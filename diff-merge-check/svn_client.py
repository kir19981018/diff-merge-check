"""SVN 仓库交互。

仓库根 (/svn) 通常没访问权限，需要按分支 URL 逐个查询。
所以 `SvnAuth` 携带一组 branch_urls，所有 log/diff 操作都遍历这些 URL。
"""
from __future__ import annotations

import re
import subprocess
import xml.etree.ElementTree as ET
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field

# trust-server-cert 在 SVN 1.12+ 已弃用，新版需要列出失败类型
_TRUST_FLAGS = [
    "--trust-server-cert-failures",
    "unknown-ca,cn-mismatch,expired,not-yet-valid,other",
]


@dataclass
class ChangedPath:
    branch: str          # 例如 "stable" / "trunk_bjs" / "publish" / "trunk"
    rel_path: str        # 去掉分支前缀后的相对路径
    full_path: str       # 完整 SVN 路径
    action: str          # "A" 新增 / "M" 修改 / "D" 删除 / "R" 替换
    rev: int


@dataclass
class SvnAuth:
    host: str                            # 仓库根 URL，用于拼绝对路径
    username: str = ""
    password: str = ""
    branch_urls: list[str] = field(default_factory=list)
    parallel: int = 6                    # 并行查询并发数

    def cli_args(self) -> list[str]:
        args = ["--non-interactive", *_TRUST_FLAGS]
        if self.username:
            args += ["--username", self.username]
        if self.password:
            args += ["--password", self.password]
        return args


def _run(cmd: list[str], timeout: int = 60) -> tuple[int, str, str]:
    """返回 (returncode, stdout, stderr)。不抛异常。"""
    proc = subprocess.run(
        cmd,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=timeout,
    )
    return proc.returncode, proc.stdout, proc.stderr


# 路径规则: /branches/branch_<name>/...  或  /trunk/...
_BRANCH_RE = re.compile(r"^/branches/branch_([^/]+)(/.*)?$")
_TRUNK_RE = re.compile(r"^/trunk(/.*)?$")


def branch_of(svn_path: str) -> tuple[str, str]:
    """解析 SVN 路径 → (branch_name, rel_path)。"""
    m = _BRANCH_RE.match(svn_path)
    if m:
        return m.group(1), m.group(2) or "/"
    m = _TRUNK_RE.match(svn_path)
    if m:
        return "trunk", m.group(1) or "/"
    return "unknown", svn_path


def _log_xml_against(rev: int, url: str, auth: SvnAuth) -> ET.Element | None:
    """对单个 URL 跑 svn log -r REV -v，返回 <log> Element 或 None。"""
    rc, out, err = _run(
        ["svn", "log", "-r", str(rev), "-v", "--xml", url, *auth.cli_args()]
    )
    if rc != 0:
        return None
    try:
        return ET.fromstring(out)
    except ET.ParseError:
        return None


def get_paths_with_props(
    rev: int, auth: SvnAuth
) -> tuple[list[ChangedPath], dict[str, str]]:
    """对配置的全部分支 URL 并行查询，返回 (paths, props)。

    props 含 author/msg/date。一个 rev 通常只改动一个分支，但合并提交可能跨分支。
    """
    seen_paths: set[str] = set()
    paths: list[ChangedPath] = []
    props: dict[str, str] = {"author": "", "msg": "", "date": ""}

    def query(url: str):
        return url, _log_xml_against(rev, url, auth)

    with ThreadPoolExecutor(max_workers=auth.parallel) as pool:
        for url, xml_root in pool.map(query, auth.branch_urls):
            if xml_root is None:
                continue
            for entry in xml_root.iter("logentry"):
                if not props["author"]:
                    a = entry.find("author")
                    m = entry.find("msg")
                    d = entry.find("date")
                    props["author"] = (a.text or "").strip() if a is not None else ""
                    props["msg"] = (m.text or "").strip() if m is not None else ""
                    props["date"] = (d.text or "").strip() if d is not None else ""
                for path_elem in entry.iter("path"):
                    # svn log -v 也会记目录变更 (Add/Delete 目录), 过滤掉,
                    # 否则后续 svn cat / 等价比都会失败, 还可能误报漏 merge.
                    kind = path_elem.attrib.get("kind", "")
                    if kind and kind != "file":
                        continue
                    full = path_elem.text or ""
                    if full in seen_paths:
                        continue
                    seen_paths.add(full)
                    branch, rel = branch_of(full)
                    paths.append(
                        ChangedPath(
                            branch=branch,
                            rel_path=rel,
                            full_path=full,
                            action=path_elem.attrib.get("action", "?"),
                            rev=rev,
                        )
                    )
    return paths, props


def get_paths(rev: int, auth: SvnAuth) -> list[ChangedPath]:
    """对配置的全部分支 URL 并行查询，找出 rev 改动了哪些路径。"""
    paths, _ = get_paths_with_props(rev, auth)
    return paths


def get_diff(rev: int, full_path: str, auth: SvnAuth) -> str:
    """拿单文件在某 revision 的 unified diff 文本。"""
    url = auth.host.rstrip("/") + full_path
    rc, out, err = _run(
        ["svn", "diff", "-c", str(rev), url, *auth.cli_args()],
        timeout=180,
    )
    if rc != 0:
        return f"<<svn diff 失败: {err.strip()[:200]}>>"
    return out


def cumulative_diff(
    pre_rev: int, post_rev: int, full_path: str, auth: SvnAuth
) -> str:
    """从 pre_rev 到 post_rev 的累计 diff (-r pre:post)。"""
    url = auth.host.rstrip("/") + full_path
    rc, out, err = _run(
        ["svn", "diff", "-r", f"{pre_rev}:{post_rev}", url, *auth.cli_args()],
        timeout=180,
    )
    if rc != 0:
        return f"<<累计 diff 失败: {err.strip()[:200]}>>"
    return out


def cat_hash(rev: int, full_path: str, auth: SvnAuth) -> str:
    """对 file@rev 求 SHA1，用于二进制文件等价比对。"""
    import hashlib

    data = cat_bytes(rev, full_path, auth)
    if not data:
        return ""
    return hashlib.sha1(data).hexdigest()


def cat_bytes(rev: int, full_path: str, auth: SvnAuth) -> bytes:
    """拉取 file@rev 原始字节内容。失败返回 b''。"""
    url = auth.host.rstrip("/") + full_path + f"@{rev}"
    proc = subprocess.run(
        ["svn", "cat", url, *auth.cli_args()],
        capture_output=True,
        timeout=180,
    )
    if proc.returncode != 0:
        return b""
    return proc.stdout


def head_hash(full_path: str, auth: SvnAuth) -> str:
    """获取文件当前 HEAD 内容的 SHA1。文件不存在或被删除返回空字符串。"""
    import hashlib

    url = auth.host.rstrip("/") + full_path
    proc = subprocess.run(
        ["svn", "cat", url, *auth.cli_args()],
        capture_output=True,
        timeout=180,
    )
    if proc.returncode != 0:
        return ""
    return hashlib.sha1(proc.stdout).hexdigest()


def branch_name_of_url(branch_url: str) -> str:
    """https://.../trunk -> trunk; .../branches/branch_stable -> stable"""
    s = branch_url.rstrip("/")
    m = re.search(r"/branches/branch_([^/]+)$", s)
    if m:
        return m.group(1)
    m = re.search(r"/trunk$", s)
    if m:
        return "trunk"
    return s.rsplit("/", 1)[-1]


def head_hashes_for_path(
    rel_path: str, auth: SvnAuth, branches: list[str] | None = None,
    timeout: int = 30, parallel: int = 12,
) -> dict[str, str]:
    """对 auth 配置的所有分支 (或指定 branches), 拉 rel_path 的 HEAD hash。

    返回 {branch_name: sha1}; 文件不存在 / 拉取失败 → ""。
    """
    import hashlib

    bytes_map = head_bytes_for_path(
        rel_path, auth, branches=branches,
        timeout=timeout, parallel=parallel,
    )
    return {
        bn: (hashlib.sha1(b).hexdigest() if b else "")
        for bn, b in bytes_map.items()
    }


def head_bytes_for_path(
    rel_path: str, auth: SvnAuth, branches: list[str] | None = None,
    timeout: int = 30, parallel: int = 12,
) -> dict[str, bytes]:
    """对 auth 配置的所有分支 (或指定 branches), 拉 rel_path 的 HEAD 原始字节。

    返回 {branch_name: bytes}; 文件不存在 / 拉取失败 → b""。
    """
    selected = []
    for url in auth.branch_urls:
        bn = branch_name_of_url(url)
        if branches is not None and bn not in branches:
            continue
        selected.append((bn, url))

    def fetch(item):
        bn, url = item
        full = url.rstrip("/") + rel_path
        try:
            proc = subprocess.run(
                ["svn", "cat", full, *auth.cli_args()],
                capture_output=True, timeout=timeout,
            )
        except subprocess.TimeoutExpired:
            return bn, b""
        if proc.returncode != 0 or not proc.stdout:
            return bn, b""
        return bn, proc.stdout

    out: dict[str, bytes] = {}
    with ThreadPoolExecutor(max_workers=parallel) as pool:
        for bn, b in pool.map(fetch, selected):
            out[bn] = b
    return out


def _get_revprop(rev: int, prop: str, auth: SvnAuth) -> str:
    """从任一可访问分支拿 revision 的属性 (author/log)。"""
    for url in auth.branch_urls:
        xml_root = _log_xml_against(rev, url, auth)
        if xml_root is None:
            continue
        elem = xml_root.find(f".//{prop}")
        if elem is not None and elem.text:
            return elem.text.strip()
    return ""


def get_log_message(rev: int, auth: SvnAuth) -> str:
    return _get_revprop(rev, "msg", auth)


def get_author(rev: int, auth: SvnAuth) -> str:
    return _get_revprop(rev, "author", auth)


def get_revprops_batch(
    revs: list[int], auth: SvnAuth
) -> dict[int, dict[str, str]]:
    """一次性拿一组 rev 的 author/msg/date。"""
    out: dict[int, dict[str, str]] = {r: {"author": "", "msg": "", "date": ""} for r in revs}
    remaining = set(revs)
    for url in auth.branch_urls:
        if not remaining:
            break
        # 一次查多个 rev: -r 不支持列表，用多个 -r 也不行；只能逐 rev 查
        for rev in list(remaining):
            xml_root = _log_xml_against(rev, url, auth)
            if xml_root is None:
                continue
            for entry in xml_root.iter("logentry"):
                a = entry.find("author")
                m = entry.find("msg")
                d = entry.find("date")
                out[rev] = {
                    "author": (a.text or "").strip() if a is not None else "",
                    "msg": (m.text or "").strip() if m is not None else "",
                    "date": (d.text or "").strip() if d is not None else "",
                }
                remaining.discard(rev)
                break
    return out
