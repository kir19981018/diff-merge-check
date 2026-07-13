"""diff 内容比对 / 等价性判断。

核心：把 unified diff 拆成 "规范化指纹"，在不同分支之间比对。
- 忽略行号 (上下文行的位置不同不算差异)
- 默认保留空白; 提供 strict=False 可去空白
- 新增/删除行的有序序列必须一致
- 二进制文件 svn 不返回 +/- 行，需要单独检测
"""
from __future__ import annotations

import hashlib
from dataclasses import dataclass, field

from unidiff import PatchSet


_BINARY_MARKERS = (
    "Cannot display: file marked as a binary type",
    "svn:mime-type = application/octet-stream",
    "Binary files differ",
)


def is_binary_diff(text: str) -> bool:
    """判断这段 diff 输出是否对应二进制文件（svn 无法展示）。"""
    if not text:
        return False
    return any(m in text for m in _BINARY_MARKERS)


def is_empty_diff(text: str) -> bool:
    """判断 diff 是否实质上为空（无 +/- 行）。"""
    if not text.strip():
        return True
    for line in text.splitlines():
        if line.startswith("+") and not line.startswith("+++"):
            return False
        if line.startswith("-") and not line.startswith("---"):
            return False
    return True


@dataclass
class FilePatch:
    """一个文件的全部修改，归一化后的形式。"""
    filename: str                    # 仅文件名 (去掉路径)
    added: list[str] = field(default_factory=list)
    removed: list[str] = field(default_factory=list)

    def fingerprint(self, ignore_ws: bool = True) -> str:
        """计算指纹，用于跨分支比对。"""
        norm = (lambda s: "".join(s.split())) if ignore_ws else (lambda s: s)
        body = "\n".join(
            ["A:" + norm(x) for x in self.added]
            + ["R:" + norm(x) for x in self.removed]
        )
        return hashlib.sha1(body.encode("utf-8")).hexdigest()


def parse_diff(diff_text: str) -> list[FilePatch]:
    """解析 unified diff，返回每个文件的 added/removed 行（去掉首尾的 +/-）。"""
    if not diff_text.strip():
        return []
    try:
        ps = PatchSet(diff_text)
    except Exception:
        return []
    result: list[FilePatch] = []
    for f in ps:
        fp = FilePatch(filename=(f.path or f.source_file or "?").split("/")[-1])
        for hunk in f:
            for line in hunk:
                if line.is_added:
                    fp.added.append(line.value.rstrip("\n"))
                elif line.is_removed:
                    fp.removed.append(line.value.rstrip("\n"))
        result.append(fp)
    return result


def diff_equivalent(a: str, b: str, ignore_ws: bool = True) -> bool:
    """两段 unified diff 是否等价（忽略上下文行号位置差异）。"""
    fa = parse_diff(a)
    fb = parse_diff(b)
    if len(fa) != len(fb):
        return False
    if not fa and not fb:
        # 两边都解析出 0 个 patch（可能空 diff、二进制、解析失败）
        # 不能盲目判定等价，由调用方先做 binary/empty 检查
        return True
    fa_sorted = sorted(fa, key=lambda x: x.filename)
    fb_sorted = sorted(fb, key=lambda x: x.filename)
    return all(
        x.fingerprint(ignore_ws) == y.fingerprint(ignore_ws)
        for x, y in zip(fa_sorted, fb_sorted)
    )
