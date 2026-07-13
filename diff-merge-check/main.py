"""bug 漏 merge 检测 PoC。

核心思路：
- 单个 bug: 对比该 bug 在不同分支的提交内容是否等价
- 多个 bug: 把多个 bug 的全部提交并起来，按 (路径, 分支) 聚合后对比"提交内容和"

用法:
    python main.py --issue 838286
    python main.py --issue 838286,834264,805955
"""
from __future__ import annotations

import argparse
import configparser
import sys
import webbrowser
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path

import compass_client
import redmine_client
import svn_client
from diff_compare import diff_equivalent, is_binary_diff, is_empty_diff
from report import render_html
from xlsx_render import (
    load_xlsx_bytes, WorkbookData, xlsx_views_equivalent,
    xlsx_semantic_hash, xlsx_semantic_hash_for_ids,
    xlsx_changed_ids_per_sheet,
)


@dataclass
class CommitInfo:
    """单条 commit 的展示信息（不参与等价判断）。"""
    rev: int
    full_path: str
    action: str
    diff_text: str = ""
    log: str = ""
    author: str = ""
    from_issue: int = 0     # 来源 bug 单号（聚合多单时区分）


@dataclass
class BranchView:
    """指定 (分支, 文件) 上、本次检测涉及的全部 bug 的全部提交聚合。"""
    branch: str
    rel_path: str
    full_path: str
    commits: list[CommitInfo] = field(default_factory=list)
    is_binary: bool = False
    final_hash: str = ""        # 二进制: 末 commit 后内容 SHA1
    cumulative_diff: str = ""   # 文本: 从 first_rev-1 到 last_rev 的累计 diff
    xlsx_data: WorkbookData | None = None          # xlsx: 末次提交后的表格
    xlsx_before_data: WorkbookData | None = None   # xlsx: 首次提交前的表格
    # xlsx: 真"本 bug 改动" id 集合 (commit-by-commit 累加,
    # 排除 [first_rev, last_rev] 区间内别 bug 提交带来的行)
    xlsx_real_changed_ids: dict[str, set[str]] = field(default_factory=dict)
    # 覆写 issues 的最终展示值 (用于过滤 carry-only issue), None = 用 commits 推算
    issues_override: list[int] | None = None

    @property
    def first_rev(self) -> int:
        return min(c.rev for c in self.commits)

    @property
    def last_rev(self) -> int:
        return max(c.rev for c in self.commits)

    @property
    def is_xlsx(self) -> bool:
        return self.rel_path.lower().endswith(".xlsx")

    @property
    def issues(self) -> list[int]:
        if self.issues_override is not None:
            return list(self.issues_override)
        seen = []
        for c in self.commits:
            if c.from_issue and c.from_issue not in seen:
                seen.append(c.from_issue)
        return seen

    @property
    def is_effectively_empty(self) -> bool:
        """本 BV 上本 issue 的 commit 是否实质为"无内容贡献".

        典型场景:
        - 文本: 所有 commit 的 svn diff -c 输出无 +/- 行 (props-only / record-only)
        - xlsx: 没有任何真本 bug 改动 id (按 cat 逐 rev 累加为空)
        - 非 xlsx 二进制: 没法靠 diff_text 判, 只能保守 False
        """
        if self.is_xlsx:
            return not any(self.xlsx_real_changed_ids.values())
        if self.is_binary:
            return False
        return all(
            (not c.diff_text) or is_empty_diff(c.diff_text)
            for c in self.commits
        )


@dataclass
class PathGroup:
    """同一逻辑路径在各分支的提交集合。"""
    rel_path: str
    branch_views: list[BranchView] = field(default_factory=list)
    all_equivalent: bool = False
    diff_groups: list[list[str]] = field(default_factory=list)  # 等价分组（按分支名）
    # 跨所有配置分支的 HEAD 比对（用于发现工具 merge 后是否真的同步)
    head_hashes: dict[str, str] = field(default_factory=dict)  # branch -> sha1 ("" = 不存在)
    head_groups: list[list[str]] = field(default_factory=list)  # 按 hash 分组的分支名
    head_synced: bool | None = None  # True=全部一致 / False=有差异 / None=未检查或全不存在
    # 按 merge chain 判定的漏点 / 警告 (HEAD 维度)
    leak_msgs: list[str] = field(default_factory=list)
    chain_warnings: list[str] = field(default_factory=list)
    # 本 issue 在上游(chain[0]=trunk_bjs/trunk)是否有实质(非空)提交.
    # HEAD 维度对非 xlsx 走整文件 sha1, 会把"别单造成的跨分支差异"误算真漏.
    # 只有本单在上游真改过此文件, HEAD 不一致才可能是本单漏 merge.
    top_real_commit: bool = False
    # commit 维度是否存在"下游层缺本单提交"(missing): 上游层有 commit、
    # 下游某层无 → True. 用于区分 commit_synced=True 的两种来源:
    #   全层都有真实等价 commit (False) → 信任 commit, HEAD 差异属别单, 不算漏;
    #   下游 missing 走兜底       (True)  → 需 HEAD 兜底判真漏 (record-only / 真漏).
    commit_has_missing: bool = False
    # 按 merge chain 判定的 commit 维度 verdict (优先级 > HEAD)
    commit_synced: bool | None = None
    commit_leak_msgs: list[str] = field(default_factory=list)
    commit_chain_warnings: list[str] = field(default_factory=list)
    # HEAD 行级细节 (仅 xlsx 路径 + head_synced=False 时填充, 让用户能看到具体不同步的行)
    head_xlsx_data: dict[str, "WorkbookData | None"] = field(default_factory=dict)
    head_xlsx_interest: dict[str, set[str]] = field(default_factory=dict)  # sheet -> ids


@dataclass
class IssueReport:
    issue_ids: list[int]
    revisions: list[int]                 # 全部bug的全部revision并集（去重）
    rev_to_issue: dict[int, int] = field(default_factory=dict)
    path_groups: list[PathGroup] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
    merge_chain: list[list[str]] = field(default_factory=list)
    # 每个 issue 来源: "input" / "#xxx 子单" / "#xxx 关联单" / "#xxx 父单"
    issue_source: dict[int, str] = field(default_factory=dict)


def _build_branch_view(
    branch: str, rel_path: str, full_path: str,
    commits: list[CommitInfo], auth: svn_client.SvnAuth,
) -> BranchView:
    """聚合 commit -> BranchView，计算 final_hash / cumulative_diff。"""
    bv = BranchView(branch=branch, rel_path=rel_path, full_path=full_path,
                    commits=sorted(commits, key=lambda c: c.rev))
    # xlsx 永远当 binary 处理: merge 工具的 record-only 提交 svn diff 输出空,
    # 仅靠 diff_text 嗅探会漏判 → 直接按文件后缀强制
    bv.is_binary = bv.is_xlsx or any(
        is_binary_diff(c.diff_text) for c in bv.commits
    )

    last_rev = bv.last_rev
    first_rev = bv.first_rev

    if bv.is_binary:
        try:
            bv.final_hash = svn_client.cat_hash(last_rev, full_path, auth)
        except Exception:
            bv.final_hash = ""
        if bv.is_xlsx:
            # xlsx: 每个本 bug rev 单独 cat(rev-1) vs cat(rev),
            # 取并集作为真改动 ids. 不能跨 rev 复用 prev (中间会夹别 bug 提交).
            sorted_revs = sorted({c.rev for c in bv.commits})
            accum: dict[str, set[str]] = {}
            last_curr_data: WorkbookData | None = None
            first_prev_data: WorkbookData | None = None
            for i, r in enumerate(sorted_revs):
                try:
                    prev_bytes = svn_client.cat_bytes(r - 1, full_path, auth)
                    prev_data = (
                        load_xlsx_bytes(prev_bytes) if prev_bytes else None
                    )
                except Exception:
                    prev_data = None
                try:
                    cur_bytes = svn_client.cat_bytes(r, full_path, auth)
                    curr_data = (
                        load_xlsx_bytes(cur_bytes) if cur_bytes else None
                    )
                except Exception:
                    curr_data = None
                if i == 0:
                    first_prev_data = prev_data
                if curr_data is not None:
                    pair = xlsx_changed_ids_per_sheet(curr_data, prev_data)
                    for s, ids in pair.items():
                        if ids:
                            accum.setdefault(s, set()).update(ids)
                last_curr_data = curr_data
            bv.xlsx_data = last_curr_data
            bv.xlsx_before_data = first_prev_data
            bv.xlsx_real_changed_ids = accum
    else:
        # 文本: 拼每个 commit 的 patch (svn diff -c REV), 而非 svn diff 区间.
        # 区间 diff 会把 [first_rev, last_rev] 间别 bug 的提交混入.
        sorted_commits = sorted(bv.commits, key=lambda c: c.rev)
        diffs = [c.diff_text for c in sorted_commits if c.diff_text]
        bv.cumulative_diff = "\n".join(diffs)
    return bv


def _branch_views_equivalent(a: BranchView, b: BranchView) -> bool:
    if a.is_binary != b.is_binary:
        return False
    # 双方都 props-only / 无实质改动 → 视为等价 (commit 维度都没贡献),
    # 避免单空一方拉出独立组导致假阳 leak. 真不一致由 HEAD 兜底.
    if a.is_effectively_empty and b.is_effectively_empty:
        return True
    if a.is_binary:
        # xlsx 用本次改动行的内容比 (zip 元数据/无关提交噪声不可靠)
        if a.is_xlsx and b.is_xlsx:
            if a.xlsx_data is not None and b.xlsx_data is not None:
                return xlsx_views_equivalent(
                    a.xlsx_data, a.xlsx_before_data,
                    b.xlsx_data, b.xlsx_before_data,
                    a_changed=a.xlsx_real_changed_ids or None,
                    b_changed=b.xlsx_real_changed_ids or None,
                )
            return bool(a.final_hash) and a.final_hash == b.final_hash
        return bool(a.final_hash) and a.final_hash == b.final_hash
    return diff_equivalent(a.cumulative_diff, b.cumulative_diff)


def check_issues(
    issue_ids: list[int],
    project_code: str,
    auth: svn_client.SvnAuth,
    compass_url: str,
    max_workers: int = 16,
    exclude_auto_export: bool = True,
) -> IssueReport:
    from concurrent.futures import ThreadPoolExecutor, as_completed

    rep = IssueReport(issue_ids=issue_ids, revisions=[])

    # 1. 并发聚合 compass revisions (issue_id → revs)
    def fetch_revs(iid: int):
        try:
            return iid, compass_client.get_revisions(
                iid, project_code, compass_url,
            ), None
        except Exception as e:
            return iid, [], str(e)

    print(f"      [1/3.1] compass.svn_diffs × {len(issue_ids)} (并发)", flush=True)
    issue_to_revs: dict[int, list[int]] = {}
    with ThreadPoolExecutor(max_workers=max_workers) as ex:
        for iid, revs, err in ex.map(fetch_revs, issue_ids):
            if err:
                rep.errors.append(f"#{iid} compass.svn_diffs 失败: {err}")
                continue
            if not revs:
                rep.errors.append(f"#{iid} 无关联 SVN 提交")
                continue
            issue_to_revs[iid] = revs
    # 按 issue_ids 输入顺序遍历, 保留 rev_to_issue 首次归属
    all_revs: list[int] = []
    for iid in issue_ids:
        for r in issue_to_revs.get(iid, []):
            if r not in rep.rev_to_issue:
                rep.rev_to_issue[r] = iid
                all_revs.append(r)
    rep.revisions = sorted(all_revs)
    if not all_revs:
        return rep
    print(f"      [1/3.1] revisions: {len(rep.revisions)}", flush=True)

    # 2. 并发拉每个 rev 的 changed paths + log props
    print(
        f"      [1/3.2] svn log -v × {len(rep.revisions)} (并发)", flush=True,
    )

    def fetch_paths(rev: int):
        try:
            paths, props = svn_client.get_paths_with_props(rev, auth)
            return rev, paths, props, None
        except Exception as e:
            return rev, [], {}, str(e)

    rev_paths: dict[int, tuple[list, dict]] = {}
    with ThreadPoolExecutor(max_workers=max_workers) as ex:
        for rev, paths, props, err in ex.map(fetch_paths, rep.revisions):
            if err:
                rep.errors.append(f"svn log r{rev} 失败: {err}")
                continue
            rev_paths[rev] = (paths, props)

    # 2.5 过滤"Export Asset Auto Commit"自动导出提交 (大模型/贴图批量导出单).
    # 这类 rev 的 commit msg 形如 "refs #xxx Export Asset Auto Commit!!!",
    # 是引擎导出工具自动生成的资源提交, 往往只在 trunk_bjs 导出未合下游,
    # 会淹没真正的 bug 修复漏检. 默认排除, --keep-auto-export 可保留.
    if exclude_auto_export:
        dropped = [
            rev for rev, (_p, props) in rev_paths.items()
            if "Export Asset Auto Commit" in props.get("msg", "")
        ]
        for rev in dropped:
            rev_paths.pop(rev, None)
        if dropped:
            print(
                f"      [1/3.2] 已排除 {len(dropped)} 个 Export Asset 自动导出提交 "
                f"(--keep-auto-export 可保留)",
                flush=True,
            )

    # 3. 并发拉每个 (rev, path) 的 diff
    diff_tasks: list[tuple[int, str]] = []
    for rev, (paths, _props) in rev_paths.items():
        for p in paths:
            diff_tasks.append((rev, p.full_path))
    print(
        f"      [1/3.3] svn diff × {len(diff_tasks)} (并发)", flush=True,
    )

    def fetch_diff(args):
        rev, full_path = args
        try:
            return (rev, full_path), svn_client.get_diff(rev, full_path, auth)
        except Exception as e:
            return (rev, full_path), f"<<svn diff 失败: {e}>>"

    diff_map: dict[tuple[int, str], str] = {}
    with ThreadPoolExecutor(max_workers=max_workers) as ex:
        for key, dt in ex.map(fetch_diff, diff_tasks):
            diff_map[key] = dt

    # 4. 装桶 (rel_path, branch) → CommitInfo
    bucket: dict[tuple[str, str], list[tuple[str, CommitInfo]]] = defaultdict(list)
    for rev, (paths, props) in rev_paths.items():
        log_msg = props.get("msg", "")
        author = props.get("author", "")
        from_issue = rep.rev_to_issue.get(rev, 0)
        for p in paths:
            dt = diff_map.get((rev, p.full_path), "")
            ci = CommitInfo(
                rev=p.rev, full_path=p.full_path, action=p.action,
                diff_text=dt, log=log_msg, author=author,
                from_issue=from_issue,
            )
            bucket[(p.rel_path, p.branch)].append((p.full_path, ci))

    # 5. 构建 PathGroup -> BranchView，做等价分组 (build_branch_view 内含 svn cat, 也并发)
    print(
        f"      [1/3.4] BranchView (含 svn cat) × {len(bucket)} (并发)",
        flush=True,
    )

    def build_one(item):
        (rel_path, branch), entries = item
        full_path = entries[0][0]
        commits = [ci for _, ci in entries]
        return rel_path, _build_branch_view(branch, rel_path, full_path, commits, auth)

    by_rel_path: dict[str, list[BranchView]] = defaultdict(list)
    with ThreadPoolExecutor(max_workers=max_workers) as ex:
        for rel_path, bv in ex.map(build_one, list(bucket.items())):
            by_rel_path[rel_path].append(bv)

    for rel_path, views in by_rel_path.items():
        grp = PathGroup(rel_path=rel_path, branch_views=views)
        equiv: list[list[int]] = []
        for i, v in enumerate(views):
            placed = False
            for bk in equiv:
                ref = views[bk[0]]
                if _branch_views_equivalent(v, ref):
                    bk.append(i)
                    placed = True
                    break
            if not placed:
                equiv.append([i])
        grp.diff_groups = [[views[i].branch for i in bk] for bk in equiv]
        grp.all_equivalent = len(equiv) == 1
        rep.path_groups.append(grp)

    return rep


def refine_with_chain_interest(
    rep: IssueReport, chain: list[list[str]],
) -> None:
    """用 chain 第一层 (源头分支) 的 changed_ids 作为基准, 收紧每个
    PathGroup 的 effective changed_ids, 重新计算 equiv / diff_groups。

    解决: 下游分支的 svn merge commit 一次合并多 bug, 把别 bug 的改动也
    塞进本 bug 的 commit, 导致 BV.xlsx_real_changed_ids 被污染, equiv
    误判 + 渲染显示别 bug 的 id 行。

    策略: source = chain[0] 上 BV 的 changed_ids 并集 (per sheet).
    - source 非空 → 把所有 BV 的 effective 都替换为 source.
    - source 空 (chain[0] 无 commit) → 不动 (退化到原 per-BV 真值).
    """
    if not chain:
        return
    top_layer = set(chain[0])
    for grp in rep.path_groups:
        if not any(bv.is_xlsx for bv in grp.branch_views):
            continue
        source: dict[str, set[str]] = {}
        for bv in grp.branch_views:
            if bv.branch not in top_layer:
                continue
            for s, ids in bv.xlsx_real_changed_ids.items():
                if ids:
                    source.setdefault(s, set()).update(ids)
        if not any(source.values()):
            continue
        for bv in grp.branch_views:
            if bv.is_xlsx:
                bv.xlsx_real_changed_ids = {
                    s: set(ids) for s, ids in source.items()
                }
        views = grp.branch_views
        equiv: list[list[int]] = []
        for i, v in enumerate(views):
            placed = False
            for bk in equiv:
                if _branch_views_equivalent(v, views[bk[0]]):
                    bk.append(i)
                    placed = True
                    break
            if not placed:
                equiv.append([i])
        grp.diff_groups = [[views[i].branch for i in bk] for bk in equiv]
        grp.all_equivalent = len(equiv) == 1


def filter_carry_only_issues(
    rep: IssueReport, chain: list[list[str]],
) -> None:
    """过滤下游 BV 的 carry-only issue.

    场景: 下游分支 (stable/publish) 一次 svn merge commit 携带多 issue 的 rev,
    compass 也把这条 merge commit 关联给所有被 ref 的 issue. 但实际"碰了文件"
    的 issue 可能只是其中一部分.

    判定规则: issue X 在 chain[0] (trunk_bjs/trunk) 全局有 source → 它的真改动应
    在 trunk-side 体现. 若 X 在某 PathGroup 的 trunk-side BV 不出现, 仅在下游
    BV 出现 → X 不是真改了该 path, 是 carry-only, 从下游 BV.issues 过滤.

    若 X 在 chain[0] 全局都没出现 → 它本来就只活在下游 (hot-fix only-stable),
    保留, 避免误杀.
    """
    if not chain:
        return
    top_layer = set(chain[0])
    issues_with_top_source: set[int] = set()
    for grp in rep.path_groups:
        for bv in grp.branch_views:
            if bv.branch not in top_layer:
                continue
            for c in bv.commits:
                if c.from_issue:
                    issues_with_top_source.add(c.from_issue)

    for grp in rep.path_groups:
        path_top_issues: set[int] = set()
        for bv in grp.branch_views:
            if bv.branch not in top_layer:
                continue
            for c in bv.commits:
                if c.from_issue:
                    path_top_issues.add(c.from_issue)
        for bv in grp.branch_views:
            if bv.branch in top_layer:
                continue
            raw: list[int] = []
            for c in bv.commits:
                if c.from_issue and c.from_issue not in raw:
                    raw.append(c.from_issue)
            kept: list[int] = []
            for iid in raw:
                if iid in path_top_issues:
                    kept.append(iid)
                    continue
                if iid not in issues_with_top_source:
                    kept.append(iid)
                    continue
                # carry-only: 此 issue 全局有 trunk source, 但此 path 的 trunk
                # 端没改 → 下游的它来自 svn merge 携带, 过滤
            if len(kept) != len(raw):
                bv.issues_override = kept


def parse_merge_chain(s: str) -> list[list[str]]:
    """'trunk_bjs,trunk=>stable=>publish' → [['trunk_bjs','trunk'],['stable'],['publish']]

    同层 (逗号): 合线分支, 取并集; 内部不一致视为合线正常态, 不算漏.
    层间 (=>): 上游→下游 merge 方向, 上层有内容下层缺/不同 → 漏 merge.
    """
    layers: list[list[str]] = []
    for part in (s or "").split("=>"):
        bs = [b.strip() for b in part.split(",") if b.strip()]
        if bs:
            layers.append(bs)
    return layers


def verdict_by_chain(
    hashes: dict[str, str], chain: list[list[str]],
    missing_label: str = "整文件缺失",
    treat_missing_as_leak: bool = True,
) -> tuple[bool, list[str], list[str]]:
    """按 merge chain 判定 (synced, leak_msgs, warnings).

    hashes: {branch: hash 或 ""}; "" = 该分支无此文件.
    missing_label: 下层 sigs 全空时的漏点描述
        - HEAD 维度: "整文件缺失" (文件物理不存在)
        - commit 维度: "无本 bug 提交" (有可能 record-only / 漏 merge / 物理缺)
    treat_missing_as_leak:
        - True (HEAD): 下层 missing 直接判 leak.
        - False (commit): 下层 missing 仅记 warning, 由 HEAD 维度兜底判定.
    规则:
      - 同层多分支 → 取并集 sigs; sigs 含 >1 个 → 合线状态, 不能判上→下, 标 warning.
      - 上层全 missing → 跳过此层间检查 (没源, 无法判).
      - 上层有 (统一 hash), 下层 missing → 漏 (整文件未 merge 下去).
      - 上层有 X, 下层有 Y != X (单一) → 漏 (内容不一致).
      - 下层多分支: X 在下层 sigs 中 → 其余分支未同步 (warning); 否则漏.
    """
    layer_sigs: list[set[str]] = []
    for layer in chain:
        present = {hashes.get(b, "") for b in layer if hashes.get(b, "")}
        layer_sigs.append(present)

    leaks: list[str] = []
    warnings: list[str] = []
    for i in range(1, len(chain)):
        u_sigs = layer_sigs[i - 1]
        l_sigs = layer_sigs[i]
        u_name = "+".join(chain[i - 1])
        l_name = "+".join(chain[i])
        if not u_sigs:
            continue  # 上层都没该文件, 无源可判
        if len(u_sigs) > 1:
            warnings.append(
                f"{u_name} 合线分支内部状态不一致 (常态), 跳过 → {l_name} 比较"
            )
            continue
        u_hash = next(iter(u_sigs))
        if not l_sigs:
            msg = f"{u_name} → {l_name} {missing_label}"
            if treat_missing_as_leak:
                leaks.append(msg)
            else:
                warnings.append(msg + " (HEAD 兜底)")
            continue
        if u_hash in l_sigs:
            if len(l_sigs) > 1:
                missing = [
                    b for b in chain[i]
                    if hashes.get(b, "") and hashes.get(b, "") != u_hash
                ]
                if missing:
                    warnings.append(
                        f"{l_name} 内部部分分支未同步上游: {','.join(missing)}"
                    )
        else:
            leaks.append(f"{u_name} → {l_name} 内容不一致")
    return (len(leaks) == 0), leaks, warnings


def compute_commit_chain_verdict(
    rep: IssueReport, chain: list[list[str]],
) -> None:
    """对每个 PathGroup, 基于 commit 等价分组按 chain 判 commit 维度同步。

    sig 来源: branch 在 diff_groups 中所属分组的 index → 'g{n}'。
              chain 中出现但该 grp 没该分支提交 → sig=""  (没 commit)。
    """
    if not chain:
        for grp in rep.path_groups:
            grp.commit_synced = None
        return
    chain_branches = {b for layer in chain for b in layer}
    top_layer = set(chain[0]) if chain else set()
    for grp in rep.path_groups:
        # 本单在上游(chain[0])是否有实质提交 (非 effectively_empty).
        grp.top_real_commit = any(
            bv.branch in top_layer and not bv.is_effectively_empty
            for bv in grp.branch_views
        )
        sigs: dict[str, str] = {}
        for gi, group in enumerate(grp.diff_groups):
            for br in group:
                sigs[br] = f"g{gi}"
        # effective_empty 的 BV (props-only / record-only / 无 xlsx 真改动) 视同
        # 无 commit 贡献, sig 强制空, 让 verdict 走 missing_label 兜底, 由 HEAD 判.
        empty_branches: set[str] = set()
        for bv in grp.branch_views:
            if bv.is_effectively_empty:
                empty_branches.add(bv.branch)
        chain_sigs = {
            b: ("" if b in empty_branches else sigs.get(b, ""))
            for b in chain_branches
        }
        if not any(chain_sigs.values()):
            # chain 上所有分支都没 commit / 都是空 → 视为同步
            grp.commit_synced = True
            continue
        # 是否存在 missing: 上游层(已出现本单 commit)之后, 某下游层无 commit.
        seen_commit = False
        has_missing = False
        for layer in chain:
            layer_has = any(chain_sigs.get(b) for b in layer)
            if layer_has:
                seen_commit = True
            elif seen_commit:
                has_missing = True
        grp.commit_has_missing = has_missing
        synced, leaks, warns = verdict_by_chain(
            chain_sigs, chain,
            missing_label="无本 bug 提交",
            treat_missing_as_leak=False,
        )
        grp.commit_synced = synced
        grp.commit_leak_msgs = leaks
        grp.commit_chain_warnings = warns


def check_head_sync(
    rep: IssueReport, auth: svn_client.SvnAuth,
    branches: list[str] | None = None,
    chain: list[list[str]] | None = None,
    progress: bool = True,
    max_workers: int = 16,
) -> None:
    """对每个 PathGroup 拉跨分支 HEAD 内容, 按 merge chain 判定同步.

    chain 为空 → 退化到旧逻辑 (任两分支 hash 不同即报漏).
    chain 给定 → 只看链上层间是否同步, 同层多分支(合线)视为正常.
    branches=None 时检查 auth.branch_urls 全部分支.
    """
    import hashlib
    from concurrent.futures import ThreadPoolExecutor, as_completed

    total = len(rep.path_groups)

    def process(idx_grp):
        i, grp = idx_grp
        is_xlsx = grp.rel_path.lower().endswith(".xlsx")
        try:
            byts = svn_client.head_bytes_for_path(
                grp.rel_path, auth, branches=branches,
            )
        except Exception as e:
            return i, grp, f"HEAD 比对失败 {grp.rel_path}: {e}"
        hashes: dict[str, str] = {}
        if is_xlsx:
            interest: dict[str, set[str]] = {}
            for bv in grp.branch_views:
                if bv.xlsx_data is None:
                    continue
                # 优先用 commit-by-commit 累加的真改动 ids;
                # 没有时 (老数据 / 加载失败) 兜底 after-vs-before.
                ch = bv.xlsx_real_changed_ids or xlsx_changed_ids_per_sheet(
                    bv.xlsx_data, bv.xlsx_before_data,
                )
                for s, ids in ch.items():
                    interest.setdefault(s, set()).update(ids)
            if not any(interest.values()):
                for bn, b in byts.items():
                    hashes[bn] = xlsx_semantic_hash(b) if b else ""
            else:
                grp.head_xlsx_interest = interest
                for bn, b in byts.items():
                    if not b:
                        hashes[bn] = ""
                        grp.head_xlsx_data[bn] = None
                        continue
                    head_wb = load_xlsx_bytes(b)
                    grp.head_xlsx_data[bn] = head_wb
                    hashes[bn] = xlsx_semantic_hash_for_ids(head_wb, interest)
        else:
            for bn, b in byts.items():
                if not b:
                    hashes[bn] = ""
                else:
                    hashes[bn] = hashlib.sha1(b).hexdigest()
        grp.head_hashes = hashes
        groups: dict[str, list[str]] = {}
        for bn, h in hashes.items():
            groups.setdefault(h, []).append(bn)
        ordered = sorted(groups.items(), key=lambda kv: -len(kv[1]))
        grp.head_groups = [g for _, g in ordered]

        if chain:
            chain_branches = {b for layer in chain for b in layer}
            chain_hashes = {b: hashes.get(b, "") for b in chain_branches}
            if not any(chain_hashes.values()):
                # chain 上各分支当前都没此文件 (例: 文件已被全分支删除).
                # commit 维度的历史差异在 HEAD 已不存在, 视为同步.
                grp.head_synced = True
            else:
                synced, leaks, warns = verdict_by_chain(chain_hashes, chain)
                grp.head_synced = synced
                grp.leak_msgs = leaks
                grp.chain_warnings = warns
        else:
            nonempty = [h for h in hashes.values() if h]
            if not nonempty:
                grp.head_synced = True
            else:
                grp.head_synced = len(set(nonempty)) == 1
        return i, grp, None

    done = 0
    with ThreadPoolExecutor(max_workers=max_workers) as ex:
        futs = [
            ex.submit(process, (i, grp))
            for i, grp in enumerate(rep.path_groups, 1)
        ]
        for fut in as_completed(futs):
            _i, _grp, err = fut.result()
            if err:
                rep.errors.append(err)
            done += 1
            if progress and (done % 20 == 0 or done == total):
                print(f"      HEAD 比对进度: {done}/{total}", flush=True)


def load_config(path: Path) -> configparser.ConfigParser:
    if not path.exists():
        sys.exit(
            f"找不到配置文件 {path}\n"
            f"请把 config.ini.example 复制为 config.ini 并填写。"
        )
    cfg = configparser.ConfigParser()
    cfg.read(path, encoding="utf-8")
    return cfg


def parse_issue_ids(s: str) -> list[int]:
    out = []
    for token in s.replace(";", ",").split(","):
        token = token.strip().lstrip("#")
        if not token:
            continue
        try:
            out.append(int(token))
        except ValueError:
            sys.exit(f"非法 bug 单号: {token!r}")
    if not out:
        sys.exit("--issue 至少传一个单号")
    return out


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="bug 漏 merge 检测 PoC")
    parser.add_argument(
        "--issue", required=True,
        help="bug 单号；多个用逗号分隔，如 --issue 838286,834264",
    )
    parser.add_argument("--config", default="config.ini", help="配置文件路径")
    parser.add_argument(
        "--output", default=None,
        help="HTML 报告输出路径，默认 reports/issue_<id>.html",
    )
    parser.add_argument(
        "--no-open", action="store_true", help="生成后不自动打开浏览器"
    )
    parser.add_argument(
        "--no-related", action="store_true",
        help="禁用 Redmine 关联单/子单自动发现; 默认会自动展开",
    )
    parser.add_argument(
        "--include-parent", action="store_true",
        help="自动发现时同时拉父单 (默认只拉子单 + 关联单)",
    )
    parser.add_argument(
        "--related-depth", type=int, default=1,
        help="(已弃用, 子树永远全展开; 仅历史兼容保留)",
    )
    parser.add_argument(
        "--full-relations", action="store_true",
        help="对后代树每个节点都查关联单 (慢, 默认仅查 seed 自身的关联)",
    )
    parser.add_argument(
        "--no-head", action="store_true",
        help="禁用跨分支 HEAD 比对 (默认会做, 用于发现工具 merge 是否真同步)",
    )
    parser.add_argument(
        "--head-branches", default="",
        help="HEAD 比对仅限定这些分支 (逗号分隔), 默认 = merge-chain 内所有分支",
    )
    parser.add_argument(
        "--merge-chain",
        default="trunk_bjs,trunk=>stable=>publish",
        help=(
            "merge 链, 例: 'trunk_bjs,trunk=>stable=>publish'. "
            "同层逗号表示合线分支 (内部不一致视为正常), "
            "=> 表示 merge 方向 (上层→下层缺/不同则报漏). "
            "传空串关闭, 退化到旧的'任两分支 hash 不同即报漏'"
        ),
    )
    parser.add_argument(
        "--keep-auto-export", action="store_true",
        help=(
            "保留 'Export Asset Auto Commit' 自动导出提交 (大模型/贴图批量导出单). "
            "默认排除这类资源导出提交, 避免淹没真正的 bug 修复漏检"
        ),
    )
    parser.add_argument(
        "--dump-json", default="",
        help="额外把每条 PathGroup verdict (含真漏明细) 写到 JSON, 给二次复核用",
    )
    args = parser.parse_args(argv)

    issue_ids = parse_issue_ids(args.issue)
    seed_ids = list(issue_ids)
    cfg_path = Path(args.config)
    cfg = load_config(cfg_path)
    branches_raw = cfg["svn"].get("branches", "")
    branch_urls = [
        line.strip()
        for chunk in branches_raw.replace(",", "\n").splitlines()
        if (line := chunk.strip())
    ]
    if not branch_urls:
        sys.exit("config.ini [svn].branches 必须至少配置一个分支 URL")
    auth = svn_client.SvnAuth(
        host=cfg["svn"]["host"].strip(),
        username=cfg["svn"].get("username", "").strip(),
        password=cfg["svn"].get("password", "").strip(),
        branch_urls=branch_urls,
    )
    project_code = cfg["compass"].get("project_code", "H72").strip()
    compass_url = cfg["compass"].get(
        "base_url", "http://compass.odin.netease.com"
    ).strip()
    redmine_host = cfg["redmine"].get("host", "").strip() if cfg.has_section("redmine") else ""
    redmine_key = cfg["redmine"].get("api_key", "").strip() if cfg.has_section("redmine") else ""

    issue_source: dict[int, str] = {i: "input" for i in issue_ids}
    if not args.no_related:
        if not redmine_host or not redmine_key:
            print("[!] 未配置 [redmine].host / api_key, 跳过关联单自动发现")
        else:
            try:
                expanded, src_map = redmine_client.expand_related_issues(
                    issue_ids, redmine_host, redmine_key,
                    include_children=True, include_relations=True,
                    include_parent=args.include_parent,
                    full_relations=args.full_relations,
                    max_depth=args.related_depth,
                )
                added = [i for i in expanded if i not in issue_source]
                if added:
                    print(
                        f"[+] Redmine 扩展 {len(added)} 个关联/子单: "
                        + ", ".join(
                            f"#{i}({src_map.get(i, '')})" for i in added
                        )
                    )
                    issue_ids = expanded
                    issue_source = src_map
                else:
                    print("[+] 输入单无关联/子单, 不扩展")
            except Exception as e:
                print(f"[!] Redmine 关联单查询失败, 仅用输入单: {e}")

    label = (
        f"#{issue_ids[0]}"
        if len(issue_ids) == 1
        else f"{len(issue_ids)}个单({','.join('#'+str(i) for i in issue_ids[:5])}{'…' if len(issue_ids)>5 else ''})"
    )
    print(f"[1/3] 查询 {label} 的 SVN revisions ...")
    rep = check_issues(
        issue_ids, project_code, auth, compass_url,
        exclude_auto_export=not args.keep_auto_export,
    )
    rep.issue_source = dict(issue_source)
    print(f"      revisions 总数: {len(rep.revisions)}")
    print(f"      路径分组数: {len(rep.path_groups)}")

    if not args.no_head and rep.path_groups:
        chain = parse_merge_chain(args.merge_chain)
        # 用 chain 第一层 (源头) 的 changed_ids 收紧 effective ids,
        # 排除下游 merge commit 把别 bug 改动一并带进来的污染. 必须在
        # commit 维度 verdict / HEAD 比对前做.
        refine_with_chain_interest(rep, chain)
        # 过滤下游 BV.issues 中的 carry-only issue (见函数注释).
        filter_carry_only_issues(rep, chain)
        # 先算 commit 维度 verdict (主判据)
        compute_commit_chain_verdict(rep, chain)
        head_branches: list[str] | None = None
        if args.head_branches.strip():
            head_branches = [
                b.strip() for b in args.head_branches.split(",") if b.strip()
            ]
        elif chain:
            # 默认: head 比对范围 = chain 中提到的所有分支
            seen: list[str] = []
            for layer in chain:
                for b in layer:
                    if b not in seen:
                        seen.append(b)
            head_branches = seen
        scope = ",".join(head_branches) if head_branches else "全部配置分支"
        chain_desc = " => ".join("+".join(l) for l in chain) if chain else "(无, 旧逻辑)"
        print(
            f"[1.5/3] 跨分支 HEAD 比对 ({len(rep.path_groups)} 路径 × {scope}) "
            f"merge 链: {chain_desc}"
        )
        check_head_sync(rep, auth, branches=head_branches, chain=chain)
        rep.merge_chain = chain

    if len(seed_ids) == 1:
        default_name = f"issue_{seed_ids[0]}.html"
    else:
        default_name = f"issues_{'-'.join(str(i) for i in seed_ids[:3])}{'_etc' if len(seed_ids)>3 else ''}.html"
    out_path = Path(args.output or f"reports/{default_name}")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    print(f"[2/3] 生成 HTML 报告 ...")
    html = render_html(rep)
    out_path.write_text(html, encoding="utf-8")
    print(f"[3/3] 报告已生成: {out_path.resolve()}")

    if args.dump_json:
        import json as _json
        dump = {
            "issue_ids": rep.issue_ids,
            "merge_chain": rep.merge_chain,
            "path_groups": [
                {
                    "rel_path": g.rel_path,
                    "branches": [bv.branch for bv in g.branch_views],
                    "diff_groups": g.diff_groups,
                    "all_equivalent": g.all_equivalent,
                    "commit_synced": g.commit_synced,
                    "commit_leak_msgs": g.commit_leak_msgs,
                    "commit_chain_warnings": g.commit_chain_warnings,
                    "head_synced": g.head_synced,
                    "head_hashes": g.head_hashes,
                    "head_groups": g.head_groups,
                    "leak_msgs": g.leak_msgs,
                    "chain_warnings": g.chain_warnings,
                    "is_xlsx": any(
                        bv.is_xlsx for bv in g.branch_views
                    ),
                    "verdict": (
                        "true_leak"
                        if (g.commit_synced is False and g.head_synced is not True)
                        else "head_rescued"
                        if (g.commit_synced is False and g.head_synced is True)
                        else "all_synced"
                        if g.commit_synced is True
                        else "unknown"
                    ),
                }
                for g in rep.path_groups
            ],
        }
        Path(args.dump_json).parent.mkdir(parents=True, exist_ok=True)
        Path(args.dump_json).write_text(
            _json.dumps(dump, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        print(f"      verdict JSON: {Path(args.dump_json).resolve()}")

    if rep.errors:
        print("\n错误:")
        for e in rep.errors:
            print(f"  - {e}")
    print("\n=== 路径检测概要 ===")
    for grp in rep.path_groups:
        # 主 verdict: commit 优先 (准确直接). commit 有漏才用 HEAD 兜底
        # (HEAD 用于识别 record-only merge 这种 commit 缺失但实际已同步的场景)
        if grp.commit_synced is True:
            tag = "✓"
            detail = "commit 已同步"
            if grp.commit_chain_warnings:
                detail += " | warn: " + "; ".join(grp.commit_chain_warnings)
        elif grp.commit_synced is False:
            if grp.head_synced is True:
                tag = "✓"
                detail = (
                    "commit 缺/差, 但 HEAD 已同步 (可能 record-only merge): "
                    + "; ".join(grp.commit_leak_msgs)
                )
            elif grp.head_synced is False:
                tag = "⚠"
                detail = "漏 merge — commit: " + "; ".join(grp.commit_leak_msgs)
                if grp.leak_msgs:
                    detail += " | HEAD: " + "; ".join(grp.leak_msgs)
            else:
                tag = "⚠"
                detail = "commit 漏 (HEAD 未检查): " + "; ".join(grp.commit_leak_msgs)
        elif grp.all_equivalent and len(grp.branch_views) > 1:
            tag = "✓"
            detail = f"全部等价 [{','.join(v.branch for v in grp.branch_views)}]"
        elif len(grp.branch_views) == 1:
            tag = "·"
            detail = f"单分支 [{grp.branch_views[0].branch}]"
        elif len(grp.diff_groups) > 1:
            tag = "⚠"
            detail = "不一致 " + " | ".join(
                "[" + ",".join(g) + "]" for g in grp.diff_groups
            )
        else:
            tag = "?"
            detail = ""
        print(f"  {tag} {grp.rel_path}")
        print(f"     {detail}")

    if not args.no_open:
        webbrowser.open(out_path.resolve().as_uri())
    return 0


if __name__ == "__main__":
    sys.exit(main())
