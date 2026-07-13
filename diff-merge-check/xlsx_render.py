"""xlsx 表格 diff 渲染。

读取 xlsx 字节 → {sheet_name: 2D 单元格矩阵}。
跨分支比对时按 (sheet, row_idx, col_idx) 取值比较，差异单元格高亮。
"""
from __future__ import annotations

import html
import io
import re

try:
    from openpyxl import load_workbook
except ImportError:
    load_workbook = None


SheetData = list[list[str]]
WorkbookData = dict[str, SheetData]


def load_xlsx_bytes(data: bytes) -> WorkbookData | None:
    """字节 → {sheet: rows of cell strings}。失败返回 None。"""
    if not data or load_workbook is None:
        return None
    try:
        wb = load_workbook(io.BytesIO(data), data_only=True, read_only=True)
    except Exception:
        return None
    out: WorkbookData = {}
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        rows: SheetData = []
        for row in ws.iter_rows(values_only=True):
            rows.append(["" if v is None else str(v) for v in row])
        # 去掉尾部全空行
        while rows and not any(c.strip() for c in rows[-1]):
            rows.pop()
        out[sheet_name] = rows
    try:
        wb.close()
    except Exception:
        pass
    return out


def _cell_html(value: str, cls: str = "") -> str:
    val = value or ""
    esc = html.escape(val)
    title = html.escape(val[:500]) if val else ""
    title_attr = f' title="{title}"' if val else ""
    if cls:
        return f'<td class="{cls}"{title_attr}>{esc}</td>'
    return f"<td{title_attr}>{esc}</td>"


def _build_id_index(
    rows: SheetData, header_rows: int, id_col: int = 0
) -> dict[str, int] | None:
    """body 部分按首列 id 做 {id_value::occurrence: row_idx}。

    - 空 id 行跳过 (注释行)
    - 重复 id 用 "id::n" 区分第 n 次出现，以便跨分支按 id+次序对齐
    - 整个 body 没有任何有效 id → None
    """
    out: dict[str, int] = {}
    counter: dict[str, int] = {}
    for r in range(header_rows, len(rows)):
        row = rows[r]
        if not row:
            continue
        key = ""
        if id_col < len(row):
            key = (row[id_col] or "").strip()
        if not key:
            continue
        n = counter.get(key, 0)
        counter[key] = n + 1
        composite = key if n == 0 else f"{key}::{n}"
        out[composite] = r
    return out if out else None


def _row_normalized(row: list[str] | None) -> tuple[str, ...] | None:
    """剥掉尾部空 cell 后做 tuple，便于跨长度比较 (xlsx 行末尾空格列长度可变)。"""
    if row is None:
        return None
    end = len(row)
    while end > 0 and not (row[end - 1] or "").strip():
        end -= 1
    return tuple(row[:end])


def xlsx_changed_ids_per_sheet(
    after: WorkbookData | None,
    before: WorkbookData | None,
    header_rows: int = 3,
) -> dict[str, set[str]]:
    """计算 after vs before, 每个 sheet 上本次改动的 id 集合。"""
    out: dict[str, set[str]] = {}
    if after is None:
        return out
    for s, rows in after.items():
        idx = _build_id_index(rows, header_rows)
        if idx is None:
            continue
        before_rows = (before or {}).get(s)
        out[s] = _changed_ids_within_branch(rows, before_rows, idx, header_rows)
    return out


def xlsx_semantic_hash_for_ids(
    data: WorkbookData | None,
    interest: dict[str, set[str]],
    header_rows: int = 3,
) -> str:
    """对 data 在 interest (sheet -> ids) 范围内取 normalized 内容算 hash。

    用于跨分支 HEAD 比对: 只看本 bug 改过的那些 id 行, 忽略别的单造成的演进差异。
    """
    import hashlib

    if data is None:
        return ""
    parts: list[str] = []
    for s in sorted(interest):
        ids = interest[s]
        if not ids:
            continue
        rows = data.get(s, [])
        idx = _build_id_index(rows, header_rows) or {}
        parts.append(f"##SHEET##{s}")
        for k in sorted(ids):
            if k in idx:
                norm = _row_normalized(rows[idx[k]]) or ()
                parts.append(f"{k}\t" + "\t".join(norm))
            else:
                parts.append(f"{k}\t<MISSING>")
    if not parts:
        return ""
    return hashlib.sha1("\n".join(parts).encode("utf-8")).hexdigest()


def xlsx_semantic_hash(data: bytes) -> str:
    """对 xlsx 字节算"内容 hash": 解析为 workbook 数据后 normalize, 跳过 zip 元数据噪声。

    解析失败 → 返回原 raw bytes 的 sha1 (兜底)。
    """
    import hashlib

    if not data:
        return ""
    wb = load_xlsx_bytes(data)
    if wb is None:
        return hashlib.sha1(data).hexdigest()
    parts: list[str] = []
    for s in sorted(wb.keys()):
        parts.append(f"##SHEET##{s}")
        for row in wb[s]:
            norm = _row_normalized(row) or ()
            parts.append("\t".join(norm))
    return hashlib.sha1("\n".join(parts).encode("utf-8")).hexdigest()


def xlsx_views_equivalent(
    a_after: WorkbookData | None,
    a_before: WorkbookData | None,
    b_after: WorkbookData | None,
    b_before: WorkbookData | None,
    header_rows: int = 3,
    a_changed: dict[str, set[str]] | None = None,
    b_changed: dict[str, set[str]] | None = None,
) -> bool:
    """判定两个分支 xlsx 是否"本次提交的改动一致"。

    只比较任一方本次改动的 id 行，避开 zip 元数据/无关提交噪声。
    行比较先剥尾部空 cell，避免 openpyxl 列长不一致的伪差异。

    a_changed/b_changed: 外部传入的"真本 bug 改动 ids" (commit-by-commit 累加),
    优先于 (after vs before) 推算。区间内有别 bug 提交时, 这是唯一准确口径。
    """
    if a_after is None or b_after is None:
        return False
    sheets = set(a_after) | set(b_after)
    for s in sheets:
        ra = a_after.get(s)
        rb = b_after.get(s)
        if (ra is None) != (rb is None):
            return False
        if ra is None:
            continue
        ba = (a_before or {}).get(s)
        bb = (b_before or {}).get(s)
        idx_a = _build_id_index(ra, header_rows)
        idx_b = _build_id_index(rb, header_rows)
        if idx_a is None or idx_b is None:
            # id 不可用 → 只比"任一分支本次提交改过的行号"
            ch_a = _changed_rows_by_position(ra, ba)
            ch_b = _changed_rows_by_position(rb, bb)
            for r in ch_a | ch_b:
                row_a = ra[r] if r < len(ra) else None
                row_b = rb[r] if r < len(rb) else None
                if _row_normalized(row_a) != _row_normalized(row_b):
                    return False
            continue
        if a_changed is not None:
            ca = a_changed.get(s, set())
        else:
            ca = _changed_ids_within_branch(ra, ba, idx_a, header_rows)
        if b_changed is not None:
            cb = b_changed.get(s, set())
        else:
            cb = _changed_ids_within_branch(rb, bb, idx_b, header_rows)
        for k in ca | cb:
            row_a = ra[idx_a[k]] if k in idx_a else None
            row_b = rb[idx_b[k]] if k in idx_b else None
            if _row_normalized(row_a) != _row_normalized(row_b):
                return False
    return True


def _changed_rows_by_position(
    after: SheetData, before: SheetData | None,
) -> set[int]:
    """位置对齐口径下, 该分支本次提交改过的行号集合。"""
    rows: set[int] = set()
    if after is None:
        return rows
    if before is None:
        for r in range(len(after)):
            if _row_normalized(after[r]):
                rows.add(r)
        return rows
    n = max(len(after), len(before))
    for r in range(n):
        ra = after[r] if r < len(after) else None
        rb = before[r] if r < len(before) else None
        if _row_normalized(ra) != _row_normalized(rb):
            rows.add(r)
    return rows


def _changed_ids_within_branch(
    after: SheetData, before: SheetData | None,
    after_idx: dict[str, int],
    header_rows: int,
) -> set[str]:
    """该分支本次提交改动的 id (after vs before)。before=None → 全为新增。"""
    if before is None:
        return set(after_idx.keys())
    before_idx = _build_id_index(before, header_rows) or {}
    changed: set[str] = set()
    # after 中相对 before 改了/新增了
    for k, ar in after_idx.items():
        br = before_idx.get(k)
        if br is None:
            changed.add(k)
            continue
        if _row_normalized(after[ar]) != _row_normalized(before[br]):
            changed.add(k)
    # before 中被删除的
    for k in before_idx:
        if k not in after_idx:
            changed.add(k)
    return changed


def render_xlsx_diff(
    branch_data: list[tuple[str, WorkbookData, WorkbookData | None]],
    header_rows: int = 3,
    changed_overrides: list[dict[str, set[str]] | None] | None = None,
) -> str:
    """渲染 N 个分支 xlsx 数据 → HTML。

    branch_data: [(branch, after_wb, before_wb_or_None), ...]
    优先按首列 id 对齐；范围限定为"任一分支本次提交改动的 id" 的并集。
    changed_overrides: 与 branch_data 等长, 每项 = {sheet -> 真本 bug 改动 id 集合}
        或 None。提供时优先使用; 否则回退到 (after vs before) 推算 (区间内有别 bug
        提交时会误算)。
    """
    if not branch_data:
        return '<div class="xlsx-empty">(无可解析的 xlsx 数据)</div>'

    sheet_names: list[str] = []
    for _, wb, _b in branch_data:
        if wb is None:
            continue
        for s in wb.keys():
            if s not in sheet_names:
                sheet_names.append(s)

    parts: list[str] = ['<div class="xlsx-diff">']
    sheet_blocks: list[tuple[str, str, str]] = []  # (sheet, anchor, summary)
    for sheet in sheet_names:
        per_branch_after: list[tuple[str, SheetData | None]] = [
            (br, (wb or {}).get(sheet)) for br, wb, _b in branch_data
        ]
        per_branch_before: list[SheetData | None] = [
            (b or {}).get(sheet) if b is not None else None
            for _, _w, b in branch_data
        ]
        per_branch_changed_override: list[set[str] | None] = []
        if changed_overrides is None:
            per_branch_changed_override = [None] * len(branch_data)
        else:
            for ov in changed_overrides:
                if ov is None:
                    per_branch_changed_override.append(None)
                else:
                    per_branch_changed_override.append(ov.get(sheet, set()))
        max_cols = max(
            (max((len(r) for r in d), default=0)
             for _, d in per_branch_after if d is not None),
            default=0,
        )

        id_indices: list[dict[str, int] | None] = [
            _build_id_index(d, header_rows) if d is not None else None
            for _, d in per_branch_after
        ]
        usable_id = True
        for (br, d), idx in zip(per_branch_after, id_indices):
            if d is None:
                continue
            if idx is None:
                usable_id = False
                break

        if usable_id and any(idx for idx in id_indices):
            block = _render_sheet_by_id(
                sheet, per_branch_after, per_branch_before,
                id_indices, header_rows, max_cols,
                changed_overrides=per_branch_changed_override,
            )
        else:
            block = _render_sheet_by_position(
                sheet, per_branch_after, per_branch_before,
                header_rows, max_cols,
            )
        if block:
            sheet_blocks.append((sheet, "", block))

    if not sheet_blocks:
        parts.append(
            '<div class="xlsx-empty">'
            '(各 sheet 在本次提交后跨分支均无不一致)</div>'
        )
        parts.append("</div>")
        return "".join(parts)

    # TOC: 列出有内容的 sheet 名 + 锚点
    parts.append('<div class="xlsx-toc">📌 关注 sheet: ')
    for sheet, _a, blk in sheet_blocks:
        m = re.search(r'id="(sheet-[0-9a-f]+)"', blk)
        anchor = m.group(1) if m else ""
        link = f' <a href="#{anchor}">{html.escape(sheet)}</a>' if anchor else f' {html.escape(sheet)}'
        d = re.search(r'⚠ (\d+) 行不同步', blk)
        if d:
            parts.append(
                f'{link} <span class="badge-divergent">⚠ {d.group(1)}</span>'
            )
        else:
            parts.append(f'{link}')
    parts.append('</div>')

    # 图例
    parts.append(
        '<div class="xlsx-legend">'
        '<b>怎么看这张表：</b>'
        '<span class="leg-item"><span class="leg-cell cell-diff">cell</span>'
        ' = 跨分支同列值不一致</span>'
        '<span class="leg-item"><span class="leg-cell row-missing-mark">'
        '(该分支无 id=…)</span> = 本分支文件里根本没这行 → '
        '<b style="color:#cf222e">漏 merge 主要信号</b></span>'
        '<span class="leg-item">"<b>本 bug 提交直接修改 N/M 行</b>" '
        '= 当前展示的 M 行里, 本分支被 <em>本次 bug 的 commit</em> '
        '改过的有 N 行 (其余可能由别的 commit 带入或缺失)</span>'
        '</div>')

    for _s, _a, blk in sheet_blocks:
        parts.append(blk)
    parts.append("</div>")
    return "".join(parts)


def _id_leaks_on_chain(
    sigs_per_branch: dict[str, tuple],
    chain: list[list[str]],
) -> bool:
    """对一个 id 按 chain 判 leak. sig 为空 = 该分支缺该 id."""
    layer_sigs: list[set] = []
    for layer in chain:
        present = {sigs_per_branch.get(b) for b in layer if sigs_per_branch.get(b)}
        layer_sigs.append(present)
    for i in range(1, len(chain)):
        u, l = layer_sigs[i - 1], layer_sigs[i]
        if not u:
            continue            # 上层都没该 id, 无源
        if len(u) > 1:
            continue            # 合线内部不一, 跳过
        u_v = next(iter(u))
        if not l:
            return True         # 上层有, 下层全缺
        if u_v not in l:
            return True         # 上层 hash 不在下层任一分支中
    return False


def render_xlsx_head_diff(
    head_data: list[tuple[str, "WorkbookData | None"]],
    interest: dict[str, set[str]],
    header_rows: int = 3,
    chain: list[list[str]] | None = None,
) -> str:
    """HEAD 端跨分支按 interest ids 逐行对比, 让用户看到 HEAD 不同步具体在哪行.

    chain 给定时: 按 chain 判 leak (同层合线视为正常, 只看链上层间).
    chain 为空: 老逻辑 (任一分支缺 / 任一 cell 不同 = diverg).
    """
    if not interest or not head_data:
        return ""
    parts: list[str] = ['<div class="xlsx-head-diff">']
    parts.append(
        '<div class="xlsx-head-banner">'
        '🔍 <b>HEAD 行级详情</b> — 下表是 SVN 当前 4 个分支 HEAD 文件中, '
        '本次 bug 改过的 id 在每个分支的<b>实际内容</b>。'
        '差异 cell 高亮, 红行 = 该分支没有这条 id (强烈漏 merge 信号)。'
        '</div>')

    for sheet in sorted(interest.keys()):
        ids_set = interest[sheet]
        if not ids_set:
            continue
        per_branch: list[tuple[str, SheetData | None]] = [
            (br, (wb or {}).get(sheet)) for br, wb in head_data
        ]
        max_cols = max(
            (max((len(r) for r in d), default=0) if d else 0
             for _, d in per_branch),
            default=0,
        )
        if max_cols == 0:
            parts.append(
                f'<div class="xlsx-sheet"><h4>📋 sheet: '
                f'{html.escape(sheet)} '
                f'<span class="badge-divergent">⚠ 所有 HEAD 均缺该 sheet'
                f'</span></h4></div>'
            )
            continue
        id_indices = [
            _build_id_index(d, header_rows) if d else None
            for _, d in per_branch
        ]
        ids_list = sorted(ids_set)
        id_diff_mask: dict[str, list[bool]] = {}
        diverg_ids: list[str] = []
        sync_ids: list[str] = []
        for key in ids_list:
            rows_per_branch: list[list | None] = []
            for bi, (_, d) in enumerate(per_branch):
                idx = id_indices[bi]
                if d is None or idx is None or key not in idx:
                    rows_per_branch.append(None)
                else:
                    rows_per_branch.append(d[idx[key]])
            mask = [False] * max_cols
            present_rows = [r for r in rows_per_branch if r is not None]
            any_missing = len(present_rows) < len(rows_per_branch)
            # cell 高亮只反映"存在该 id 的分支之间"的内容差异;
            # 缺失分支由 (该分支无 id=…) 的红行单独表示, 不污染其他分支高亮
            for c in range(max_cols):
                vals = set()
                for row in present_rows:
                    v = row[c] if c < len(row) else ""
                    vals.add("" if v is None else str(v))
                if len(vals) > 1:
                    mask[c] = True
            id_diff_mask[key] = mask

            if chain:
                # chain 模式: 用归一化后的 row 作为 sig, 按 chain 判 leak
                sigs = {}
                for bi, (br, _) in enumerate(per_branch):
                    row = rows_per_branch[bi]
                    if row is None:
                        sigs[br] = ()
                    else:
                        norm = _row_normalized(row) or ()
                        sigs[br] = tuple(norm)
                is_diverg = _id_leaks_on_chain(sigs, chain)
            else:
                is_diverg = any_missing or any(mask)
            (diverg_ids if is_diverg else sync_ids).append(key)

        # HEAD 视角无 "本次 bug 直接改" 概念, changed_per_branch 全空
        changed_per_branch: list[set[str]] = [set() for _ in per_branch]
        anchor = f"head-sheet-{abs(hash(sheet)) & 0xffffff:x}"
        parts.append(
            f'<div class="xlsx-sheet" id="{anchor}"><h4>'
            f'📋 sheet: {html.escape(sheet)} '
        )
        if diverg_ids:
            parts.append(
                f'<span class="badge-divergent">⚠ {len(diverg_ids)} 行 HEAD 不同步'
                f'</span> '
            )
        if sync_ids:
            parts.append(
                f'<span class="badge-synced">✓ {len(sync_ids)} 行 HEAD 已同步'
                f'</span>'
            )
        parts.append('</h4>')
        if diverg_ids:
            parts.append(_render_id_block(
                "HEAD 不同步行 (跨分支当前内容差异)",
                diverg_ids, per_branch, id_indices,
                id_diff_mask, changed_per_branch, header_rows, max_cols,
                collapsed=False, only_diff_cols=True,
            ))
        parts.append("</div>")
    parts.append("</div>")
    return "".join(parts)


def _render_sheet_by_id(
    sheet: str,
    per_branch: list[tuple[str, SheetData | None]],
    per_branch_before: list[SheetData | None],
    id_indices: list[dict[str, int] | None],
    header_rows: int,
    max_cols: int,
    changed_overrides: list[set[str] | None] | None = None,
) -> str:
    """按首列 id 对齐渲染。

    分类:
      - 不同步: 跨分支 after 不一致 → 默认展开 (真正的漏 merge 嫌疑)
      - 已同步: 任一分支改了, 但所有分支 after 都相同 → 默认折叠
      - 未触及: 没分支改 → 不展示
    """
    # 各分支本次提交改动的 id 集合
    changed_per_branch: list[set[str]] = []
    for i, ((br, after), before, idx) in enumerate(zip(
        per_branch, per_branch_before, id_indices
    )):
        if after is None or idx is None:
            changed_per_branch.append(set())
            continue
        ov = (
            changed_overrides[i]
            if changed_overrides is not None and i < len(changed_overrides)
            else None
        )
        if ov is not None:
            changed_per_branch.append(set(ov))
        else:
            changed_per_branch.append(
                _changed_ids_within_branch(after, before, idx, header_rows)
            )
    interest_ids: set[str] = set()
    for s in changed_per_branch:
        interest_ids |= s

    if not interest_ids:
        return ""  # 整张 sheet 隐掉

    # 顺序: 各分支 idx row_idx 升序，仅保留 interest_ids
    ordered_ids: list[str] = []
    seen: set[str] = set()
    for idx in id_indices:
        if not idx:
            continue
        for k, _r in sorted(idx.items(), key=lambda kv: kv[1]):
            if k in interest_ids and k not in seen:
                seen.add(k)
                ordered_ids.append(k)
    for k in sorted(interest_ids - seen):
        ordered_ids.append(k)

    # 计算每个 id 的 (跨分支 mask, 是否真不同步)
    id_diff_mask: dict[str, list[bool]] = {}
    id_divergent: dict[str, bool] = {}
    for key in ordered_ids:
        rows_per_branch: list[list[str] | None] = []
        for (_, after), idx in zip(per_branch, id_indices):
            if after is None or idx is None or key not in idx:
                rows_per_branch.append(None)
            else:
                rows_per_branch.append(after[idx[key]])
        mask = [False] * max_cols
        divergent = False
        # 行存在性差异本身就是不同步
        present_flags = [r is not None for r in rows_per_branch]
        if len(set(present_flags)) > 1:
            divergent = True
        for c in range(max_cols):
            vals = [
                (r[c] if c < len(r) else "") if r is not None else None
                for r in rows_per_branch
            ]
            present_vals = [v for v in vals if v is not None]
            if len(set(present_vals)) > 1:
                mask[c] = True
                divergent = True
        id_diff_mask[key] = mask
        id_divergent[key] = divergent

    divergent_ids = [k for k in ordered_ids if id_divergent[k]]
    synced_ids = [k for k in ordered_ids if not id_divergent[k]]

    if not divergent_ids and not synced_ids:
        return ""

    sheet_anchor = f"sheet-{abs(hash(sheet)) & 0xffffff:x}"
    parts: list[str] = []
    parts.append(
        f'<div class="xlsx-sheet" id="{sheet_anchor}"><h4>'
        f'📋 sheet: {html.escape(sheet)} '
    )
    if divergent_ids:
        parts.append(
            f'<span class="badge-divergent">⚠ {len(divergent_ids)} 行不同步</span> '
        )
    if synced_ids:
        parts.append(
            f'<span class="badge-synced">✓ {len(synced_ids)} 行已同步</span>'
        )
    parts.append('</h4>')

    # 不同步行 (始终展开)
    if divergent_ids:
        parts.append(_render_id_block(
            "不同步行", divergent_ids, per_branch, id_indices,
            id_diff_mask, changed_per_branch, header_rows, max_cols,
            collapsed=False, only_diff_cols=True,
        ))
    # 已同步行 (折叠 + 单分支表展示, 自动剔除空列)
    if synced_ids:
        parts.append(_render_synced_block(
            synced_ids, per_branch, id_indices,
            changed_per_branch, header_rows, max_cols,
        ))
    parts.append("</div>")
    return "".join(parts)


def _render_synced_block(
    ids: list[str],
    per_branch: list[tuple[str, SheetData | None]],
    id_indices: list[dict[str, int] | None],
    changed_per_branch: list[set[str]],
    header_rows: int,
    max_cols: int,
) -> str:
    """渲染已同步行: 单分支表, 自动剔除全空列。"""
    # 找首个可用分支
    pick_bi = -1
    for bi, (_br, d) in enumerate(per_branch):
        if d is not None and id_indices[bi] is not None:
            pick_bi = bi
            break
    if pick_bi < 0:
        # 兜底: 仍显示 id 列表
        sample = ids[:50]
        more = len(ids) - len(sample)
        sample_disp = ", ".join(html.escape(k.split("::", 1)[0]) for k in sample)
        more_disp = f" … 及另外 {more} 个" if more > 0 else ""
        return (
            f'<details class="id-block">'
            f'<summary>已同步行 ({len(ids)})</summary>'
            f'<div class="synced-list"><b>id 列表</b>: {sample_disp}{more_disp}'
            f'</div></details>'
        )

    branch, data = per_branch[pick_bi]
    idx_map = id_indices[pick_bi]
    own_changed = changed_per_branch[pick_bi]

    # 计算每个 id 在这个分支的 row, 收集"有意义"的列 (任一同步行有非空值)
    rows_to_show: list[tuple[str, int, list[str]]] = []
    for k in ids:
        if k not in idx_map:
            continue
        r = idx_map[k]
        rows_to_show.append((k, r, data[r]))

    nonempty_cols: set[int] = {0}  # 首列 (id) 必留
    for _k, _r, row in rows_to_show:
        for c in range(min(len(row), max_cols)):
            if (row[c] or "").strip():
                nonempty_cols.add(c)
    cols_to_show = sorted(nonempty_cols)

    # 表头同样剔空列
    parts: list[str] = []
    parts.append(
        f'<details class="id-block">'
        f'<summary>已同步行 (各分支本次都改了, 内容一致) ({len(ids)})'
        f' — 展示 <b>{html.escape(branch)}</b> 分支的内容</summary>'
    )
    parts.append('<div class="xlsx-table-wrap"><table class="xlsx-tbl">')
    for r in range(min(header_rows, len(data))):
        parts.append(f'<tr class="row-header r{r % 2}">')
        parts.append(f'<td class="rownum">{r + 1}</td>')
        for c in cols_to_show:
            val = data[r][c] if c < len(data[r]) else ""
            parts.append(_cell_html(val))
        parts.append("</tr>")
    for k, r, row in rows_to_show:
        in_own = k in own_changed
        tr_cls = "row-diff" + (" row-own-change" if in_own else "")
        parts.append(f'<tr class="{tr_cls}">')
        parts.append(f'<td class="rownum">{r + 1}</td>')
        for c in cols_to_show:
            val = row[c] if c < len(row) else ""
            parts.append(_cell_html(val))
        parts.append("</tr>")
    parts.append("</table></div></details>")
    return "".join(parts)


def _render_id_block(
    title: str,
    ids: list[str],
    per_branch: list[tuple[str, SheetData | None]],
    id_indices: list[dict[str, int] | None],
    id_diff_mask: dict[str, list[bool]],
    changed_per_branch: list[set[str]],
    header_rows: int,
    max_cols: int,
    collapsed: bool,
    only_diff_cols: bool,
) -> str:
    """渲染一组 id 的 N 分支表格。only_diff_cols: 只输出有差异 + key 的列。"""
    parts: list[str] = []
    open_attr = "" if collapsed else " open"
    parts.append(
        f'<details class="id-block"{open_attr}>'
        f'<summary>{html.escape(title)} ({len(ids)})</summary>'
    )

    # 跨所有 ids 求并 mask 用于决定哪些列要显示
    if only_diff_cols:
        union_mask = [False] * max_cols
        for k in ids:
            for c in range(max_cols):
                if id_diff_mask[k][c]:
                    union_mask[c] = True
        # id 列 (col 0) 始终保留作为参照
        union_mask[0] = True
        cols_to_show = [c for c in range(max_cols) if union_mask[c]]
    else:
        cols_to_show = list(range(max_cols))

    for bi, (branch, data) in enumerate(per_branch):
        own_changed = changed_per_branch[bi]
        own_in_set = sum(1 for k in ids if k in own_changed)
        parts.append('<div class="xlsx-branch-block">')
        parts.append(
            f'<div class="xlsx-branch-name"><b>{html.escape(branch)}</b>'
            f' <span class="xlsx-stat" '
            f'title="当前展示的 {len(ids)} 行里, 本分支被 *本次 bug 的 commit* 直接改过的有 {own_in_set} 行。其余行可能来自别的 commit, 或本分支没有 (红行)">'
            f'本 bug 提交直接修改 {own_in_set}/{len(ids)} 行</span>'
        )
        if data is None:
            parts.append(' <span class="xlsx-missing">(缺该 sheet)</span>')
            parts.append("</div></div>")
            continue
        parts.append("</div>")
        parts.append('<div class="xlsx-table-wrap"><table class="xlsx-tbl">')
        # 表头 (前 header_rows 行)
        for r in range(min(header_rows, len(data))):
            parts.append(f'<tr class="row-header r{r % 2}">')
            parts.append(f'<td class="rownum">{r + 1}</td>')
            for c in cols_to_show:
                val = data[r][c] if c < len(data[r]) else ""
                parts.append(_cell_html(val))
            parts.append("</tr>")
        # 数据行
        idx_map = id_indices[bi] or {}
        for key in ids:
            mask = id_diff_mask[key]
            in_own = key in own_changed
            if key in idx_map:
                r = idx_map[key]
                tr_cls = "row-diff" + (" row-own-change" if in_own else "")
                parts.append(f'<tr class="{tr_cls}">')
                parts.append(f'<td class="rownum">{r + 1}</td>')
                row = data[r]
                for c in cols_to_show:
                    val = row[c] if c < len(row) else ""
                    cls = "cell-diff" if mask[c] else ""
                    parts.append(_cell_html(val, cls))
                parts.append("</tr>")
            else:
                disp = key.split("::", 1)[0]
                parts.append('<tr class="row-missing">')
                parts.append(
                    f'<td class="rownum">—</td>'
                    f'<td class="cell-missing" colspan="{len(cols_to_show)}">'
                    f'(该分支无 id={html.escape(disp)})</td>'
                )
                parts.append("</tr>")
        parts.append("</table></div></div>")
    parts.append("</details>")
    return "".join(parts)


def _render_sheet_by_position(
    sheet: str,
    per_branch: list[tuple[str, SheetData | None]],
    per_branch_before: list[SheetData | None],
    header_rows: int,
    max_cols: int,
) -> str:
    """位置对齐渲染 (回退方案)。

    限定: 只看任一分支本次提交改过的行号 (after vs before 不同)。
    避免把 stable 历史就有的、与本次 bug 无关的差异也当成漏 merge。
    """
    max_rows = max(
        (len(d) for _, d in per_branch if d is not None), default=0
    )

    # 各分支本次 bug 改过的行号 (位置对齐口径)
    changed_per_branch: list[set[int]] = []
    for (_, after), before in zip(per_branch, per_branch_before):
        rows: set[int] = set()
        if after is None:
            changed_per_branch.append(rows)
            continue
        if before is None:
            for r in range(len(after)):
                if _row_normalized(after[r]):
                    rows.add(r)
            changed_per_branch.append(rows)
            continue
        n = max(len(after), len(before))
        for r in range(n):
            ra = after[r] if r < len(after) else None
            rb = before[r] if r < len(before) else None
            if _row_normalized(ra) != _row_normalized(rb):
                rows.add(r)
        changed_per_branch.append(rows)
    interest_rows: set[int] = set()
    for s in changed_per_branch:
        interest_rows |= s
    if not interest_rows:
        return ""  # 整张 sheet 本次 bug 没碰 → 隐藏

    diff_mask = [[False] * max_cols for _ in range(max_rows)]
    row_has_diff = [False] * max_rows
    for r in interest_rows:
        if r >= max_rows:
            continue
        # 先剥尾部空 cell 再决定哪些 cell 真有差异
        norm_rows: list[tuple[str, ...] | None] = []
        for _, d in per_branch:
            if d is None or r >= len(d):
                norm_rows.append(None)
            else:
                norm_rows.append(_row_normalized(d[r]))
        if len(set(norm_rows)) <= 1:
            continue  # 跨分支这一行其实一样
        for c in range(max_cols):
            vals = []
            for nr in norm_rows:
                if nr is None:
                    vals.append(None)
                else:
                    vals.append(nr[c] if c < len(nr) else "")
            present_vals = [v for v in vals if v is not None]
            if len(set(present_vals)) > 1 or len(set(v is None for v in vals)) > 1:
                diff_mask[r][c] = True
                row_has_diff[r] = True

    show_set: set[int] = set(range(min(header_rows, max_rows)))
    for r in range(max_rows):
        if row_has_diff[r]:
            show_set.add(r)
    show_rows = sorted(show_set)
    diff_count = sum(1 for v in row_has_diff if v)

    if diff_count == 0:
        return ""  # 本次 bug 改过的行跨分支也都一致 → 整张 sheet 隐掉

    sheet_anchor = f"sheet-{abs(hash(sheet)) & 0xffffff:x}"
    parts: list[str] = []
    parts.append(
        f'<div class="xlsx-sheet" id="{sheet_anchor}"><h4>'
        f'📋 sheet: {html.escape(sheet)}'
        f' <span class="badge-divergent">⚠ {diff_count} 行不同步</span>'
        f' <span class="xlsx-stat">'
        f'(位置对齐, 本次 bug 影响 {len(interest_rows)} 行)'
        f'</span></h4>'
    )
    if not show_rows:
        parts.append('<div class="xlsx-empty">(无差异行)</div></div>')
        return "".join(parts)

    for branch, data in per_branch:
        parts.append('<div class="xlsx-branch-block">')
        parts.append(
            f'<div class="xlsx-branch-name"><b>{html.escape(branch)}</b>'
        )
        if data is None:
            parts.append(' <span class="xlsx-missing">(缺该 sheet)</span>')
            parts.append("</div></div>")
            continue
        parts.append("</div>")
        parts.append('<div class="xlsx-table-wrap"><table class="xlsx-tbl">')
        prev_r = -1
        for r in show_rows:
            if prev_r >= 0 and r != prev_r + 1:
                skipped = r - prev_r - 1
                parts.append(
                    f'<tr class="row-skip"><td colspan="{max_cols + 1}">'
                    f'… 跳过 {skipped} 行 …</td></tr>'
                )
            prev_r = r
            row = data[r] if r < len(data) else None
            row_missing = row is None
            is_header = r < header_rows
            tr_cls = [f"r{r % 2}"]
            if row_missing:
                tr_cls.append("row-missing")
            if is_header:
                tr_cls.append("row-header")
            parts.append(f'<tr class="{" ".join(tr_cls)}">')
            parts.append(f'<td class="rownum">{r + 1}</td>')
            for c in range(max_cols):
                if row_missing:
                    parts.append('<td class="cell-missing">·</td>')
                    continue
                val = row[c] if c < len(row) else ""
                cls = "cell-diff" if diff_mask[r][c] else ""
                parts.append(_cell_html(val, cls))
            parts.append("</tr>")
        parts.append("</table></div></div>")
    parts.append("</div>")
    return "".join(parts)


XLSX_CSS = """
.xlsx-diff { margin: 0; padding: 8px 12px; background: #fff;
             border-top: 1px solid #eef0f2; }
.xlsx-sheet { margin-bottom: 16px; }
.xlsx-sheet h4 { margin: 4px 0 8px; font-size: 14px; }
.xlsx-stat { color: #57606a; font-weight: normal; font-size: 12px; }
.xlsx-branch-block { margin-bottom: 12px; }
.xlsx-branch-name { font-size: 13px; padding: 4px 6px; background: #f6f8fa;
                    border: 1px solid #e1e4e8; border-bottom: none; }
.xlsx-missing { color: #cf222e; font-size: 12px; }
.xlsx-head-diff { margin-top: 8px; border: 1px solid #d1242f; border-radius: 4px;
                  padding: 8px; background: #fff5f5; }
.xlsx-head-banner { font-size: 13px; color: #82071e; margin-bottom: 8px;
                    padding: 6px 10px; background: #ffebe9; border-radius: 3px; }
.xlsx-table-wrap { overflow: auto; max-height: 480px; max-width: 100%;
                   border: 1px solid #e1e4e8; }
.xlsx-tbl { border-collapse: collapse; font-size: 12px;
            font-family: ui-monospace, Consolas, monospace; }
.xlsx-tbl td { border: 1px solid #e1e4e8; padding: 3px 6px;
               white-space: pre-wrap; word-break: break-word;
               vertical-align: top; min-width: 90px;
               max-width: 360px; overflow-wrap: break-word; }
.synced-list { padding: 8px 10px; background: #f6f8fa;
               border: 1px solid #e1e4e8; border-top: none;
               font-size: 12px; color: #57606a;
               font-family: ui-monospace, Consolas, monospace;
               word-break: break-all; }
.synced-list b { color: #1a7f37; margin-right: 4px; }
.xlsx-tbl td.rownum { background: #f6f8fa; color: #57606a;
                      text-align: right; position: sticky; left: 0;
                      font-weight: 600; min-width: 32px; }
.xlsx-tbl tr.r1 td { background: #fafbfc; }
.xlsx-tbl tr.r1 td.rownum { background: #f0f2f4; }
.xlsx-tbl td.cell-diff { background: #fff0b4 !important; color: #6a4900;
                         font-weight: 600; }
.xlsx-tbl tr.row-missing td { background: #ffebe9 !important;
                              color: #cf222e; font-style: italic; }
.xlsx-tbl td.cell-missing { color: #cf222e; text-align: center; }
.xlsx-tbl tr.row-header td { background: #eaf5ff !important;
                             color: #0550ae; font-weight: 600; }
.xlsx-tbl tr.row-header td.rownum { background: #cfe5ff !important; }
.xlsx-tbl tr.row-skip td { background: #fafbfc; color: #57606a;
                           text-align: center; font-style: italic;
                           padding: 4px 0; }
.xlsx-tbl tr.row-diff td { background: #fffbeb; }
.xlsx-tbl tr.row-diff td.rownum { background: #fff3c4; }
.xlsx-tbl tr.row-own-change td.rownum { background: #b8e2c5;
                                        color: #1a7f37; }
.xlsx-toc { padding: 8px 12px; background: #f6f8fa;
            border-bottom: 1px solid #e1e4e8; font-size: 13px;
            line-height: 1.8; }
.xlsx-toc a { color: #0969da; text-decoration: none; margin-right: 4px; }
.xlsx-toc a:hover { text-decoration: underline; }
.xlsx-legend { padding: 8px 12px; background: #fffbeb;
               border-bottom: 1px solid #f0d97e; font-size: 12px;
               color: #6a4900; line-height: 1.8; }
.xlsx-legend b { color: #24292f; margin-right: 6px; }
.xlsx-legend .leg-item { display: inline-block; margin: 0 12px 0 0; }
.xlsx-legend .leg-cell { display: inline-block; padding: 1px 6px;
                         border-radius: 3px; font-size: 11px;
                         font-family: Consolas, monospace; }
.xlsx-legend .row-missing-mark { background: #ffebe9; color: #cf222e;
                                 font-style: italic; }
.badge-divergent { display: inline-block; padding: 1px 6px;
                   background: #ffebe9; color: #cf222e;
                   border-radius: 3px; font-size: 11px; font-weight: 600;
                   margin: 0 8px 0 4px; }
.badge-synced { display: inline-block; padding: 1px 6px;
                background: #dafbe1; color: #1a7f37;
                border-radius: 3px; font-size: 11px; font-weight: 600; }
details.id-block { margin: 6px 0; }
details.id-block > summary { cursor: pointer; user-select: none;
                             padding: 6px 8px; background: #f6f8fa;
                             border: 1px solid #e1e4e8; border-radius: 3px;
                             font-size: 13px; font-weight: 600; }
details.id-block > summary:hover { background: #eaeef2; }
details.id-block[open] > summary { background: #ddf4ff; color: #0550ae; }
"""
