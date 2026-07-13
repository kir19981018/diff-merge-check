"""HTML 报告渲染。"""
from __future__ import annotations

import html

from jinja2 import Template

from xlsx_render import render_xlsx_diff, render_xlsx_head_diff, XLSX_CSS


_TEMPLATE = Template(
    """<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<title>{{ title }} 漏merge检测报告</title>
<style>
* { box-sizing: border-box; }
body { font-family: -apple-system, "Segoe UI", "Microsoft YaHei", sans-serif;
       margin: 24px; background: #f6f8fa; color: #24292f; line-height: 1.5; }
h1 { font-size: 22px; padding-bottom: 8px; border-bottom: 2px solid #e1e4e8;
     margin: 0 0 12px; }
.meta { color: #57606a; font-size: 14px; margin-bottom: 16px; }
.summary { background: #fff; border: 1px solid #d1d5da; border-radius: 6px;
           padding: 14px 18px; margin-bottom: 18px; }
.summary .row { display: flex; gap: 20px; flex-wrap: wrap; }
.summary span { color: #57606a; }
.summary b { color: #24292f; }
.errors { background: #ffebe9; border-left: 4px solid #d1242f; padding: 8px 12px;
          color: #82071e; margin-bottom: 16px; border-radius: 4px; }
.path-group { background: #fff; border: 1px solid #d1d5da; border-radius: 6px;
              margin-bottom: 16px; overflow: hidden; }
.pg-head { padding: 12px 16px; cursor: pointer; user-select: none;
           display: flex; align-items: center; gap: 12px; }
.pg-head:hover { background: #f6f8fa; }
.badge { display: inline-block; padding: 2px 8px; font-size: 12px;
         border-radius: 10px; font-weight: 600; }
.badge-ok { background: #dafbe1; color: #1a7f37; }
.badge-warn { background: #fff8c5; color: #9a6700; }
.badge-err { background: #ffebe9; color: #cf222e; }
.badge-info { background: #ddf4ff; color: #0969da; }
.path { font-family: ui-monospace, "SF Mono", Consolas, monospace;
        font-size: 13px; flex: 1; word-break: break-all; }
.pg-body { display: none; padding: 12px 16px; border-top: 1px solid #e1e4e8;
           background: #fafbfc; }
.pg-body.open { display: block; }
.branch-view { background: #fff; border: 1px solid #e1e4e8; border-radius: 4px;
               margin-bottom: 12px; }
.bv-head { padding: 8px 12px; background: #f6f8fa;
           border-bottom: 1px solid #e1e4e8; font-size: 13px;
           display: flex; gap: 12px; flex-wrap: wrap; align-items: center; }
.bv-head b { font-size: 14px; }
.commit { background: #fcfcfc; border-top: 1px solid #eef0f2;
          padding: 6px 12px; font-size: 12px; color: #57606a; }
.commit-row { display: flex; gap: 10px; flex-wrap: wrap; align-items: baseline; }
.action-A { color: #1a7f37; font-weight: 600; }
.action-M { color: #9a6700; font-weight: 600; }
.action-D { color: #cf222e; font-weight: 600; }
.action-R { color: #6f42c1; font-weight: 600; }
.commit-log { white-space: pre-wrap; max-height: 80px; overflow: auto;
              padding: 4px 0 0; }
.issue-tag { background: #ddf4ff; color: #0969da; padding: 1px 6px;
             border-radius: 3px; font-size: 11px; font-weight: 600; }
pre.diff { margin: 0; padding: 10px 12px; font-family: ui-monospace, Consolas,
          monospace; font-size: 12px; line-height: 1.45; overflow-x: auto;
          background: #fff; border-top: 1px solid #eef0f2;
          max-height: 500px; }
.diff-add { background: #e6ffec; color: #1a7f37; display: block; }
.diff-del { background: #ffebe9; color: #cf222e; display: block; }
.diff-hunk { color: #0969da; background: #ddf4ff; display: block; }
.diff-meta { color: #57606a; display: block; }
.equiv-groups { font-size: 13px; padding: 8px 16px; background: #fff8c5;
                border-bottom: 1px solid #e1e4e8; color: #6a4900; }
.equiv-issues { margin-top: 8px; padding-top: 6px;
                border-top: 1px dashed #d4c980; font-size: 12px; }
.equiv-issue-row { margin: 3px 0; display: flex; align-items: flex-start;
                   gap: 8px; flex-wrap: wrap; }
.equiv-branches { font-family: Consolas, monospace; min-width: 200px;
                  color: #57606a; font-weight: 600; }
.equiv-issue-list { display: flex; flex-wrap: wrap; gap: 4px; }
.equiv-issue-empty { color: #8c959f; font-style: italic; }
.equiv-summary { margin-top: 6px; padding: 4px 8px;
                 background: #ffeed5; border-radius: 4px;
                 border: 1px solid #f3c98a; font-size: 12px; }
.issue-tag.issue-unique { background: #ffd8c2; color: #d04d00;
                          border: 1px solid #ed9b6a; }
.binary-mark { font-family: Consolas, monospace; font-size: 12px;
               background: #ddf4ff; color: #0969da; padding: 2px 6px;
               border-radius: 3px; }
.issue-list { display: flex; flex-wrap: wrap; gap: 6px; margin-top: 4px; }
.issue-row { margin: 6px 0; display: flex; align-items: flex-start; gap: 8px; }
.issue-row-label { color: #57606a; font-weight: 600; min-width: 110px;
                   flex-shrink: 0; padding-top: 2px; font-size: 12px; }
.issue-child { background: #ecf6ff; color: #0969da; }
.issue-relation { background: #fff8c5; color: #9a6700; }
.issue-parent { background: #ffebe9; color: #cf222e; }
.badge-ok-soft { background: #dafbe1; color: #1a7f37; }
.badge-soft { background: #eaeef2; color: #57606a; font-size: 11px; padding: 1px 6px; }
.badge-soft-warn { background: #fff8c5; color: #9a6700; font-size: 11px; padding: 1px 6px; }
.head-status { padding: 6px 10px; margin: 6px 0 0;
               font-size: 12px; border-radius: 3px; }
.head-synced { background: #dafbe1; color: #1a7f37; }
.head-diverged { background: #ffebe9; color: #cf222e; }
.head-group { display: inline-block; padding: 1px 6px;
              background: #fff; border: 1px solid #d0d7de;
              border-radius: 3px; margin: 0 2px;
              font-family: Consolas, monospace; font-size: 11px; }
{{ xlsx_css }}
</style>
</head>
<body>
  <h1>{{ title }}</h1>
  <div class="meta">
    {% if rep.issue_ids | length > 1 %}
    检测 {{ rep.issue_ids | length }} 个单号:
    {% set src = rep.issue_source or {} %}
    {% for label, kind, items in issue_groups %}
    {% if items %}
    <div class="issue-row"><span class="issue-row-label">{{ label }} ({{ items|length }}):</span>
      <div class="issue-list">
        {% for i in items %}
        <a class="issue-tag{% if kind %} issue-{{ kind }}{% endif %}" target="_blank"
           {% if src.get(i) %}title="{{ src.get(i) }}"{% endif %}
           href="https://h72.pm.netease.com/issues/{{ i }}">#{{ i }}</a>
        {% endfor %}
      </div>
    </div>
    {% endif %}
    {% endfor %}
    {% else %}
    <a href="https://h72.pm.netease.com/issues/{{ rep.issue_ids[0] }}"
       target="_blank">查看 #{{ rep.issue_ids[0] }}</a>
    {% endif %}
    <div style="margin-top:6px">SVN revisions ({{ rep.revisions | length }} 个):
      {{ rep.revisions | join(', ') }}
    </div>
  </div>

  {% if rep.errors %}
  <div class="errors">
    <b>错误：</b>
    <ul>{% for e in rep.errors %}<li>{{ e }}</li>{% endfor %}</ul>
  </div>
  {% endif %}

  <div class="summary">
    <div class="row">
      <div><span>文件路径数：</span><b>{{ rep.path_groups | length }}</b></div>
      {% if commit_checked %}
      <div><span>⚠ 真漏 merge：</span>
        <b style="color:#cf222e">{{ true_leak_count }}</b></div>
      <div><span>✓ 已同步：</span>
        <b style="color:#1a7f37">{{ all_synced_count }}</b></div>
      <div><span>commit 缺/差但 HEAD 已同步 (record-only)：</span>
        <b style="color:#9a6700">{{ head_rescued_count }}</b></div>
      {% else %}
      <div><span>分支等价：</span>
        <b style="color:#1a7f37">{{ equiv_count }}</b></div>
      <div><span>分支不一致：</span>
        <b style="color:#cf222e">{{ mismatch_count }}</b></div>
      <div><span>仅单分支：</span>
        <b>{{ single_branch_count }}</b></div>
      {% endif %}
    </div>
    {% if commit_checked %}
    <div style="margin-top:6px;color:#57606a;font-size:12px">
      <b>判定逻辑</b>: 主判据 = <b>commit 维度</b>是否按 merge chain 同步 (准确直接)。
      仅当 commit 显示某下游缺/不同, 才用 <b>HEAD 兜底</b>判定:
      HEAD 实际已同步 → 可能是合并工具 record-only 提交 (放过),
      HEAD 也不同步 <b>且本单在上游(trunk)有实质提交</b> → <b style="color:#cf222e">真漏 merge</b>。
      若 HEAD 不同步但本单上游无实质提交 → 差异由别单/分支独立内容造成, 标为「本单无关差异」, 不计真漏。
      排序: <b style="color:#cf222e">真漏</b> → record-only 兜底 → 其他 → ✓ 同步。
    </div>
    {% endif %}
  </div>

  {% for grp in rep.path_groups %}
  <div class="path-group">
    <div class="pg-head" onclick="this.nextElementSibling.classList.toggle('open')">
      {% set branches = grp.branch_views | map(attribute='branch') | list %}
      {% set has_binary = grp.branch_views | selectattr('is_binary') | list | length > 0 %}
      {# 主 verdict: commit 优先 (准确). commit 漏 → HEAD 兜底 #}
      {% if grp.head_synced is sameas false and grp.top_real_commit
            and (not (grp.commit_synced is sameas true) or grp.commit_has_missing) %}
        <span class="badge badge-err"
              title="本单在上游有实质提交, commit 维度非全层等价(漏或下游missing), 且 HEAD 实际内容不一致 → 真漏 merge">
          ⚠ 真漏 merge
        </span>
      {% elif grp.head_synced is sameas false %}
        <span class="badge badge-info"
              title="HEAD 跨分支不一致, 但: 本单上游无实质提交, 或 commit 维度全层真实等价(差异属别单/导出) → 不算本单漏 merge">
          本单无关差异 (HEAD✗)
        </span>
      {% elif grp.commit_synced is sameas true %}
        <span class="badge badge-ok" title="commit 维度按 merge 链同步">✓ commit 已同步</span>
      {% elif grp.commit_synced is sameas false and grp.head_synced is sameas true %}
        <span class="badge badge-warn"
              title="commit 缺/差但 HEAD 已同步, 可能是 merge 工具 record-only 提交">
          ⚠ commit 缺/差 (HEAD 兜底✓ — 疑似 record-only merge)
        </span>
      {% elif grp.commit_synced is sameas false %}
        <span class="badge badge-err" title="commit 不同步, HEAD 未检查">⚠ commit 漏 (无 HEAD 数据)</span>
      {% elif grp.all_equivalent and branches | length > 1 %}
        <span class="badge badge-ok">✓ 全部等价{% if has_binary %} (二进制 hash){% endif %}</span>
      {% elif branches | length == 1 %}
        <span class="badge badge-info">单分支</span>
      {% elif grp.diff_groups | length > 1 %}
        <span class="badge badge-err">✗ 内容不一致{% if has_binary %} (二进制){% endif %}</span>
      {% else %}
        <span class="badge badge-warn">?</span>
      {% endif %}
      {# 辅助信息: HEAD 结果作为次要标注 #}
      {% if grp.head_synced is sameas true %}
        <span class="badge badge-soft">HEAD ✓</span>
      {% elif grp.head_synced is sameas false %}
        <span class="badge badge-soft-warn">HEAD ✗</span>
      {% endif %}
      <span class="path">{{ grp.rel_path }}</span>
      <span style="font-size:12px;color:#57606a">
        分支: {{ branches | join(', ') }}
      </span>
    </div>
    <div class="pg-body">
      {# commit 维度详情 (主) #}
      {% if grp.commit_synced is sameas false %}
      <div class="head-status head-diverged">
        <b>commit 维度漏点：</b>
        {% for m in grp.commit_leak_msgs %}
          <span class="head-group">{{ m }}</span>
        {% endfor %}
        {% if grp.commit_chain_warnings %}
        <div style="margin-top:4px;color:#9a6700;font-size:11px">
          {% for w in grp.commit_chain_warnings %}<span>· {{ w }}</span>{% endfor %}
        </div>
        {% endif %}
      </div>
      {% elif grp.commit_synced is sameas true and grp.commit_chain_warnings %}
      <div class="head-status head-synced">
        <b>commit ✓ 已同步</b>
        <div style="margin-top:4px;color:#9a6700;font-size:11px">
          {% for w in grp.commit_chain_warnings %}<span>· {{ w }}</span>{% endfor %}
        </div>
      </div>
      {% endif %}

      {# HEAD 维度详情 (兜底/辅助) #}
      {% if grp.head_groups | length > 0 %}
      <div class="head-status {% if grp.head_synced is sameas false %}head-diverged{% else %}head-synced{% endif %}">
        <b>跨分支 HEAD：</b>
        {% if grp.head_synced is sameas true %}
          ✓ 链上每层都同步
          {% if grp.commit_synced is sameas false %}
            <span style="color:#9a6700">(兜底了 commit 视角的缺/差 — 疑似 record-only merge)</span>
          {% endif %}
        {% elif grp.leak_msgs %}
          ⚠ 漏 merge:
          {% for m in grp.leak_msgs %}
            <span class="head-group">{{ m }}</span>
          {% endfor %}
        {% else %}
          ⚠ 不同步 →
          {% for g in grp.head_groups %}
            <span class="head-group">[{{ g | join(', ') }}]</span>{% if not loop.last %} ≠ {% endif %}
          {% endfor %}
        {% endif %}
        {% if grp.chain_warnings %}
        <div style="margin-top:4px;color:#9a6700;font-size:11px">
          {% for w in grp.chain_warnings %}<span>· {{ w }}</span>{% endfor %}
        </div>
        {% endif %}
      </div>
      {% endif %}

      {% if grp.diff_groups | length > 1 %}
      <div class="equiv-groups">
        <b>⚠ 等价分组：</b>
        {% for g in grp.diff_groups %}
          [{{ g | join(', ') }}]{% if not loop.last %} ≠ {% endif %}
        {% endfor %}
        {% set dgi = diff_group_issues(grp) %}
        {% if dgi.groups %}
        <div class="equiv-issues">
          <b>各组对应单号：</b>
          {% for item in dgi.groups %}
          <div class="equiv-issue-row">
            <span class="equiv-branches">[{{ item.branches | join(', ') }}]</span>
            {% if item.issues %}
            <span class="equiv-issue-list">
              {% for i in item.issues %}
              <a class="issue-tag{% if i in item.unique_issues %} issue-unique{% endif %}"
                 target="_blank" href="https://h72.pm.netease.com/issues/{{ i }}"
                 {% if i in item.unique_issues %}title="独有: 只在该组提交, 是导致 commit 不一致的单"{% endif %}
                 >#{{ i }}</a>
              {% endfor %}
            </span>
            {% else %}
            <span class="equiv-issue-empty">(无本 bug 提交)</span>
            {% endif %}
          </div>
          {% endfor %}
          {% if dgi.diff_issues %}
          <div class="equiv-summary">
            🎯 <b>差异关键单：</b>
            {% for i in dgi.diff_issues %}
            <a class="issue-tag issue-unique" target="_blank"
               href="https://h72.pm.netease.com/issues/{{ i }}">#{{ i }}</a>
            {% endfor %}
          </div>
          {% endif %}
        </div>
        {% endif %}
      </div>
      {% endif %}

      {% set xlsx_views = grp.branch_views | selectattr('is_xlsx') | list %}
      {% if xlsx_views | length > 0 %}
        {% if grp.head_xlsx_data %}
        {# HEAD 当前真实内容 (权威): 行存在性/差异以 SVN 当前 HEAD 为准, #}
        {# 避免 commit 提交快照滞后于 HEAD 造成的"该分支无 id"误判 #}
        {{ render_xlsx_head(grp.head_xlsx_data, grp.head_xlsx_interest, rep.merge_chain) | safe }}
        <details class="commit-snapshot">
          <summary>📜 提交时快照 (各分支 bug 提交那一刻的内容, <b>可能滞后于 HEAD</b> — 若某行在此显示"该分支无 id"但 HEAD 已有, 说明该行是提交后由别的提交补入, 不是真漏)</summary>
          {{ render_xlsx(grp.branch_views) | safe }}
        </details>
        {% else %}
        {{ render_xlsx(grp.branch_views) | safe }}
        {% endif %}
      {% endif %}

      {% for bv in grp.branch_views %}
      <div class="branch-view">
        <div class="bv-head">
          <b>{{ bv.branch }}</b>
          <span>r{{ bv.first_rev }}{% if bv.first_rev != bv.last_rev %}–r{{ bv.last_rev }}{% endif %}</span>
          <span>共 {{ bv.commits | length }} 次提交</span>
          {% if bv.issues | length > 0 %}
          <span style="font-size:11px;color:#57606a">来自:
            {% for i in bv.issues %}<span class="issue-tag">#{{ i }}</span>{% endfor %}
          </span>
          {% endif %}
          {% if bv.is_binary %}
          <span class="binary-mark">末次内容 sha1: {{ bv.final_hash[:12] or '(无)' }}</span>
          {% endif %}
          <span style="flex:1;text-align:right;font-family:Consolas,monospace;
                       color:#57606a;font-size:12px">
            {{ bv.full_path }}
          </span>
        </div>

        {% for c in bv.commits %}
        <div class="commit">
          <div class="commit-row">
            <span class="action-{{ c.action }}">{{ c.action }}</span>
            <span>r{{ c.rev }}</span>
            {% if c.from_issue %}<span class="issue-tag">#{{ c.from_issue }}</span>{% endif %}
            <span>@{{ c.author }}</span>
          </div>
          {% if c.log %}<div class="commit-log">{{ c.log }}</div>{% endif %}
        </div>
        {% endfor %}

        {% if bv.is_binary %}
        {% if not bv.is_xlsx %}
        <pre class="diff"><span class="diff-meta">[二进制文件] 末次提交后内容 sha1 = {{ bv.final_hash or '(无法读取)' }}</span></pre>
        {% endif %}
        {% else %}
        <pre class="diff">{{ render_diff(bv.cumulative_diff) | safe }}</pre>
        {% endif %}
      </div>
      {% endfor %}
    </div>
  </div>
  {% endfor %}
</body>
</html>
"""
)


def _render_diff_html(text: str) -> str:
    if not text or not text.strip():
        return (
            '<span class="diff-meta">'
            '(本次 commit 未实际修改文件内容 — 多为自动 merge 工具产生的空提交)'
            '</span>'
        )
    out = []
    for line in text.splitlines():
        esc = html.escape(line)
        if line.startswith("+++") or line.startswith("---"):
            out.append(f'<span class="diff-meta">{esc}</span>')
        elif line.startswith("@@"):
            out.append(f'<span class="diff-hunk">{esc}</span>')
        elif line.startswith("+"):
            out.append(f'<span class="diff-add">{esc}</span>')
        elif line.startswith("-"):
            out.append(f'<span class="diff-del">{esc}</span>')
        elif line.startswith("Index:") or line.startswith("==="):
            out.append(f'<span class="diff-meta">{esc}</span>')
        else:
            out.append(html.escape(line))
    return "\n".join(out)


def _diff_group_issues(grp) -> dict:
    """返回 {groups: [...], diff_issues: [int]}.

    groups: [{branches, issues, unique_issues}, ...]
    diff_issues: 所有 group 的 unique_issues 并集 (去重保序),
                 即"导致 commit 维度不一致" 的关键单号.
    """
    name_to_bv = {bv.branch: bv for bv in grp.branch_views}
    out = []
    issue_sets = []
    for g in grp.diff_groups:
        issues: list[int] = []
        for br in g:
            bv = name_to_bv.get(br)
            if not bv:
                continue
            for i in bv.issues:
                if i not in issues:
                    issues.append(i)
        out.append({"branches": list(g), "issues": issues})
        issue_sets.append(set(issues))
    diff_issues: list[int] = []
    for i, item in enumerate(out):
        others: set = set()
        for j, s in enumerate(issue_sets):
            if j != i:
                others |= s
        item["unique_issues"] = [x for x in item["issues"] if x not in others]
        for x in item["unique_issues"]:
            if x not in diff_issues:
                diff_issues.append(x)
    return {"groups": out, "diff_issues": diff_issues}


def _render_xlsx_for_group(branch_views) -> str:
    """传入 PathGroup.branch_views，渲染表格 diff。"""
    data = []
    overrides = []
    for bv in branch_views:
        if getattr(bv, "is_xlsx", False):
            data.append((
                bv.branch,
                bv.xlsx_data,
                getattr(bv, "xlsx_before_data", None),
            ))
            overrides.append(getattr(bv, "xlsx_real_changed_ids", None) or None)
    if not data:
        return ""
    return render_xlsx_diff(data, changed_overrides=overrides)


def _render_xlsx_head_for_group(head_xlsx_data, head_xlsx_interest, chain) -> str:
    """HEAD 端跨分支按 interest ids 行级对比 (按 chain 判 leak)。"""
    if not head_xlsx_data or not head_xlsx_interest:
        return ""
    # 优先按 chain 顺序排; chain 外的 branches 排后面
    if chain:
        order: list[str] = []
        for layer in chain:
            for b in layer:
                if b not in order:
                    order.append(b)
    else:
        order = ["trunk_bjs", "stable", "publish", "trunk"]
    ordered = [(b, head_xlsx_data[b]) for b in order if b in head_xlsx_data]
    rest = sorted(b for b in head_xlsx_data if b not in order)
    ordered += [(b, head_xlsx_data[b]) for b in rest]
    return render_xlsx_head_diff(ordered, head_xlsx_interest, chain=chain)


def render_html(rep) -> str:
    if len(rep.issue_ids) == 1:
        title = f"Bug #{rep.issue_ids[0]} 分支提交一致性检测"
    else:
        title = f"{len(rep.issue_ids)} 个单号的分支提交一致性检测"
    mismatch = sum(
        1 for g in rep.path_groups
        if not g.all_equivalent and len(g.diff_groups) > 1
    )
    single = sum(1 for g in rep.path_groups if len(g.branch_views) == 1)
    equiv = sum(
        1 for g in rep.path_groups
        if g.all_equivalent and len(g.branch_views) > 1
    )
    commit_checked = any(g.commit_synced is not None for g in rep.path_groups)
    # 真漏 merge 判据:
    #   (a) HEAD 实际不一致 (head False) 且本单在上游(chain[0])有实质提交,
    #       且 commit 维度不是"全层真实等价"
    #       —— 即 commit 漏(False) 或 走了下游 missing 兜底(commit_has_missing).
    #       这样可保留 ba6671e6 类真漏 (下游 missing + HEAD 真不同),
    #       同时放过"commit 全层等价、仅整文件 sha1 因别单/导出差异不同"的非 xlsx 假阳.
    #   (b) HEAD 无数据 (None) 时, commit 不一致也算真漏 (兜底).
    def _is_true_leak(g):
        if g.head_synced is False:
            return bool(
                g.top_real_commit
                and (g.commit_synced is not True or g.commit_has_missing)
            )
        if g.head_synced is None:
            return g.commit_synced is False
        return False
    true_leak_count = sum(1 for g in rep.path_groups if _is_true_leak(g))
    head_rescued_count = sum(
        1 for g in rep.path_groups
        if g.commit_synced is False and g.head_synced is True
    )
    all_synced_count = sum(
        1 for g in rep.path_groups
        if not _is_true_leak(g)
        and not (g.commit_synced is False and g.head_synced is True)
    )

    # 排序: 真漏 > record-only 兜底 > 其他 > 同步
    def sort_key(g):
        if _is_true_leak(g):
            tier = 0   # 真漏
        elif g.commit_synced is False and g.head_synced is True:
            tier = 1   # record-only 兜底
        elif len(g.diff_groups) > 1:
            tier = 2
        elif g.commit_synced is True:
            tier = 3   # 同步
        elif len(g.branch_views) == 1:
            tier = 4
        else:
            tier = 5
        return (tier, g.rel_path)
    rep.path_groups.sort(key=sort_key)

    # 按来源标签把 issue_ids 分类, 模板按顺序渲染
    src = rep.issue_source or {}
    inputs: list[int] = []
    children: list[int] = []
    relations: list[int] = []
    parents: list[int] = []
    others: list[int] = []
    for i in rep.issue_ids:
        tag = src.get(i, "")
        if tag == "input" or not tag:
            inputs.append(i)
        elif "子单" in tag:
            children.append(i)
        elif "关联单" in tag:
            relations.append(i)
        elif "父单" in tag:
            parents.append(i)
        else:
            others.append(i)
    issue_groups = [
        ("输入单", "", inputs),
        ("子单", "child", children),
        ("关联单", "relation", relations),
        ("父单", "parent", parents),
        ("其他", "", others),
    ]

    return _TEMPLATE.render(
        title=title,
        rep=rep,
        render_diff=_render_diff_html,
        render_xlsx=_render_xlsx_for_group,
        render_xlsx_head=_render_xlsx_head_for_group,
        diff_group_issues=_diff_group_issues,
        xlsx_css=XLSX_CSS,
        mismatch_count=mismatch,
        single_branch_count=single,
        equiv_count=equiv,
        commit_checked=commit_checked,
        true_leak_count=true_leak_count,
        head_rescued_count=head_rescued_count,
        all_synced_count=all_synced_count,
        issue_groups=issue_groups,
    )
