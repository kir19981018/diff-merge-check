---
name: diff-merge-check
description: "检测 bug 单在 SVN 分支链 (trunk_bjs+trunk → stable → publish) 上是否漏 merge。用户提供 bug 单号即可，自动拉取该单及其子单/关联单的所有提交，跨分支比对 commit 内容与 HEAD 内容，生成可视化 HTML 报告，区分真漏 merge / record-only 假阳 / 已同步。"
metadata:
  version: "1.1.0"
  rules_version: "2026-06-16"
---
# 漏 merge 检测器 (diff-merge-check)

基于 bug 单号，检测其改动在 SVN 分支链上是否完整地 merge 到了下游分支。
通过 compass 拿单子关联的 revision，svn 拉每个 rev 的改动路径与 diff，按 merge 链做
**commit 维度** + **HEAD 维度**双重比对，生成 HTML 报告。

## 核心原则

1. **双维度判定**：
   - **commit 维度**（主判据）：各分支上本单累计的提交 diff 是否一致
   - **HEAD 维度**（兜底/纠偏）：各分支文件当前实际内容 (svn cat HEAD) 的 sha1 是否一致
2. **HEAD 不一致需归因本单才算真漏**：HEAD 实际不一致是最终事实，但对非 xlsx 走整文件 sha1 易混入别单/资源导出差异；需经"上游实质提交"(规则7) + "commit 非全层等价"(规则8) 双闸门归因，才判真漏，否则标"本单无关差异"
3. **降噪优先**：carry-only issue 过滤、props-only commit 兜底、Export Asset 自动导出过滤、目录条目过滤，尽量不误报
4. **分级展示**：真漏 merge / record-only 兜底 / 已同步 三档，真漏排最前

## 工作流程

### 0. 获取用户输入
用户提供一个或多个 bug 单号（逗号分隔）。默认自动展开该单的子单 + 关联单一起检测。

### 1. 执行命令
```
cd C:\Users\wb.hejinwen\.codemaker\skills\diff-merge-check
python main.py --issue <单号> [选项]
```
报告默认生成在 `reports/issue_<id>.html` 并自动打开浏览器。

### 2. AI 执行说明
- 用户说"查 #835546 有没有漏 merge" → `python main.py --issue 835546`
- 用户给多个单 → `--issue 835546,836576`
- 用户说"只查这个单别拉子单" → 加 `--no-related`
- 用户说"别自动开浏览器" → 加 `--no-open`
- 跑完后**解读报告**：汇报真漏数 / record-only 数 / 已同步数，列出真漏文件清单
- 用户对某条结论存疑时，按"判定逻辑速查"自行用 svn 命令独立复核后再回复，讲事实依据

---

## 📏 判定逻辑速查

> 这些是工具内部判定规则，也是 AI 复核报告结论时的依据。编号固定，新增在末尾追加。

### 规则1：commit 维度等价比对
- **分类**：main.py / `_branch_views_equivalent`
- **内容**：同一单在各分支的所有 commit，按文件类型比对：
  - 文本：拼接各 commit 的 `svn diff -c` 的 +/- 行，忽略行号/上下文比指纹
  - xlsx：按 id 行内容比对本单真实改动行（逐 rev `cat(r-1)` vs `cat(r)` 累加，排除区间内别单提交）
  - 二进制：final 内容 sha1

### 规则2：HEAD 维度按 merge 链判定
- **分类**：main.py / `verdict_by_chain` + `check_head_sync`
- **链**：默认 `trunk_bjs,trunk => stable => publish`（同层逗号=合线，内部不一致视为正常）
- **判漏**：上层有统一内容、下层缺失或内容不同 → 漏

### 规则3：carry-only issue 过滤
- **分类**：main.py / `filter_carry_only_issues`
- **背景**：下游 svn merge / ResMerge 一次携带多单 rev，compass 把这条 merge commit 关联给所有被 ref 的单
- **规则**：单 X 在 chain[0]（trunk 侧）全局有 source，但在某 path 的 trunk 侧 BV 不出现、只在下游 BV 出现 → X 是 carry-only，从下游 BV.issues 过滤（避免误标"差异关键单"）
- **例外**：X 在 trunk 侧全局都没出现（hot-fix only-stable）→ 保留

### 规则4：props-only / record-only commit 兜底
- **分类**：main.py / `BranchView.is_effectively_empty`
- **背景**：`svn merge --record-only`、批量加 `svn:mime-type` 等纯属性提交，`svn diff -c` 内容为空，但 `svn log -v` 仍列该文件
- **规则**：BV 上本单所有 commit 的 diff 实质为空 → 视为"无本单提交"，commit 维度走 HEAD 兜底，不报 commit-leak

### 规则5：真漏 merge 最终判定
- **分类**：report.py / `_is_true_leak`
- **规则**（HEAD 不一致需经"归因本单"双闸门，避免别单/导出差异误报）：
  - `HEAD 不一致` **且** `本单在上游(chain[0])有实质提交`(规则7) **且** `commit 维度非全层真实等价`(规则8) → **真漏 merge**
  - `HEAD 不一致` 但不满足上述闸门 → **本单无关差异**（别单/分支独立内容造成，不计真漏）
  - `HEAD 一致 + commit 不一致` → record-only 兜底（放过）
  - `HEAD 一致 + commit 一致` → 已同步
  - `HEAD 无数据 + commit 不一致` → commit 漏（无 HEAD 数据）

### 规则6：目录条目过滤
- **分类**：svn_client.py / `get_paths_with_props`
- **规则**：`svn log -v` 里 `kind != "file"` 的路径（目录 Add/Delete）跳过，避免 svn cat 失败造成假漏

### 规则7：真漏归因闸门 — 上游实质提交 (top_real_commit)
- **分类**：main.py / `PathGroup.top_real_commit`
- **背景**：HEAD 维度对非 xlsx 文件走**整文件 sha1**，会把"别单造成的跨分支差异"也算进来。只有本单在上游真改过此文件，HEAD 不一致才可能是本单漏 merge。
- **规则**：chain[0]（trunk_bjs/trunk 层）存在任一 BV 且 `not is_effectively_empty` → `top_real_commit=True`。否则该 path 的 HEAD 差异与本单无关，不计真漏（标"本单无关差异"）。
- **典型**：某资源只在 publish 提交、trunk 侧无本单提交 → 不算本单漏。

### 规则8：真漏归因闸门 — commit 非全层等价 (commit_has_missing)
- **分类**：main.py / `PathGroup.commit_has_missing`
- **背景**：`commit_synced=True` 有两种来源——①各层本单 commit 真实等价；②下游层缺本单 commit 走 missing 兜底。前者可信（HEAD 差异属别单），后者需 HEAD 兜底判真漏。
- **规则**：chain 上"已出现本单 commit 的层"之后存在无 commit 的层 → `commit_has_missing=True`。真漏要求 `commit_synced is not True 或 commit_has_missing`，即排除"全层真实等价"的情形。
- **典型**：本单逐层 merge、各层都有等价 commit、仅整文件 sha1 因导出差异不同 → 不算漏。

### 规则9：Export Asset 自动导出提交过滤
- **分类**：main.py / `check_issues(exclude_auto_export=True)`
- **背景**：大模型/贴图批量导出单的 commit msg 形如 `refs #xxx Export Asset Auto Commit!!!`，是引擎导出工具自动生成的资源提交，常只在 trunk_bjs 导出未合下游，会用海量资源文件淹没真正的 bug 修复漏检。
- **规则**：**默认排除** commit msg 含 `Export Asset Auto Commit` 的 rev（连同其全部资源路径）。`--keep-auto-export` 可保留。
- **依据**：实测 832769 --full-relations，排除 2 个自动导出 rev 后，路径 456→393、真漏 65→2（只剩 xlsx 真漏），与人工预期一致。

### 规则10：xlsx 行级详情以 HEAD 为权威（渲染层）
- **分类**：report.py 模板 / `render_xlsx_head` + `render_xlsx`
- **背景**：commit 维度行级详情用各分支"bug 提交那一刻的快照"判断行存在性。某行若在该分支提交后才由别的提交补入，快照里会误显示"(该分支无 id=X)"，但 HEAD 实际已有，造成假"缺行漏 merge"信号。
- **规则**：xlsx 路径若有 HEAD 数据（`head_xlsx_data`），**优先展示 HEAD 行级详情**（SVN 当前真实内容）作为主视图；commit 提交快照降级到可折叠的"📜 提交时快照"区，并注明可能滞后于 HEAD。判定结果（真漏与否）不受影响，仅修正展示误导。
- **依据**：832769 models-others.xlsx，旧快照显示"publish 无 id=42204"，实测三分支 HEAD 均有 42204（publish==stable），真实差异仅 `in_stable` 列 trunk=1 vs stable/publish 空。

---

## 🔧 命令行选项

| 选项 | 说明 |
|---|---|
| `--issue <ids>` | **必填**，bug 单号，逗号分隔 |
| `--config <path>` | 配置文件，默认 `config.ini` |
| `--output <path>` | HTML 报告输出路径 |
| `--no-open` | 不自动打开浏览器 |
| `--no-related` | 不自动展开子单/关联单 |
| `--full-relations` | 对后代树每个节点都查关联单（慢，默认仅查 seed 自身关联） |
| `--include-parent` | 自动发现时同时拉父单 |
| `--keep-auto-export` | 保留 Export Asset 自动导出提交（默认排除，见规则9） |
| `--no-head` | 禁用 HEAD 比对（不建议，会失去兜底） |
| `--head-branches <s>` | HEAD 比对仅限定这些分支（逗号分隔），默认 merge 链内全部 |
| `--merge-chain <s>` | 自定义 merge 链，默认 `trunk_bjs,trunk=>stable=>publish` |
| `--dump-json <path>` | 额外导出每条 PathGroup verdict 的 JSON，供二次复核 |

---

## 📁 文件结构

```
.codemaker/skills/diff-merge-check/
├── main.py             ← 主入口：流程编排 + 判定逻辑
├── svn_client.py       ← SVN 交互 (log/diff/cat/HEAD)
├── compass_client.py   ← compass svn_diffs 接口 (单号→revisions)
├── redmine_client.py   ← redmine 子单/关联单展开
├── diff_compare.py     ← unified diff 等价比对
├── report.py           ← HTML 报告生成 (Jinja2)
├── xlsx_render.py       ← xlsx 表格 diff 渲染
├── requirements.txt    ← Python 依赖
├── config.ini.example  ← 配置模板 (复制为 config.ini 填真实值)
└── reports/            ← 生成的报告 (运行时创建)
```

## 🔑 使用前提

1. **Python 依赖**：`pip install -r requirements.txt`（openpyxl / jinja2 / requests / unidiff）
2. **SVN 命令行**：系统已装 `svn` CLI，且已缓存 H72 仓库凭证（先手动 `svn info <branch_url>` 一次）
3. **配置文件**：复制 `config.ini.example` 为 `config.ini`，填 svn 用户名 + redmine api_key
4. **网络**：能访问 compass.odin.netease.com 与 h72.pm.netease.com

## 使用示例

```
# 查单个 bug（自动拉子单/关联单）
python main.py --issue 835546

# 多单 + 不开浏览器 + 导出 JSON
python main.py --issue 835546,836576 --no-open --dump-json out.json

# 只查输入单本身
python main.py --issue 837324 --no-related
```
