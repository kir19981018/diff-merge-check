# diff-merge-check

检测 bug 单的改动在 SVN 分支链（`trunk_bjs+trunk => stable => publish`）上是否漏 merge。

输入 bug 单号，自动展开其子单/关联单，拉取全部关联 SVN 提交，跨分支做 **commit 维度** + **HEAD 维度** 双重比对，生成可视化 HTML 报告，区分：真漏 merge / record-only 假阳 / 已同步。

## 功能特性

- 输入单号自动展开子单 + 关联单，拉全部关联 SVN 提交
- commit 维度比对：各分支本单累计提交 diff 是否一致（文本按 +/- 行指纹、xlsx 按 id 行内容、二进制按 sha1）
- HEAD 维度比对：各分支文件当前实际内容（`svn cat HEAD`）sha1 是否一致
- 降噪：carry-only 单过滤、props-only/record-only 兜底、Export Asset 自动导出过滤、真漏归因双闸门
- HTML 报告：真漏 / record-only / 已同步 三档分级；xlsx 提供行级 diff（HEAD 真实内容优先展示）

## 目录结构

```
diff-merge-check.md              # skill 主文档（AI 读取的规则/指令）
功能介绍使用说明.txt              # 功能介绍与使用说明
diff-merge-check/
  main.py                        # 主入口：流程编排 + 判定逻辑
  svn_client.py                  # SVN 交互 (log/diff/cat/HEAD)
  compass_client.py              # compass svn_diffs 接口 (单号→revisions)
  redmine_client.py              # redmine 子单/关联单展开
  diff_compare.py                # unified diff 等价比对
  report.py                      # HTML 报告生成 (Jinja2)
  xlsx_render.py                 # xlsx 表格 diff 渲染
  requirements.txt               # Python 依赖
  config.ini.example             # 配置模板（复制为 config.ini 填真实值）
```

## 使用

1. `pip install -r diff-merge-check/requirements.txt`
2. 安装 svn 命令行客户端，先手动 `svn info <branch_url>` 一次缓存凭证
3. 复制 `config.ini.example` 为 `config.ini`，填写 svn 用户名 + redmine api_key
4. 运行：

```
cd diff-merge-check
python main.py --issue 835546
```

常用选项见 `功能介绍使用说明.txt`。

## 注意

`config.ini`（含 svn 用户名 / redmine api_key）已在 `.gitignore` 中排除，请勿提交真实密钥。
