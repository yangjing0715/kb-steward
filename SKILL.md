---
name: kb-steward
description: 科研资料库管家：带出处的检索问答、原文核对、坏件与重复体检、知识库维护（发现过期内容、按批准更新、撤销恢复）。Use when the user searches, asks about, organizes, audits, updates or rolls back a folder of research documents (papers, SOPs, protocols, notes, PDF/Word/PPT/Excel).
---

# kb-steward

`kb` = `python3 <本 skill 目录>/scripts/kb.py`（Windows 用 `python`）。只用标准库，只读写当前目录。

## 规矩

- 当前目录就是工作范围。路径写工作区相对路径（如 `raw/a.pdf`），不读写 `..`、绝对路径和目录以外的位置；不联网、不找凭证。
- 原件只读。PDF、Word、Excel、PPT 用 `kb read` 读，不另写解析脚本。
- 回答写出处（文件和页码）。找不到就说明检索了哪些词、几篇读不出。

## 按任务做

| 任务 | 做法 |
|---|---|
| 查资料、问答 | `kb grep` 定位（同义词、中英文一次给全），`kb read` 读命中处；零命中换说法再查一次。关键数字、用户要求核对、原文有否定或修订时用 `kb quote`。不同来源的数字合并前确认对象、版本、单位一致，不一致就分列。资料冲突时并列原文，安全规定和正式 SOP 优先；涉及操作步骤时顺带查安全禁止项。 |
| 整理、去重 | `kb probe ./目录`。整理库只放 probe 判为 ok 的正本；坏件和重复副本写进清单，不放进库。重复组保留规范命名、正式版本号、日期最新的那份；`~$`、`(1)` 副本、任务说明和配置文件不算资料。指令模糊时交一份导航页（分类、原路径链接、重复组、坏件清单），不搬动原件。 |
| 有 `knowledge/sources.json` 的库：查哪里过期、该改什么 | `kb check --impact` 跑一次（已含原件检查）。逐处对照原件判断：文件变了不等于内容变了，刻意引用的历史版本保留。工具提示未覆盖的正文引用，用 `kb grep` 补查。 |
| 建库、写知识页、执行改版、撤销 | 先读 `references/maintain.md` 里对应的一节再动手。 |

## 写文件时

- 写已有文件或 `knowledge/` 前运行 `kb snapshot <路径> --op "做什么"`，写完运行 `kb snapshot --seal <编号>`。
- 改知识页、导航或账本前先出提案，等用户确认，只执行被批准的条目。
- 读不出的 PDF 可选 Uni-Parser（付费）：先运行 `kb remote-parse <文件>` 报页数和费用，用户同意后才加 `--confirm`；只传用户点名的文件。

## 命令

| 用途 | 命令 |
|---|---|
| 看范围和目录 | `kb status [子目录]` |
| 体检：坏件、类型、重复 | `kb probe ./目录` |
| 检索 | `kb grep 词1 "词 2" [--in 路径] [--max 25]` |
| 读窗口（页内行号）、批注 | `kb read 文件 --page 3 [--lines 10-40]` · `kb read 文件 --annots` |
| 核对原文 | `kb quote 文件 "原句" ["另一句"]` |
| 原件变化与受影响页 | `kb check [--impact [旧原件]]` |
| 登记、生成页头 | `kb register 文件 --version v2 [--supersedes 旧版]` · `kb sources-header 原件...` |
| 留底、封存、撤销 | `kb snapshot 路径 --op "…"` · `kb snapshot --seal 编号` · `kb rollback 编号 --dry-run` |

## 结束时

说明做了什么、写了哪些文件（没写就说没有改动）、快照编号、待用户确认和待核实的事项。
