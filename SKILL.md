---
name: kb-steward
description: 科研资料库管家：体检与去重、带出处的检索问答、引文与数值核对、跨文档矛盾体检、版本更新与撤销。第一步固定运行 python <本 skill 目录>/scripts/kb.py status。Use when the user organizes, searches, asks questions about, audits, updates or rolls back a folder of research documents (papers, SOPs, protocols, notes, PDF/Word/PPT/Excel).
---

# kb-steward

基于 CowAgent knowledge-wiki（MIT，Copyright (c) 2022 zhayujie），纯 Python 标准库。
下文 `kb` = `python3 <本 skill 目录>/scripts/kb.py`（Windows 用 `python` 或 `py -3`）。

## 第一步

运行 `kb status`。它给出工作范围、模式、可读格式、PDF 解析器是否可用和两层目录摘要。**只用 `kb status` / `kb status <子目录>` 看目录，不另跑 `ls`/`find`/`dir`。**

## 工作范围

- 当前目录就是全部工作范围。路径一律写成 `./` 开头的相对路径（本 skill 脚本除外）；不读写 `..`、绝对路径、`/tmp` 和工作目录以外的任何位置。
- 不找凭证、不装软件、不联网，用户明确要求时除外。
- 读 PDF、Word、Excel、PPT 一律用 `kb read`，不自己写解析脚本或另调 pdftotext。

## 命令速查（不用再看 --help）

| 用途 | 命令 |
|---|---|
| 体检、重复组、预览 | `kb probe ./来料目录` |
| 检索（多个词一次给） | `kb grep 词1 "词 2" 词3 [--in ./目录或文件] [--max 25]` |
| 读窗口（带页内行号） | `kb read ./文件 --page 3` · `--page 3 --lines 10-40` · `--offset 12000` · `--max-chars 8000` |
| 核对原文（可一次多句） | `kb quote ./文件 "原文一句" "原文另一句"` |
| 批注/高亮/修订 | `kb read ./文件 --annots` |
| 写前留底 / 写后封存 | `kb snapshot ./要写的路径 --op "做什么"` → `kb snapshot --seal <编号>` |
| 撤销 | `kb rollback <编号> --dry-run`，确认后去掉 `--dry-run`；单个文件加 `--file ./路径` |
| 登记 / 核对登记 | `kb register ./文件 --version v2 [--supersedes ./旧版]` · `kb check` |

## 五条承诺（每条都由命令保证）

1. **不碰用户文件**：资料原件只读，不改、不移动、不改名、不删除；用户要求另建整理库时才复制。本 Skill 只写导航页、整理库、提案、报告和 `.kb/` 派生数据。
2. **只撤销自己写的**：写任何已有文件或新目录前 `kb snapshot <路径...> --op "<做什么>"`，写完立刻 `kb snapshot --seal <编号>`。撤销用 `kb rollback <编号> --dry-run` 先给用户看清单，再执行；封存后被别人改过的文件会被跳过。
3. **回答带出处，找不到就说找不到**：每个事实写文件名和页码/行号。关键数字、引文用 `kb quote <文件> "<原文那一句>"` 核对：
   - `verified` → 可写「已核对」，并给出原文那一句
   - `mismatch` / `negated_in_source` / `inconclusive` → 标「待核实」，附上工具给出的最接近原文
   - 库里没有：说明检索了哪些词、检索了几篇、几篇读不出（`kb grep` 会给出这些数字）
4. **跨会话记得**：养库模式下资料登记在 `knowledge/sources.json`，操作记在 `.kb/log.md`；开始先 `kb check` 看哪些原件被改过、缺失或新增未登记。
5. **库大时先定位再读**：`kb grep` 定位，`kb read --page/--lines/--offset` 小窗读（默认上限 5,000 字），不整篇打印。

## 检索规则

- 一次把中英文、同义词、缩写都放进 `kb grep <词1> <词2> ...`；结果按命中词数排序。
- 零命中时换一组说法（全称/缩写、中/英、单位写法）再查一次，仍为零才说库里没有。
- `kb grep` 报「另有 N 篇读不出正文」时，回答里要提到这 N 篇没参与检索。

## 读不出的文件

- `kb probe <目录>`：一次得到坏件、真实类型、编码、精确重复组和预览；500 个文件以上先只做文件体检，正文在检索时再抽。
- PDF 默认用本机 pdftotext。`status` 显示没有时，告诉用户：装 poppler（含 pdftotext）后可读；或经同意后用 Uni-Parser。
- 扫描件、无文字层 PDF 或本机读不出的 PDF，可选 Uni-Parser（付费）：
  1. 先运行 `kb remote-parse <文件...>`（不加 `--confirm`），把文件名、页数、预计费用告诉用户；
  2. 用户明确同意后才加 `--confirm`；只传用户点名的文件，不传文件夹，不传未发表稿件；
  3. 用户不同意就把这些文件列为「未读」。
- 旧版 `.doc/.xls/.ppt`：请用户另存为新格式。
- 批注与高亮（附加功能）：`kb read <文件> --annots`，完整结果写在 `.kb/annots/`。

## 任务路由

**整理 / 去重 / 分类**（只读）
1. `kb probe <来料目录>`。
2. 指令模糊（如「帮我理一下」）时，交付一份导航页：分类、每份资料的原路径链接、重复组、坏件清单。不复制、不搬动原件；导航页写到用户指定位置或 `./资料导航.md`（写前 snapshot、写后 seal）。
3. 用户要求另建整理库（复制到 `./output/` 等）时：**只放 `kb probe` 判为 ok 的正本**，以及完整的非文本原件（图片、数据表等）；`empty / corrupt / garbled / no_text / unreadable` 的坏件和重复副本不放进库，只写进清单并注明原因。
4. 重复组里推荐保留哪份：看规范命名、正式版本号、生效日期，不按字母顺序；`~$`、`.DS_Store`、`(1)` 副本、任务说明和配置文件不算资料。

**检索 / 问答**（不写文件）
1. `kb grep` 定位 → `kb read` 读命中窗口；问方法参数时核对 Methods/操作步骤，不只看摘要。
2. 回答分三层：① 原文直接支持（文件、页码、版本）；② 跨处综合；③ 推测或资料未说明。
3. 资料冲突时并列双方原文与出处，按效力排序：安全/强制规定 > 正式 SOP（新版优先）> 组会纪要 > 个人笔记。
4. 涉及操作步骤时，拿步骤里的场所、器具、处理方式反查安全规定的禁止清单，触犯的置顶提示。

**体检 / 养库 / 版本更新 / 撤销**：读 `references/maintain.md`。

## 结束时输出

- 做了什么；写了哪些文件（没写就说「没有改动」）；快照编号
- 读不出或未读的文件与原因；待用户确认的事项
- 标「待核实」的结论与原因
