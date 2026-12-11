# kb-steward：科研资料库管家

基于 CowAgent knowledge-wiki（MIT，Copyright (c) 2022 zhayujie），纯 Python 标准库，Windows / macOS / Linux 通用。

## 五条承诺

1. 不碰用户文件：原件只读，不复制、不移动、不删除。
2. 只撤销自己写的：写前快照、写后封存；撤销时跳过封存后被别人改过的文件，动手前备份当前版本。
3. 回答带出处；找不到就说找不到，并说明检索了几篇、几篇读不出。
4. 跨会话记得：登记账本、操作日志；原件被改过会被发现。
5. 库大时先定位再读。

## 文件

```
SKILL.md                 主指令
references/maintain.md   养库、体检、版本更新、撤销
scripts/kb.py            核心工具（体检、检索、核对、读取、登记、快照、撤销、可选 Uni-Parser）
scripts/annots.py        附加：PDF / Word 批注、高亮、修订
```

## 读得了什么

| 格式 | 怎么读 |
|---|---|
| 文本 | UTF-8 / UTF-16 / GB18030 / Big5 / Shift-JIS，自动判断；判断不了会说「编码不确定」 |
| Word / PPT / Excel | 自带解析：内容控件、自动编号、脚注、修订痕迹；幻灯片顺序与备注；Excel 空单元格保位、日期、真实行数 |
| PDF | 本机 pdftotext（Linux/macOS 常见；Windows 需装 poppler）。没有时如实报「缺少 PDF 解析器」 |
| 扫描件 / 读不出的 PDF | 可选 Uni-Parser（付费，0.05 元/页）：先报页数与费用，用户同意后逐个上传，结果本地缓存不重复付费 |
| 旧版 .doc/.xls/.ppt | 不读，提示另存为新格式 |

## 常用命令

```bash
KB="<skill目录>/scripts/kb.py"      # Windows: python "<skill目录>\scripts\kb.py"

python3 "$KB" status
python3 "$KB" probe ./资料
python3 "$KB" grep "CTAB" "13000 rpm" 离心 --in ./资料
python3 "$KB" quote ./资料/paper.pdf "Kd of about 1.2 uM"
python3 "$KB" read ./资料/paper.pdf --page 2
python3 "$KB" read ./资料/safety.docx --annots
python3 "$KB" snapshot ./knowledge --op "建库"
python3 "$KB" snapshot --seal <编号>
python3 "$KB" rollback <编号> --dry-run
python3 "$KB" register ./资料/sop_v2.docx --version v2 --supersedes ./资料/sop_v1.docx
python3 "$KB" check
python3 "$KB" remote-parse ./资料/scan.pdf          # 只报页数和费用；用户同意后加 --confirm
```

## 回归测试

`kb_adversarial_suite/run_suite.py <kb.py>`：64 条检查（安全与撤销、不说假话、覆盖面、规模、独立评测发现的问题），约 20 秒，只用标准库。
