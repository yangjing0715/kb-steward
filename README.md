# kb-steward：科研资料知识库管家（v1.1）

在 CowAgent knowledge-wiki（MIT, Copyright (c) 2022 zhayujie）基础上升级，仅用 Python 标准库。提供多格式体检与坏件门禁、小窗缓存检索与原生批注读取、三层证据问答、跨文档矛盾与过期引用体检、受控版本更新提案及一键快照回滚。

## 文件结构

```
SKILL.md                 主指令（第一步、范围、5 条不变量与路由）
references/maintain.md   养库模式手册（按需读取）
scripts/kb.py            统一纯标准库工具（7 个命令）
```

## 常用命令

```bash
KB="<skill目录>/scripts/kb.py"

python3 "$KB" status
python3 "$KB" probe ./input/library
python3 "$KB" probe ./output/library --certify-out ./work/cert.json
python3 "$KB" grep "CTAB" "13000 rpm" --in ./input/library
python3 "$KB" grep --quote ./input/library/paper.pdf "Kd of about 1.2 uM"
python3 "$KB" read ./input/library/paper.pdf --page 1-2
python3 "$KB" read ./input/library/safety.docx --annots
python3 "$KB" register raw/sop_v2.md --version v2 --supersedes raw/sop_v1.md
python3 "$KB" check
python3 "$KB" snapshot knowledge/pages/sop.md --op "update v2"
python3 "$KB" rollback <快照编号> --dry-run
```
