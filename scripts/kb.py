#!/usr/bin/env python3
"""kb.py — kb-steward 核心工具（纯 Python 标准库，Windows / macOS / Linux 通用）。

命令：
    status         工作范围、模式、可读格式与目录概况（第一步固定调用）
    probe          体检：坏件、真实类型、编码、精确重复、跳过项计数；小目录同时抽取正文
    grep           在资料里检索（自动核对原文是否改过；报告读不出、未参与检索的文件数）
    read           按页 / 行 / 字符偏移读取窗口
    quote          严格核对一句原文或一个数字是否出自某文件
    register       登记资料（养库模式），支持 --supersedes
    sources-header 按账本打印可粘贴的知识页页头，不写文件
    check          核对已登记资料是否被改、缺失、未登记，可按需追踪受影响的知识页
    snapshot       写前留底；写完用 --seal 封存「本 Skill 写了哪些文件」
    rollback       只撤销本 Skill 写过、且封存后没被别人动过的文件
    remote-parse   可选：经用户同意后，把指定 PDF 交给 Uni-Parser 解析（先报页数与费用）
"""

from __future__ import annotations

import argparse
import difflib
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from collections import defaultdict
from datetime import date, datetime, timedelta, timezone

SOURCES_FILE = os.path.join("knowledge", "sources.json")
RAW_DIR = "raw"
TOOL_DIRS = {
    ".git", ".kb", ".dsh", ".svn", ".hg", "__pycache__", "__MACOSX", ".Trash", ".Trashes",
    ".Spotlight-V100", ".fseventsd", ".ipynb_checkpoints", ".venv", "venv", ".idea", ".vscode",
    ".cache", ".pytest_cache", "node_modules",
}
SILENT_DIRS = {".git", ".kb", ".dsh", ".svn", ".hg", "__pycache__", "__MACOSX", ".Trash", ".Trashes", ".Spotlight-V100",
               ".fseventsd", ".idea", ".vscode", ".pytest_cache", ".ipynb_checkpoints"}  # 不可能放资料，跳过不计数
JUNK_FILES = {".DS_Store", "Thumbs.db", "desktop.ini", "Icon\r"}
READ_CAP = 5000
READ_HARD_CAP = 20000
LARGE_DIR = 500
UNIPARSER_YUAN_PER_PAGE = 0.05
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
R_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


class NotReadable(Exception):
    def __init__(self, rec):
        super().__init__(rec.get("status"))
        self.rec = rec


class Missing(Exception):
    pass


# ----------------------------------------------------------------------------- 基础

def _now() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def _cwd() -> str:
    return os.path.realpath(os.getcwd())


def _inside(real: str) -> bool:
    base = _cwd()
    return real == base or real.startswith(base + os.sep)


def _guard(path: str) -> str:
    """路径守卫：解析后落在工作目录以外的路径一律拒绝（退出码 2）。"""
    real = os.path.realpath(path if os.path.isabs(path) else os.path.join(_cwd(), path))
    if not _inside(real):
        print(f"[拦截] 路径不在当前工作目录内: {path}", file=sys.stderr)
        sys.exit(2)
    rel = os.path.relpath(real, _cwd())
    return "." if rel == "." else rel


def _is_maintain() -> bool:
    return os.path.isfile(SOURCES_FILE)


def _must_inside(path: str) -> str:
    """派生数据或知识库目录如果是指向工作区外的链接，拒绝写入。"""
    real = os.path.realpath(path)
    if os.path.lexists(path) and not _inside(real):
        print(f"[拦截] ./{path} 指向工作区以外，不往那里写数据", file=sys.stderr)
        sys.exit(2)
    return path


def _kb_dir() -> str:
    """派生数据目录。一旦建立就固定，不随模式或 work/ 目录变化。"""
    for cand in (".kb", os.path.join("work", ".kb")):
        if os.path.lexists(cand):
            return _must_inside(cand)
    return _must_inside(os.path.join("work", ".kb") if os.path.isdir("work") else ".kb")


def _snap_root() -> str:
    return os.path.join(_kb_dir(), "snapshots")


def _log(line: str) -> None:
    p = os.path.join(_kb_dir(), "log.md")
    os.makedirs(os.path.dirname(p), exist_ok=True)
    with open(p, "a", encoding="utf-8") as f:
        f.write(f"- [{_now()}] {line}\n")


def _sha256(path: str) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 16), b""):
            h.update(chunk)
    return h.hexdigest()


def _walk_files(targets: list[str]) -> tuple[list[str], dict]:
    """遍历文件。工具目录跳过并计数；指向工作区外的链接拦截并计数；隐藏子目录照常扫描。"""
    files, skipped = [], defaultdict(int)
    for t in targets:
        rel = _guard(t)
        if os.path.isfile(rel):
            files.append(rel)
            continue
        if not os.path.isdir(rel):
            continue
        def _err(_e, sk=skipped):
            sk["没有权限读取的目录"] += 1
        for root, dirs, fnames in os.walk(rel, onerror=_err):
            keep = []
            for d in sorted(dirs):
                full = os.path.join(root, d)
                if d in TOOL_DIRS:
                    if d not in SILENT_DIRS:
                        skipped["程序环境或缓存目录（venv、node_modules、.cache 等）"] += 1
                elif os.path.islink(full) and not _inside(os.path.realpath(full)):
                    skipped["指向工作区外的链接"] += 1
                else:
                    keep.append(d)
            dirs[:] = keep
            for fn in sorted(fnames):
                p = os.path.normpath(os.path.join(root, fn))
                if os.path.islink(p) and not _inside(os.path.realpath(p)):
                    skipped["指向工作区外的链接"] += 1
                    continue
                files.append(p)
    return sorted(set(files)), dict(skipped)


def _skip_note(skipped: dict) -> str:
    if not skipped:
        return ""
    return "；跳过 " + "、".join(f"{k} {v} 个" for k, v in skipped.items())


# ----------------------------------------------------------------------------- 类型与编码

def _detect_real_type(path: str, head: bytes) -> str:
    ext = os.path.splitext(path)[1].lower()
    if head.startswith(b"%PDF-"):
        return "pdf"
    if head.startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"):
        return "ole"
    if head.startswith(b"PK\x03\x04"):
        try:
            with zipfile.ZipFile(path) as zf:
                names = set(zf.namelist())
            if "word/document.xml" in names:
                return "docx"
            if "ppt/presentation.xml" in names:
                return "pptx"
            if "xl/workbook.xml" in names:
                return "xlsx"
        except Exception:
            pass
        return "zip"
    if head.startswith((b"\x89PNG", b"\xff\xd8\xff", b"GIF8", b"II*\x00", b"MM\x00*")) or head[8:12] == b"WEBP":
        return "image"
    if head.lstrip()[:15].lower().startswith((b"<!doctype html", b"<html")):
        return "html"
    if b"\x00" in head[:512] and not head.startswith((b"\xff\xfe", b"\xfe\xff")) and ext not in (".txt", ".md", ".csv", ".tsv"):
        if not _looks_utf16(head):
            return "binary"
    return "text"


def _looks_utf16(raw: bytes) -> str:
    sample = raw[:2000]
    if len(sample) < 4:
        return ""
    half = len(sample) // 2
    even = sum(1 for i in range(0, half * 2, 2) if sample[i] == 0) / half
    odd = sum(1 for i in range(1, half * 2, 2) if sample[i] == 0) / half
    if odd > 0.25 and even < 0.1:
        return "utf-16-le"
    if even > 0.25 and odd < 0.1:
        return "utf-16-be"
    return ""


def _cjk_score(enc: str, text: str) -> float:
    s = text[:4000]
    if not s:
        return 0.0
    good = 0
    for ch in s:
        cp = ord(ch)
        if (0x20 <= cp <= 0x7E) or ch in "\r\n\t" or (0x4E00 <= cp <= 0x9FFF) or (0x3000 <= cp <= 0x303F) \
                or (0xFF00 <= cp <= 0xFFEF) or (0x3040 <= cp <= 0x30FF):
            good += 1
    score = good / len(s)
    kana = sum(1 for ch in s if 0x3040 <= ord(ch) <= 0x30FF) / len(s)
    if enc in ("shift_jis", "euc_jp"):
        score += 0.2 if kana > 0.05 else -0.5
    return score


def _decode_text(raw: bytes) -> tuple[str, str, bool]:
    """按固定顺序严格解码。返回 (文本, 编码, 是否可信)。合法 UTF-8 一律接受。"""
    if raw.startswith(b"\xef\xbb\xbf"):
        return raw[3:].decode("utf-8", errors="replace"), "utf-8-sig", True
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        try:
            return raw.decode("utf-16"), "utf-16", True
        except UnicodeDecodeError:
            pass
    u16 = _looks_utf16(raw)
    if u16:
        try:
            return raw.decode(u16), u16, True
        except UnicodeDecodeError:
            pass
    try:
        return raw.decode("utf-8"), "utf-8", True
    except UnicodeDecodeError:
        pass
    best = ("", "unknown", 0.0)
    for enc in ("gb18030", "big5", "shift_jis", "euc_jp"):
        try:
            t = raw.decode(enc)
        except UnicodeDecodeError:
            continue
        sc = _cjk_score(enc, t)
        if sc > best[2]:
            best = (t, enc, sc)
    return best[0], best[1], best[2] >= 0.85


def _garble_ratio(text: str) -> float:
    sample = text[:8000]
    if not sample:
        return 1.0
    bad = sum(1 for ch in sample if ch == "�" or 0xE000 <= ord(ch) <= 0xF8FF
              or (ord(ch) < 32 and ch not in "\r\n\t\f"))
    return round(bad / len(sample), 4)


# ----------------------------------------------------------------------------- PDF

def _pdf_text(path: str) -> tuple[str | None, int, str]:
    exe = shutil.which("pdftotext")
    if not exe:
        return None, 0, "no_pdf_parser：本机没有 pdftotext，也未用 Uni-Parser 解析过此文件"
    res = subprocess.run([exe, "-enc", "UTF-8", path, "-"], capture_output=True)
    if res.returncode != 0:
        err = res.stderr.decode("utf-8", errors="replace").lower()
        if "password" in err or "encrypt" in err:
            return None, 0, "encrypted_pdf：PDF 已加密"
        return None, 0, f"pdftotext_failed：{err[:100].strip()}"
    txt = res.stdout.decode("utf-8", errors="replace")
    pages = max(1, txt.count("\f") + (0 if txt.endswith("\f") else 1))
    return txt, pages, ""


def _pdf_page_count(path: str) -> int:
    try:
        data = open(path, "rb").read()
    except OSError:
        return 0
    m = re.findall(rb"/Count\s+(\d+)", data)
    if m:
        return max(int(x) for x in m)
    return max(1, len(re.findall(rb"/Type\s*/Page\b", data)))


# ----------------------------------------------------------------------------- Word

def _num_fmt(n: int, fmt: str) -> str:
    if fmt == "lowerLetter":
        return chr(96 + (n - 1) % 26 + 1)
    if fmt == "upperLetter":
        return chr(64 + (n - 1) % 26 + 1)
    if fmt in ("lowerRoman", "upperRoman"):
        vals = [(1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"), (50, "l"), (40, "xl"),
                (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")]
        out, k = "", n
        for v, s in vals:
            while k >= v:
                out += s
                k -= v
        return out.upper() if fmt == "upperRoman" else out
    if fmt in ("chineseCounting", "chineseCountingThousand", "ideographTraditional", "japaneseCounting"):
        digits = "零一二三四五六七八九"
        if n < 10:
            return digits[n]
        if n < 20:
            return "十" + (digits[n % 10] if n % 10 else "")
        if n < 100:
            return digits[n // 10] + "十" + (digits[n % 10] if n % 10 else "")
        return str(n)
    if fmt == "bullet":
        return "•"
    if fmt == "none":
        return ""
    return str(n)


def _docx_numbering(zf: zipfile.ZipFile, names: set) -> dict:
    """numId -> {ilvl: (fmt, lvlText, start)}"""
    if "word/numbering.xml" not in names:
        return {}
    root = ET.fromstring(zf.read("word/numbering.xml"))
    abstract = {}
    for an in root.findall(W + "abstractNum"):
        aid = an.get(W + "abstractNumId")
        lv = {}
        for lvl in an.findall(W + "lvl"):
            il = int(lvl.get(W + "ilvl", "0"))
            fmt = lvl.find(W + "numFmt")
            txt = lvl.find(W + "lvlText")
            st = lvl.find(W + "start")
            lv[il] = (fmt.get(W + "val") if fmt is not None else "decimal",
                      txt.get(W + "val") if txt is not None else f"%{il + 1}.",
                      int(st.get(W + "val")) if st is not None else 1)
        abstract[aid] = lv
    out = {}
    for num in root.findall(W + "num"):
        nid = num.get(W + "numId")
        a = num.find(W + "abstractNumId")
        if a is not None and a.get(W + "val") in abstract:
            out[nid] = abstract[a.get(W + "val")]
    return out


def _docx_style_numpr(zf: zipfile.ZipFile, names: set) -> dict:
    if "word/styles.xml" not in names:
        return {}
    root = ET.fromstring(zf.read("word/styles.xml"))
    out = {}
    for st in root.findall(W + "style"):
        np_ = st.find(f"{W}pPr/{W}numPr")
        if np_ is None:
            continue
        nid = np_.find(W + "numId")
        il = np_.find(W + "ilvl")
        if nid is not None:
            out[st.get(W + "styleId")] = (nid.get(W + "val"), int(il.get(W + "val")) if il is not None else 0)
    return out


def _docx_runs(el, out: list, state: dict, ins: bool = False) -> None:
    for ch in el:
        tag = ch.tag
        if tag == W + "ins":
            state["rev"] = True
            _docx_runs(ch, out, state, True)
        elif tag == W + "del":
            state["rev"] = True
            t = "".join(x.text for x in ch.iter(W + "delText") if x.text)
            if t:
                out.append(f"[-删改:{t}]")
        elif tag == W + "t":
            if ch.text:
                out.append(f"[+修订:{ch.text}]" if ins else ch.text)
        elif tag == W + "tab":
            out.append("\t")
        elif tag in (W + "br", W + "cr"):
            out.append("\n")
        elif tag in (W + "footnoteReference", W + "endnoteReference"):
            out.append(f"[注{ch.get(W + 'id')}]")
        else:
            _docx_runs(ch, out, state, ins)


def _docx_text(path: str) -> tuple[str, bool]:
    with zipfile.ZipFile(path) as zf:
        names = set(zf.namelist())
        root = ET.fromstring(zf.read("word/document.xml"))
        numbering = _docx_numbering(zf, names)
        style_num = _docx_style_numpr(zf, names)
        notes = []
        for part, label in (("word/footnotes.xml", "脚注"), ("word/endnotes.xml", "尾注")):
            if part in names:
                nroot = ET.fromstring(zf.read(part))
                for fn in nroot:
                    fid = fn.get(W + "id")
                    if fid is None or int(fid) <= 0 or fn.get(W + "type") in ("separator", "continuationSeparator"):
                        continue
                    t = "".join(x.text for x in fn.iter(W + "t") if x.text).strip()
                    if t:
                        notes.append(f"[{label}{fid}] {t}")
    state = {"rev": False}
    counters: dict = {}
    lines: list[str] = []

    def para(p) -> str:
        prefix = ""
        ppr = p.find(W + "pPr")
        nid, il = None, 0
        if ppr is not None:
            np_ = ppr.find(W + "numPr")
            if np_ is not None:
                n = np_.find(W + "numId")
                lv = np_.find(W + "ilvl")
                nid = n.get(W + "val") if n is not None else None
                il = int(lv.get(W + "val")) if lv is not None else 0
            else:
                ps = ppr.find(W + "pStyle")
                if ps is not None and ps.get(W + "val") in style_num:
                    nid, il = style_num[ps.get(W + "val")]
        if nid and nid != "0" and nid in numbering:
            levels = numbering[nid]
            c = counters.setdefault(nid, {})
            start = levels.get(il, ("decimal", "", 1))[2]
            c[il] = c.get(il, start - 1) + 1
            for deeper in [k for k in c if k > il]:
                del c[deeper]
            fmt, lvl_text, _ = levels.get(il, ("decimal", f"%{il + 1}.", 1))

            def sub(m):
                k = int(m.group(1)) - 1
                f2 = levels.get(k, ("decimal", "", 1))[0]
                return _num_fmt(c.get(k, levels.get(k, ("", "", 1))[2]), f2)
            prefix = re.sub(r"%(\d)", sub, lvl_text)
            if prefix:
                prefix += " "
        out: list[str] = []
        _docx_runs(p, out, state)
        return (prefix + "".join(out)).strip()

    def cell_text(tc) -> str:
        parts = []
        for el in tc.iter():
            if el.tag == W + "p":
                t = []
                _docx_runs(el, t, state)
                s = "".join(t).strip()
                if s:
                    parts.append(s)
        return " ".join(parts)

    def block(el) -> None:
        for ch in el:
            if ch.tag == W + "p":
                t = para(ch)
                if t:
                    lines.append(t)
            elif ch.tag == W + "tbl":
                for tr in ch.findall(W + "tr"):
                    cells = [cell_text(tc) for tc in tr.findall(W + "tc")]
                    if any(cells):
                        lines.append(" | ".join(cells))
            elif ch.tag == W + "sdt":
                content = ch.find(W + "sdtContent")
                if content is not None:
                    block(content)

    body = root.find(W + "body")
    if body is not None:
        block(body)
    if notes:
        lines.append("")
        lines.extend(notes)
    return "\n".join(lines), state["rev"]


# ----------------------------------------------------------------------------- PPT / Excel

def _rels(zf: zipfile.ZipFile, path: str) -> dict:
    try:
        root = ET.fromstring(zf.read(path))
    except KeyError:
        return {}
    return {r.get("Id"): (r.get("Target"), r.get("Type", "")) for r in root}


def _resolve(base_dir: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return os.path.normpath(os.path.join(base_dir, target)).replace(os.sep, "/")


def _pptx_text(path: str) -> tuple[str, int]:
    out = []
    with zipfile.ZipFile(path) as zf:
        names = set(zf.namelist())
        pres = ET.fromstring(zf.read("ppt/presentation.xml"))
        rels = _rels(zf, "ppt/_rels/presentation.xml.rels")
        order = []
        for sid in pres.iter():
            if sid.tag.endswith("}sldId"):
                rid = sid.get(R_NS + "id")
                if rid in rels:
                    order.append(_resolve("ppt", rels[rid][0]))
        if not order:
            order = sorted((n for n in names if re.match(r"^ppt/slides/slide\d+\.xml$", n)),
                           key=lambda x: int(re.search(r"(\d+)\.xml$", x).group(1)))
        for i, sf in enumerate(order, 1):
            if sf not in names:
                continue
            root = ET.fromstring(zf.read(sf))
            texts = [el.text.strip() for el in root.iter() if el.tag.endswith("}t") and el.text and el.text.strip()]
            body = "\n".join(texts)
            srels = _rels(zf, f"{os.path.dirname(sf)}/_rels/{os.path.basename(sf)}.rels")
            for tgt, typ in srels.values():
                if typ.endswith("/notesSlide"):
                    np_ = _resolve(os.path.dirname(sf), tgt)
                    if np_ in names:
                        nroot = ET.fromstring(zf.read(np_))
                        notes = [el.text.strip() for el in nroot.iter()
                                 if el.tag.endswith("}t") and el.text and el.text.strip() and not el.text.strip().isdigit()]
                        if notes:
                            body += "\n[备注] " + " ".join(notes)
            out.append(f"[第 {i} 页]\n{body}".strip())
    return "\f".join(out), max(1, len(out))


def _col_index(ref: str) -> int:
    m = re.match(r"([A-Z]+)", ref or "")
    if not m:
        return -1
    n = 0
    for ch in m.group(1):
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def _is_date_format(code: str) -> bool:
    clean = re.sub(r'"[^"]*"|\[[^\]]*\]|\\.', "", code or "").lower()
    return bool(re.search(r"[dy]|h|m.*s", clean))


def _xlsx_text(path: str, max_rows: int = 200000) -> tuple[str, int]:
    out = []
    with zipfile.ZipFile(path) as zf:
        names = set(zf.namelist())
        shared = []
        if "xl/sharedStrings.xml" in names:
            for si in ET.fromstring(zf.read("xl/sharedStrings.xml")):
                if si.tag.endswith("}si"):
                    shared.append("".join(t.text for t in si.iter() if t.tag.endswith("}t") and t.text))
        wb = ET.fromstring(zf.read("xl/workbook.xml"))
        date1904 = any(el.tag.endswith("}workbookPr") and el.get("date1904") in ("1", "true") for el in wb.iter())
        rels = _rels(zf, "xl/_rels/workbook.xml.rels")
        sheets = []
        for sh in wb.iter():
            if sh.tag.endswith("}sheet"):
                rid = sh.get(R_NS + "id")
                tgt = rels.get(rid, (None,))[0]
                sheets.append((sh.get("name"), _resolve("xl", tgt) if tgt else None))
        date_styles = set()
        if "xl/styles.xml" in names:
            st = ET.fromstring(zf.read("xl/styles.xml"))
            custom = {}
            for nf in st.iter():
                if nf.tag.endswith("}numFmt"):
                    custom[int(nf.get("numFmtId"))] = nf.get("formatCode", "")
            xfs = next((el for el in st if el.tag.endswith("}cellXfs")), None)
            if xfs is not None:
                for i, xf in enumerate(x for x in xfs if x.tag.endswith("}xf")):
                    fid = int(xf.get("numFmtId", "0"))
                    if 14 <= fid <= 22 or 45 <= fid <= 47 or (fid in custom and _is_date_format(custom[fid])):
                        date_styles.add(i)
        base = date(1904, 1, 1) if date1904 else date(1899, 12, 30)
        for name, sp in sheets:
            if not sp or sp not in names:
                continue
            root = ET.fromstring(zf.read(sp))
            rows, total, max_c = [], 0, 0
            for row in root.iter():
                if not row.tag.endswith("}row"):
                    continue
                cells: dict[int, str] = {}
                for k, c in enumerate(ch for ch in row if ch.tag.endswith("}c")):
                    idx = _col_index(c.get("r")) if c.get("r") else k
                    t = c.get("t", "")
                    val = ""
                    if t == "inlineStr":
                        val = "".join(x.text for x in c.iter() if x.tag.endswith("}t") and x.text)
                    else:
                        v = next((x for x in c if x.tag.endswith("}v")), None)
                        if v is not None and v.text is not None:
                            raw = v.text
                            if t == "s":
                                try:
                                    val = shared[int(raw)]
                                except (ValueError, IndexError):
                                    val = raw
                            elif t == "b":
                                val = "TRUE" if raw == "1" else "FALSE"
                            elif t in ("str", "e"):
                                val = raw
                            else:
                                val = raw
                                if c.get("s") and int(c.get("s")) in date_styles:
                                    try:
                                        f = float(raw)
                                        d = datetime.combine(base, datetime.min.time()) + timedelta(days=f)
                                        val = d.date().isoformat() if f == int(f) else d.isoformat(sep=" ", timespec="minutes")
                                    except ValueError:
                                        pass
                    val = val.strip()
                    if val:
                        cells[idx] = val
                if not cells:
                    continue
                total += 1
                width = max(cells) + 1
                max_c = max(max_c, width)
                if len(rows) < max_rows:
                    rows.append(" | ".join(cells.get(i, "") for i in range(width)))
            note = f"，只缓存了前 {max_rows} 行" if total > max_rows else ""
            out.append(f"[工作表：{name}]（有内容的行 {total} 行，最多 {max_c} 列{note}；空单元格保留为空位）\n" + "\n".join(rows))
    return "\f".join(out), max(1, len(out))


# ----------------------------------------------------------------------------- 体检与索引

def _cache_paths(sha: str) -> tuple[str, str]:
    d = os.path.join(_kb_dir(), "cache")
    return os.path.join(d, f"{sha[:16]}.txt"), os.path.join(d, f"{sha[:16]}.meta.json")


def _write_cache(sha: str, text: str, meta: dict) -> None:
    tp, mp = _cache_paths(sha)
    os.makedirs(os.path.dirname(tp), exist_ok=True)
    with open(tp, "w", encoding="utf-8") as f:
        f.write(text)
    with open(mp, "w", encoding="utf-8") as f:
        json.dump(meta, f, ensure_ascii=False)


def _read_cache(sha: str) -> tuple[str | None, dict]:
    tp, mp = _cache_paths(sha)
    if os.path.isfile(tp) and os.path.isfile(mp):
        try:
            return open(tp, encoding="utf-8").read(), json.load(open(mp, encoding="utf-8"))
        except (OSError, ValueError):
            pass
    return None, {}


def _probe_one(rel: str, extract: bool = True) -> dict:
    ext = os.path.splitext(rel)[1].lower()
    rec = {"path": rel, "sha256": None, "size": 0, "mtime_ns": 0, "real_type": "unknown", "status": "ok",
           "reason": None, "encoding": None, "extractor": None, "pages": 1, "chars": 0, "has_revisions": False,
           "preview": "", "original_ok": False}
    try:
        st = os.stat(rel)
        rec["size"], rec["mtime_ns"], rec["ctime_ns"] = st.st_size, st.st_mtime_ns, st.st_ctime_ns
    except FileNotFoundError:
        raise Missing(rel)
    except OSError as exc:
        rec.update(status="unreadable", reason=str(exc))
        return rec
    if os.path.basename(rel) in JUNK_FILES or os.path.basename(rel).startswith("~$"):
        rec.update(status="junk", reason="系统或编辑器生成的杂项文件（不是资料）")
        return rec
    if rec["size"] == 0:
        rec.update(status="empty", reason="0 字节空文件")
        return rec
    try:
        with open(rel, "rb") as f:
            head = f.read(2048)
            f.seek(max(0, rec["size"] - 2048))
            tail = f.read(2048)
        rec["sha256"] = _sha256(rel)
    except PermissionError:
        rec.update(status="unreadable", reason="没有读取权限")
        return rec
    except OSError as exc:
        rec.update(status="unreadable", reason=str(exc))
        return rec
    rtype = _detect_real_type(rel, head)
    rec["real_type"] = rtype
    if ext == ".pdf" or rtype == "pdf":
        if rtype != "pdf":
            rec.update(status="corrupt", reason=f"扩展名是 .pdf，实际是 {rtype}")
            return rec
        if b"%%EOF" not in tail:
            rec.update(status="corrupt", reason="PDF 被截断（缺少文件结尾）")
            return rec
    elif ext in (".docx", ".xlsx", ".pptx") or rtype in ("docx", "xlsx", "pptx", "zip"):
        try:
            with zipfile.ZipFile(rel) as zf:
                bad = zf.testzip()
            if bad is not None:
                rec.update(status="corrupt", reason=f"压缩包内文件损坏：{bad}")
                return rec
        except Exception:
            rec.update(status="corrupt", reason="Office 文件或压缩包结构损坏")
            return rec
    if rtype == "ole":
        rec.update(status="unsupported", reason="旧版 Office 二进制格式（.doc/.xls/.ppt），请另存为 .docx/.xlsx/.pptx", original_ok=True)
        return rec
    if rtype in ("image", "binary", "zip"):
        rec.update(status="unsupported", reason=f"非文本原件（{rtype}），可按原件登记保留", original_ok=True)
        return rec
    if not extract:
        rec.update(status="unextracted", reason="大目录先只做文件体检，检索或读取时再抽取正文")
        return rec

    cached, meta = _read_cache(rec["sha256"])
    if cached is not None and meta.get("status") == "ok":
        rec.update(extractor=meta.get("extractor"), pages=meta.get("pages", 1), encoding=meta.get("encoding"),
                   has_revisions=meta.get("has_revisions", False), chars=len(cached),
                   preview=re.sub(r"\s+", " ", cached).strip()[:160])
        return rec

    text, pages = "", 1
    try:
        if rtype == "pdf":
            text, pages, err = _pdf_text(rel)
            rec["extractor"] = "pdftotext"
            if text is None:
                rec.update(status="unreadable", reason=err)
                return rec
            eff = len(re.sub(r"\s+", "", text))
            if eff == 0 or (pages >= 2 and eff / pages < 30):
                rec.update(status="no_text", reason="几乎没有文字层，可能是扫描件或图片 PDF（需要 OCR，可选 Uni-Parser）",
                           pages=pages)
                return rec
        elif rtype == "docx":
            text, rec["has_revisions"] = _docx_text(rel)
            rec["extractor"] = "docx-xml"
        elif rtype == "pptx":
            text, pages = _pptx_text(rel)
            rec["extractor"] = "pptx-xml"
        elif rtype == "xlsx":
            text, pages = _xlsx_text(rel)
            rec["extractor"] = "xlsx-xml"
        else:
            raw = open(rel, "rb").read()
            text, enc, trusted = _decode_text(raw)
            rec["encoding"], rec["extractor"] = enc, "text"
            if not trusted:
                rec.update(status="garbled", reason=f"无法确定文本编码（最接近 {enc}），请确认文件编码")
                return rec
    except Exception as exc:  # 解析异常 = 文件结构异常
        rec.update(status="corrupt", reason=f"解析失败：{exc.__class__.__name__}")
        return rec
    gr = _garble_ratio(text)
    if gr > 0.05:
        rec.update(status="garbled", reason=f"抽出的文字乱码比例 {gr:.0%}")
        return rec
    rec.update(pages=pages, chars=len(text), preview=re.sub(r"\s+", " ", text).strip()[:160])
    _write_cache(rec["sha256"], text, {"status": "ok", "extractor": rec["extractor"], "pages": pages,
                                       "encoding": rec["encoding"], "has_revisions": rec["has_revisions"]})
    return rec


def _index_path() -> str:
    return os.path.join(_kb_dir(), "index.jsonl")


def _load_index() -> dict:
    out = {}
    p = _index_path()
    if os.path.isfile(p):
        with open(p, encoding="utf-8") as f:
            for line in f:
                if line.strip():
                    try:
                        r = json.loads(line)
                        out[r["path"]] = r
                    except ValueError:
                        continue
    return out


def _save_index(idx: dict) -> None:
    os.makedirs(_kb_dir(), exist_ok=True)
    with open(_index_path(), "w", encoding="utf-8") as f:
        for k in sorted(idx):
            f.write(json.dumps(idx[k], ensure_ascii=False) + "\n")


def _get_text(rel: str, idx: dict, verify: bool = False) -> tuple[str, dict, bool]:
    """以原文为准：大小、修改时间或状态变更时间变了就重新体检；verify=True 时再比对内容指纹
    （quote/read 用，单个文件开销很小）。文件不在了就从索引里移除。"""
    dirty = False
    try:
        st = os.stat(rel)
    except FileNotFoundError:
        if idx.pop(rel, None) is not None:
            dirty = True
        raise Missing(rel)
    rec = idx.get(rel)
    fresh = (rec is not None and rec.get("size") == st.st_size and rec.get("mtime_ns") == st.st_mtime_ns
             and rec.get("ctime_ns") == st.st_ctime_ns)
    if fresh and verify and rec.get("sha256") and _sha256(rel) != rec["sha256"]:
        fresh = False
    if fresh and str(rec.get("reason") or "").startswith("no_pdf_parser") and shutil.which("pdftotext"):
        fresh = False  # 当时没有 PDF 解析器，现在有了
    if not fresh or rec.get("status") == "unextracted":
        rec = _probe_one(rel, extract=True)
        idx[rel] = rec
        dirty = True
    if rec.get("status") != "ok":
        raise NotReadable(rec)
    text, _ = _read_cache(rec["sha256"])
    if text is None:
        rec = _probe_one(rel, extract=True)
        idx[rel] = rec
        dirty = True
        if rec.get("status") != "ok":
            raise NotReadable(rec)
        text, _ = _read_cache(rec["sha256"])
    return text or "", rec, dirty


# ----------------------------------------------------------------------------- 命令

def cmd_status(args):
    if args.path:
        rel = _guard(args.path)
        files, skipped = _walk_files([rel])
        by_dir = defaultdict(int)
        for f in files:
            by_dir[os.path.dirname(f) or "."] += 1
        print(f"./{rel}：共 {len(files)} 个文件{_skip_note(skipped)}")
        for d in sorted(by_dir)[:40]:
            print(f"  ./{d}/  {by_dir[d]} 个文件")
        if len(by_dir) > 40:
            print(f"  …另有 {len(by_dir) - 40} 个目录")
        return
    mode = "养库（有 knowledge/sources.json；查过期用 kb check --impact，建库、改版、撤销时读 references/maintain.md 对应一节）" if _is_maintain() else "直检（一次性整理、检索、问答、只读体检）"
    hint = ""
    if not _is_maintain() and os.path.isfile(os.path.join("knowledge", "index.md")):
        hint = "（检测到 knowledge/index.md 但没有 sources.json：若这是本 Skill 建的库，按 maintain.md 登记后进入养库模式；否则当作普通资料）"
    pdf = "pdftotext 可用" if shutil.which("pdftotext") else "本机没有 pdftotext：读不了 PDF 正文。可让用户安装 poppler（含 pdftotext），或经同意后用 Uni-Parser"
    up = "已配置，可选，默认关闭（0.05 元/页，需用户同意）" if (shutil.which("uniparser") or os.environ.get("UNIPARSER_API_KEY")) else "未配置"
    lines = [
        f"范围：{_cwd()}（只在此目录内读写；上级目录不在范围内）",
        f"模式：{mode}{hint}",
        "可读格式：文本（UTF-8/16、GB18030、Big5、Shift-JIS）、Word、PPT、Excel；旧版 .doc/.xls/.ppt 需另存为新格式",
        f"PDF：{pdf}",
        f"Uni-Parser：{up}",
        f"派生数据：./{_kb_dir()}（缓存、索引、快照、日志）",
        f"运行命令：{os.path.basename(sys.executable)} 可用；Windows 用 python 或 py -3，macOS/Linux 用 python3",
    ]
    if _is_maintain():
        try:
            srcs = json.load(open(SOURCES_FILE, encoding="utf-8"))
            cur = sum(1 for s in srcs if s.get("status") == "current")
            lines.append(f"已登记资料：{len(srcs)} 条（现行 {cur}，已取代 {len(srcs) - cur}）")
        except (OSError, ValueError):
            lines.append("已登记资料：sources.json 读不出，请检查")
    lines.append("工作区（2 层摘要；看子目录用 kb status <子目录>）：")
    entries = [e for e in sorted(os.listdir(".")) if e not in TOOL_DIRS]
    for e in entries[:20]:
        if os.path.isdir(e):
            subs = [x for x in sorted(os.listdir(e)) if x not in TOOL_DIRS]
            pre = "、".join(subs[:8]) + (f" …（+{len(subs) - 8}）" if len(subs) > 8 else "")
            lines.append(f"  ./{e}/（{len(subs)} 项）：{pre}")
        else:
            lines.append(f"  ./{e}")
    if len(entries) > 20:
        lines.append(f"  …另有 {len(entries) - 20} 项")
    print("\n".join(lines))


def cmd_probe(args):
    files, skipped = _walk_files(args.paths)
    if not files:
        print("没有找到文件" + _skip_note(skipped) + "。")
        return
    extract = len(files) <= LARGE_DIR or args.force_extract
    idx = _load_index()
    counts = defaultdict(int)
    by_hash = defaultdict(list)
    bad, ok, unext = [], [], []
    for fp in files:
        try:
            rec = _probe_one(fp, extract=extract)
        except Missing:
            continue
        idx[fp] = rec
        counts[rec["status"]] += 1
        if rec.get("sha256"):
            by_hash[rec["sha256"]].append(fp)
        (ok if rec["status"] == "ok" else unext if rec["status"] == "unextracted" else bad).append(rec)
    _save_index(idx)
    dups = [sorted(v) for v in by_hash.values() if len(v) > 1]
    print(f"共 {len(files)} 个文件{_skip_note(skipped)}｜状态："
          + "，".join(f"{k}={v}" for k, v in sorted(counts.items())))
    if bad:
        print("不能作为正文资料的文件（原件保留不动）：")
        for r in bad[:30]:
            print(f"  - ./{r['path']} [{r['status']}] {r['reason']}")
        if len(bad) > 30:
            print(f"  …另有 {len(bad) - 30} 个，完整清单见 ./{_index_path()}")
    if unext:
        print(f"大目录：{len(unext)} 个文件只做了文件体检，正文在检索或读取时再抽取（不代表已通过正文体检）。")
    if dups:
        print(f"内容完全相同的重复组（{len(dups)} 组）：")
        for g in dups[:15]:
            print("  - " + " == ".join(f"./{p}" for p in g))
    show = ok or unext
    if show:
        print(f"{'可读资料' if ok else '待抽取资料'}（前 {min(20, len(show))}/{len(show)}）：")
        for r in show[:20]:
            extra = f" {r['encoding']}" if r.get("encoding") else ""
            rev = " 含修订" if r.get("has_revisions") else ""
            pg = "" if r["status"] == "unextracted" else f"，{r['pages']} 页"
            print(f"  - ./{r['path']}（{r['real_type']}{extra}{pg}{rev}）{r['preview'][:80]}")
    if args.certify_out or args.compare:
        fmap = {r["path"]: r["sha256"] for r in ok + unext + bad if r.get("sha256")}
        h = hashlib.sha256()
        for k in sorted(fmap):
            h.update(f"{k}:{fmap[k]}\n".encode("utf-8"))
        cert = {"generated_at": _now(), "file_count": len(fmap), "tree_sha256": h.hexdigest(), "files": fmap}
        if args.compare:
            prev = json.load(open(_guard(args.compare), encoding="utf-8"))
            pf = prev.get("files", {})
            added = sorted(set(fmap) - set(pf))
            removed = sorted(set(pf) - set(fmap))
            mod = sorted(k for k in set(fmap) & set(pf) if fmap[k] != pf[k])
            same = cert["tree_sha256"] == prev.get("tree_sha256")
            cert["comparison"] = {"identical": same, "added": added, "removed": removed, "modified": mod}
            print(f"重跑一致性：{'完全一致' if same else '有差异'}｜新增 {len(added)}，缺少 {len(removed)}，改动 {len(mod)}")
        else:
            print(f"目录指纹：{cert['tree_sha256'][:12]}（{len(fmap)} 个文件）")
        if args.certify_out:
            outp = _guard(args.certify_out)
            if os.path.exists(outp):
                try:
                    is_cert = "tree_sha256" in json.load(open(outp, encoding="utf-8"))
                except Exception:
                    is_cert = False
                if not is_cert:
                    print(f"[拦截] ./{outp} 已存在且不是本工具的证书，不覆盖。换一个文件名（建议放在 ./{_kb_dir()}/ 下）。", file=sys.stderr)
                    sys.exit(2)
            os.makedirs(os.path.dirname(os.path.abspath(outp)), exist_ok=True)
            json.dump(cert, open(outp, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
            print(f"证书已写入：./{outp}")


def _snorm(s: str) -> str:
    s = unicodedata.normalize("NFKC", s)
    s = re.sub(r"[‐-―−]", "-", s)
    s = re.sub(r"[µμ](?=[A-Za-z])", "u", s)
    return s.lower()


def cmd_grep(args):
    idx = _load_index()
    scope = _guard(args.in_path or ".")
    targets, skipped = _walk_files([scope])
    if not targets:
        print("范围内没有文件" + _skip_note(skipped) + "。")
        return
    terms = [(t, _snorm(t)) for t in args.terms]
    hits_by_term = {t: 0 for t, _ in terms}
    results, unreadable, missing, dirty, searched = [], defaultdict(int), 0, False, 0
    for rel in targets:
        try:
            text, _, d = _get_text(rel, idx)
            dirty |= d
        except Missing:
            missing += 1
            dirty = True
            continue
        except NotReadable as e:
            dirty = True
            if e.rec.get("status") not in ("junk",):
                unreadable[e.rec.get("status")] += 1
            continue
        searched += 1
        doc_terms, doc_hits, first = set(), 0, None
        offset = 0
        for pno, page in enumerate(text.split("\f"), 1):
            lines = page.splitlines(keepends=True)
            pos = offset
            for lno, raw in enumerate(lines, 1):
                line = raw.rstrip("\r\n")
                ln = _snorm(line)
                nxt = _snorm(lines[lno].rstrip("\r\n")) if lno < len(lines) else ""
                for t, tn in terms:
                    found = tn in ln
                    if not found and nxt and (" " in tn or (line.rstrip() and _wide(line.rstrip()[-1]))):
                        tail = ln[-(len(tn) + 5):]
                        joined = (tail[:-1] + nxt[:len(tn) + 5]) if tail.endswith("-") else (tail + " " + nxt[:len(tn) + 5])
                        found = tn in re.sub(r"\s+", " ", joined)
                        if not found and line.rstrip() and _wide(line.rstrip()[-1]):
                            found = tn in (ln.rstrip() + nxt.lstrip())
                    if found:
                        hits_by_term[t] += 1
                        doc_terms.add(t)
                        doc_hits += 1
                        if first is None:
                            k = line.lower().find(t.lower())
                            if k < 0 and ln:
                                k = ln.find(tn) * len(line) // len(ln)
                            if len(line) > 160 and k >= 0:
                                a, b = max(0, k - 50), min(len(line), k + 110)
                                first = f"p.{pno} L.{lno} @{pos + a}: …{line[a:b]}…"
                            else:
                                first = f"p.{pno} L.{lno}: {line.strip()[:150]}"
                pos += len(raw)
            offset += len(page) + 1
        if doc_hits:
            results.append((len(doc_terms), doc_hits, rel, first))
    tset = set(targets)
    for k in [k for k in idx if (scope == "." or k == scope or k.startswith(scope + os.sep)) and k not in tset
              and not os.path.exists(k)]:
        idx.pop(k)
        missing += 1
        dirty = True
    if dirty:
        _save_index(idx)
    results.sort(key=lambda x: (-x[0], -x[1], x[2]))
    print("词频：" + "，".join(f"{t}={c}" for t, c in hits_by_term.items())
          + f" ｜检索了 {searched} 篇，命中 {len(results)} 篇（按相关度列前 {min(len(results), args.max)} 篇）")
    zero = [t for t, c in hits_by_term.items() if c == 0]
    if zero:
        print("零命中：" + "，".join(zero) + "（换同义词、缩写或中英文再试一次；仍无就如实说库里没有）")
    if unreadable:
        print(f"另有 {sum(unreadable.values())} 篇读不出正文，未参与检索（"
              + "，".join(f"{k} {v}" for k, v in unreadable.items()) + "；原因见 kb probe）")
    if skipped:
        print("未检索的目录或链接：" + "、".join(f"{k} {v} 个" for k, v in skipped.items()))
    if missing:
        print(f"{missing} 个已删除或移走的文件已从索引移除")
    for n_t, n_h, rel, snip in results[:args.max]:
        print(f"  [{n_t}词/{n_h}次] ./{rel} {snip}")
    if not results:
        print("（无命中）")


def _page_line(text: str, i: int) -> str:
    page = text.count("\f", 0, i) + 1
    start = text.rfind("\f", 0, i) + 1
    line = text.count("\n", start, i) + 1
    return f"p.{page} L.{line}"


def _wide(ch: str) -> bool:
    cp = ord(ch)
    return 0x2E80 <= cp <= 0x9FFF or 0xAC00 <= cp <= 0xD7AF or 0xF900 <= cp <= 0xFAFF or 0xFF00 <= cp <= 0xFFEF


def _qnorm_map(s: str) -> tuple[str, list[int]]:
    """核对用归一（保留大小写）：NFKC、减号统一、µ→u、行尾连字符接回、空白合并。
    返回 (归一文本, 每个字符对应的原文位置)，用于报告原文页码行号与原句。"""
    out, pos = [], []
    i, n = 0, len(s)
    ws = " \t\r\n\f 　"
    while i < n:
        c = s[i]
        if c == "-" and out and out[-1].isalnum():
            j = i + 1
            while j < n and s[j] in " \t\r":
                j += 1
            if j < n and s[j] in "\n\f":
                k = j + 1
                while k < n and s[k] in ws:
                    k += 1
                if k < n and s[k].isalpha() and s[k].islower():
                    i = k
                    continue
        if c in ws:
            # 中日韩文字之间的换行/空格是排版产生的，不算内容（PDF 里一句话被折行时常见）
            j = i
            while j < n and s[j] in ws:
                j += 1
            if out and out[-1] != " " and not (j < n and _wide(s[pos[-1]]) and _wide(s[j])):
                out.append(" ")
                pos.append(i)
            i = j
            continue
        if c in "µμ" and i + 1 < n and s[i + 1].isascii() and s[i + 1].isalpha():
            t = "u"
        elif c in "‘’ʼ":
            t = "'"
        elif "‐" <= c <= "―" or c == "−":
            t = "-"
        else:
            t = unicodedata.normalize("NFKC", c)
            if t != c and unicodedata.category(c) == "No":
                t = c  # 上标、下标、分数（10⁵、½）保持原样，不变成普通数字
        for ch in t:
            out.append(ch)
            pos.append(i)
        i += 1
    return "".join(out), pos


def _qnorm(s: str) -> str:
    return _qnorm_map(s)[0]


NEG_EN = re.compile(r"\b(?:no|not|never|neither|nor|without|cannot|none|nothing|lack(?:s|ed|ing)?\s+of|absence\s+of|"
                    r"fail(?:s|ed|ing)?\s+to|unable\s+to|no\s+evidence)\b|n't\b", re.I)
NEG_ZH = re.compile(r"不|未|无|没|非|否|勿|禁")
ZH_BENIGN = re.compile(r"不同|不仅|不断|不久|无论|未来|无菌|无水|无机|非常|无关紧要")
TOOL_MARK = re.compile(r"\[工作表：[^\]\n]*\]（[^）\n]*）|\[第 \d+ 页\]|\[备注\] ?|\[(?:脚注|尾注)-?\d+\] ?|\[注-?\d+\]")


def _blank_marks(text: str) -> str:
    """工具自己加的标签（工作表头、页码、备注、脚注编号）不算原文：换成占位符，引文不会匹配到它们。"""
    return TOOL_MARK.sub(lambda m: "\x01" * len(m.group(0)), text)


def _negated(t: str, i: int) -> bool:
    """引文前面、同一分句里有否定词，就不判为核对通过。"""
    before = t[max(0, i - 120):i]
    clause = re.split(r"\.\s|[;:!?\u3002\uff1b\uff1a\uff01\uff1f]", before)[-1]
    words = clause.split()
    if NEG_EN.search(" ".join(words[-8:])):
        return True
    zh = re.split(r"[,\uff0c]", clause)[-1][-15:]
    return bool(NEG_ZH.search(ZH_BENIGN.sub("", zh)))


def _quote_hits(q: str, t: str) -> list[int]:
    """严格匹配：逐字、区分大小写。数字两端不能紧挨数字、小数点、千分位或正负号；英文单词两端不能被截断。"""
    hits, i = [], t.find(q)
    while i != -1 and len(hits) < 50:
        j = i + len(q)
        prev = t[i - 1] if i > 0 else ""
        nxt = t[j] if j < len(t) else ""
        ok = True
        if q[0].isdigit() and prev and (prev.isdigit() or prev in ".,-+±~^" or
                                        (prev == " " and i > 1 and t[i - 2].isdigit() and re.match(r"\d{3}(?!\d)", q))):
            ok = False
        if q[-1].isdigit() and nxt and (nxt.isdigit() or (nxt in ".," and j + 1 < len(t) and t[j + 1].isdigit())):
            ok = False
        if q[0].isascii() and q[0].isalpha() and prev.isascii() and prev.isalpha():
            ok = False
        if q[-1].isascii() and q[-1].isalpha() and nxt.isascii() and nxt.isalpha():
            ok = False
        if ok:
            hits.append(i)
        i = t.find(q, i + 1)
    return hits


def _accepted(text: str) -> str:
    """Word 修订：接受全部修订后的文本。"""
    text = re.sub(r"\[-删改:[^\]]*\]", "", text)
    return re.sub(r"\[\+修订:([^\]]*)\]", r"\1", text)


def _rejected(text: str) -> str:
    """Word 修订：拒绝全部修订（修订前）的文本。"""
    text = re.sub(r"\[\+修订:[^\]]*\]", "", text)
    return re.sub(r"\[-删改:([^\]]*)\]", r"\1", text)


def _find_quote(q: str, src: str):
    """在 src 里找引文。返回 ('verified'|'negated', 位置描述, 原句) 或 None。"""
    t, tmap = _qnorm_map(_blank_marks(src))

    def orig(a, b):
        a0 = tmap[min(max(0, a), len(tmap) - 1)]
        b0 = tmap[min(len(tmap) - 1, max(0, b - 1))] + 1
        return re.sub(r"\s+", " ", src[a0:b0].replace("\x01", "")).strip()

    negated = None
    for i in _quote_hits(q, t):
        where = _page_line(src, tmap[i])
        if _negated(t, i):
            negated = negated or ("negated", where, orig(i - 60, i + len(q) + 40))
            continue
        return "verified", where, orig(i - 40, i + len(q) + 40)
    return negated


def cmd_quote(args):
    for tx in args.text:
        _quote_one(argparse.Namespace(file=args.file, text=tx, expect_sha=args.expect_sha))


def _quote_one(args):
    rel = _guard(args.file)
    idx = _load_index()
    try:
        text, rec, dirty = _get_text(rel, idx, verify=True)
    except Missing:
        print(json.dumps({"path": rel, "status": "missing"}, ensure_ascii=False))
        sys.exit(2)
    except NotReadable as e:
        _save_index(idx)
        print(json.dumps({"path": rel, "status": "inconclusive",
                          "reason": f"{e.rec.get('status')}：{e.rec.get('reason')}"}, ensure_ascii=False))
        return
    if dirty:
        _save_index(idx)
    if args.expect_sha and not rec["sha256"].startswith(args.expect_sha):
        print(json.dumps({"path": rel, "status": "file_changed", "current_sha": rec["sha256"][:8]}, ensure_ascii=False))
        sys.exit(2)
    q = _qnorm(args.text).strip()
    if not q:
        print(json.dumps({"path": rel, "status": "empty_quote"}, ensure_ascii=False))
        return
    revised = bool(rec.get("has_revisions"))
    main = _accepted(text) if revised else text
    found = _find_quote(q, main)
    if found and found[0] == "verified":
        out = {"path": rel, "status": "verified", "where": found[1], "original": found[2]}
        if revised and not _find_quote(q, _rejected(text)):
            out["note"] = "引文含 Word 里尚未接受的修订内容（按接受全部修订后的文本核对）"
        print(json.dumps(out, ensure_ascii=False))
        return
    if found:
        print(json.dumps({"path": rel, "status": "negated_in_source", "where": found[1], "original": found[2],
                          "note": "原文同一分句里引文前面有否定词，意思可能反了，标待核实"}, ensure_ascii=False))
        return
    if revised:
        old = _find_quote(q, _rejected(text))
        if old:
            print(json.dumps({"path": rel, "status": "deleted_in_revision", "where": old[1], "original": old[2],
                              "note": "这段文字在 Word 修订里已被删改，现行文本里没有，标待核实"}, ensure_ascii=False))
            return
    t, tmap = _qnorm_map(_blank_marks(main))
    tokens = sorted(set(re.findall(r"[A-Za-z]{4,}|\d+(?:\.\d+)?|[一-鿿]{2,}", q)), key=len, reverse=True)[:5]
    best = (0.0, 0, 0)
    for tok in tokens:
        k, n = t.find(tok), 0
        while k != -1 and n < 20:
            a = max(0, k - len(q))
            win = t[a: k + len(q)]
            for s0 in range(0, max(1, len(win) - len(q) + 1), max(1, len(q) // 8)):
                cand = win[s0:s0 + len(q)]
                r = difflib.SequenceMatcher(None, q, cand, autojunk=False).ratio()
                if r > best[0]:
                    best = (r, a + s0, a + s0 + len(cand))
            k = t.find(tok, k + 1)
            n += 1
    res = {"path": rel, "status": "mismatch", "note": "原文里找不到这句；把最接近的原文给用户看，标待核实"}
    if best[0] > 0 and tmap:
        a0 = tmap[min(best[1], len(tmap) - 1)]
        b0 = tmap[min(best[2], len(tmap)) - 1] + 1
        res.update(closest=re.sub(r"\s+", " ", main[a0:b0].replace("\x01", "")).strip()[:200],
                   closest_ratio=round(best[0], 2), where=_page_line(main, a0))
        if best[0] > 0.999:
            res["note"] = ("这段文字在原文里只作为更长的数字或单词的一部分出现（或前面有正负号、千分位、"
                           "否定以外的连接），不算原文出处，标待核实")
    print(json.dumps(res, ensure_ascii=False))


def _range(spec: str) -> tuple[int, int]:
    m = re.fullmatch(r"\s*(\d+)\s*(?:-\s*(\d+)\s*)?", spec or "")
    if not m:
        print(f"错误：范围要写成 N 或 N-M：{spec}", file=sys.stderr)
        sys.exit(1)
    a = int(m.group(1))
    return a, int(m.group(2) or a)


def cmd_read(args):
    if args.annots:
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        import annots  # noqa: E402
        for p in args.paths:
            annots.report(_guard(p), _kb_dir())
        return
    idx = _load_index()
    dirty = False
    for p in args.paths:
        rel = _guard(p)
        try:
            text, rec, d = _get_text(rel, idx, verify=True)
            dirty |= d
        except Missing:
            print(f"=== ./{rel}：文件不存在")
            continue
        except NotReadable as e:
            dirty = True
            print(f"=== ./{rel}：读不出正文（{e.rec.get('status')}：{e.rec.get('reason')}）")
            continue
        if args.offset is not None:
            window = text[max(0, args.offset):]
        elif args.page:
            pages = text.split("\f")
            a, b = _range(args.page)
            la, lb = _range(args.lines) if args.lines else (1, 10 ** 9)
            parts = []
            for pno in range(max(1, a), min(len(pages), b) + 1):
                lns = pages[pno - 1].splitlines()
                body = "\n".join(f"L{i}: {ln}" for i, ln in enumerate(lns, 1) if la <= i <= lb)
                parts.append(f"--- p.{pno} ---\n{body}")
            window = "\n".join(parts)
        elif args.lines:
            lns = text.splitlines()
            a, b = _range(args.lines)
            window = "\n".join(f"L{i}: {ln}" for i, ln in enumerate(lns, 1) if a <= i <= b)
        else:
            window = text
        args.max_chars = max(1, min(args.max_chars, READ_HARD_CAP))
        cut = len(window) > args.max_chars
        print(f"=== ./{rel}（共 {rec['pages']} 页 / {len(text)} 字，显示 {min(len(window), args.max_chars)} 字"
              f"{'，已截断：用 --offset 或 --page 继续' if cut else ''}）===")
        print(window[:args.max_chars].replace("\f", "\n--- 换页 ---\n"))
    if dirty:
        _save_index(idx)


def _load_sources() -> list:
    if not os.path.isfile(SOURCES_FILE):
        return []
    return json.load(open(SOURCES_FILE, encoding="utf-8"))


def _save_sources(s: list) -> None:
    os.makedirs(os.path.dirname(SOURCES_FILE), exist_ok=True)
    with open(SOURCES_FILE, "w", encoding="utf-8") as f:
        json.dump(s, f, ensure_ascii=False, indent=2)


def cmd_register(args):
    rel = _guard(args.file)
    try:
        rec = _probe_one(rel, extract=True)
    except Missing:
        print(f"错误：文件不存在 ./{rel}", file=sys.stderr)
        sys.exit(1)
    if rec["status"] != "ok" and not (rec["status"] == "unsupported" and rec.get("original_ok")):
        print(f"[拦截] 不能登记（{rec['status']}：{rec['reason']}）：./{rel}", file=sys.stderr)
        sys.exit(2)
    sources = _load_sources()
    if args.supersedes:
        old_rel = _guard(args.supersedes)
        old = next((s for s in sources if s["path"] == old_rel), None)
        if not old:
            print(f"错误：--supersedes 的旧版尚未登记：./{old_rel}", file=sys.stderr)
            sys.exit(1)
        old.update(status="superseded", superseded_by=rel, superseded_at=_now())
    entry = {"path": rel, "sha256": rec["sha256"], "version": args.version, "status": "current",
             "kind": "text" if rec["status"] == "ok" else "original", "registered_at": _now()}
    if args.supersedes:
        entry["supersedes"] = _guard(args.supersedes)
    cur = next((s for s in sources if s["path"] == rel), None)
    if cur:
        cur.update(entry)
    else:
        sources.append(entry)
    _save_sources(sources)
    _log(f"register ./{rel} version={args.version} sha={rec['sha256'][:8]}" + (f" supersedes=./{entry['supersedes']}" if args.supersedes else ""))
    print(f"已登记：./{rel}（{args.version}，{entry['kind']}，指纹 {rec['sha256'][:8]}）")


def _relative(path):
    """页头只做路径匹配，不拿未登记的字符串去访问文件。"""
    if (not isinstance(path, str) or not path.strip() or os.path.isabs(path)
            or os.path.splitdrive(path)[0] or re.search(r"^[A-Za-z]:|[\x00-\x1f\x7f\ud800-\udfff]", path)):
        return None
    path = path.replace("/", os.sep)
    if ".." in path.split(os.sep):
        return None
    rel = os.path.normpath(path)
    return rel if rel != "." else None


def _ref_key(path):
    """NFC 仅用于匹配，磁盘访问用实际登记路径。"""
    rel = _relative(path)
    return unicodedata.normalize("NFC", rel) if rel else None


def _check_path(path):
    """在访问账本、原件和知识页前逐级排除链接。"""
    rel = _relative(path)
    part = ""
    for name in rel.split(os.sep) if rel else ():
        part = os.path.join(part, name)
        if os.path.islink(part):
            return None
    return rel


def _checked_registry():
    """逐条校验。不让坏行遮住其他资料，也不用歧义路径推断替代关系。"""
    if not _check_path(SOURCES_FILE):
        sys.exit("[拦截] 登记账本或上级目录是链接，未核对。")
    if not os.path.exists(SOURCES_FILE):
        return None, set(), {}
    try:
        if not os.path.isfile(SOURCES_FILE):
            raise ValueError
        with open(SOURCES_FILE, encoding="utf-8-sig") as f:
            records = json.load(f)
        if not isinstance(records, list):
            raise ValueError
    except (OSError, ValueError, RecursionError):
        sys.exit("[未核对] 账本不可读或不是 JSON 数组。")

    reg, seen, errors, first = {}, set(), {}, {}
    for n, row in enumerate(records, 1):
        path = _check_path(row.get("path")) if isinstance(row, dict) else None
        if not path:
            errors[n] = "路径缺失、越界、含链接或不是有效记录"
            continue
        key = _ref_key(path)
        seen.add(key)
        sha = row.get("sha256")
        if not isinstance(sha, str) or not re.fullmatch(r"[a-fA-F0-9]{64}", sha):
            errors[n] = f"./{key} 的 SHA256 不是 64 位十六进制"
        elif key in first:
            errors[n] = errors[first[key]] = f"./{key} 路径重复，未采用该路径的登记"
            reg.pop(key, None)
        else:
            first[key] = n
            reg[key] = dict(row, path=path, sha256=sha.lower())
    return reg, seen, errors


def cmd_sources_header(args):
    reg, _, errors = _checked_registry()
    if not reg:
        sys.exit("没有有效的登记记录，未生成页头。")
    lines = ["Status: current", "Sources:"]
    for key in dict.fromkeys(_ref_key(_check_path(p)) for p in args.files):
        if key not in reg:
            sys.exit("来源未登记、路径不安全或登记异常，请先检查账本。")
        row = reg[key]
        version = row.get("version")
        if (row.get("status") != "current" or row.get("superseded_by")
                or not isinstance(version, str) or not version.strip() or version != version.strip()
                or key != key.strip() or re.search(r"[|\x00-\x1f\x7f\ud800-\udfff]", key + version)):
            sys.exit(f"./{key} 不是可直接引用的现行记录，未生成页头。")
        try:
            if not os.path.isfile(row["path"]) or _sha256(row["path"]) != row["sha256"]:
                raise ValueError
        except (OSError, ValueError):
            sys.exit(f"./{key} 与登记不符或不可读，未生成页头。")
        lines.append(f"- ./{key.replace(os.sep, '/')} | {row['sha256'][:8]} | {version}")
    if errors:
        print(f"其他异常登记 {len(errors)} 条，详见 kb check。", file=sys.stderr)
    print("\n".join(lines))


def _page_header(page):
    """只认三列式页头。区分没有 Sources 和写了但无法确定来源。"""
    status, entries, blank = "", None, False
    with open(page, encoding="utf-8-sig") as f:
        for n, line in enumerate(iter(lambda: f.readline(8193), ""), 1):
            if n > 512 or len(line) > 8192:
                raise ValueError
            line = line.strip()
            if entries is not None:
                if not line:
                    blank = True
                    continue
                if line.startswith(("- ", "* ")) and (not blank or "|" in line):
                    entries.append((n, line[2:].strip()))
                    blank = False
                    continue
                if not blank and not line.startswith(("#", "---", "```", "~~~")):
                    entries.append((n, ""))
                break
            if n > 12 or line.startswith(("```", "~~~", "## ")):
                break
            field = re.fullmatch(r"(?:[-*]\s+)?(Status|Sources)\s*[:：]\s*(.*)", line, re.I)
            if field and field[1].lower() == "status":
                status = field[2].strip().lower() if not status else "ambiguous"
            elif field:
                entries = []
                if field[2].strip():
                    entries.append((n, ""))  # 未约定的行内格式不能当作无来源
                    break
    return status, entries


def _replacement_ends(reg):
    """沿账本的替代链找到现行版。断链、循环和矛盾状态不推断终点。"""
    ends = {}
    for start in reg:
        chain = set()
        p = start
        while p in reg and p not in chain and p not in ends:
            row = reg[p]
            chain.add(p)
            if row.get("status") != "superseded":
                ends[p] = p if row.get("status") == "current" and not row.get("superseded_by") else None
                break
            p = _ref_key(row.get("superseded_by"))
        ends.update(dict.fromkeys(chain, ends.get(p)))
    return ends


def _index_hits(reasons):
    """只解析导航中常用的 Markdown 行内链接，永不按链接打开文件。"""
    from urllib.parse import unquote
    index = os.path.join("knowledge", "index.md")
    if not _check_path(index):
        print("[未核对] knowledge/index.md 是链接。")
        return
    if not os.path.exists(index):
        return
    try:
        if not os.path.isfile(index):
            raise ValueError
        fence = ""
        with open(index, encoding="utf-8-sig") as f:
            for n, line in enumerate(f, 1):
                if line.lstrip().startswith(("```", "~~~")):
                    mark = line.lstrip()[:3]
                    fence = "" if fence == mark else fence or mark
                    continue
                if fence:
                    continue
                line = re.sub(r"`[^`]*`", "", line)
                for dest in re.findall(r"(?<!!)\[[^\]]*\]\(\s*(<[^>]+>|(?:[^()]|\([^()]*\))+)\)", line):
                    dest = re.sub(r'\s+"[^"]*"$', "", dest.strip()).strip("<>")
                    path = unquote(re.split(r"[?#]", dest, 1)[0])
                    if not path or os.path.isabs(path) or re.match(r"^[A-Za-z][\w+.-]*:", path):
                        continue
                    key = _ref_key(os.path.normpath(os.path.join("knowledge", path)))
                    if key in reasons:
                        print(f"  [导航链接] ./{index} L{n} ← ./{key}　" + "，".join(reasons[key]))
                        yield key
    except (OSError, ValueError):
        print("[未核对] knowledge/index.md 无法读取。")


def _impact(reg, reasons, target):
    if target:
        print(f"仅预览 ./{target} 的可识别直接引用。")
    ends = _replacement_ends(reg)
    for key, end in ends.items():
        if (not target or key == target) and key != end:
            reasons[key].append(f"已被 ./{end} 取代" if end else "登记状态或替代关系异常，待核实")
    nav = list(_index_hits(reasons))
    root = os.path.join("knowledge", "pages")
    pages, skipped = [], {}
    if not _check_path(root):
        print("[未核对] knowledge/pages 是链接。")
    elif os.path.isdir(root):
        pages, skipped = _walk_files([root])
    elif not os.path.lexists(root):
        print("无 knowledge/pages，本次只查导航。")
    else:
        print("[未核对] knowledge/pages 不是可读目录。")
    counts, referenced = defaultdict(set), set(nav)
    total = 0

    def report(label, detail):
        counts[label].add(page)
        print(f"  [{label}] ./{page} {detail}")

    for page in pages:
        if not page.lower().endswith(".md"):
            continue
        total += 1
        try:
            if not _check_path(page) or not os.path.isfile(page):
                raise ValueError
            status, items = _page_header(page)
        except (OSError, ValueError):
            if not target:
                report("待核实", "页头不可读、过长或路径不安全")
            continue
        if items is None:
            counts["无来源"].add(page)
            continue
        if not items and not target:
            report("待核实", "Sources 没有条目")
        for n, entry in items:
            fields = [s.strip() for s in entry.split("|")]
            key = _ref_key(fields[0])
            if target and key != target:
                continue
            if not key or re.match(r"!?\[.*\]\(", fields[0]):
                report("待核实", f"L{n} 路径须为工作区相对路径，按“路径 | 指纹 | 版本”填写")
                continue
            if len(fields) != 3 or not re.fullmatch("[a-fA-F0-9]{8,64}", fields[1]) or not fields[2]:
                report("待核实", f"L{n} 需要标准来源行“路径 | 指纹 | 版本”")
                continue
            if key not in reg:
                report("待核实", f"L{n} 来源未登记或登记异常")
                continue
            referenced.add(key)
            src, sha, version = reg[key], fields[1].lower(), fields[2]
            why = list(reasons.get(key, ()))
            if status not in ("", "current", "superseded"):
                report("待核实", f"L{n} 页头状态不明确")
            if not src["sha256"].startswith(sha):
                why.append(f"页内指纹 {sha} 与登记 {src['sha256'][:len(sha)]} 不同")
            if not isinstance(src.get("version"), str) or not src["version"].strip():
                report("待核实", f"L{n} ./{key} 登记版本缺失或格式异常")
            elif version != src["version"]:
                why.append("页内版本与登记版本不同")
            if why:
                label = "历史页" if status == "superseded" else "需复核"
                report(label if ends[key] else "待核实", f"L{n} ← ./{key}　" + "，".join(why))

    for key, why in reasons.items():
        if key not in referenced:
            print(f"  [未见页头或导航引用] ./{key}（{'，'.join(why)}），请用 kb grep 补查正文和其他链接。")
    print(f"检查知识页 {total} 页｜需复核的导航链接 {len(nav)} 条｜页头直接引用中需复核 {len(counts['需复核'])}，历史页提示 {len(counts['历史页'])}"
          + ("" if target else f"，待核实 {len(counts['待核实'])}，无来源页 {len(counts['无来源'])}")
          + _skip_note(skipped) + "。仅查标准页头与导航行内链接，未核对正文或间接引用。")


def cmd_check(args):
    reg, seen, errors = _checked_registry()
    if reg is None:
        print("没有 knowledge/sources.json（直检模式，不需要核对登记）。")
        if args.impact is not None:
            print("[未核对] 没有登记账本，无法追踪知识页。")
        return
    if errors:
        print(f"异常登记 {len(errors)} 条，已跳过，其他原件继续核对。")
        for n in sorted(errors):
            print(f"  [未核对] 第 {n} 条 {errors[n]}")
    reasons = defaultdict(list)
    target = None
    if args.impact:
        target = _ref_key(_check_path(args.impact))
        if target not in reg:
            sys.exit("[未核对] 指定的旧原件未登记、登记异常或路径不安全。")
        reasons[target].append("拟更新，尚未执行")
    res = {"changed": [], "missing": [], "unregistered_raw": []}
    for key, s in reg.items():
        p = s["path"]
        try:
            if not os.path.isfile(p):
                raise FileNotFoundError
            digest = _sha256(p)
        except OSError as err:
            detail = "原件缺失或非普通文件" if isinstance(err, FileNotFoundError) else "原件不可读"
            res["missing"].append(f"./{p}（{detail}）")
        else:
            if digest == s["sha256"]:
                continue
            change = f"登记 {s['sha256'][:8]}，现在 {digest[:8]}"
            res["changed"].append(f"./{p}（{change}）")
            detail = "原件改动，" + change
        if args.impact is not None and (not target or key == target):
            reasons[key].append(detail)
    folders = {os.path.dirname(s["path"]) for s in reg.values() if not s["path"].startswith("knowledge" + os.sep)}
    folders = {f for f in folders if f and f != "." and os.path.isdir(f)}
    if _check_path(RAW_DIR) and os.path.isdir(RAW_DIR):
        folders.add(RAW_DIR)
    for p in _walk_files(sorted(folders))[0] if folders else []:
        if _ref_key(p) not in seen and os.path.basename(p) not in JUNK_FILES and not os.path.basename(p).startswith("~$"):
            res["unregistered_raw"].append(f"./{p}")
    print(f"已登记 {len(reg)} 条｜被改动 {len(res['changed'])}，缺失 {len(res['missing'])}，"
          f"资料文件夹里新出现未登记 {len(res['unregistered_raw'])}")
    for k, label in (("changed", "被改动（引用它的页可能过期）"), ("missing", "缺失"), ("unregistered_raw", "未登记")):
        for x in res[k][:30]:
            print(f"  [{label}] {x}")
    if args.impact is not None:
        _impact(reg, reasons, target)


# ----------------------------------------------------------------------------- 快照与撤销

SNAP_ID = re.compile(r"^[0-9A-Za-z_-]+$")


def _state(paths: list[str]) -> dict:
    """路径 -> 指纹（不存在为 None），目录展开为其中的文件。"""
    out = {}
    for p in paths:
        if os.path.isfile(p):
            out[p] = _sha256(p)
        elif os.path.isdir(p):
            for f in _walk_files([p])[0]:
                out[f] = _sha256(f)
        else:
            out.setdefault(p, None)
    return out


def _dirs_now(roots: list[str]) -> list[str]:
    """快照时已经存在的目录（含各范围的上级目录），撤销时这些目录一律不删。"""
    out = set()
    for r in roots:
        d = r
        while d and d not in (".", os.sep):
            if os.path.isdir(d):
                out.add(d)
            d = os.path.dirname(d)
        if os.path.isdir(r):
            for root, dirs, _ in os.walk(r):
                dirs[:] = [x for x in dirs if x not in TOOL_DIRS]
                out.add(os.path.normpath(root))
    return sorted(out)


def _manifest_path(sid: str) -> str:
    if not SNAP_ID.match(sid or ""):
        print(f"错误：快照编号不合法：{sid}", file=sys.stderr)
        sys.exit(2)
    return os.path.join(_snap_root(), sid, "manifest.json")


def _snap_key(sid: str):
    m = re.match(r"^(\d{8}-\d{6})-(\d+)$", sid)
    return (m.group(1), int(m.group(2))) if m else (sid, 0)


def cmd_snapshot(args):
    if args.seal is not None:
        sid = args.seal
        root = _snap_root()
        if sid == "latest":
            cands = []
            if os.path.isdir(root):
                for d in os.listdir(root):
                    mp = os.path.join(root, d, "manifest.json")
                    if SNAP_ID.match(d) and os.path.isfile(mp):
                        try:
                            if "post" not in json.load(open(mp, encoding="utf-8")):
                                cands.append(d)
                        except ValueError:
                            pass
            if not cands:
                print("没有待封存的快照。", file=sys.stderr)
                sys.exit(1)
            sid = sorted(cands, key=_snap_key)[-1]
        mp = _manifest_path(sid)
        if not os.path.isfile(mp):
            print(f"错误：找不到快照 {sid}", file=sys.stderr)
            sys.exit(1)
        man = json.load(open(mp, encoding="utf-8"))
        if "post" in man:
            print(f"[拦截] 快照 {sid} 已在 {man.get('sealed_at')} 封存过，不重复封存（之后的改动不算本次写入）。", file=sys.stderr)
            sys.exit(2)
        post = _state(man["roots"])
        for p in man["pre"]:
            post.setdefault(p, _sha256(p) if os.path.isfile(p) else None)
        written = sorted(p for p in post if post[p] != man["pre"].get(p))
        man.update(sealed_at=_now(), post=post, written=written)
        json.dump(man, open(mp, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        _log(f"seal {sid}：本次写入 {len(written)} 个文件")
        print(f"已封存 {sid}：本次写入或删除了 {len(written)} 个文件" + ("：" + "、".join(f"./{p}" for p in written[:10]) if written else ""))
        return
    if not args.paths:
        print("用法：kb snapshot <要写入的文件或目录...> --op \"做什么\"；写完后 kb snapshot --seal <编号>", file=sys.stderr)
        sys.exit(1)
    roots = []
    for p in args.paths:
        rel = _guard(p)
        if rel == ".":
            print("错误：不能对整个工作区做快照，请指定要写入的文件或子目录。", file=sys.stderr)
            sys.exit(2)
        if any(part in TOOL_DIRS for part in rel.split(os.sep)):
            print(f"错误：./{rel} 是派生数据或工具目录，不做快照。", file=sys.stderr)
            sys.exit(2)
        roots.append(rel)
    root = _snap_root()
    os.makedirs(root, exist_ok=True)
    base = datetime.now().strftime("%Y%m%d-%H%M%S")
    n = 1
    while os.path.exists(os.path.join(root, f"{base}-{n}")):
        n += 1
    sid = f"{base}-{n}"
    sdir = os.path.join(root, sid)
    os.makedirs(os.path.join(sdir, "files"))
    pre = _state(roots)
    for p, sha in pre.items():
        if sha is not None:
            dst = os.path.join(sdir, "files", p)
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            shutil.copy2(p, dst)
    man = {"id": sid, "created_at": _now(), "op": args.op or "", "roots": roots, "pre": pre, "pre_dirs": _dirs_now(roots)}
    json.dump(man, open(os.path.join(sdir, "manifest.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    kept = sum(1 for v in pre.values() if v)
    _log(f"snapshot {sid} op=\"{args.op}\" 留底 {kept} 个文件，范围 " + "、".join(f"./{r}" for r in roots))
    print(f"快照已创建：{sid}（留底 {kept} 个文件）。写完立刻运行：kb snapshot --seal {sid}")


def _safe_target(p: str) -> bool:
    """撤销只动工作区内的真实路径：路径本身或任何上级目录是指向工作区外的链接时跳过。"""
    return _inside(os.path.realpath(p)) and _inside(os.path.realpath(os.path.dirname(os.path.abspath(p))))


def cmd_rollback(args):
    mp = _manifest_path(args.snap_id)
    if not os.path.isfile(mp):
        print(f"错误：找不到快照 {args.snap_id}（快照都在 ./{_snap_root()}/）", file=sys.stderr)
        sys.exit(1)
    man = json.load(open(mp, encoding="utf-8"))
    sdir = os.path.dirname(mp)
    pre, post = man["pre"], man.get("post")
    pre_dirs = set(man.get("pre_dirs") or [])
    cur = _state(man["roots"])
    for p in set(pre) | set(post or {}):
        cur.setdefault(p, _sha256(p) if os.path.isfile(p) else None)
    only = os.path.normpath(_guard(args.file)) if args.file else None
    restore, delete, conflict, others = [], [], [], []
    for p in sorted(set(pre) | set(post or {}) | set(cur)):
        if only and os.path.normpath(p) != only:
            continue
        c, b = cur.get(p), pre.get(p)
        if post is None:
            if c == b:
                continue
            if args.force:
                (restore if b else delete).append(p)
            else:
                conflict.append((p, "快照没有封存，无法确认这处改动是不是本 Skill 写的"))
            continue
        if p in post:
            a = post[p]
            if a == b:
                continue
            if c != a:
                conflict.append((p, "封存之后又被改动或删除过（可能是用户自己的修改）"))
                continue
            (restore if b else delete).append(p)
        elif c is not None:
            others.append(p)
    unsafe = [p for p in restore + delete if not _safe_target(p)]
    for p in unsafe:
        conflict.append((p, "路径经过指向工作区外的链接，不动"))
    restore = [p for p in restore if p not in unsafe]
    delete = [p for p in delete if p not in unsafe]
    if only and not (restore or delete or conflict or others):
        print(f"快照 {man['id']} 里没有需要撤回的 ./{only}")
        return
    verb = "预演" if args.dry_run else "执行"
    print(f"撤销{verb}（{man['id']}，{man.get('op', '')}）：恢复 {len(restore)} 个，删除本 Skill 新建的 {len(delete)} 个，"
          f"跳过 {len(conflict)} 个，保留快照后别人新放的 {len(others)} 个")
    for p in restore:
        print(f"  恢复  ./{p}")
    for p in delete:
        print(f"  删除  ./{p}")
    for p, why in conflict:
        print(f"  跳过  ./{p}：{why}")
    for p in others:
        print(f"  保留  ./{p}（快照封存后才出现，不是本 Skill 写的）")
    if args.dry_run:
        return
    undo = os.path.join(sdir, "undo-" + datetime.now().strftime("%Y%m%d-%H%M%S-%f"))
    for p in restore + delete:  # 动手前先把当前版本备份，撤销本身也可以反悔
        if os.path.isfile(p):
            dst = os.path.join(undo, p)
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            shutil.copy2(p, dst)
    for p in restore:
        os.makedirs(os.path.dirname(os.path.abspath(p)), exist_ok=True)
        shutil.copy2(os.path.join(sdir, "files", p), p)
    for p in delete:
        if os.path.isfile(p):
            os.remove(p)
            d = os.path.dirname(p)
            while d and d not in (".", "") and d not in pre_dirs and man.get("pre_dirs") is not None \
                    and os.path.isdir(d) and not os.path.islink(d) and not os.listdir(d):
                os.rmdir(d)
                d = os.path.dirname(d)
    for r in man["roots"]:
        if man.get("pre_dirs") is not None and r not in pre_dirs and os.path.isdir(r) and not os.path.islink(r) \
                and not os.listdir(r):
            os.rmdir(r)
    if restore or delete:
        print(f"撤销前的当前版本已备份到 ./{undo}")
    _log(f"rollback {man['id']}：恢复 {len(restore)}，删除 {len(delete)}，跳过 {len(conflict)}，保留他人文件 {len(others)}"
         + (f"，备份 ./{undo}" if restore or delete else ""))
    if conflict:
        sys.exit(3)


# ----------------------------------------------------------------------------- Uni-Parser（可选）

def cmd_remote_parse(args):
    files = []
    for p in args.files:
        rel = _guard(p)
        if os.path.isdir(rel):
            print(f"[拦截] 只接受用户同意的单个文件，不接受文件夹：./{rel}", file=sys.stderr)
            sys.exit(2)
        if not os.path.isfile(rel):
            print(f"[拦截] 文件不存在：./{rel}", file=sys.stderr)
            sys.exit(2)
        with open(rel, "rb") as f:
            if not f.read(5).startswith(b"%PDF-") and os.path.splitext(rel)[1].lower() not in (".png", ".jpg", ".jpeg"):
                print(f"[拦截] Uni-Parser 只处理 PDF 和图片：./{rel}", file=sys.stderr)
                sys.exit(2)
        files.append(rel)
    plan = []
    for rel in files:
        sha = _sha256(rel)
        cached, meta = _read_cache(sha)
        pages = _pdf_page_count(rel) if rel.lower().endswith(".pdf") else 1
        plan.append((rel, sha, pages, cached is not None and meta.get("extractor") == "uniparser"))
    todo = [x for x in plan if not x[3]]
    total_pages = sum(x[2] for x in todo)
    print(f"Uni-Parser 计划：{len(todo)} 个文件需上传解析，共约 {total_pages} 页，预计 {total_pages * UNIPARSER_YUAN_PER_PAGE:.2f} 元"
          f"（0.05 元/页，解析成功才收费）；{len(plan) - len(todo)} 个已有本地解析结果，不再上传")
    for rel, sha, pages, done in plan:
        print(f"  {'已解析' if done else '待上传'}  ./{rel}（约 {pages} 页）")
    if not args.confirm:
        print("尚未上传。把上面的清单和费用告诉用户；用户明确同意后，加 --confirm 重新运行。")
        return
    exe = shutil.which("uniparser")
    if not exe:
        print("未找到 uniparser 命令：请按 https://github.com/dptech-corp/UniParser-Tools 安装并运行 uniparser auth。", file=sys.stderr)
        sys.exit(1)
    idx = _load_index()
    for rel, sha, pages, done in todo:
        out_dir = os.path.join(_kb_dir(), "tmp_uniparser", sha[:12])
        os.makedirs(out_dir, exist_ok=True)
        _log(f"uniparser_upload ./{rel} sha={sha[:8]} pages≈{pages}")
        try:
            res = subprocess.run([exe, "parse", os.path.abspath(rel), "-o", os.path.abspath(out_dir)],
                                 capture_output=True, timeout=1800)
            mds = [os.path.join(r, f) for r, _, fs in os.walk(out_dir) for f in sorted(fs) if f.lower().endswith(".md")]
            if res.returncode != 0 or not mds:
                err = (res.stderr or res.stdout).decode("utf-8", errors="replace")[:150]
                print(f"  失败  ./{rel}：{err.strip() or '没有生成 Markdown'}")
                continue
            text = open(mds[0], encoding="utf-8", errors="replace").read()
            _write_cache(sha, text, {"status": "ok", "extractor": "uniparser", "pages": pages, "encoding": None,
                                     "has_revisions": False})
            idx.pop(rel, None)
            print(f"  完成  ./{rel}（结果已永久缓存到本地，同一文件不再重复上传）")
        except Exception as exc:
            print(f"  失败  ./{rel}：{exc}")
        finally:
            shutil.rmtree(out_dir, ignore_errors=True)
    _save_index(idx)


# ----------------------------------------------------------------------------- 入口

def main():
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass
    ap = argparse.ArgumentParser(description="kb-steward 核心工具")
    sub = ap.add_subparsers(dest="cmd")

    p = sub.add_parser("status", help="工作范围、模式、可读格式与目录概况")
    p.add_argument("path", nargs="?", default=None, help="可选：查看某个子目录的文件分布")

    p = sub.add_parser("probe", help="体检：坏件、类型、编码、重复、跳过项计数")
    p.add_argument("paths", nargs="+")
    p.add_argument("--force-extract", action="store_true", help="大目录也立刻抽取全部正文")
    p.add_argument("--certify-out", default=None)
    p.add_argument("--compare", default=None)

    p = sub.add_parser("grep", help="检索资料")
    p.add_argument("terms", nargs="+")
    p.add_argument("--in", dest="in_path", default=None)
    p.add_argument("--max", type=int, default=25)

    p = sub.add_parser("quote", help="严格核对一句原文或一个数字")
    p.add_argument("file")
    p.add_argument("text", nargs="+", help="一句或多句原文，每句一个参数；每句输出一行 JSON")
    p.add_argument("--expect-sha", default=None)

    p = sub.add_parser("read", help="按页/行/字符偏移读取")
    p.add_argument("paths", nargs="+")
    p.add_argument("--page", "--pages", dest="page", default=None, help="页或页范围：3 或 2-4；输出带页内行号")
    p.add_argument("--lines", default=None, help="行范围：12 或 10-30；与 --page 同用时为页内行号（与 grep 的 L 对应）")
    p.add_argument("--offset", type=int, default=None)
    p.add_argument("--max-chars", type=int, default=READ_CAP)
    p.add_argument("--annots", action="store_true", help="改用 scripts/annots.py 提取批注")

    p = sub.add_parser("register", help="登记资料")
    p.add_argument("file")
    p.add_argument("--version", required=True)
    p.add_argument("--supersedes", default=None)

    p = sub.add_parser("sources-header", help="只读核对指定原件并打印标准知识页页头")
    p.add_argument("files", nargs="+")

    p = sub.add_parser("check", help="核对已登记资料")
    p.add_argument("--impact", nargs="?", const="", metavar="旧原件", help="定位需复核的知识页，可指定拟更新的已登记旧原件")

    p = sub.add_parser("snapshot", help="写前留底 / 写后封存")
    p.add_argument("paths", nargs="*")
    p.add_argument("--op", default="")
    p.add_argument("--seal", nargs="?", const="latest", default=None, help="封存快照：记录本次写了哪些文件")

    p = sub.add_parser("rollback", help="撤销本 Skill 写过的文件")
    p.add_argument("snap_id")
    p.add_argument("--file", default=None)
    p.add_argument("--dry-run", action="store_true")
    p.add_argument("--force", action="store_true", help="仅用于未封存的旧快照：把所有改动都当作本 Skill 写的")

    p = sub.add_parser("remote-parse", help="可选：经用户同意后用 Uni-Parser 解析指定 PDF")
    p.add_argument("files", nargs="+")
    p.add_argument("--confirm", action="store_true")

    args = ap.parse_args()
    fn = {"status": cmd_status, "probe": cmd_probe, "grep": cmd_grep, "quote": cmd_quote, "read": cmd_read,
          "register": cmd_register, "sources-header": cmd_sources_header, "check": cmd_check, "snapshot": cmd_snapshot, "rollback": cmd_rollback,
          "remote-parse": cmd_remote_parse}.get(args.cmd)
    if not fn:
        ap.print_help()
        sys.exit(1)
    fn(args)


if __name__ == "__main__":
    main()
