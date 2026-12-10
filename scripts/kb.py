#!/usr/bin/env python3
"""kb.py — kb-steward 统一纯标准库核心工具（7 个命令，零第三方依赖）。

命令：
    status    工作区范围、模式、解析器与目录概况（首步固定调用）
    probe     多格式体检、编码打分、缓存抽取、重复组与目录树认证
    grep      缓存全文检索与原文引文逐字/近似核验（--quote）
    read      缓存分页/分行小窗读取与 PDF/DOCX 原生批注（--annots）
    register  坏件门禁后登记资料到 knowledge/sources.json
    check     核对已登记资料哈希篡改、缺失与未登记文件
    snapshot / rollback  写前快照（含新建追踪）与一键原子回滚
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
import zlib
from collections import defaultdict
from datetime import datetime, timezone

W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
SOURCES_FILE = os.path.join("knowledge", "sources.json")
RAW_DIR = "raw"


def _now() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def _cwd() -> str:
    return os.path.realpath(os.getcwd())


def _guard(path: str) -> str:
    """路径守卫：拒绝工作目录以外的路径与绝对越界路径，退出码 2。"""
    base = _cwd()
    if os.path.isabs(path):
        real = os.path.realpath(path)
        if not (real == base or real.startswith(base + os.sep)):
            print(f"[拦截] 越界路径不在当前工作目录内: {path}", file=sys.stderr)
            sys.exit(2)
        return os.path.relpath(real, base)
    real = os.path.realpath(os.path.join(base, path))
    if not (real == base or real.startswith(base + os.sep)):
        print(f"[拦截] 路径逃逸出当前工作目录: {path}", file=sys.stderr)
        sys.exit(2)
    rel = os.path.relpath(real, base)
    return "." if rel == "." else rel


def _is_maintain() -> bool:
    return (
        os.path.isfile(SOURCES_FILE)
        or os.path.isfile(os.path.join("knowledge", "INDEX.md"))
        or os.path.isfile(os.path.join("knowledge", "index.md"))
    )


def _kb_dir() -> str:
    if _is_maintain():
        return os.path.join("knowledge", ".kb")
    if os.path.isdir("work"):
        return os.path.join("work", ".kb")
    return ".kb"


def _snap_root() -> str:
    return os.path.join("knowledge", "snapshots") if _is_maintain() else os.path.join(_kb_dir(), "snapshots")


def _log_file() -> str:
    return os.path.join("knowledge", "log.md") if _is_maintain() else os.path.join(_kb_dir(), "log.md")


def _sha256(path: str) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(8192), b""):
            h.update(chunk)
    return h.hexdigest()


def _detect_real_type(path: str, head: bytes) -> str:
    ext = os.path.splitext(path)[1].lower()
    if head.startswith(b"%PDF-"):
        return "pdf"
    if head.startswith(b"PK\x03\x04"):
        try:
            with zipfile.ZipFile(path, "r") as zf:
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
    if head.startswith((b"\x89PNG", b"\xff\xd8\xff", b"GIF8", b"RIFF")):
        return "image"
    if head.lstrip()[:15].lower().startswith((b"<!doctype html", b"<html")):
        return "html"
    if b"\x00" in head[:512] and ext not in (".txt", ".md", ".csv", ".tsv", ".json", ".xml"):
        return "binary"
    return "text"


def _score_text(text: str) -> float:
    if not text:
        return 0.0
    good = 0
    for ch in text[:4000]:
        cp = ord(ch)
        if 0x4E00 <= cp <= 0x9FFF or 0x20 <= cp <= 0x7E or ch in "\r\n\t，。！？、；：（）《》【】“”‘’—…":
            good += 1
    return good / min(len(text), 4000)


def _garble_ratio(text: str) -> float:
    if not text:
        return 1.0
    sample = text[:8000]
    bad = 0
    for ch in sample:
        cp = ord(ch)
        if ch == "\ufffd" or (0xE000 <= cp <= 0xF8FF) or (cp < 32 and ch not in "\r\n\t\f"):
            bad += 1
    return round(bad / len(sample), 4)


def _decode_text_smart(raw: bytes) -> tuple[str, str, float]:
    if raw.startswith(b"\xef\xbb\xbf"):
        t = raw.decode("utf-8-sig", errors="strict")
        return t, "utf-8-sig", round(_score_text(t), 3)
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        t = raw.decode("utf-16", errors="strict")
        return t, "utf-16-bom", round(_score_text(t), 3)
    # 无 BOM UTF-16 检测：偶数字节且奇/偶位 \x00 占比高
    if len(raw) >= 4 and len(raw) % 2 == 0:
        sample = raw[:2000]
        even_z = sum(1 for i in range(0, len(sample), 2) if sample[i] == 0) / (len(sample) // 2)
        odd_z = sum(1 for i in range(1, len(sample), 2) if sample[i] == 0) / (len(sample) // 2)
        if odd_z > 0.25 and even_z < 0.1:
            try:
                t = raw.decode("utf-16-le")
                return t, "utf-16-le", round(_score_text(t), 3)
            except UnicodeDecodeError:
                pass
        elif even_z > 0.25 and odd_z < 0.1:
            try:
                t = raw.decode("utf-16-be")
                return t, "utf-16-be", round(_score_text(t), 3)
            except UnicodeDecodeError:
                pass
    try:
        t = raw.decode("utf-8", errors="strict")
        return t, "utf-8", round(_score_text(t), 3)
    except UnicodeDecodeError:
        pass
    best = ("", "unknown", 0.0)
    for enc in ("gb18030", "big5"):
        try:
            t = raw.decode(enc, errors="strict")
            sc = _score_text(t)
            if sc > best[2]:
                best = (t, enc, round(sc, 3))
        except UnicodeDecodeError:
            continue
    return best


def _extract_docx(path: str) -> tuple[str, bool]:
    lines = []
    has_rev = False
    with zipfile.ZipFile(path, "r") as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
    if root.find(f".//{W_NS}ins") is not None or root.find(f".//{W_NS}del") is not None:
        has_rev = True
    body = root.find(f"{W_NS}body")
    if body is None:
        return "", has_rev
    for child in body:
        if child.tag == f"{W_NS}p":
            parts = []
            for elem in child:
                if elem.tag == f"{W_NS}ins":
                    t = "".join(x.text for x in elem.iter(f"{W_NS}t") if x.text)
                    if t:
                        parts.append(f"[+修订:{t}]")
                elif elem.tag == f"{W_NS}del":
                    t = "".join(x.text for x in elem.iter(f"{W_NS}delText") if x.text)
                    if t:
                        parts.append(f"[-删改:{t}]")
                else:
                    parts.append("".join(x.text for x in elem.iter(f"{W_NS}t") if x.text))
            txt = "".join(parts).strip()
            if txt:
                lines.append(txt)
        elif child.tag == f"{W_NS}tbl":
            for tr in child.findall(f"{W_NS}tr"):
                cells = [
                    " ".join("".join(t.text for t in p.iter(f"{W_NS}t") if t.text).strip() for p in tc.findall(f"{W_NS}p")).strip()
                    for tc in tr.findall(f"{W_NS}tc")
                ]
                if any(cells):
                    lines.append(" | ".join(cells))
    return "\n".join(lines), has_rev


def _extract_pptx(path: str) -> tuple[str, int]:
    """纯标准库提取 PPTX 每页文字与演讲者备注，按幻灯片分页（\\f）。"""
    slides_out = []
    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        slide_files = sorted(
            (n for n in names if re.match(r"^ppt/slides/slide\d+\.xml$", n)),
            key=lambda x: int(re.search(r"(\d+)\.xml$", x).group(1)),
        )
        for sf in slide_files:
            num = int(re.search(r"(\d+)\.xml$", sf).group(1))
            root = ET.fromstring(zf.read(sf))
            texts = [el.text.strip() for el in root.iter() if el.tag.endswith("}t") and el.text and el.text.strip()]
            nf = f"ppt/notesSlides/notesSlide{num}.xml"
            notes = []
            if nf in names:
                nroot = ET.fromstring(zf.read(nf))
                notes = [el.text.strip() for el in nroot.iter() if el.tag.endswith("}t") and el.text and el.text.strip()]
            body = "\n".join(texts)
            if notes:
                body += "\n[备注] " + " ".join(notes)
            slides_out.append(f"[Slide {num}]\n{body}".strip())
    return "\f".join(slides_out), max(1, len(slides_out))


def _extract_xlsx(path: str) -> tuple[str, int]:
    """纯标准库盘点 XLSX 工作表名、行列数与单元格文本（不做公式重算与日期换算）。"""
    sheets_out = []
    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        shared = []
        if "xl/sharedStrings.xml" in names:
            sroot = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in sroot:
                if si.tag.endswith("}si"):
                    shared.append("".join(t.text for t in si.iter() if t.tag.endswith("}t") and t.text))
        sheet_names = []
        if "xl/workbook.xml" in names:
            wroot = ET.fromstring(zf.read("xl/workbook.xml"))
            for sh in wroot.iter():
                if sh.tag.endswith("}sheet") and sh.attrib.get("name"):
                    sheet_names.append(sh.attrib["name"])
        sheet_files = sorted(
            (n for n in names if re.match(r"^xl/worksheets/sheet\d+\.xml$", n)),
            key=lambda x: int(re.search(r"(\d+)\.xml$", x).group(1)),
        )
        for idx_s, sf in enumerate(sheet_files):
            sname = sheet_names[idx_s] if idx_s < len(sheet_names) else f"Sheet{idx_s + 1}"
            root = ET.fromstring(zf.read(sf))
            rows_txt, max_c = [], 0
            for row in root.iter():
                if not row.tag.endswith("}row"):
                    continue
                vals = []
                for c in row:
                    if not c.tag.endswith("}c"):
                        continue
                    ct = c.attrib.get("t", "")
                    val = ""
                    if ct == "inlineStr":
                        val = "".join(t.text for t in c.iter() if t.tag.endswith("}t") and t.text)
                    else:
                        v_el = next((ch for ch in c if ch.tag.endswith("}v")), None)
                        if v_el is not None and v_el.text is not None:
                            if ct == "s":
                                try:
                                    val = shared[int(v_el.text)]
                                except Exception:
                                    val = v_el.text
                            else:
                                val = v_el.text
                    if val.strip():
                        vals.append(val.strip())
                if vals:
                    max_c = max(max_c, len(vals))
                    if len(rows_txt) < 400:
                        rows_txt.append(" | ".join(vals))
            header = f"[Sheet: {sname}] (non_empty_rows={len(rows_txt)}, max_cols={max_c})"
            sheets_out.append(header + ("\n" + "\n".join(rows_txt) if rows_txt else ""))
    return "\f".join(sheets_out), max(1, len(sheets_out))


def _extract_pdf_uniparser(path: str, sha: str, size: int) -> tuple[str, str, int, str]:
    """按需调用公司开源 Uni-Parser CLI（仅在用户明确授权传入 --parser uniparser 时调用），写上传日志。"""
    up = shutil.which("uniparser")
    if not up:
        return "", "uniparser", 0, "uniparser_not_installed"
    tmp_out = os.path.join(_kb_dir(), "tmp_uniparser", sha[:12])
    os.makedirs(tmp_out, exist_ok=True)
    try:
        res = subprocess.run([up, "parse", os.path.abspath(path), "-o", os.path.abspath(tmp_out)],
                             capture_output=True, text=True, timeout=180)
        if res.returncode != 0:
            res = subprocess.run([up, "parse", os.path.abspath(path)],
                                 cwd=tmp_out, capture_output=True, text=True, timeout=180)
        if res.returncode != 0:
            return "", "uniparser", 0, f"uniparser_failed:{(res.stderr or res.stdout)[:120].strip()}"
        md_files = []
        for r, _, fns in os.walk(tmp_out):
            for fn in sorted(fns):
                if fn.lower().endswith(".md"):
                    md_files.append(os.path.join(r, fn))
        if not md_files:
            return "", "uniparser", 0, "uniparser_no_markdown_output"
        txt = open(md_files[0], "r", encoding="utf-8", errors="replace").read()
        os.makedirs(os.path.dirname(os.path.abspath(_log_file())), exist_ok=True)
        with open(_log_file(), "a", encoding="utf-8") as lf:
            lf.write(f"- [{_now()}] uniparser_upload path=./{path} sha={sha[:8]} size={size}\n")
        pages = max(1, txt.count("\f") + 1)
        return txt, "uniparser", pages, ""
    except Exception as exc:
        return "", "uniparser", 0, f"uniparser_error:{exc}"
    finally:
        shutil.rmtree(tmp_out, ignore_errors=True)


def _extract_pdf(path: str, parser: str = "auto", sha: str = "", size: int = 0) -> tuple[str, str, int, str]:
    """返回 (text, extractor, pages, err_reason)。"""
    if parser == "uniparser":
        return _extract_pdf_uniparser(path, sha, size)
    pdftotext = shutil.which("pdftotext")
    if pdftotext:
        res = subprocess.run([pdftotext, "-layout", path, "-"], capture_output=True, text=True)
        if res.returncode == 0:
            txt = res.stdout
            pages = max(1, txt.count("\f") + (0 if txt.endswith("\f") else 1))
            return txt, "pdftotext", pages, ""
        err = (res.stderr or "").lower()
        if "password" in err or "encrypt" in err:
            return "", "pdftotext", 0, "encrypted_pdf"
    # 纯标准库兜底（仅提取未加密流中可读片段并受质量门禁约束）
    data = open(path, "rb").read()
    pages = max(1, len(re.findall(rb"/Type\s*/Page\b", data)))
    chunks = []
    for m in re.finditer(rb"stream\r?\n(.*?)\r?\nendstream", data, re.S):
        blob = m.group(1)
        try:
            blob = zlib.decompress(blob)
        except Exception:
            pass
        for tm in re.findall(rb"\(([^()]{2,200})\)", blob):
            s = tm.decode("latin-1", errors="ignore")
            if any(c.isalnum() for c in s):
                chunks.append(s)
    return "\n".join(chunks), "stdlib-fallback", pages, ""


def _lang_hint(text: str) -> str:
    s = text[:2000]
    zh = sum(1 for c in s if "\u4e00" <= c <= "\u9fff")
    en = sum(1 for c in s if ("a" <= c.lower() <= "z"))
    if zh > 20 and en > 40:
        return "mixed"
    return "zh" if zh >= en / 3 and zh > 5 else "en"


def _probe_one(rel: str, extract: bool = True, parser: str = "auto") -> dict:
    ext = os.path.splitext(rel)[1].lower()
    base = {"path": rel, "sha256": None, "size": 0, "real_type": "unknown", "status": "ok",
            "reason": None, "encoding": None, "extractor": None, "pages": 1, "chars": 0,
            "garble_ratio": 0.0, "has_revisions": False, "lang": None, "preview": ""}
    try:
        size = os.path.getsize(rel)
        base["size"] = size
        if size == 0:
            base.update(status="empty", reason="empty_file")
            return base
        with open(rel, "rb") as f:
            head = f.read(1024)
            f.seek(max(0, size - 2048))
            tail = f.read(2048)
        sha = _sha256(rel)
        base["sha256"] = sha
    except PermissionError:
        base.update(status="unreadable", reason="permission_denied")
        return base
    except OSError as exc:
        base.update(status="unreadable", reason=str(exc))
        return base

    rtype = _detect_real_type(rel, head)
    base["real_type"] = rtype

    # 容器完整性门禁（文件头 + 扩展名交叉核对）
    if ext == ".pdf" or rtype == "pdf":
        if rtype != "pdf":
            base.update(status="corrupt", reason=f"ext_mismatch:expected_pdf_got_{rtype}")
            return base
        if size < 100 or b"%%EOF" not in tail:
            base.update(status="corrupt", reason="truncated_pdf_missing_eof")
            return base
    elif ext in (".docx", ".xlsx", ".pptx", ".zip") or rtype in ("docx", "xlsx", "pptx", "zip"):
        try:
            with zipfile.ZipFile(rel, "r") as zf:
                bad = zf.testzip()
                if bad is not None:
                    base.update(status="corrupt", reason=f"corrupt_zip_member:{bad}")
                    return base
        except Exception:
            base.update(status="corrupt", reason="invalid_zip_or_office")
            return base

    if rtype in ("image", "binary", "zip"):
        base.update(status="unsupported", reason=f"non_text_format:{rtype}")
        return base

    if not extract:
        base.update(status="unextracted", reason="metadata_only_large_dir")
        return base

    text = ""
    if rtype == "pdf":
        text, extor, pages, err = _extract_pdf(rel, parser=parser, sha=sha, size=size)
        base["extractor"], base["pages"] = extor, pages
        if err:
            base.update(status="unreadable", reason=err)
            return base
        eff = len(re.sub(r"\s+", "", text))
        if eff == 0 or (pages >= 2 and eff / pages < 20):
            base.update(status="no_text", reason="scanned_or_low_text_pdf_need_ocr", chars=len(text))
            return base
    elif rtype == "docx":
        try:
            text, has_rev = _extract_docx(rel)
            base["extractor"], base["has_revisions"] = "docx-xml", has_rev
        except Exception as exc:
            base.update(status="corrupt", reason=f"docx_parse_error:{exc}")
            return base
    elif rtype == "pptx":
        try:
            text, pages = _extract_pptx(rel)
            base["extractor"], base["pages"] = "pptx-xml", pages
        except Exception as exc:
            base.update(status="corrupt", reason=f"pptx_parse_error:{exc}")
            return base
    elif rtype == "xlsx":
        try:
            text, pages = _extract_xlsx(rel)
            base["extractor"], base["pages"] = "xlsx-xml", pages
        except Exception as exc:
            base.update(status="corrupt", reason=f"xlsx_parse_error:{exc}")
            return base
    else:
        raw = open(rel, "rb").read()
        text, enc, conf = _decode_text_smart(raw)
        base["encoding"], base["extractor"] = enc, "text-decode"
        if conf < 0.6 or enc == "unknown":
            base.update(status="garbled", reason=f"low_encoding_confidence:{conf}")
            return base

    gr = _garble_ratio(text)
    base["chars"], base["garble_ratio"] = len(text), gr
    if gr > 0.08:
        base.update(status="garbled", reason=f"high_garble_ratio:{gr}")
        return base
    if base.get("extractor") == "stdlib-fallback":
        good_c = sum(1 for c in text if c.isalnum() or ("\u4e00" <= c <= "\u9fff") or c in " .,;:!?()-_/\n")
        words = len(re.findall(r"[A-Za-z]{3,}|[\u4e00-\u9fff]{2,}", text))
        if (len(text) > 0 and good_c / len(text) < 0.55) or words < 8:
            base.update(status="garbled", reason="stdlib_low_readability_need_pdf_parser")
            return base

    base["lang"] = _lang_hint(text)
    preview = re.sub(r"\s+", " ", text).strip()[:160]
    base["preview"] = preview
    cache_dir = os.path.join(_kb_dir(), "cache")
    os.makedirs(cache_dir, exist_ok=True)
    with open(os.path.join(cache_dir, f"{sha[:16]}.txt"), "w", encoding="utf-8") as cf:
        cf.write(text)
    return base


def _load_index() -> dict[str, dict]:
    p = os.path.join(_kb_dir(), "index.jsonl")
    out = {}
    if os.path.isfile(p):
        with open(p, "r", encoding="utf-8") as f:
            for line in f:
                if line.strip():
                    rec = json.loads(line)
                    out[rec["path"]] = rec
    return out


def _save_index(records: dict[str, dict]) -> None:
    os.makedirs(_kb_dir(), exist_ok=True)
    p = os.path.join(_kb_dir(), "index.jsonl")
    with open(p, "w", encoding="utf-8") as f:
        for k in sorted(records):
            f.write(json.dumps(records[k], ensure_ascii=False) + "\n")


def _walk_files(targets: list[str]) -> tuple[list[str], int]:
    files = []
    hidden_skipped = 0
    skip_dirs = {".git", ".kb", ".home", ".dsh", "__pycache__"}
    for t in targets:
        rel = _guard(t)
        if os.path.isfile(rel):
            files.append(rel)
        elif os.path.isdir(rel):
            for root, dirs, fnames in os.walk(rel):
                kept_dirs = []
                for d in sorted(dirs):
                    if d in skip_dirs or d.startswith("."):
                        if d.startswith(".") and d not in skip_dirs:
                            hidden_skipped += 1
                    else:
                        kept_dirs.append(d)
                dirs[:] = kept_dirs
                for fn in sorted(fnames):
                    if fn.startswith("."):
                        hidden_skipped += 1
                    else:
                        p = os.path.normpath(os.path.join(root, fn))
                        files.append(p)
    return sorted(set(files)), hidden_skipped


def cmd_status(_args):
    if _is_maintain():
        mode = "养库（存在 knowledge/ 索引或 sources.json，请先读 references/maintain.md）"
    else:
        mode = "直检（无 knowledge/ 索引，用于一次性整理/检索/批注/只读体检）"
    parsers = [n for n in ("pdftotext",) if shutil.which(n)]
    has_up = bool(shutil.which("uniparser"))
    if parsers:
        parser_desc = ", ".join(parsers) + ("；另检测到 uniparser（默认关闭，需用户明确同意后按需上传）" if has_up else "")
    else:
        parser_desc = "仅 Python 标准库（提示：无外部 PDF 工具，复杂学术 PDF 解析受限" + ("；检测到 uniparser 可选，默认关闭，需用户同意上传" if has_up else "") + "）"
    lines = [
        f"范围: {_cwd()}（上级目录不在范围内，请勿执行 ls .. 或访问工作区外路径）",
        f"模式: {mode}",
        f"可用解析器: {parser_desc}",
        f"缓存目录: ./{_kb_dir()}",
    ]
    if os.path.isfile(SOURCES_FILE):
        srcs = json.load(open(SOURCES_FILE, "r", encoding="utf-8"))
        cur = sum(1 for s in srcs if s.get("status") == "current")
        lines.append(f"已登记资料: 共 {len(srcs)} 条（current={cur}，superseded={len(srcs)-cur}）")
    lines.append("工作区目录（2 层摘要）:")
    skip = {".git", ".home", ".dsh", "__pycache__"}
    for entry in sorted(os.listdir("."))[:20]:
        if entry in skip:
            continue
        if os.path.isdir(entry):
            subs = [x for x in sorted(os.listdir(entry)) if not x.startswith(".")]
            preview = ", ".join(subs[:8]) + (f" ...(+{len(subs)-8})" if len(subs) > 8 else "")
            lines.append(f"  ./{entry}/ ({len(subs)} 项): {preview}")
        else:
            lines.append(f"  ./{entry}")
    print("\n".join(lines[:30]))


def cmd_probe(args):
    files, hidden_skipped = _walk_files(args.paths)
    if not files:
        print(f"未找到有效文件（另跳过 {hidden_skipped} 个隐藏项）。" if hidden_skipped else "未找到文件。")
        return
    # 超大目录保护：超过 100 个文件默认仅元数据扫描，避免超时
    do_extract = (len(files) <= 100) or args.force_extract
    idx = _load_index()
    counts = defaultdict(int)
    by_hash = defaultdict(list)
    non_ok, ok_list, unext_list = [], [], []
    parser_mode = getattr(args, "parser", "auto")
    for fp in files:
        prev = idx.get(fp)
        # 若使用 uniparser 且同指纹已由 uniparser 缓存过，直接复用避免重复上传
        if parser_mode == "uniparser" and prev and prev.get("extractor") == "uniparser" and prev.get("status") == "ok":
            cpath = os.path.join(_kb_dir(), "cache", f"{prev['sha256'][:16]}.txt")
            if os.path.isfile(cpath) and _sha256(fp) == prev["sha256"]:
                rec = prev
            else:
                rec = _probe_one(fp, extract=do_extract, parser=parser_mode)
        else:
            rec = _probe_one(fp, extract=do_extract, parser=parser_mode)
        idx[fp] = rec
        counts[rec["status"]] += 1
        # 精确重复检测前置到哈希阶段，不依赖正文提取是否成功
        if rec.get("sha256"):
            by_hash[rec["sha256"]].append(fp)
        if rec["status"] == "ok":
            ok_list.append(rec)
        elif rec["status"] == "unextracted":
            unext_list.append(rec)
        else:
            non_ok.append(rec)
    _save_index(idx)

    dups = [paths for paths in by_hash.values() if len(paths) > 1]
    hid_note = f"，另跳过 {hidden_skipped} 个隐藏项" if hidden_skipped else ""
    print(f"扫描 {len(files)} 文件{hid_note}（extract={do_extract}）| 状态: " + ", ".join(f"{k}={v}" for k, v in sorted(counts.items())))
    if non_ok:
        print("非 ok 文件（绝不入正式库）:")
        for r in non_ok[:20]:
            print(f"  - ./{r['path']} [{r['status']}] reason={r['reason']} size={r['size']}")
    if unext_list:
        print(f"未抽取正文（大目录延迟抽取，不视为已通过正文体检）: {len(unext_list)} 文件，检索/读取时按需抽取并写回真实状态。")
    if dups:
        print(f"精确重复组 ({len(dups)}):")
        for grp in dups[:10]:
            print("  - " + " == ".join(f"./{p}" for p in grp))
    preview_src = ok_list if ok_list else unext_list
    if preview_src:
        lbl = "有效文件预览" if ok_list else "待抽取文件预览"
        print(f"{lbl}（显示前 {min(len(preview_src), 20)}/{len(preview_src)}，完整索引见 ./{_kb_dir()}/index.jsonl）:")
        for r in preview_src[:20]:
            rev = " [含修订]" if r.get("has_revisions") else ""
            enc = f" enc={r['encoding']}" if r.get("encoding") else ""
            print(f"  - ./{r['path']} ({r['real_type']}{enc}, p={r['pages']}, {r['lang']}{rev}) | {r['preview'][:90]}")

    # 可选目录树认证（合并原 certify）
    if args.certify_out or args.compare:
        file_map = {r["path"]: r["sha256"] for r in ok_list if r.get("sha256")}
        h = hashlib.sha256()
        for k in sorted(file_map):
            h.update(f"{k}:{file_map[k]}\n".encode("utf-8"))
        cert = {"generated_at": _now(), "file_count": len(file_map), "tree_sha256": h.hexdigest(), "files": file_map}
        if args.compare:
            prev = json.load(open(_guard(args.compare), "r", encoding="utf-8"))
            pf = prev.get("files", {})
            added = sorted(set(file_map) - set(pf))
            removed = sorted(set(pf) - set(file_map))
            mod = sorted(k for k in set(file_map) & set(pf) if file_map[k] != pf[k])
            same = cert["tree_sha256"] == prev.get("tree_sha256")
            cert["comparison"] = {"certified_idempotent": same, "added": added, "removed": removed, "modified": mod}
            print(f"幂等认证: {'PASS (完全一致)' if same else 'DIFF'} | tree={cert['tree_sha256'][:12]} | +{len(added)} -{len(removed)} ~{len(mod)}")
        else:
            print(f"目录树指纹: tree={cert['tree_sha256'][:12]} ({len(file_map)} 文件)")
        if args.certify_out:
            outp = _guard(args.certify_out)
            os.makedirs(os.path.dirname(os.path.abspath(outp)), exist_ok=True)
            json.dump(cert, open(outp, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
            print(f"证书已写入: ./{outp}")


def _get_cached_text(rel: str, idx: dict | None = None) -> tuple[str, dict, bool]:
    """返回 (text, rec, idx_dirty)。复用外部传入的 idx 避免 O(N^2) 重复读索引，且把失败状态写回避免重复抽取。"""
    own_idx = idx is None
    if own_idx:
        idx = _load_index()
    dirty = False
    rec = idx.get(rel)
    if not rec or rec.get("status") == "unextracted":
        rec = _probe_one(rel, extract=True)
        idx[rel] = rec
        dirty = True
    if rec.get("status") != "ok":
        if own_idx and dirty:
            _save_index(idx)
        raise RuntimeError(f"{rec['status']}: {rec.get('reason')}")
    cpath = os.path.join(_kb_dir(), "cache", f"{rec['sha256'][:16]}.txt")
    if not os.path.isfile(cpath):
        rec = _probe_one(rel, extract=True)
        idx[rel] = rec
        dirty = True
        if rec.get("status") != "ok":
            if own_idx:
                _save_index(idx)
            raise RuntimeError(f"{rec['status']}: {rec.get('reason')}")
        cpath = os.path.join(_kb_dir(), "cache", f"{rec['sha256'][:16]}.txt")
    if own_idx and dirty:
        _save_index(idx)
    return open(cpath, "r", encoding="utf-8").read(), rec, dirty


def _norm(s: str) -> str:
    s = unicodedata.normalize("NFKC", s)
    # 去行末断词连字符、统一各类连字符/减号与常见科研希腊符号
    s = re.sub(r"([A-Za-z])-\s*\n\s*([A-Za-z])", r"\1\2", s)
    s = re.sub(r"[\u2010-\u2015\u2212]", "-", s)
    s = s.replace("µ", "u").replace("μ", "u").replace("α", "alpha").replace("β", "beta").replace("γ", "gamma")
    return re.sub(r"\s+", " ", s).strip()


def cmd_grep(args):
    # --quote 模式：引文逐字与近似核验
    if args.quote:
        rel = _guard(args.quote)
        text, rec, _ = _get_cached_text(rel)
        if args.expect_sha and not rec["sha256"].startswith(args.expect_sha):
            print(json.dumps({"path": rel, "status": "file_changed", "current_sha": rec["sha256"][:8]}, ensure_ascii=False))
            sys.exit(2)
        q = " ".join(args.terms)
        if q in text:
            i = text.find(q)
            print(json.dumps({"path": rel, "status": "verified", "snippet": text[max(0, i-40):i+len(q)+40]}, ensure_ascii=False))
            return
        nt, nq = _norm(text), _norm(q)
        if nq.lower() in nt.lower():
            i = nt.lower().find(nq.lower())
            print(json.dumps({"path": rel, "status": "verified_normalized", "snippet": nt[max(0, i-40):i+len(nq)+40]}, ensure_ascii=False))
            return
        # 最接近原文窗口
        lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
        best_r, best_ln = 0.0, ""
        for ln in lines:
            r = difflib.SequenceMatcher(None, nq.lower(), _norm(ln).lower()).ratio()
            if r > best_r:
                best_r, best_ln = r, ln
        low_qual = (rec.get("extractor") == "stdlib-fallback") or (rec.get("garble_ratio", 0.0) > 0.02)
        if low_qual:
            print(json.dumps({"path": rel, "status": "inconclusive", "reason": "low_extraction_quality", "closest_ratio": round(best_r, 3), "closest": best_ln[:200]}, ensure_ascii=False))
        else:
            print(json.dumps({"path": rel, "status": "mismatch", "closest_ratio": round(best_r, 3), "closest": best_ln[:200]}, ensure_ascii=False))
        return

    idx = _load_index()
    targets = _walk_files([args.in_path])[0] if args.in_path else list(idx.keys())
    if not targets:
        print("尚无缓存索引，请先运行 kb probe <目录> 或指定 --in <目录>。")
        return
    terms_norm = [(t, unicodedata.normalize("NFKC", t).lower()) for t in args.terms]
    hits_by_term = {t: 0 for t, _ in terms_norm}
    doc_results = []
    any_dirty = False
    for rel in targets:
        try:
            text, _, dirty = _get_cached_text(rel, idx)
            if dirty:
                any_dirty = True
        except Exception:
            any_dirty = True
            continue
        doc_terms = set()
        doc_hits = 0
        best_snip = None
        char_base = 0
        for pno, page_txt in enumerate(text.split("\f"), 1):
            line_pos = char_base
            for lno, raw_line in enumerate(page_txt.splitlines(keepends=True), 1):
                line = raw_line.rstrip("\r\n")
                ln_norm = unicodedata.normalize("NFKC", line).lower()
                matched_pairs = [(t, tn) for t, tn in terms_norm if tn in ln_norm]
                if matched_pairs:
                    for t, _ in matched_pairs:
                        hits_by_term[t] += 1
                        doc_terms.add(t)
                        doc_hits += 1
                    if best_snip is None:
                        hit_idx = ln_norm.find(matched_pairs[0][1])
                        if len(line) > 160 and hit_idx >= 0:
                            s_a = max(0, hit_idx - 50)
                            s_b = min(len(line), hit_idx + 110)
                            snip = ("..." if s_a > 0 else "") + line[s_a:s_b] + ("..." if s_b < len(line) else "")
                            best_snip = f"p.{pno} L.{lno} @{line_pos + s_a}: {snip}"
                        else:
                            best_snip = f"p.{pno} L.{lno}: {line.strip()[:140]}"
                line_pos += len(raw_line)
            char_base += len(page_txt) + 1
        if doc_hits > 0:
            doc_results.append((len(doc_terms), doc_hits, rel, best_snip))
    if any_dirty:
        _save_index(idx)
    doc_results.sort(key=lambda x: (-x[0], -x[1], x[2]))
    print("词频: " + ", ".join(f"{t}={c}" for t, c in hits_by_term.items()) + f" | 命中文件: {len(doc_results)} 篇（按相关度显示前 {min(len(doc_results), args.max)} 篇）")
    for n_terms, n_hits, rel, snip in doc_results[:args.max]:
        print(f"  [{n_terms}词/{n_hits}次] ./{rel} {snip}")
    if not doc_results:
        print("（无命中）")


def _decode_pdf_str(raw: bytes) -> str:
    out, i, n = bytearray(), 0, len(raw)
    while i < n:
        if raw[i] == 0x5C and i + 1 < n:
            nxt = raw[i + 1]
            mp = {ord("n"): 10, ord("r"): 13, ord("t"): 9, ord("b"): 8, ord("f"): 12, ord("("): 40, ord(")"): 41, ord("\\"): 92}
            if nxt in mp:
                out.append(mp[nxt]); i += 2
            elif 48 <= nxt <= 55:
                m = re.match(rb"[0-7]{1,3}", raw[i+1:i+4])
                out.append(int(m.group(0), 8) & 0xFF); i += 1 + len(m.group(0))
            else:
                out.append(nxt); i += 2
        else:
            out.append(raw[i]); i += 1
    b = bytes(out)
    if b.startswith(b"\xfe\xff"):
        return b[2:].decode("utf-16-be", errors="replace")
    if b.startswith(b"\xff\xfe"):
        return b[2:].decode("utf-16-le", errors="replace")
    try:
        return b.decode("utf-8")
    except UnicodeDecodeError:
        return b.decode("latin-1", errors="replace")


_PDF_TOK_RE = re.compile(rb"<<|>>|\\.|[()]")


def _iter_pdf_dicts(blob: bytes):
    """按 << >> 嵌套深度切分 PDF 顶层字典（C 级正则扫描，避开 /AP <<...>> 截断且对大 PDF 毫秒级完成）。"""
    if b"/Subtype" not in blob and b"/Annot" not in blob:
        return
    depth, start, in_str = 0, -1, 0
    for m in _PDF_TOK_RE.finditer(blob):
        tok = m.group(0)
        if in_str > 0:
            if tok == b"(":
                in_str += 1
            elif tok == b")":
                in_str -= 1
            continue
        if tok == b"(":
            if depth > 0:
                in_str = 1
        elif tok == b"<<":
            if depth == 0:
                start = m.start()
            depth += 1
        elif tok == b">>":
            if depth > 0:
                depth -= 1
                if depth == 0 and start >= 0:
                    if m.end() - start <= 16384:
                        yield blob[start:m.end()]
                    start = -1


def _extract_pdf_annots(path: str) -> list[dict]:
    data = open(path, "rb").read()
    # 先剥离二进制 stream 避免图片/ASCII85流里的伪 "<<" 干扰，再仅对含批注关键字的压缩对象流解压
    blobs = [re.sub(rb"stream\r?\n.*?endstream", b"stream\nendstream", data, flags=re.S)]
    for m in re.finditer(rb"stream\r?\n(.*?)\r?\n?endstream", data, re.S):
        raw_s = m.group(1)
        if len(raw_s) > 2_000_000:
            continue
        try:
            dec = zlib.decompress(raw_s)
            if b"/Subtype" in dec or b"/Annot" in dec:
                blobs.append(dec)
        except Exception:
            pass
    annots, seen = [], set()
    annot_subtypes = {"Text", "Highlight", "FreeText", "Underline", "StrikeOut", "Squiggly", "Ink", "Note", "Caret"}
    for blob in blobs:
        for chunk in _iter_pdf_dicts(blob):
            if b"/Subtype" not in chunk and b"/Annot" not in chunk:
                continue
            st = re.search(rb"/Subtype\s*/([A-Za-z0-9]+)", chunk)
            subtype = st.group(1).decode("ascii") if st else ""
            if subtype not in annot_subtypes:
                if not (re.search(rb"/Type\s*/Annot\b", chunk) and subtype == ""):
                    continue
                subtype = "Annot"
            def _f(k: bytes) -> str:
                mp = re.search(k + rb"\s*\(((?:\\.|[^\\()])*)\)", chunk, re.S)
                if mp:
                    return _decode_pdf_str(mp.group(1)).strip()
                mh = re.search(k + rb"\s*<([0-9A-Fa-f\s]+)>", chunk)
                if mh:
                    b = bytes.fromhex(re.sub(rb"\s+", b"", mh.group(1)).decode("ascii"))
                    return b[2:].decode("utf-16-be", errors="replace").strip() if b.startswith(b"\xfe\xff") else b.decode("utf-8", errors="replace").strip()
                return ""
            c, a, s = _f(rb"/Contents"), _f(rb"/T"), _f(rb"/Subj")
            if not c and not s and not a:
                continue
            key = (subtype, a, c, s)
            if key not in seen:
                seen.add(key)
                annots.append({"subtype": subtype, "author": a, "subject": s, "contents": c, "page": None})
    return annots


def _extract_docx_annots(path: str) -> dict:
    comments, highlights, anchored = [], [], {}
    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        if "word/document.xml" in names:
            active = []
            for elem in ET.fromstring(zf.read("word/document.xml")).iter():
                if elem.tag == f"{W_NS}commentRangeStart":
                    cid = elem.attrib.get(f"{W_NS}id")
                    if cid:
                        active.append(cid); anchored.setdefault(cid, [])
                elif elem.tag == f"{W_NS}commentRangeEnd":
                    cid = elem.attrib.get(f"{W_NS}id")
                    if cid in active:
                        active.remove(cid)
                elif elem.tag == f"{W_NS}r":
                    txt = "".join(t.text for t in elem.findall(f"{W_NS}t") if t.text)
                    if txt:
                        for cid in active:
                            anchored[cid].append(txt)
                        rpr = elem.find(f"{W_NS}rPr")
                        if rpr is not None and rpr.find(f"{W_NS}highlight") is not None:
                            highlights.append({"color": rpr.find(f"{W_NS}highlight").attrib.get(f"{W_NS}val", "yellow"), "text": txt})
        if "word/comments.xml" in names:
            for c in ET.fromstring(zf.read("word/comments.xml")).findall(f"{W_NS}comment"):
                cid = c.attrib.get(f"{W_NS}id", "")
                comments.append({
                    "id": cid, "author": c.attrib.get(f"{W_NS}author", ""),
                    "date": c.attrib.get(f"{W_NS}date", ""),
                    "anchor_text": "".join(anchored.get(cid, [])).strip(),
                    "comment": "".join(t.text for t in c.iter(f"{W_NS}t") if t.text).strip(),
                })
    return {"comments": comments, "highlights": highlights}


def cmd_read(args):
    for p in args.paths:
        rel = _guard(p)
        if args.annots:
            ext = os.path.splitext(rel)[1].lower()
            res = _extract_docx_annots(rel) if ext == ".docx" else ({"annotations": _extract_pdf_annots(rel)} if ext == ".pdf" else {"note": f"不支持批注:{ext}"})
            print(json.dumps({"path": rel, **res}, ensure_ascii=False, indent=2))
            continue
        text, rec, _ = _get_cached_text(rel)
        if args.offset is not None:
            window = text[max(0, args.offset):]
        elif args.page:
            pages = text.split("\f")
            parts = args.page.split("-")
            a, b = int(parts[0]), int(parts[-1])
            window = "\n--- PAGE ---\n".join(pages[max(0, a-1):min(len(pages), b)])
        elif args.lines:
            lns = text.splitlines()
            parts = args.lines.split("-")
            a, b = int(parts[0]), int(parts[-1])
            window = "\n".join(lns[max(0, a-1):min(len(lns), b)])
        else:
            window = text
        trunc = len(window) > args.max_chars
        out = window[:args.max_chars]
        print(f"=== ./{rel} (pages={rec['pages']}, total_chars={len(text)}, shown={len(out)}{', TRUNCATED' if trunc else ''}) ===")
        print(out)


def cmd_register(args):
    rel = _guard(args.file)
    rec = _probe_one(rel, extract=True)
    if rec["status"] != "ok":
        print(f"[拦截] 未通过完整性检查 ({rec['status']}: {rec['reason']}): ./{rel}", file=sys.stderr)
        sys.exit(2)
    sources = json.load(open(SOURCES_FILE, "r", encoding="utf-8")) if os.path.isfile(SOURCES_FILE) else []
    if args.supersedes:
        old_rel = _guard(args.supersedes)
        old = next((s for s in sources if s["path"] == old_rel), None)
        if not old:
            print(f"错误：--supersedes 未登记: ./{old_rel}", file=sys.stderr)
            sys.exit(1)
        old.update(status="superseded", superseded_by=rel, superseded_at=_now())
    cur = next((s for s in sources if s["path"] == rel), None)
    entry = {"path": rel, "sha256": rec["sha256"], "version": args.version, "status": "current", "registered_at": _now()}
    if args.supersedes:
        entry["supersedes"] = _guard(args.supersedes)
    if cur:
        cur.update(entry)
    else:
        sources.append(entry)
    os.makedirs(os.path.dirname(SOURCES_FILE), exist_ok=True)
    json.dump(sources, open(SOURCES_FILE, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
    print(f"已登记: ./{rel} version={args.version} sha={rec['sha256'][:8]} status=current")


def cmd_check(_args):
    if not os.path.isfile(SOURCES_FILE):
        print("knowledge/sources.json 不存在（直检模式）。")
        return
    sources = json.load(open(SOURCES_FILE, "r", encoding="utf-8"))
    res = {"changed": [], "missing": [], "unreadable": [], "unregistered_raw": []}
    for s in sources:
        if s.get("status") != "current":
            continue
        p = s["path"]
        if not os.path.isfile(p):
            res["missing"].append(p); continue
        try:
            sha = _sha256(p)
        except OSError as exc:
            res["unreadable"].append({"path": p, "reason": str(exc)}); continue
        if sha != s["sha256"]:
            res["changed"].append({"path": p, "old": s["sha256"][:8], "new": sha[:8]})
    reg = {s["path"] for s in sources}
    if os.path.isdir(RAW_DIR):
        for p in _walk_files([RAW_DIR])[0]:
            if p not in reg:
                res["unregistered_raw"].append(p)
    print(json.dumps(res, ensure_ascii=False, indent=2))


def cmd_snapshot(args):
    snap_id = datetime.now(timezone.utc).strftime("%Y%m%d-%H%M%S")
    sdir = os.path.join(_snap_root(), snap_id)
    os.makedirs(sdir, exist_ok=True)
    manifest = {"id": snap_id, "created_at": _now(), "op": args.op, "items": []}
    for p in args.paths:
        rel = _guard(p)
        if os.path.isfile(rel):
            dst = os.path.join(sdir, "files", rel)
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            shutil.copy2(rel, dst)
            manifest["items"].append({"path": rel, "state": "exists", "sha256": _sha256(rel)})
        else:
            manifest["items"].append({"path": rel, "state": "absent", "sha256": None})
    json.dump(manifest, open(os.path.join(sdir, "manifest.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)
    os.makedirs(os.path.dirname(os.path.abspath(_log_file())), exist_ok=True)
    with open(_log_file(), "a", encoding="utf-8") as lf:
        lf.write(f"- [{_now()}] snapshot={snap_id} op=\"{args.op}\" files={len(manifest['items'])}\n")
    print(f"快照已创建: {snap_id}（{len(manifest['items'])} 项）")


def cmd_rollback(args):
    sdir = os.path.join(_snap_root(), args.snap_id)
    mpath = os.path.join(sdir, "manifest.json")
    if not os.path.isfile(mpath):
        print(f"错误：找不到快照 {args.snap_id}", file=sys.stderr)
        sys.exit(1)
    manifest = json.load(open(mpath, "r", encoding="utf-8"))
    target_rel = _guard(args.file) if getattr(args, "file", None) else None
    items = [it for it in manifest["items"] if not target_rel or os.path.normpath(it["path"]) == os.path.normpath(target_rel)]
    if target_rel and not items:
        print(f"错误：快照 {args.snap_id} 中不包含 ./{target_rel}", file=sys.stderr)
        sys.exit(1)
    restored, deleted = [], []
    for it in items:
        rel = _guard(it["path"])
        if it["state"] == "exists":
            src = os.path.join(sdir, "files", rel)
            if not args.dry_run:
                os.makedirs(os.path.dirname(os.path.abspath(rel)), exist_ok=True)
                shutil.copy2(src, rel)
            restored.append(rel)
        elif it["state"] == "absent" and os.path.isfile(rel):
            if not args.dry_run:
                os.remove(rel)
                parent = os.path.dirname(rel)
                while parent and parent not in (".", "") and os.path.isdir(parent) and not os.listdir(parent):
                    os.rmdir(parent); parent = os.path.dirname(parent)
            deleted.append(rel)
    print(f"回滚{'预演' if args.dry_run else '完成'} ({args.snap_id}): 恢复 {len(restored)} 项, 删除新建 {len(deleted)} 项")
    if restored:
        print("  恢复:", ", ".join(f"./{x}" for x in restored[:15]))
    if deleted:
        print("  删除:", ", ".join(f"./{x}" for x in deleted[:15]))
    if target_rel and _is_maintain():
        print("  提示：仅撤回单文件时，请确认 ./knowledge/INDEX.md、index.md 或相关笔记引用是否仍一致。")


def main():
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass
    ap = argparse.ArgumentParser(description="kb-steward 统一纯标准库工具")
    sub = ap.add_subparsers(dest="cmd")

    sub.add_parser("status", help="查看工作区范围、模式、解析器与目录概况")

    p_pr = sub.add_parser("probe", help="多格式体检、缓存抽取、去重与目录树认证")
    p_pr.add_argument("paths", nargs="+")
    p_pr.add_argument("--force-extract", action="store_true")
    p_pr.add_argument("--parser", choices=("auto", "uniparser"), default="auto", help="PDF 解析器（默认本地 auto；uniparser 需用户明确同意上传后使用）")
    p_pr.add_argument("--certify-out", default=None)
    p_pr.add_argument("--compare", default=None)

    p_gr = sub.add_parser("grep", help="缓存检索或引文核验（--quote）")
    p_gr.add_argument("terms", nargs="+")
    p_gr.add_argument("--in", dest="in_path", default=None)
    p_gr.add_argument("--max", type=int, default=25)
    p_gr.add_argument("--quote", default=None, help="指定文件路径做逐字/近似引文核验")
    p_gr.add_argument("--expect-sha", default=None)

    p_rd = sub.add_parser("read", help="分页/分行/按偏移小窗读取或抽原生批注（--annots）")
    p_rd.add_argument("paths", nargs="+")
    p_rd.add_argument("--page", default=None)
    p_rd.add_argument("--lines", default=None)
    p_rd.add_argument("--offset", type=int, default=None, help="从第 N 个字符起读取（适合无换行长单行文本）")
    p_rd.add_argument("--annots", action="store_true")
    p_rd.add_argument("--max-chars", type=int, default=5000)

    p_reg = sub.add_parser("register", help="坏件门禁后登记资料")
    p_reg.add_argument("file")
    p_reg.add_argument("--version", required=True)
    p_reg.add_argument("--supersedes", default=None)

    sub.add_parser("check", help="核对已登记资料哈希篡改与缺失")

    p_sn = sub.add_parser("snapshot", help="写前快照并记录日志")
    p_sn.add_argument("paths", nargs="+")
    p_sn.add_argument("--op", required=True)

    p_rb = sub.add_parser("rollback", help="按快照恢复并清理新建文件与空目录")
    p_rb.add_argument("snap_id")
    p_rb.add_argument("--file", default=None, help="仅撤回快照中的指定单个文件")
    p_rb.add_argument("--dry-run", action="store_true")

    args = ap.parse_args()
    dispatch = {"status": cmd_status, "probe": cmd_probe, "grep": cmd_grep, "read": cmd_read,
                "register": cmd_register, "check": cmd_check, "snapshot": cmd_snapshot, "rollback": cmd_rollback}
    fn = dispatch.get(args.cmd)
    if fn:
        fn(args)
    else:
        ap.print_help(); sys.exit(1)


if __name__ == "__main__":
    main()
