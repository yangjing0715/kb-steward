#!/usr/bin/env python3
"""annots.py — kb-steward 附加功能：提取 PDF / Word 里的批注、高亮与修订人信息。

用法（也可经 kb.py read <文件> --annots 调用）：
    python3 annots.py <文件...>

终端只打印摘要（最多 20 条）；完整结果写入 <派生目录>/annots/<指纹>.json。
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import xml.etree.ElementTree as ET
import zipfile
import zlib

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
SHOW = 60
SUBTYPES = {"Text", "Highlight", "FreeText", "Underline", "StrikeOut", "Squiggly", "Ink", "Note", "Caret"}
MARKUPS = {"Highlight", "Underline", "StrikeOut", "Squiggly"}


# ----------------------------------------------------------------------------- PDF

def _decode_pdf_str(raw: bytes) -> str:
    out, i, n = bytearray(), 0, len(raw)
    esc = {ord("n"): 10, ord("r"): 13, ord("t"): 9, ord("b"): 8, ord("f"): 12, ord("("): 40, ord(")"): 41, ord("\\"): 92}
    while i < n:
        if raw[i] == 0x5C and i + 1 < n:
            nxt = raw[i + 1]
            if nxt in esc:
                out.append(esc[nxt])
                i += 2
            elif 48 <= nxt <= 55:
                m = re.match(rb"[0-7]{1,3}", raw[i + 1:i + 4])
                out.append(int(m.group(0), 8) & 0xFF)
                i += 1 + len(m.group(0))
            else:
                out.append(nxt)
                i += 2
        else:
            out.append(raw[i])
            i += 1
    b = bytes(out)
    if b.startswith(b"\xfe\xff"):
        return b[2:].decode("utf-16-be", errors="replace")
    if b.startswith(b"\xff\xfe"):
        return b[2:].decode("utf-16-le", errors="replace")
    try:
        return b.decode("utf-8")
    except UnicodeDecodeError:
        return b.decode("latin-1", errors="replace")


_TOK = re.compile(rb"<<|>>|\\.|[()]")


def _iter_dicts(blob: bytes):
    if b"/Subtype" not in blob and b"/Annot" not in blob:
        return
    depth, start, in_str = 0, -1, 0
    for m in _TOK.finditer(blob):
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
        elif tok == b">>" and depth > 0:
            depth -= 1
            if depth == 0 and start >= 0:
                if m.end() - start <= 16384:
                    yield blob[start:m.end()]
                start = -1


def _objects(data: bytes) -> dict:
    objs = {}
    stripped = re.sub(rb"stream\r?\n.*?endstream", b"stream\nendstream", data, flags=re.S)
    for m in re.finditer(rb"(\d+)\s+\d+\s+obj\b(.*?)\bendobj", stripped, re.S):
        objs[int(m.group(1))] = m.group(2)
    for m in re.finditer(rb"(\d+)\s+\d+\s+obj\b(.*?)stream\r?\n(.*?)\r?\n?endstream", data, re.S):
        hdr = m.group(2)
        if b"/ObjStm" not in hdr:
            continue
        mf, mn = re.search(rb"/First\s+(\d+)", hdr), re.search(rb"/N\s+(\d+)", hdr)
        if not (mf and mn) or len(m.group(3)) > 4_000_000:
            continue
        try:
            dec = zlib.decompress(m.group(3))
        except Exception:
            continue
        first, n = int(mf.group(1)), int(mn.group(1))
        nums = [int(x) for x in re.findall(rb"\d+", dec[:first])]
        pairs = [(nums[i], nums[i + 1]) for i in range(0, min(len(nums) - 1, n * 2), 2)]
        body = dec[first:]
        for k, (onum, off) in enumerate(pairs):
            end = pairs[k + 1][1] if k + 1 < len(pairs) else len(body)
            if 0 <= off < end <= len(body):
                objs[onum] = body[off:end]
    return objs


def _page_maps(objs: dict) -> tuple[dict, dict, dict]:
    """返回 (页对象->页码, 批注对象->页码, 页码->页面高度)。"""
    nodes = {o: b for o, b in objs.items() if re.search(rb"/Type\s*/Pages\b", b)}
    leaves = [o for o, b in objs.items() if re.search(rb"/Type\s*/Page\b", b)]
    ordered: list[int] = []
    seen: set = set()

    def dfs(o):
        if o in seen:
            return
        seen.add(o)
        body = objs.get(o, b"")
        if re.search(rb"/Type\s*/Pages\b", body):
            mk = re.search(rb"/Kids\s*\[(.*?)\]", body, re.S)
            if mk:
                for km in re.finditer(rb"(\d+)\s+\d+\s+R", mk.group(1)):
                    dfs(int(km.group(1)))
        elif re.search(rb"/Type\s*/Page\b", body):
            ordered.append(o)

    for r in [o for o, b in nodes.items() if b"/Parent" not in b] or list(nodes):
        dfs(r)
    if not ordered:
        ordered = sorted(leaves)
    page_map = {o: i for i, o in enumerate(ordered, 1)}
    annot_map, heights = {}, {}
    for p_obj, pno in page_map.items():
        body = objs.get(p_obj, b"")
        mb = re.search(rb"/MediaBox\s*\[\s*([-\d.]+)\s+([-\d.]+)\s+([-\d.]+)\s+([-\d.]+)", body)
        heights[pno] = float(mb.group(4)) if mb else 792.0
        ma = re.search(rb"/Annots\s*\[(.*?)\]", body, re.S)
        arr = ma.group(1) if ma else b""
        if not ma:
            mr = re.search(rb"/Annots\s+(\d+)\s+\d+\s+R", body)
            if mr:
                arr = objs.get(int(mr.group(1)), b"")
        for am in re.finditer(rb"(\d+)\s+\d+\s+R", arr):
            annot_map[int(am.group(1))] = pno
    return page_map, annot_map, heights


def _marked_text(path: str, page: int, quads: list, height: float) -> str:
    """用 pdftotext -bbox 取高亮区域里的文字（没有 pdftotext 时返回空）。"""
    exe = shutil.which("pdftotext")
    if not exe or not quads:
        return ""
    try:
        res = subprocess.run([exe, "-bbox", "-f", str(page), "-l", str(page), path, "-"], capture_output=True, timeout=60)
    except Exception:
        return ""
    html = res.stdout.decode("utf-8", errors="replace")
    words = []
    for m in re.finditer(r'<word xMin="([\d.]+)" yMin="([\d.]+)" xMax="([\d.]+)" yMax="([\d.]+)">(.*?)</word>', html):
        x0, y0, x1, y1 = (float(m.group(i)) for i in range(1, 5))
        cx, cy = (x0 + x1) / 2, height - (y0 + y1) / 2  # 转成 PDF 坐标（原点在左下）
        for qx0, qy0, qx1, qy1 in quads:
            if qx0 - 1 <= cx <= qx1 + 1 and qy0 - 1 <= cy <= qy1 + 1:
                words.append(m.group(5))
                break
    import html as _h
    return _h.unescape(" ".join(words))


def _quads(chunk: bytes) -> list:
    m = re.search(rb"/QuadPoints\s*\[([^\]]*)\]", chunk)
    vals = [float(x) for x in re.findall(rb"-?[\d.]+", m.group(1))] if m else []
    out = []
    for i in range(0, len(vals) - 7, 8):
        xs, ys = vals[i:i + 8:2], vals[i + 1:i + 8:2]
        out.append((min(xs), min(ys), max(xs), max(ys)))
    if not out:
        r = re.search(rb"/Rect\s*\[\s*([-\d.]+)\s+([-\d.]+)\s+([-\d.]+)\s+([-\d.]+)", chunk)
        if r:
            a = [float(r.group(i)) for i in range(1, 5)]
            out.append((min(a[0], a[2]), min(a[1], a[3]), max(a[0], a[2]), max(a[1], a[3])))
    return out


def pdf_annots(path: str) -> list:
    data = open(path, "rb").read()
    objs = _objects(data)
    page_map, annot_map, heights = _page_maps(objs)
    sources = [(o, b) for o, b in objs.items() if b"/Subtype" in b or b"/Annot" in b]
    out, seen = [], set()
    for onum, blob in sources:
        for chunk in _iter_dicts(blob):
            st = re.search(rb"/Subtype\s*/([A-Za-z0-9]+)", chunk)
            subtype = st.group(1).decode("ascii") if st else ""
            if subtype not in SUBTYPES:
                continue

            def field(k: bytes) -> str:
                mp = re.search(k + rb"\s*\(((?:\\.|[^\\()])*)\)", chunk, re.S)
                if mp:
                    return _decode_pdf_str(mp.group(1)).strip()
                mh = re.search(k + rb"\s*<([0-9A-Fa-f\s]+)>", chunk)
                if mh:
                    b = bytes.fromhex(re.sub(rb"\s+", b"", mh.group(1)).decode("ascii"))
                    return (b[2:].decode("utf-16-be", errors="replace") if b.startswith(b"\xfe\xff")
                            else b.decode("utf-8", errors="replace")).strip()
                return ""

            c, a, s = field(rb"/Contents"), field(rb"/T"), field(rb"/Subj")
            mc = re.search(rb"/C\s*\[\s*([-\d.\s]+)\]", chunk)
            color = ""
            if mc:
                vals = [float(x) for x in mc.group(1).split()[:3]]
                if len(vals) == 3:
                    color = "#" + "".join(f"{max(0, min(255, round(v * 255))):02x}" for v in vals)
            if not (c or s or a) and subtype not in MARKUPS:
                continue
            pno = annot_map.get(onum)
            if pno is None:
                ref = re.search(rb"/P\s+(\d+)\s+\d+\s+R", chunk)
                if ref:
                    pno = page_map.get(int(ref.group(1)))
            q = tuple(_quads(chunk)) if subtype in MARKUPS else ()
            key = (subtype, a, c, s, pno, q)
            if key in seen:
                continue
            seen.add(key)
            out.append({"type": subtype, "page": pno, "author": a, "note": c or s, "color": color, "_quads": list(q)})
    out.sort(key=lambda x: (x["page"] is None, x["page"] or 0))
    for item in out:
        quads = item.pop("_quads")
        if item["type"] in MARKUPS and item["page"]:
            item["marked_text"] = _marked_text(path, item["page"], quads, heights.get(item["page"], 792.0))
    return out


# ----------------------------------------------------------------------------- Word

def docx_annots(path: str) -> list:
    out, anchored = [], {}
    with zipfile.ZipFile(path) as zf:
        names = set(zf.namelist())
        active = []
        for el in ET.fromstring(zf.read("word/document.xml")).iter():
            if el.tag == W + "commentRangeStart":
                cid = el.get(W + "id")
                active.append(cid)
                anchored.setdefault(cid, [])
            elif el.tag == W + "commentRangeEnd":
                cid = el.get(W + "id")
                if cid in active:
                    active.remove(cid)
            elif el.tag == W + "r":
                txt = "".join(t.text for t in el.findall(W + "t") if t.text)
                if not txt:
                    continue
                for cid in active:
                    anchored[cid].append(txt)
                rpr = el.find(W + "rPr")
                if rpr is not None and rpr.find(W + "highlight") is not None:
                    out.append({"type": "Highlight", "color": rpr.find(W + "highlight").get(W + "val", "yellow"),
                                "marked_text": txt})
            elif el.tag in (W + "ins", W + "del"):
                t = "".join(x.text for x in el.iter() if x.tag in (W + "t", W + "delText") and x.text)
                if t:
                    out.append({"type": "修订-插入" if el.tag == W + "ins" else "修订-删除",
                                "author": el.get(W + "author", ""), "date": el.get(W + "date", ""), "marked_text": t})
        if "word/comments.xml" in names:
            for c in ET.fromstring(zf.read("word/comments.xml")).findall(W + "comment"):
                cid = c.get(W + "id", "")
                out.append({"type": "Comment", "author": c.get(W + "author", ""), "date": c.get(W + "date", ""),
                            "marked_text": "".join(anchored.get(cid, [])).strip(),
                            "note": "".join(t.text for t in c.iter(W + "t") if t.text).strip()})
    return out


# ----------------------------------------------------------------------------- 输出

def report(rel: str, kb_dir: str = ".kb") -> None:
    if not os.path.isfile(rel):
        print(f"=== ./{rel}：文件不存在")
        return
    ext = os.path.splitext(rel)[1].lower()
    with open(rel, "rb") as f:
        head = f.read(5)
    try:
        if head.startswith(b"%PDF-"):
            items = pdf_annots(rel)
        elif ext == ".docx":
            items = docx_annots(rel)
        else:
            print(f"=== ./{rel}：只支持 PDF 和 .docx 的批注")
            return
    except Exception as exc:
        print(f"=== ./{rel}：批注提取失败（{exc.__class__.__name__}），原件未改动")
        return
    sha = hashlib.sha256(open(rel, "rb").read()).hexdigest()
    d = os.path.join(kb_dir, "annots")
    os.makedirs(d, exist_ok=True)
    full = os.path.join(d, f"{sha[:16]}.json")
    with open(full, "w", encoding="utf-8") as f:
        json.dump({"path": rel, "sha256": sha, "items": items}, f, ensure_ascii=False, indent=1)
    by_type: dict = {}
    for it in items:
        by_type[it["type"]] = by_type.get(it["type"], 0) + 1
    print(f"=== ./{rel}：批注/高亮/修订共 {len(items)} 条（" + "，".join(f"{k} {v}" for k, v in by_type.items())
          + f"）。完整结果：./{full}")
    for it in items[:SHOW]:
        where = f"p.{it['page']} " if it.get("page") else ""
        who = f"[{it['author']}] " if it.get("author") else ""
        mark = f"「{it['marked_text'][:80]}」" if it.get("marked_text") else ""
        note = f" → {it['note'][:120]}" if it.get("note") else ""
        col = f"({it['color']}) " if it.get("color") else ""
        print(f"  - {where}{it['type']} {col}{who}{mark}{note}".rstrip())
    if len(items) > SHOW:
        print(f"  …其余 {len(items) - SHOW} 条见完整结果文件（按页码排序，可用 kb read 分段查看）")


def main():
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import kb  # noqa: E402
    for p in sys.argv[1:]:
        report(kb._guard(p), kb._kb_dir())


if __name__ == "__main__":
    main()
