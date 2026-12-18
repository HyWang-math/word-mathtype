"""Word MathType 公式盘点 / 编号 / 版式工具。

用法（用 DSH 自带 Python，或任何装有 lxml 的 Python 3.10+）:
    python mathtype_tool.py scan   <docx>
    python mathtype_tool.py number <docx> --out <out.docx> --scheme chapter|sequential
    python mathtype_tool.py check  <docx>      # 检查已转换公式是否有红字/乱码

设计约束:
  - 只读/改写 OOXML 的文字、段落属性、制表位；MathType OLE 对象原样保留。
  - 永不原地覆盖：--out 必须与输入不同。
  - 编号是普通文字（不是 Word 域），改编号后正文里的“式(n)”按旧号→新号映射同步。
"""
from __future__ import annotations

import argparse
import os
import re
import shutil
import struct
import sys
import zipfile
from collections import Counter

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
O = "urn:schemas-microsoft-com:office:office"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"

NS = {"w": W, "o": O}

LATEX_RE = re.compile(
    r"\$\$(?P<dd>.+?)\$\$"
    r"|\$(?P<d>[^$\n]+?)\$"
    r"|\\\((?P<p>.+?)\\\)"
    r"|\\\[(?P<b>.+?)\\\]",
    re.S,
)
NUMBER_TOKEN_RE = re.compile(r"[（(]\s*(\d+(?:\s*[-–—.]\s*\d+)*)\s*[)）]\s*$")
CJK_RE = re.compile(r"[\u2e80-\u9fff\uf900-\ufaff\uff00-\uffef]")
NON_ASCII_RE = re.compile(r"[^\x00-\x7f]")
REF_RE = re.compile(
    r"(?:式|公式|方程|Equation|Eq\.?)\s*[（(]\s*(\d+(?:\s*[-–—.]\s*\d+)*)\s*[)）]",
    re.I,
)
HEAD_CN = re.compile(r"^\s*第\s*([0-9一二三四五六七八九十百零]+)\s*章")
HEAD_EN = re.compile(r"^\s*(?:Chapter|CHAPTER)\s+(\d+)")
HEAD_NUM = re.compile(r"^\s*(\d+)(?:\.\d+)*[\s、]+\S")
CN_DIGITS = {"零": 0, "一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}


def q(ns: str, tag: str) -> str:
    return "{%s}%s" % (ns, tag)


def cn_to_int(s: str) -> int:
    if s.isdigit():
        return int(s)
    if "百" in s:
        a, _, b = s.partition("百")
        return (CN_DIGITS.get(a, 1) if a else 1) * 100 + (cn_to_int(b) if b else 0)
    if "十" in s:
        a, _, b = s.partition("十")
        return (CN_DIGITS.get(a, 1) if a else 1) * 10 + (CN_DIGITS.get(b, 0) if b else 0)
    return CN_DIGITS.get(s, 0)


def para_text(p) -> str:
    return "".join(t.text or "" for t in p.iter(q(W, "t")))


def objects_of(p):
    out = []
    for obj in p.iter(q(W, "object")):
        ole = obj.find(q(O, "OLEObject"))
        if ole is not None:
            out.append(ole.get("ProgID") or "")
    return out


def is_equation(progid: str) -> bool:
    return progid.startswith("Equation.") or "MathType" in progid


def style_of(p):
    ppr = p.find(q(W, "pPr"))
    if ppr is None:
        return ""
    st = ppr.find(q(W, "pStyle"))
    return st.get(q(W, "val")) if st is not None else ""


def jc_of(p):
    ppr = p.find(q(W, "pPr"))
    if ppr is None:
        return ""
    jc = ppr.find(q(W, "jc"))
    return jc.get(q(W, "val")) if jc is not None else ""


def display_equation_info(p):
    """返回 (is_display, old_number_str | None)。纯公式段: 文本去掉编号后为空。"""
    progs = objects_of(p)
    if not progs:
        return False, None
    if not all(is_equation(x) for x in progs):
        return False, None
    text = para_text(p)
    # 去掉可能有多个对象占位后剩下的编号
    m = NUMBER_TOKEN_RE.search(text)
    old = m.group(1) if m else None
    stem = (text[: m.start()] if m else text).strip().strip("\t \u3000")
    return (stem == ""), old


def contents_of(paragraphs):
    """返回章节标题 [(para, chapter_label)]。"""
    out = []
    for p in paragraphs:
        if objects_of(p):
            continue
        text = para_text(p).strip()
        if not text or len(text) > 80 or "。" in text:
            continue
        m = HEAD_CN.match(text)
        if m:
            out.append((p, str(cn_to_int(m.group(1)))))
            continue
        m = HEAD_EN.match(text)
        if m:
            out.append((p, m.group(1)))
            continue
        m = HEAD_NUM.match(text)
        if m:
            out.append((p, m.group(1)))
    return out


def scan(path: str):
    info = {"path": path}
    with zipfile.ZipFile(path) as z:
        root = etree.fromstring(z.read("word/document.xml"))
    body = root.find(q(W, "body"))
    paras = [p for p in body if p.tag == q(W, "p")]
    all_text = "\n".join(para_text(p) for p in paras)

    objects = 0
    display = []
    inline_objects = 0
    for i, p in enumerate(paras):
        progs = objects_of(p)
        eq = [x for x in progs if is_equation(x)]
        objects += len(eq)
        if not eq:
            continue
        disp, old = display_equation_info(p)
        if disp:
            display.append({"paragraph": i, "old_number": old, "style": style_of(p), "jc": jc_of(p)})
        else:
            inline_objects += len(eq)

    table_objects = 0
    for tbl in body.iter(q(W, "tbl")):
        for obj in tbl.iter(q(W, "object")):
            ole = obj.find(q(O, "OLEObject"))
            if ole is not None and is_equation(ole.get("ProgID") or ""):
                table_objects += 1

    native_omml = 0
    if body is not None:
        native_omml = len(list(body.iter(q(M, "oMath"))))

    latex = []
    for m in LATEX_RE.finditer(all_text):
        if m.group("d") is not None:
            kind = "$...$"
            body_text = m.group("d")
        elif m.group("dd") is not None:
            kind = "$$...$$"
            body_text = m.group("dd")
        elif m.group("p") is not None:
            kind = "\\(...\\)"
            body_text = m.group("p")
        else:
            kind = "\\[...\\]"
            body_text = m.group("b")
        latex.append(
            {
                "kind": kind,
                "text": " ".join(body_text.split())[:160],
                "cjk": bool(CJK_RE.search(body_text)),
                "non_ascii": bool(NON_ASCII_RE.search(m.group(0))),
            }
        )

    refs = [m.group(0) for m in REF_RE.finditer(all_text)]

    info.update(
        {
            "paragraphs": len(paras),
            "equation_objects_body": objects,
            "equation_objects_display": len(display),
            "equation_objects_inline": inline_objects,
            "equation_objects_in_tables_unhandled": table_objects,
            "native_omml_equations": native_omml,
            "display_equations": display,
            "latex_candidates": latex,
            "cjk_latex_candidates": sum(1 for item in latex if item["cjk"]),
            "non_ascii_latex_candidates": sum(1 for item in latex if item["non_ascii"]),
            "headings": [{"text": para_text(p).strip()[:80], "chapter": ch} for p, ch in contents_of(paras)],
            "references": refs,
            "other_ole_objects": Counter(
                x for p in paras for x in objects_of(p) if x and not is_equation(x)
            ).most_common(5),
        }
    )
    return info


def section_width(root) -> int:
    """页面可用宽度（twips）。优先正文 sectPr。"""
    body = root.find(q(W, "body"))
    sect = body.find(q(W, "sectPr")) if body is not None else None
    if sect is None:
        pars = [p for p in body if p.tag == q(W, "p")] if body is not None else []
        for p in reversed(pars):
            ppr = p.find(q(W, "pPr"))
            if ppr is not None and ppr.find(q(W, "sectPr")) is not None:
                sect = ppr.find(q(W, "sectPr"))
                break
    if sect is None:
        return 8306
    pgsz = sect.find(q(W, "pgSz"))
    pgmar = sect.find(q(W, "pgMar"))
    total = int(pgsz.get(q(W, "w"))) if pgsz is not None and pgsz.get(q(W, "w")) else 11906
    left = right = gutter = 0
    if pgmar is not None:
        left = int(pgmar.get(q(W, "left"), 0))
        right = int(pgmar.get(q(W, "right"), 0))
        gutter = int(pgmar.get(q(W, "gutter"), 0))
    width = total - left - right - gutter
    return width if width > 2000 else 8306


def remove_token_at_end(p, old_number: str) -> bool:
    """从段落末尾删除编号文字（跨 w:t 节点）。"""
    if not old_number:
        return False
    nodes = list(p.iter(q(W, "t")))
    tail = "".join(n.text or "" for n in nodes)
    m = NUMBER_TOKEN_RE.search(tail)
    if not m:
        return False
    start, end = m.start(), m.end()
    pos = 0
    for n in nodes:
        text = n.text or ""
        n_start, n_end = pos, pos + len(text)
        pos = n_end
        if n_end <= start or n_start >= end:
            continue
        a = max(start, n_start) - n_start
        b = min(end, n_end) - n_start
        n.text = text[:a] + text[b:]
        n.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    # 删除只剩空文本的 run
    for r in list(p.findall(q(W, "r"))):
        if r.find(q(W, "object")) is not None:
            continue
        ts = r.findall(q(W, "t"))
        if ts and all(not (t.text or "") for t in ts) and r.find(q(W, "tab")) is None:
            p.remove(r)
    return True


def ensure_layout(p, number: str, width: int):
    ppr = p.find(q(W, "pPr"))
    if ppr is None:
        ppr = etree.Element(q(W, "pPr"))
        p.insert(0, ppr)
    for jc in ppr.findall(q(W, "jc")):
        ppr.remove(jc)
    for tabs in ppr.findall(q(W, "tabs")):
        ppr.remove(tabs)
    tabs = etree.Element(q(W, "tabs"))
    t1 = etree.SubElement(tabs, q(W, "tab"))
    t1.set(q(W, "val"), "center")
    t1.set(q(W, "pos"), str(width // 2))
    t2 = etree.SubElement(tabs, q(W, "tab"))
    t2.set(q(W, "val"), "right")
    t2.set(q(W, "pos"), str(width))
    jc = etree.Element(q(W, "jc"))
    jc.set(q(W, "val"), "left")
    # 按 schema 顺序: tabs 在 jc 之前
    ppr.append(tabs)
    ppr.append(jc)

    # 找到第一个含公式对象的 run
    first_obj_run = None
    for r in p.findall(q(W, "r")):
        if r.find(q(W, "object")) is not None:
            first_obj_run = r
            break
    if first_obj_run is None:
        return

    # 前面是否已有一个只含 tab 的 run
    prev = first_obj_run.getprevious()
    has_leading_tab = False
    if prev is not None and prev.tag == q(W, "r") and prev.find(q(W, "tab")) is not None and not prev.findall(q(W, "t")):
        has_leading_tab = True
    if not has_leading_tab:
        tr = etree.Element(q(W, "r"))
        etree.SubElement(tr, q(W, "tab"))
        first_obj_run.addprevious(tr)

    # 清掉末尾的 tab/空白 run，然后追加 tab + 编号
    for r in list(reversed(p.findall(q(W, "r")))):
        if r.find(q(W, "object")) is not None:
            break
        if r.find(q(W, "tab")) is not None and not r.findall(q(W, "t")):
            p.remove(r)
            continue
        ts = r.findall(q(W, "t"))
        if ts and all(not (t.text or "").strip() for t in ts) and not r.findall(q(W, "drawing")):
            p.remove(r)
            continue
        break

    tr = etree.Element(q(W, "r"))
    etree.SubElement(tr, q(W, "tab"))
    p.append(tr)
    nr = etree.Element(q(W, "r"))
    nt = etree.SubElement(nr, q(W, "t"))
    nt.text = "（%s）" % number
    nt.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    p.append(nr)


def normalize_number(s: str) -> str:
    return re.sub(r"\s+", "", s).replace("–", "-").replace("—", "-")


def rewrite_zip(src: str, dst: str, document_bytes: bytes):
    if os.path.abspath(src) == os.path.abspath(dst):
        raise SystemExit("refusing to overwrite input; choose a different --out")
    tmp = dst + ".tmp"
    with zipfile.ZipFile(src) as zin:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = document_bytes if item.filename == "word/document.xml" else zin.read(item.filename)
                zout.writestr(item, data)
    os.replace(tmp, dst)


def number_doc(path: str, out: str, scheme: str, sync_refs: bool = True, verbose: bool = True):
    with zipfile.ZipFile(path) as z:
        root = etree.fromstring(z.read("word/document.xml"))
    body = root.find(q(W, "body"))
    paras = [p for p in body if p.tag == q(W, "p")]
    headings = contents_of(paras)
    chapters = [ch for _, ch in headings]
    if scheme == "chapter" and not chapters:
        raise SystemExit("没有识别到章节标题（第X章/Chapter N/1.1 标题），请改用 --scheme sequential")

    width = section_width(root)
    # 先把标题位置映射到段落序号
    head_by_para = {}
    for p, ch in headings:
        head_by_para[id(p)] = ch

    displays = []
    for i, p in enumerate(paras):
        disp, old = display_equation_info(p)
        if disp:
            displays.append((i, p, old))

    mapping = {}
    report = []
    seq = 0
    chapter = "0"
    last_chapter = None
    sub = 0
    for i, p, old in displays:
        # 找本段之前最近的标题
        found_chapter = None
        for j in range(i, -1, -1):
            if id(paras[j]) in head_by_para:
                found_chapter = head_by_para[id(paras[j])]
                break
        if found_chapter is not None:
            chapter = found_chapter
        if scheme == "sequential":
            seq += 1
            new = str(seq)
        else:
            if chapter != last_chapter:
                sub = 0
                last_chapter = chapter
            sub += 1
            new = "%s-%s" % (chapter, sub)
        if old:
            mapping[normalize_number(old)] = new
        elif scheme == "chapter":
            pass
        # 版式
        if old:
            remove_token_at_end(p, old)
        ensure_layout(p, new, width)
        report.append({"paragraph": i, "old": old, "new": new})

    # 同步正文引用（在所有 w:t 上做；跨 run 的引用会统计为未替换）
    replaced = 0
    unresolved = []
    text_nodes = list(root.iter(q(W, "t")))

    def repl(m):
        nonlocal replaced
        num = normalize_number(m.group(1))
        if num in mapping:
            replaced += 1
            return m.group(0).replace(m.group(1), mapping[num])
        unresolved.append(m.group(0))
        return m.group(0)

    if sync_refs and mapping:
        for t in text_nodes:
            if t.text:
                t.text = REF_RE.sub(repl, t.text)

    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8")
    rewrite_zip(path, out, data)

    if verbose:
        print("== numbering done ==")
        print("scheme:", scheme, "| display equations:", len(displays), "| layout width (twips):", width)
        for r in report:
            print("  P%-4s old=%-6s new=%s" % (r["paragraph"], r["old"] or "-", r["new"]))
        print("references replaced:", replaced, "| unresolved (no old-number mapping):", len(unresolved))
        for u in unresolved[:20]:
            print("   unresolved:", u)
        if not mapping:
            print("note: no existing equation numbers were found, so references were not remapped.")
        print("out:", out)
    return {
        "scheme": scheme,
        "display_equations": len(displays),
        "old_number_mappings": len(mapping),
        "sync_refs": bool(sync_refs),
        "references_replaced": replaced,
        "references_unresolved": len(unresolved),
        "references_skipped": not sync_refs,
        "out": out,
    }


# ---------------------------------------------------------------------------
# check：解析 MathType OLE / MTEF，找出红字（未解析的 TeX）和乱码
# ---------------------------------------------------------------------------

R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
MTEF_RECORD_NAMES = {
    0: "END", 1: "LINE", 2: "CHAR", 3: "TMPL", 4: "PILE", 5: "MATRIX", 6: "EMBELL",
    7: "RULER", 8: "FONT_STYLE_DEF", 9: "SIZE", 10: "FULL", 11: "SUB", 12: "SUB2",
    13: "SYM", 14: "SUBSYM", 15: "COLOR", 16: "COLOR_DEF", 17: "FONT_DEF",
    18: "EQN_PREFS", 19: "ENCODING_DEF",
}


class _MtefReader:
    """MTEF 字节流读取器（按 MTEF v5 规范实现）。"""

    def __init__(self, data: bytes):
        self.d = data
        self.i = 0
        self._nib = None

    def remaining(self) -> int:
        return len(self.d) - self.i

    def u8(self) -> int:
        if self.i >= len(self.d):
            raise ValueError("unexpected end of MTEF (at %d/%d)" % (self.i, len(self.d)))
        b = self.d[self.i]
        self.i += 1
        return b

    def i8(self) -> int:
        v = self.u8()
        return v - 256 if v >= 128 else v

    def u16(self) -> int:
        lo = self.u8()
        hi = self.u8()
        return lo | (hi << 8)

    def mt_uint(self) -> int:
        b = self.u8()
        if b == 0xFF:
            return self.u16()
        return b

    def stringz(self) -> str:
        out = bytearray()
        while True:
            b = self.u8()
            if b == 0:
                break
            out.append(b)
        try:
            return out.decode("utf-8")
        except UnicodeDecodeError:
            return out.decode("latin-1", "replace")

    def nibble(self) -> int:
        if self._nib is not None:
            v = self._nib
            self._nib = None
            return v
        b = self.u8()
        self._nib = b & 0x0F
        return b >> 4

    def align_byte(self) -> None:
        self._nib = None

    def nudge(self) -> None:
        dx = self.u8()
        dy = self.u8()
        if dx == 128 and dy == 128:
            self.u16()
            self.u16()

    def ruler(self) -> None:
        n = self.u8()
        for _ in range(n):
            self.u8()
            self.u16()

    def dimensions(self) -> int:
        n = self.u8()
        for _ in range(n):
            self.nibble()  # unit
            while True:
                nb = self.nibble()
                if nb == 0xF:
                    break
        self.align_byte()
        return n


def _parse_mtef(mtef: bytes) -> dict:
    """解析一条 MTEF v5 公式，返回文本、颜色定义与每个字符的颜色。

    颜色规则（MTEF v5 规范）：COLOR_DEF 记录按出现顺序从 1 开始编号；
    COLOR 记录指定从它开始后续字符的颜色；没有 COLOR 时为默认色（黑）。
    """
    info = {"version": None, "text": "", "chars": [], "color_defs": [], "error": None}
    try:
        cur = _MtefReader(mtef)
        ver = cur.u8()
        info["version"] = ver
        if ver != 5:
            info["error"] = "只支持 MTEF v5（MathType 4+/Equation.DSMT4），当前版本 %s" % ver
            return info
        cur.u8()  # platform
        cur.u8()  # product
        cur.u8()  # product version
        cur.u8()  # product subversion
        cur.stringz()  # application key
        cur.u8()  # equation options
        state = {"color": 0, "chars": [], "color_defs": []}
        _mtef_records(cur, state)
        info["chars"] = state["chars"]
        info["color_defs"] = state["color_defs"]
        info["text"] = "".join(c["ch"] or "" for c in state["chars"])
    except Exception as exc:  # noqa: BLE001 - surface parse failures as data
        info["error"] = "%s: %s" % (type(exc).__name__, exc)
    return info


def _mtef_char_value(cur: _MtefReader, opts: int):
    code = None
    if not (opts & 0x20):  # mtefOPT_CHAR_ENC_NO_MTCODE
        code = cur.u16()
    font_pos = None
    if opts & 0x04:  # mtefOPT_CHAR_ENC_CHAR_8
        font_pos = cur.u8()
    elif opts & 0x10:  # mtefOPT_CHAR_ENC_CHAR_16
        font_pos = cur.u16()
    return code, font_pos


def _mtef_records(cur: _MtefReader, state: dict) -> None:
    while cur.remaining() > 0:
        tag = cur.u8()
        if tag == 0:  # END
            return
        if tag == 1:  # LINE
            opts = cur.u8()
            if opts & 0x08:
                cur.nudge()
            if opts & 0x04:
                cur.u16()
            if opts & 0x02:
                cur.ruler()
            if not (opts & 0x01):  # mtefOPT_LINE_NULL
                _mtef_records(cur, state)
        elif tag == 2:  # CHAR
            opts = cur.u8()
            if opts & 0x08:
                cur.nudge()
            # MTEF stores the signed typeface value biased by 128.  Positive
            # values are MathType styles (1=text, 6=symbol, ...); negative
            # values mean an explicit font.  Keep it: a high 8-bit font
            # position in a Symbol/MathType math font is a normal glyph, not
            # evidence of ANSI/GBK-corrupted text.
            typeface = cur.i8() + 128
            code, font_pos = _mtef_char_value(cur, opts)
            ch = None
            if code is not None:
                try:
                    ch = chr(code)
                except ValueError:
                    ch = "\ufffd"
            state["chars"].append({"ch": ch, "color": state["color"], "font_pos": font_pos,
                                   "typeface": typeface})
            if opts & 0x01:  # mtefOPT_CHAR_EMBELL
                _mtef_records(cur, state)
        elif tag == 3:  # TMPL
            opts = cur.u8()
            if opts & 0x08:
                cur.nudge()
            cur.u8()  # selector
            if cur.u8() & 0x80:  # variation 2-byte form
                cur.u8()
            cur.u8()  # template-specific options
            _mtef_records(cur, state)
        elif tag == 4:  # PILE
            opts = cur.u8()
            if opts & 0x08:
                cur.nudge()
            cur.u8()  # halign
            cur.u8()  # valign
            if opts & 0x02:
                cur.ruler()
            _mtef_records(cur, state)
        elif tag == 5:  # MATRIX
            opts = cur.u8()
            if opts & 0x08:
                cur.nudge()
            cur.u8()
            cur.u8()
            cur.u8()  # valign, h_just, v_just
            rows = cur.u8()
            cols = cur.u8()
            for _ in range((rows + 4) // 4):  # row partition bytes
                cur.u8()
            for _ in range((cols + 4) // 4):
                cur.u8()
            _mtef_records(cur, state)
        elif tag == 6:  # EMBELL
            opts = cur.u8()
            if opts & 0x08:
                cur.nudge()
            cur.u8()
        elif tag == 7:  # RULER
            cur.ruler()
        elif tag == 8:  # FONT_STYLE_DEF
            cur.mt_uint()
            cur.u8()
        elif tag == 9:  # SIZE
            sel = cur.u8()
            if sel == 101:
                cur.u16()
            elif sel == 100:
                cur.u8()
                cur.u16()
            else:
                cur.u8()
        elif 10 <= tag <= 14:  # typesize records
            pass
        elif tag == 15:  # COLOR
            state["color"] = cur.mt_uint()
        elif tag == 16:  # COLOR_DEF
            opts = cur.u8()
            if opts & 0x01:  # CMYK
                vals = [cur.u16() for _ in range(4)]
                color = {"kind": "cmyk", "c": vals[0], "m": vals[1], "y": vals[2], "k": vals[3]}
            else:
                vals = [cur.u16() for _ in range(3)]
                color = {"kind": "rgb", "r": vals[0], "g": vals[1], "b": vals[2]}
            if opts & 0x04:  # mtefCOLOR_NAME
                color["name"] = cur.stringz()
            state["color_defs"].append(color)
        elif tag == 17:  # FONT_DEF
            cur.mt_uint()
            cur.stringz()
        elif tag == 18:  # EQN_PREFS
            cur.u8()  # options
            cur.dimensions()  # sizes
            cur.dimensions()  # spaces
            styles = cur.u8()
            for _ in range(styles):
                if cur.mt_uint():
                    cur.u8()
        elif tag == 19:  # ENCODING_DEF
            cur.stringz()
        elif tag >= 100:  # future record
            n = cur.mt_uint()
            if cur.i + n > len(cur.d):
                raise ValueError("future record overruns stream")
            cur.i += n
        else:
            raise ValueError("unknown MTEF record tag %s" % tag)


def _color_rgb(color) -> tuple | None:
    if not color:
        return None
    if color.get("kind") == "rgb":
        return color.get("r"), color.get("g"), color.get("b")
    if color.get("kind") == "cmyk":
        c, m, y, k = color.get("c", 0), color.get("m", 0), color.get("y", 0), color.get("k", 0)
        return (
            (1000 - c) * (1000 - k) // 1000,
            (1000 - m) * (1000 - k) // 1000,
            (1000 - y) * (1000 - k) // 1000,
        )
    return None


def _is_red(rgb) -> bool:
    if not rgb:
        return False
    r, g, b = rgb
    return r >= 600 and g <= 350 and b <= 350


def _red_chars(info: dict):
    """返回被判为红色的字符 [(ch, color_index)]。"""
    defs = info.get("color_defs") or []
    red = []
    for c in info.get("chars") or []:
        idx = c.get("color") or 0
        if idx <= 0:
            continue
        col = defs[idx - 1] if idx - 1 < len(defs) else None
        if _is_red(_color_rgb(col)):
            red.append((c.get("ch") or "", idx))
    return red


def _mojibake_runs(text: str):
    """在文本里找疑似乱码片段：Latin-1 字符按 GBK/UTF-8 可还原成中文。"""
    found = []
    for m in re.finditer(r"[\x80-\xff]{2,}", text):
        run = m.group(0)
        raw = None
        try:
            raw = run.encode("latin-1")
        except UnicodeEncodeError:
            continue
        for enc in ("gbk", "utf-8"):
            try:
                fixed = raw.decode(enc)
            except (UnicodeDecodeError, LookupError):
                continue
            if CJK_RE.search(fixed):
                found.append({"raw": run, "encoding": enc, "recovered": fixed})
                break
    return found


TEXT_TYPEFACES = {1, 9, 10, 12}  # fnTEXT, fnUSER1, fnUSER2, fnTEXT_FE
TEX_RESIDUE_RE = re.compile(r"\\[A-Za-z]+")


def _tex_residues(text: str) -> list[str]:
    """Return distinct backslash-command-looking fragments in rendered text."""
    out = []
    for m in TEX_RESIDUE_RE.finditer(text or ""):
        value = m.group(0)
        if value not in out:
            out.append(value)
    return out


def _font_pos_garbled(chars) -> list:
    """8 位字体编码字节若是 GBK 中文，说明 MathType 按 ANSI 写入了中文。

    只在真正的文本字体样式中判断。MathType 的 Symbol / MTExtra 等数学字体
    也会使用高位字符位置来表示 ∈、ℝ、≤ 等正常字形，不能把它们按 GBK 解码。
    """
    out = []
    buf = bytearray()
    for c in chars:
        fp = c.get("font_pos")
        if c.get("typeface") in TEXT_TYPEFACES and isinstance(fp, int) and 0x80 <= fp <= 0xFF:
            buf.append(fp)
        else:
            if len(buf) >= 2:
                out.append(bytes(buf))
            buf = bytearray()
    if len(buf) >= 2:
        out.append(bytes(buf))
    fixed = []
    for raw in out:
        try:
            text = raw.decode("gbk")
        except UnicodeDecodeError:
            continue
        if CJK_RE.search(text):
            fixed.append(text)
    return fixed


def _analyze_mtef(info: dict) -> list:
    """根据解析出的 MTEF 生成问题列表。"""
    issues = []
    if info.get("error"):
        issues.append({
            "code": "parse_error",
            "message": "无法解析该公式的 MathType 数据（%s）；可能是旧版 Equation/Equation Editor 3 对象或数据损坏，请人工检查" % info["error"],
        })
        return issues
    text = info.get("text") or ""
    chars = info.get("chars") or []

    red = _red_chars(info)
    tex_leaks = _tex_residues(text)
    if red or tex_leaks:
        parts = []
        snippets = []
        if red:
            red_snippet = "".join(ch for ch, _ in red)[:80]
            parts.append("公式里有 %d 个红色字符，通常是 MathType 没能解析的 LaTeX 片段（打开公式会看到红字）：%r"
                         % (len(red), red_snippet))
            snippets.append(red_snippet)
        if tex_leaks:
            shown = ", ".join(tex_leaks[:8])
            parts.append("公式文本中残留 %d 种疑似未解析的 LaTeX 命令：%s（MathType 可能未报红）"
                         % (len(tex_leaks), shown))
            if not red:
                snippets.append(" ".join(tex_leaks[:8]))
        issues.append({
            "code": "red_text",
            "message": "；".join(parts),
            "text": "\n".join(snippets)[:240],
        })

    garbled = []
    if "\ufffd" in text:
        garbled.append("包含替换字符 U+FFFD")
    for item in _mojibake_runs(text):
        garbled.append("%r 是乱码（按 %s 解码应为 %r）" % (item["raw"], item["encoding"], item["recovered"]))
    for fixed in _font_pos_garbled(chars):
        garbled.append("8 位字体编码按 GBK 解码为 %r（MathType 把中文按 ANSI 字节写入）" % fixed)
    if garbled:
        issues.append({"code": "garbled_text", "message": "疑似乱码：" + "；".join(garbled)})

    # CJK text inside a MathType equation is now expected for equations created
    # through the OMML fallback (Word 2007+ math -> MathType).  Mojibake is still
    # detected above by garbled_text; do not flag readable CJK as a problem.
    return issues


def _ole_stream(data: bytes, names=("Equation Native", "EquationNative", "Equation")) -> bytes:
    """从 OLE 复合文档（CFB）中读取 Equation Native 流（不依赖 olefile）。"""
    if not data or data[:8] != b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        raise ValueError("not an OLE compound file")
    sector_shift = struct.unpack_from("<H", data, 30)[0]
    mini_shift = struct.unpack_from("<H", data, 32)[0]
    if sector_shift not in (9, 12) or mini_shift != 6:
        raise ValueError("unsupported CFB sector size")
    sector = 1 << sector_shift
    mini_sector = 1 << mini_shift
    header = 512 if sector_shift == 9 else sector
    num_fat = struct.unpack_from("<I", data, 44)[0]
    dir_start = struct.unpack_from("<I", data, 48)[0]
    mini_cutoff = struct.unpack_from("<I", data, 56)[0]
    minifat_start = struct.unpack_from("<I", data, 60)[0]
    num_minifat = struct.unpack_from("<I", data, 64)[0]
    difat_start = struct.unpack_from("<I", data, 68)[0]
    num_difat = struct.unpack_from("<I", data, 72)[0]
    difat = list(struct.unpack_from("<109I", data, 76))
    sid = difat_start
    guard = 0
    while sid < 0xFFFFFFFE and num_difat > 0 and guard < 4096:
        guard += 1
        off = header + sid * sector
        chunk = data[off:off + sector]
        if len(chunk) < sector:
            break
        entries = struct.unpack("<%dI" % (sector // 4), chunk)
        difat.extend(entries[:-1])
        sid = entries[-1]
        num_difat -= 1
    fat = []
    for s in difat[:num_fat]:
        if s >= 0xFFFFFFFE:
            continue
        off = header + s * sector
        chunk = data[off:off + sector]
        if len(chunk) < sector:
            break
        fat.extend(struct.unpack("<%dI" % (sector // 4), chunk))

    def chain(start, max_size=None):
        out = []
        s = start
        seen = set()
        while s < 0xFFFFFFFE and s not in seen:
            seen.add(s)
            off = header + s * sector
            chunk = data[off:off + sector]
            if not chunk:
                break
            out.append(chunk)
            s = fat[s] if s < len(fat) else 0xFFFFFFFE
        blob = b"".join(out)
        return blob[:max_size] if max_size is not None else blob

    dir_data = chain(dir_start)
    entries = []
    for i in range(0, len(dir_data) - 127, 128):
        e = dir_data[i:i + 128]
        name_len = struct.unpack_from("<H", e, 64)[0]
        if name_len < 2 or name_len > 64:
            continue
        name = e[:name_len - 2].decode("utf-16-le", "ignore")
        etype = e[66]
        start = struct.unpack_from("<I", e, 116)[0]
        size = struct.unpack_from("<Q", e, 120)[0]
        entries.append((name, etype, start, size))

    root = next((e for e in entries if e[1] == 5), None)
    if root is None:
        raise ValueError("no CFB root entry")
    mini_stream = chain(root[2], root[3]) if root[3] else b""
    minifat = []
    if minifat_start < 0xFFFFFFFE and num_minifat:
        mf = chain(minifat_start)
        minifat = list(struct.unpack("<%dI" % (len(mf) // 4), mf[:len(mf) // 4 * 4]))

    def mini_chain(start, size):
        out = []
        s = start
        seen = set()
        total = 0
        while s < 0xFFFFFFFE and s not in seen and total < size:
            seen.add(s)
            chunk = mini_stream[s * mini_sector:(s + 1) * mini_sector]
            out.append(chunk)
            total += len(chunk)
            s = minifat[s] if s < len(minifat) else 0xFFFFFFFE
        return b"".join(out)[:size]

    for name, etype, start, size in entries:
        if etype == 2 and name in names:
            if size < mini_cutoff:
                return mini_chain(start, size)
            return chain(start, size)
    raise ValueError("Equation Native stream not found")


def _extract_mtef(stream: bytes) -> bytes:
    """去掉 28 字节 EQNOLEFILEHDR，返回 MTEF 数据。"""
    if len(stream) >= 28:
        cb_hdr, _ver, _cf, cb_object = struct.unpack_from("<HIHI", stream, 0)
        if cb_hdr == 28:
            body = stream[28:]
            if 0 < cb_object <= len(body):
                return body[:cb_object]
            return body
    return stream


def _table_position(p):
    """若段落位于表格单元格内，返回 1 起始的 {row, col}，否则 None。"""
    tc = p.getparent()
    while tc is not None and tc.tag != q(W, "tc"):
        tc = tc.getparent()
    if tc is None:
        return None
    tr = tc.getparent()
    while tr is not None and tr.tag != q(W, "tr"):
        tr = tr.getparent()
    if tr is None:
        return None
    table = tr.getparent()
    while table is not None and table.tag != q(W, "tbl"):
        table = table.getparent()
    if table is None:
        return None
    row = col = None
    r = 0
    for child in table:
        if child.tag == q(W, "tr"):
            if child is tr:
                row = r + 1
            r += 1
    c = 0
    for child in tr:
        if child.tag == q(W, "tc"):
            if child is tc:
                col = c + 1
            c += 1
    return {"row": row, "col": col}


def check_doc(path: str) -> dict:
    """检查 docx 中所有 MathType 公式：红字、乱码、解析失败、残留原生 OMML。"""
    out = {"path": path, "equations": 0, "parsed": 0, "problems": [], "summary": {},
           "ok": True,
           "note": "红字按 MTEF 颜色定义，并检测公式文本中残留的 \\command 形式 LaTeX 源码；乱码按 GBK/UTF-8 可还原性启发式判断，且仅针对文本样式字体；仅支持 MTEF v5（Equation.DSMT4），Equation Editor 3 旧对象会报 parse_error。"}
    summary = Counter()
    with zipfile.ZipFile(path) as z:
        root = etree.fromstring(z.read("word/document.xml"))
        rels = {}
        try:
            rel_root = etree.fromstring(z.read("word/_rels/document.xml.rels"))
            for rel in rel_root:
                rid = rel.get("Id")
                target = rel.get("Target")
                if rid and target:
                    rels[rid] = target
        except KeyError:
            pass
        body = root.find(q(W, "body"))
        native_omml = len(list(body.iter(q(M, "oMath"))))
        top_paras = [p for p in body if p.tag == q(W, "p")]
        top_index = {id(p): i for i, p in enumerate(top_paras)}

        eq_no = 0
        for p in body.iter(q(W, "p")):
            for obj in p.iter(q(W, "object")):
                ole = obj.find(q(O, "OLEObject"))
                if ole is None:
                    continue
                progid = ole.get("ProgID") or ""
                if not is_equation(progid):
                    continue
                eq_no += 1
                out["equations"] = eq_no
                disp, old_number = display_equation_info(p)
                item = {
                    "equation": eq_no,
                    "paragraph": top_index.get(id(p)),
                    "table": _table_position(p),
                    "display": disp,
                    "old_number": old_number,
                    "progid": progid,
                }
                issues = []
                rid = ole.get(q(R_NS, "id"))
                target = rels.get(rid) if rid else None
                member = None
                if target:
                    member = target.lstrip("/") if target.startswith("/") else "word/" + target
                    member = os.path.normpath(member).replace("\\", "/")
                item["embedding"] = member
                if not member or member not in z.namelist():
                    issues.append({"code": "missing_embedding", "message": "找不到该公式对应的 OLE 嵌入文件（%s）" % (member or "无关系")})
                else:
                    try:
                        ole_bytes = z.read(member)
                        stream = _ole_stream(ole_bytes)
                        mtef = _extract_mtef(stream)
                        info = _parse_mtef(mtef)
                        if not info.get("error"):
                            out["parsed"] += 1
                        item["text"] = info.get("text")
                        item["color_defs"] = info.get("color_defs")
                        issues.extend(_analyze_mtef(info))
                    except Exception as exc:  # noqa: BLE001
                        issues.append({
                            "code": "parse_error",
                            "message": "读取/解析 OLE 失败（%s: %s），请打开公式确认；若为 Equation Editor 3 旧对象则属已知不支持格式" % (type(exc).__name__, exc),
                        })
                if issues:
                    for issue in issues:
                        summary[issue["code"]] += 1
                    item["issues"] = issues
                    out["problems"].append(item)
    out["summary"] = dict(summary)
    out["native_omml_equations"] = native_omml
    out["ok"] = (not out["problems"]) and native_omml == 0
    if native_omml:
        out["native_omml_warning"] = (
            "文档里还有 %d 个 Word 原生 OMML 公式没有转成 MathType；"
            "如果是上次中断遗留，加 -ConvertExistingOmml 续转，"
            "或在 Word 里手动执行 Convert Equations。" % native_omml
        )
    return out


def main():
    ap = argparse.ArgumentParser(description="Word MathType 公式盘点/编号/校验工具")
    sub = ap.add_subparsers(dest="cmd", required=True)

    a = sub.add_parser("scan", help="盘点文档里的公式、LaTeX 文本、标题、引用")
    a.add_argument("docx")

    b = sub.add_parser("number", help="行间公式编号 + 版式（居中/编号右对齐）+ 引用同步")
    b.add_argument("docx")
    b.add_argument("--out", required=True)
    b.add_argument("--scheme", choices=["chapter", "sequential"], default="chapter")
    b.add_argument("--no-sync-refs", action="store_true", help="只编号和排版，不修改正文引用")

    c = sub.add_parser("check", help="检查已转换公式：红字/残留 TeX 命令、乱码、解析失败、残留原生 OMML")
    c.add_argument("docx")

    args = ap.parse_args()
    if args.cmd == "scan":
        import json

        info = scan(args.docx)
        print_json = json.dumps(info, ensure_ascii=False, indent=2)
        print(print_json)
    elif args.cmd == "check":
        import json

        info = check_doc(args.docx)
        print(json.dumps(info, ensure_ascii=False, indent=2))
    else:
        number_doc(args.docx, args.out, args.scheme, sync_refs=not args.no_sync_refs)


if __name__ == "__main__":
    main()
