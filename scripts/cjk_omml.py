#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Replace LaTeX text candidates that contain non-ASCII characters with native
Word OMML equations.  The OMML equations are later converted to MathType by
Word's "Convert Equations" command.

Only direct child runs of a w:p are inspected.  Candidates that span a tab,
image, hyperlink, field, or another non-text run are left alone.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import sys
import tempfile
import zipfile
from copy import deepcopy

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "vendor"))

from lxml import etree  # noqa: E402

try:
    import latex2mathml.converter as l2m  # noqa: E402
except Exception as exc:  # pragma: no cover
    raise SystemExit(
        "latex2mathml is missing. Keep scripts/vendor/latex2mathml next to this file. " + str(exc)
    )

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W = "{%s}" % W_NS
M = "{%s}" % M_NS
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

CAND_RE = re.compile(
    r"\$\$[\s\S]+?\$\$|\\\[[\s\S]+?\\\]|\\\([\s\S]+?\\\)|\$(?!\$)[^$\r\n]+?\$"
)
NON_ASCII_RE = re.compile(r"[^\x00-\x7f]")
CONTROL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
TEXT_BARRIER = "\x01"
TRANSPARENT_RUN_CHILDREN = {
    W + "rPr", W + "t", W + "lastRenderedPageBreak", W + "softHyphen",
}


def local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def is_w_el(el, name: str) -> bool:
    return el.tag == W + name


def is_eligible_run(r) -> bool:
    if r.tag != W + "r":
        return False
    # Word may put lastRenderedPageBreak or softHyphen inside a text run.
    # These layout/proofing markers are transparent for candidate scanning;
    # a plain empty run is also transparent (it contributes no characters).
    return all(ch.tag in TRANSPARENT_RUN_CHILDREN for ch in r)


def run_text(r) -> str:
    return "".join((t.text or "") for t in r.findall(W + "t"))


def build_state(p):
    """Return (full_text, segments).

    segments are dicts: run, text, start, end.  Anything that is not a plain
    run gets a control-character barrier, so a candidate can never bridge over
    a hyperlink/tab/image/field.
    """
    chunks = []
    pos = 0
    segments = []
    for child in p:
        if is_eligible_run(child):
            txt = run_text(child)
            if txt:
                segments.append(
                    {"run": child, "text": txt, "start": pos, "end": pos + len(txt)}
                )
                chunks.append(txt)
                pos += len(txt)
            # An empty text run is harmless and does not block a candidate.
            continue
        # Paragraph properties and bookmarks/proofing marks do not interrupt text.
        if child.tag in {
            W + "pPr",
            W + "bookmarkStart",
            W + "bookmarkEnd",
            W + "proofErr",
            W + "commentRangeStart",
            W + "commentRangeEnd",
            W + "rPrChange",
        }:
            continue
        chunks.append(TEXT_BARRIER)
        pos += 1
        # Do not let a candidate span a hyperlink, field, tab, image, etc.
        # A hyperlink may itself contain several runs; one barrier is enough.
    return "".join(chunks), segments


def find_segment(segments, pos, is_end=False):
    for seg in segments:
        if is_end:
            if seg["start"] < pos <= seg["end"]:
                return seg
        else:
            if seg["start"] <= pos < seg["end"]:
                return seg
    return None


def clone_run_with_text(run, text):
    new = deepcopy(run)
    for ch in list(new):
        if ch.tag != W + "rPr":
            new.remove(ch)
    t = etree.SubElement(new, W + "t")
    t.set(XML_SPACE, "preserve")
    t.text = text
    return new


def split_top_level(s: str, sep: str):
    """Split on sep only at brace depth 0 and nested environment depth 0."""
    out = []
    buf = []
    depth = 0
    i = 0
    n = len(s)
    while i < n:
        ch = s[i]
        if ch == "\\":
            if s.startswith("\\begin{", i):
                depth += 1
            elif s.startswith("\\end{", i):
                if depth > 0:
                    depth -= 1
            # Keep two-character sequences together.  Row break is handled below.
            if sep == "\\\\" and s.startswith("\\\\", i) and depth == 0:
                out.append("".join(buf))
                buf = []
                i += 2
                # optional vertical spacing, e.g. \\[4pt]
                m = re.match(r"\[[^\]]*\]", s[i:])
                if m:
                    i += m.end()
                continue
            if sep == "&" and s.startswith("\\&", i):
                buf.append("\\&")
                i += 2
                continue
            buf.append(s[i])
            if i + 1 < n:
                buf.append(s[i + 1])
            i += 2
            continue
        if ch == "{":
            depth += 1
            buf.append(ch)
            i += 1
            continue
        if ch == "}":
            if depth > 0:
                depth -= 1
            buf.append(ch)
            i += 1
            continue
        if ch == sep and depth == 0:
            out.append("".join(buf))
            buf = []
            i += 1
            continue
        buf.append(ch)
        i += 1
    out.append("".join(buf))
    return out


def transform_align_env(env_body: str) -> str:
    """Convert aligned/align into array, which latex2mathml understands."""
    # Strip labels/tags/notag markers; they are not part of the visible math.
    env_body = re.sub(r"\\label\{[^{}]*\}", "", env_body)
    env_body = re.sub(r"\\tag\{[^{}]*\}", "", env_body)
    env_body = env_body.replace("\\nonumber", "").replace("\\notag", "")
    rows = split_top_level(env_body, "\\\\")
    rows = [r.strip() for r in rows if r.strip()]
    if not rows:
        return env_body
    max_cols = 1
    for row in rows:
        cols = split_top_level(row, "&")
        max_cols = max(max_cols, len(cols))
    spec = "".join("r" if i % 2 == 0 else "l" for i in range(max_cols))
    return "\\begin{array}{" + spec + "}" + " \\\\ ".join(rows) + "\\end{array}"


def normalize_latex(inner: str) -> str:
    # Handle the common multi-line environments before calling latex2mathml.
    rx = re.compile(r"\\begin\{(aligned|align\*?)\}([\s\S]*?)\\end\{\1\}")
    inner = rx.sub(lambda m: transform_align_env(m.group(2)), inner)
    # A few LaTeX-only commands have no MathML representation.
    inner = re.sub(r"\\(?:label|tag)\{[^{}]*\}", "", inner)
    inner = inner.replace("\\nonumber", "").replace("\\notag", "")
    return inner


def locate_mml2omml():
    env = os.environ.get("WORD_MATHTYPE_MML2OMML_XSL")
    candidates = []
    if env:
        candidates.append(env)
    roots = [
        os.environ.get("ProgramFiles", r"C:\Program Files"),
        os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"),
    ]
    for root in roots:
        if not root:
            continue
        for rel in (
            r"Microsoft Office\Root\Office16\MML2OMML.XSL",
            r"Microsoft Office\Office16\MML2OMML.XSL",
            r"Microsoft Office\Root\Office15\MML2OMML.XSL",
            r"Microsoft Office\Office15\MML2OMML.XSL",
            r"Microsoft Office\Root\Office14\MML2OMML.XSL",
            r"Microsoft Office\Office14\MML2OMML.XSL",
        ):
            candidates.append(os.path.join(root, rel))
    for path in candidates:
        if path and os.path.isfile(path):
            return path
    raise SystemExit(
        "MML2OMML.XSL was not found. It is installed with Microsoft Word; "
        "set WORD_MATHTYPE_MML2OMML_XSL if Office is in a custom location."
    )


class OmmlConverter:
    def __init__(self, xsl_path):
        self.xsl = etree.XSLT(etree.parse(xsl_path))

    def __call__(self, latex):
        latex = normalize_latex(latex)
        mml = l2m.convert(latex)
        root = etree.fromstring(mml.encode("utf-8"))
        omml = self.xsl(root).getroot()
        if omml.tag != M + "oMath":
            # Some XSL versions wrap the result in a w:p or m:oMathPara; unwrap.
            found = omml.find(".//" + M + "oMath")
            if found is None:
                raise ValueError("MML2OMML.XSL did not produce m:oMath")
            omml = found
        return deepcopy(omml)


def candidate_inner(match_text: str):
    if match_text.startswith("$$"):
        return match_text[2:-2], "display"
    if match_text.startswith("\\["):
        return match_text[2:-2], "display"
    if match_text.startswith("\\("):
        return match_text[2:-2], "inline"
    if match_text.startswith("$"):
        return match_text[1:-1], "inline"
    raise ValueError("unexpected delimiter")


def replace_one(p, omml_el, start, end, state):
    _, segments = state
    first = find_segment(segments, start, is_end=False)
    last = find_segment(segments, end, is_end=True)
    if first is None or last is None:
        return False, "no segment for span"
    covered = [s for s in segments if s["start"] < end and s["end"] > start]
    if not covered:
        return False, "no covered runs"
    # The run must be contiguous in the paragraph and in text order.
    pchildren = list(p)
    try:
        first_idx = pchildren.index(covered[0]["run"])
        last_idx = pchildren.index(covered[-1]["run"])
    except ValueError:
        return False, "run no longer a direct child"
    if last_idx < first_idx:
        return False, "run order invalid"
    # Any element between the covered runs that creates a barrier indicates
    # this candidate crossed a non-text item; it should have been skipped.
    if any(local(c.tag) == "hyperlink" for c in pchildren[first_idx : last_idx + 1]):
        return False, "span crosses hyperlink"

    prefix = first["text"][: start - first["start"]]
    suffix = last["text"][end - last["start"] :]
    left_run = clone_run_with_text(first["run"], prefix) if prefix else None
    right_run = clone_run_with_text(last["run"], suffix) if suffix else None

    for s in covered:
        p.remove(s["run"])
    idx = first_idx
    if left_run is not None:
        p.insert(idx, left_run)
        idx += 1
    p.insert(idx, omml_el)
    idx += 1
    if right_run is not None:
        p.insert(idx, right_run)
    return True, None


def process_paragraph(p, conv, report, limit=None):
    # First collect candidates using the pristine text.  Process right to left
    # so that offsets of candidates to the left never change.
    text, segments = build_state(p)
    jobs = []
    for m in CAND_RE.finditer(text):
        val = m.group(0)
        if not NON_ASCII_RE.search(val):
            continue
        if CONTROL_RE.search(val):
            report["skipped_control"].append({"text": val[:120]})
            continue
        inner, kind = candidate_inner(val)
        if not inner.strip():
            continue
        jobs.append((m.start(), m.end(), val, inner, kind))
    if not jobs:
        return limit
    for start, end, val, inner, kind in reversed(jobs):
        if limit is not None and limit <= 0:
            break
        state = build_state(p)
        # Re-verify that the span still maps to the same candidate.  (A
        # different candidate to the right may have been removed.)
        cur = state[0][start:end]
        if cur != val:
            # offsets should not change for left candidates; be defensive.
            pos = state[0].find(val)
            if pos < 0:
                report["failures"].append(
                    {"text": val[:160], "reason": "candidate moved"}
                )
                continue
            start, end = pos, pos + len(val)
        try:
            omml = conv(inner)
        except Exception as exc:
            report["failures"].append(
                {"text": val[:160], "kind": kind, "reason": type(exc).__name__ + ": " + str(exc)[:200]}
            )
            continue
        ok, why = replace_one(p, omml, start, end, state)
        if not ok:
            report["failures"].append({"text": val[:160], "kind": kind, "reason": why})
            continue
        report["converted"] += 1
        report["converted_kinds"][kind] = report["converted_kinds"].get(kind, 0) + 1
        report["converted_texts"].append(val[:200])
        if limit is not None:
            limit -= 1
    return limit


def process_document_xml(xml_bytes, conv, max_total_omml=None):
    parser = etree.XMLParser(remove_blank_text=False, huge_tree=True)
    root = etree.fromstring(xml_bytes, parser)
    body = root.find(W + "body")
    existing_omml = len(list(root.iter(M + "oMath")))
    report = {
        "converted": 0,
        "converted_kinds": {},
        "converted_texts": [],
        "failures": [],
        "skipped_control": [],
        "existing_omml": existing_omml,
        "max_total_omml": max_total_omml,
    }
    insert_limit = None
    if max_total_omml is not None and max_total_omml > 0:
        insert_limit = max(0, max_total_omml - existing_omml)
    if body is not None:
        for p in body.iter(W + "p"):
            if insert_limit is not None and insert_limit <= 0:
                break
            insert_limit = process_paragraph(p, conv, report, insert_limit)
    out = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    return out, report


def rewrite_docx(in_path, out_path, new_document_xml):
    # Put the temporary file next to the target so os.replace is same-volume.
    out_dir = os.path.dirname(os.path.abspath(out_path)) or "."
    fd, tmp_out = tempfile.mkstemp(prefix=".wordmathtype-", suffix=".docx", dir=out_dir)
    os.close(fd)
    try:
        with zipfile.ZipFile(in_path, "r") as zin, zipfile.ZipFile(tmp_out, "w") as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "word/document.xml":
                    data = new_document_xml
                zi = zipfile.ZipInfo(item.filename, date_time=item.date_time)
                zi.compress_type = item.compress_type
                zi.external_attr = item.external_attr
                zi.internal_attr = item.internal_attr
                zi.create_system = item.create_system
                zout.writestr(zi, data)
        os.replace(tmp_out, out_path)
    finally:
        if os.path.exists(tmp_out):
            try:
                os.remove(tmp_out)
            except OSError:
                pass


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--in", dest="inp", required=True, help="input .docx")
    ap.add_argument("--out", dest="out", required=True, help="output .docx")
    ap.add_argument("--xsl", help="path to Office MML2OMML.XSL")
    ap.add_argument("--report", help="write JSON report here")
    ap.add_argument(
        "--max",
        type=int,
        default=0,
        help="maximum total OMML equations after insertion (0 = unlimited); existing OMML counts against it",
    )
    args = ap.parse_args()

    in_path = os.path.abspath(args.inp)
    out_path = os.path.abspath(args.out)
    if not os.path.isfile(in_path):
        raise SystemExit("input not found: " + in_path)
    if os.path.abspath(in_path) != os.path.abspath(out_path):
        shutil.copyfile(in_path, out_path)

    xsl_path = args.xsl or locate_mml2omml()
    conv = OmmlConverter(xsl_path)
    with zipfile.ZipFile(out_path, "r") as z:
        xml = z.read("word/document.xml")
    max_total = args.max if args.max and args.max > 0 else None
    new_xml, report = process_document_xml(xml, conv, max_total)
    report["xsl"] = xsl_path
    if report["converted"]:
        rewrite_docx(out_path, out_path, new_xml)
    if args.report:
        with open(args.report, "w", encoding="utf-8") as f:
            json.dump(report, f, ensure_ascii=False, indent=2)
    # stdout is for humans and for PowerShell's JSON parse.
    print(json.dumps(report, ensure_ascii=False))


if __name__ == "__main__":
    main()
