#!/usr/bin/env python3
"""word-mathtype unified runner.

One entry point for scanning, converting, numbering, checking, incremental
continuation and failed-formula retry.  Default output is a compact JSON
summary; full logs are stored locally and can be expanded with `run.py log`.

Python 3.10+ / lxml.  Word + MathType 7 are needed only for conversion.
"""
from __future__ import annotations

import argparse
import contextlib
import hashlib
import io
import json
import os
import re
import secrets
import shutil
import subprocess
import sys
import tempfile
import time
import traceback
import zipfile
from collections import Counter
from datetime import datetime
from pathlib import Path

HERE = Path(__file__).resolve().parent
SCRIPTS = HERE / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

from lxml import etree  # noqa: E402
import mathtype_tool as mt  # noqa: E402
import mt_right

W = "{%s}" % mt.W
CAND_RE = re.compile(
    r"\$\$[\s\S]+?\$\$|\\\[[\s\S]+?\\\]|\\\([\s\S]+?\\\)|\$(?!\$)[^$\r\n]+?\$"
)
CONTROL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
NON_ASCII_RE = re.compile(r"[^\x00-\x7f]")
TEXT_BARRIER = "\x01"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
MAX_SUMMARY_CHARS = 1100  # compaction guard; actual token count is checked separately.
TRANSPARENT_RUN_CHILDREN = {
    W + "rPr", W + "t", W + "lastRenderedPageBreak", W + "softHyphen",
}
RUN_DIR = Path(os.environ.get("WORD_MATHTYPE_RUN_DIR") or
               os.path.join(os.environ.get("LOCALAPPDATA") or str(Path.home()), "word-mathtype", "runs"))


# ---------------------------------------------------------------------------
# Local logging helpers
# ---------------------------------------------------------------------------

def new_run_id():
    base = datetime.now().strftime("%Y%m%d-%H%M%S") + "-" + secrets.token_hex(3)
    candidate = base
    n = 1
    while (RUN_DIR / (candidate + ".json")).exists():
        n += 1
        candidate = base + "-" + str(n)
    return candidate


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def write_state(run_id: str, state: dict, log_lines: list[str]) -> None:
    RUN_DIR.mkdir(parents=True, exist_ok=True)
    state_path = RUN_DIR / (run_id + ".json")
    state_path.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")
    (RUN_DIR / (run_id + ".log")).write_text("\n".join(log_lines) + "\n", encoding="utf-8")


def decode_console(data: bytes) -> str:
    if not data:
        return ""
    if data.startswith(b"\xff\xfe") or data.startswith(b"\xfe\xff"):
        return data.decode("utf-16", errors="replace")
    for enc in ("utf-8-sig", "utf-8", "gbk", "cp936"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", errors="replace")


def compact_summary(summary: dict) -> str:
    text = json.dumps(summary, ensure_ascii=False, separators=(",", ":"))
    if len(text) <= MAX_SUMMARY_CHARS:
        return text
    small = dict(summary)
    small.pop("errs", None)
    small.pop("preview", None)
    small["truncated"] = True
    return json.dumps(small, ensure_ascii=False, separators=(",", ":"))


# ---------------------------------------------------------------------------
# Candidate discovery, stable IDs and selection masking
# ---------------------------------------------------------------------------

def _is_eligible_run(r) -> bool:
    if r.tag != W + "r":
        return False
    # A rendered-page break and a soft hyphen are layout/proofing markup, not
    # content.  Word may place them *inside* a formula's w:r; they must not
    # split the run or create a barrier between adjacent runs.  Empty plain
    # runs are transparent too (they contribute no characters or barrier).
    return all(ch.tag in TRANSPARENT_RUN_CHILDREN for ch in r)


def _run_text(r) -> str:
    return "".join((t.text or "") for t in r.findall(W + "t"))


def _build_state(p):
    """Same eligibility/barrier rules as cjk_omml.build_state."""
    chunks = []
    pos = 0
    segments = []
    for child in p:
        if _is_eligible_run(child):
            txt = _run_text(child)
            if txt:
                segments.append({"run": child, "text": txt, "start": pos, "end": pos + len(txt)})
                chunks.append(txt)
                pos += len(txt)
            continue
        if child.tag in {
            W + "pPr", W + "bookmarkStart", W + "bookmarkEnd", W + "proofErr",
            W + "commentRangeStart", W + "commentRangeEnd", W + "rPrChange",
        }:
            continue
        chunks.append(TEXT_BARRIER)
        pos += 1
    return "".join(chunks), segments


def _paragraphs(root):
    body = root.find(W + "body")
    return list(body.iter(W + "p")) if body is not None else []


def manifest_from_xml(xml_bytes: bytes) -> dict:
    root = etree.fromstring(xml_bytes)
    paras = _paragraphs(root)
    cands = []
    for pidx, p in enumerate(paras):
        text, _ = _build_state(p)
        for m in CAND_RE.finditer(text):
            val = m.group(0)
            if val.startswith("$$"):
                kind = "$$"
            elif val.startswith("\\["):
                kind = "\\["
            elif val.startswith("\\("):
                kind = "\\("
            else:
                kind = "$"
            cands.append({
                "id": len(cands) + 1,
                "p": pidx,
                "s": m.start(),
                "e": m.end(),
                "text": val,
                "kind": kind,
                "non_ascii": bool(NON_ASCII_RE.search(val)),
            })
    return {"paragraphs": len(paras), "candidates": cands}


def _read_docxml(path: Path) -> bytes:
    with zipfile.ZipFile(path) as z:
        return z.read("word/document.xml")


def manifest_from_path(path: Path) -> dict:
    return manifest_from_xml(_read_docxml(Path(path)))


def _replace_in_run(run, local_start: int, local_end: int, mapping: dict[str, str]) -> int:
    offset = 0
    count = 0
    for t in run.findall(W + "t"):
        txt = t.text or ""
        ts, te = offset, offset + len(txt)
        offset = te
        a = max(local_start, ts) - ts
        b = min(local_end, te) - ts
        if a >= b:
            continue
        chars = list(txt)
        for i in range(a, b):
            if chars[i] in mapping:
                chars[i] = mapping[chars[i]]
                count += 1
        new_text = "".join(chars)
        if new_text != txt:
            t.text = new_text
    return count


def mask_document(src: Path, dst: Path, manifest: dict, selected_ids: set[int]):
    """Neutralise unselected candidate delimiters with private-use characters.

    Replacing delimiter characters (not inserting characters) keeps text
    offsets stable.  The converter therefore only sees the selected formulas;
    restoring the markers returns every unselected candidate byte-for-byte.
    """
    root = etree.fromstring(_read_docxml(src))
    paras = _paragraphs(root)
    all_text = "".join((t.text or "") for t in root.iter(W + "t"))
    markers = []
    for cp in range(0xE000, 0xF900):
        ch = chr(cp)
        if ch not in all_text:
            markers.append(ch)
            if len(markers) == 2:
                break
    if len(markers) != 2:
        raise RuntimeError("could not find unused private-use marker characters")
    dollar_marker, backslash_marker = markers
    replace_map = {"$": dollar_marker, "\\": backslash_marker}
    changed = 0
    for c in manifest["candidates"]:
        if c["id"] in selected_ids:
            continue
        p = paras[c["p"]]
        _, segs = _build_state(p)
        for seg in segs:
            lo = max(c["s"], seg["start"])
            hi = min(c["e"], seg["end"])
            if lo >= hi:
                continue
            changed += _replace_in_run(seg["run"], lo - seg["start"], hi - seg["start"], replace_map)
    new_xml = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    mt.rewrite_zip(str(src), str(dst), new_xml)

    after = manifest_from_xml(new_xml)
    selected_sig = sorted((c["p"], c["s"], c["e"], c["text"]) for c in manifest["candidates"] if c["id"] in selected_ids)
    after_sig = sorted((c["p"], c["s"], c["e"], c["text"]) for c in after["candidates"])
    if selected_sig != after_sig:
        raise RuntimeError("selection mask verification failed: the masked document does not contain exactly the selected candidates")
    return {"$": dollar_marker, "\\": backslash_marker}, changed, after


def restore_markers(src: Path, dst: Path, markers: dict[str, str]) -> int:
    root = etree.fromstring(_read_docxml(src))
    reverse = {v: k for k, v in markers.items()}
    before = 0
    for t in root.iter(W + "t"):
        txt = t.text or ""
        for k in reverse:
            n = txt.count(k)
            if n:
                before += n
                txt = txt.replace(k, reverse[k])
        t.text = txt
    # No marker may leak into visible document text.
    for t in root.iter(W + "t"):
        txt = t.text or ""
        if any(k in txt for k in markers.values()):
            raise RuntimeError("marker remained after restoring unselected formulas")
    new_xml = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    mt.rewrite_zip(str(src), str(dst), new_xml)
    return before


def residual_texts(xml_bytes: bytes) -> list[str]:
    root = etree.fromstring(xml_bytes)
    out = []
    for p in _paragraphs(root):
        text = "".join((t.text or "") for t in p.iter(W + "t"))
        parts = []
        pos = 0
        for m in CAND_RE.finditer(text):
            parts.append(text[pos:m.start()])
            pos = m.end()
        parts.append(text[pos:])
        residual = "".join(parts)
        if residual == "":
            # Word may add a pPr-only MTDisplayEquation paragraph next to a
            # converted display formula.  Empty MathType display paragraphs
            # are layout placeholders, not non-formula text to compare.
            style = p.find(W + "pPr/" + W + "pStyle")
            if style is not None and style.get(W + "val") == "MTDisplayEquation":
                continue
        out.append(residual)
    return out


def parse_ids(spec: str | None, max_id: int) -> list[int]:
    if spec is None:
        return list(range(1, max_id + 1))
    s = spec.strip()
    if s.lower() in ("all", "*"):
        return list(range(1, max_id + 1))
    ids = set()
    for part in re.split(r"[,\s]+", s):
        if not part:
            continue
        if "-" in part:
            bits = part.split("-")
            if len(bits) != 2:
                raise ValueError("invalid ID range: " + part)
            a, b = int(bits[0]), int(bits[1])
            if a > b:
                raise ValueError("invalid ID range: " + part)
            ids.update(range(a, b + 1))
        else:
            ids.add(int(part))
    if not ids:
        raise ValueError("empty ID selection")
    bad = sorted(i for i in ids if i < 1 or i > max_id)
    if bad:
        raise ValueError("IDs outside 1..%d: %s" % (max_id, bad[:10]))
    return sorted(ids)


# ---------------------------------------------------------------------------
# Converter invocation and integrity checks
# ---------------------------------------------------------------------------

def _run_converter(in_path: Path, out_path: Path, selected: list[dict], log_lines: list[str]):
    # Selecting only ASCII candidates means the OMML pre-pass cannot do any
    # work.  Using split mode skips its Python startup and XSL checks.
    cjk = "split" if all(not c["non_ascii"] for c in selected) else "omml"
    cmd = [
        shutil.which("powershell.exe") or "powershell.exe",
        "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(SCRIPTS / "convert_latex.ps1"),
        "-In", str(in_path), "-Out", str(out_path), "-CjkMode", cjk,
    ]
    if cjk == "omml":
        cmd += ["-Python", sys.executable]
    log_lines.append("[converter] CjkMode=" + cjk + " selected=" + str(len(selected)))
    log_lines.append("[converter] " + " ".join(cmd))
    t0 = time.perf_counter()
    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    # PowerShell 5.1's Add-Type needs a real writable TEMP/TMP directory.  The
    # parent terminal may inherit a restricted system TEMP, so point the child
    # at our own work directory.
    ps_temp = out_path.parent / "ps-temp"
    ps_temp.mkdir(parents=True, exist_ok=True)
    env = dict(os.environ)
    env["TEMP"] = str(ps_temp)
    env["TMP"] = str(ps_temp)
    try:
        proc = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                              creationflags=creationflags, env=env)
    except OSError as exc:
        log_lines.append("[converter] could not start PowerShell: " + str(exc))
        return 1, "", str(exc), cjk
    out_text = decode_console(proc.stdout)
    err_text = decode_console(proc.stderr)
    log_lines.append("[converter] rc=%s elapsed=%.2fs" % (proc.returncode, time.perf_counter() - t0))
    if out_text:
        log_lines.append("[converter stdout]")
        log_lines.append(out_text.rstrip("\n"))
    if err_text:
        log_lines.append("[converter stderr]")
        log_lines.append(err_text.rstrip("\n"))
    return proc.returncode, out_text, err_text, cjk


def _diag_lines(text: str) -> list[str]:
    keys = ("failure", "failed", "error", "exception", "warning", "unrecognized", "not found")
    hits = []
    for raw in text.splitlines():
        line = raw.strip()
        if not line or line.startswith("batch ") or line.startswith("finished:"):
            continue
        if "failures=0" in line.lower():
            continue
        if any(k in line.lower() for k in keys):
            hits.append(line[:500])
    return hits


def convert_pass(in_path: Path, out_path: Path, selected_ids: list[int], workdir: Path,
                 prefix: str, log_lines: list[str]) -> dict:
    """One conversion pass.  Writes a restored docx to out_path when possible."""
    input_manifest = manifest_from_path(in_path)
    all_ids = [c["id"] for c in input_manifest["candidates"]]
    selected_set = set(selected_ids)
    bad = [i for i in selected_ids if i < 1 or i > len(all_ids)]
    if bad:
        raise ValueError("IDs outside input manifest: " + str(bad[:10]))
    selected = [c for c in input_manifest["candidates"] if c["id"] in selected_set]
    unselected = [c for c in input_manifest["candidates"] if c["id"] not in selected_set]
    result = {
        "input": str(in_path), "output": None, "rc": 1, "selected_ids": selected_ids,
        "failed_ids": [], "pending_ids": [], "failed_candidates": [], "masked": bool(unselected),
        "cjk_mode": None, "converted": 0, "mapping_issues": [], "integrity_issues": [],
        "input_manifest": input_manifest,
    }
    markers = None
    mask_count = 0
    if unselected:
        work_input = workdir / (prefix + "_masked.docx")
        markers, mask_count, _ = mask_document(in_path, work_input, input_manifest, selected_set)
        log_lines.append("[mask] %s: masked %d non-selected candidates, %d delimiter chars replaced"
                         % (prefix, len(unselected), mask_count))
    else:
        work_input = in_path
    work_raw = workdir / (prefix + "_converted.docx")
    rc, out_text, err_text, cjk = _run_converter(work_input, work_raw, selected, log_lines)
    result["rc"] = rc
    result["cjk_mode"] = cjk
    result["converter_stdout_tail"] = out_text.splitlines()[-20:]
    if not work_raw.exists():
        log_lines.append("[pass] converter produced no output file")
        return result
    work_manifest = manifest_from_path(work_raw)
    if markers is not None:
        restored_count = restore_markers(work_raw, out_path, markers)
        if restored_count != mask_count:
            msg = "mask restore count mismatch: inserted=%d restored=%d" % (mask_count, restored_count)
            log_lines.append("[integrity] " + msg)
            result["integrity_issues"].append(msg)
        final_manifest = manifest_from_path(out_path)
    else:
        shutil.copyfile(work_raw, out_path)
        final_manifest = manifest_from_path(out_path)
    result["output"] = str(out_path)
    result["input_manifest"] = input_manifest
    result["final_manifest"] = final_manifest
    result["work_manifest"] = work_manifest
    result["selected_ids"] = selected_ids

    failed_ids = []
    if markers is not None:
        pos_map = {(c["p"], c["s"], c["e"]): c["id"] for c in final_manifest["candidates"]}
        used = set()
        for w in work_manifest["candidates"]:
            fid = pos_map.get((w["p"], w["s"], w["e"]))
            if fid is None:
                # Defensive fallback: same paragraph and text.
                for c in final_manifest["candidates"]:
                    if c["id"] not in used and c["p"] == w["p"] and c["text"] == w["text"]:
                        fid = c["id"]
                        break
            if fid is None:
                result["mapping_issues"].append({"paragraph": w["p"], "text": w["text"][:160]})
            elif fid not in failed_ids:
                failed_ids.append(fid)
                used.add(fid)
                result["failed_candidates"].append({"p": w["p"], "text": w["text"][:240]})
        if result["mapping_issues"]:
            log_lines.append("[integrity] could not map %d failed candidate(s) to the output manifest"
                             % len(result["mapping_issues"]))
    else:
        failed_ids = [c["id"] for c in final_manifest["candidates"]]
        result["failed_candidates"] = [{"p": c["p"], "text": c["text"][:240]} for c in final_manifest["candidates"]]
    result["failed_ids"] = sorted(set(failed_ids))
    result["pending_ids"] = sorted(c["id"] for c in final_manifest["candidates"]
                                   if c["id"] not in set(result["failed_ids"]))
    result["converted"] = max(0, len(selected_ids) - len(result["failed_ids"]))
    log_lines.append("[pass] %s rc=%d selected=%d converted=%d failed=%d pending=%d"
                     % (prefix, rc, len(selected_ids), result["converted"], len(result["failed_ids"]), len(result["pending_ids"])))
    return result


def _embedding_hashes(path: Path) -> dict[str, str]:
    out = {}
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if name.startswith("word/embeddings/") and not name.endswith("/"):
                out[name] = sha256_bytes(z.read(name))
    return out


def audit_preservation(in_path: Path, out_path: Path, input_manifest: dict,
                       selected_ids: list[int], failed_ids: list[int]) -> list[dict]:
    issues = []
    in_xml = _read_docxml(in_path)
    out_xml = _read_docxml(out_path)
    in_res = residual_texts(in_xml)
    out_res = residual_texts(out_xml)
    if in_res != out_res:
        diff = None
        for i, (a, b) in enumerate(zip(in_res, out_res)):
            if a != b:
                diff = i
                break
        if diff is None:
            diff = min(len(in_res), len(out_res))
        issues.append({"code": "protected_text_changed",
                       "message": "non-formula text changed after ignoring empty MTDisplayEquation paragraphs "
                                  "(first differing text item %s)" % diff})

    final_manifest = manifest_from_xml(out_xml)
    selected_set = set(selected_ids)
    failed_set = set(failed_ids)
    unselected_counts = Counter(c["text"] for c in input_manifest["candidates"] if c["id"] not in selected_set)
    remaining_counts = Counter(c["text"] for c in final_manifest["candidates"] if c["id"] not in failed_set)
    if unselected_counts != remaining_counts:
        issues.append({"code": "unselected_changed",
                       "message": "unselected LaTeX candidates were not preserved exactly"})

    in_emb = _embedding_hashes(in_path)
    out_emb = _embedding_hashes(out_path)
    # Word/MathType may renumber OLE part names when new embeddings are added, but
    # the existing OLE blobs themselves must survive byte-for-byte.
    out_by_hash = Counter(out_emb.values())
    lost = []
    for name, h in in_emb.items():
        if out_by_hash[h] > 0:
            out_by_hash[h] -= 1
        else:
            lost.append(name)
    if lost:
        issues.append({"code": "existing_embedding_changed",
                       "message": "existing OLE embedding(s) changed or missing: " + ", ".join(lost[:3])})
    return issues


def _first_errors(check: dict, limit: int = 6) -> list[dict]:
    errs = []
    for p in check.get("problems", [])[:limit]:
        codes = sorted({i.get("code") for i in p.get("issues", [])})
        errs.append({"code": ",".join(codes) or "problem", "id": p.get("equation"),
                     "p": p.get("paragraph"), "table": p.get("table"),
                     "message": "; ".join(i.get("message", "") for i in p.get("issues", []))[:300]})
    if check.get("native_omml_equations", 0) > 0:
        errs.append({"code": "native_omml", "message": check.get("native_omml_warning", "")[:300]})
    return errs


def make_summary(state: dict) -> dict:
    op = state.get("op")
    s = {"ok": bool(state.get("ok")), "run": state.get("run"), "op": op}
    if state.get("mode"):
        s["mode"] = state["mode"]
    if op == "scan":
        s["display"] = state.get("right_counts", {})
        if state.get("display_preview"):
            s["display_preview"]=state["display_preview"]
        s.update({"candidates": state.get("candidates", 0),
                  "nonascii": state.get("nonascii", 0),
                  "objects": state.get("objects", 0),
                  "native": state.get("native", 0)})
        if state.get("preview"):
            s["preview"] = state["preview"]
    elif op == "check":
        s.update({"equations": state.get("equations", 0), "parsed": state.get("parsed", 0),
                  "issues": state.get("problems_count", 0), "native": state.get("native", 0)})
    elif op == "number":
        if state.get("scheme")=="right":
            s["engine"]="MathType7"
            s["existing"]=state["number"].get("already_numbered",0)
        s.update({"equations": state.get("numbered", 0),
                  "refs": state.get("refs_replaced", 0),
                  "refs_skipped": state.get("refs_skipped", False)})
    elif op in ("convert", "retry", "continue"):
        s.update({"converted": state.get("converted", 0), "failed": state.get("failed_count", 0),
                  "pending": state.get("pending_count", 0), "check": "ok" if state.get("check_ok") else "issues"})
        if state.get("retried"):
            s["retried"] = state["retried"]
        if state.get("number"):
            s["numbered"] = state.get("numbered", 0)
        if state.get("selected_count") is not None and op != "retry":
            s["selected"] = state.get("selected_count")
        out = state.get("output")
        if out:
            name = Path(out).name
            if len(name) > 64:
                name = name[:48] + "..." + Path(out).suffix
            s["out"] = name
        if state.get("errors"):
            seen = []
            for e in state["errors"]:
                code = e.get("code")
                if code not in seen:
                    seen.append(code)
                if len(seen) == 3:
                    break
            s["errs"] = seen
    if not s.get("ok"):
        if state.get("errors"):
            s["reason"]=state["errors"][0].get("message","")[:135]
        s["exit"] = state.get("exit_code", 1)
    s["sec"] = state.get("elapsed_s")
    return s


# ---------------------------------------------------------------------------
# Commands
# ---------------------------------------------------------------------------

def _prepare_paths(inp: str, out: str | None, force: bool):
    in_path = Path(inp).expanduser().resolve()
    if not in_path.is_file():
        raise ValueError("input not found: " + str(in_path))
    if in_path.suffix.lower() != ".docx":
        raise ValueError("input must be .docx: " + str(in_path))
    if out is None:
        return in_path, None
    out_path = Path(out).expanduser().resolve()
    if out_path.suffix.lower() != ".docx":
        raise ValueError("output must be .docx: " + str(out_path))
    if os.path.normcase(str(in_path)) == os.path.normcase(str(out_path)):
        raise ValueError("refusing to overwrite input; choose a different output")
    if out_path.exists() and not force:
        raise ValueError("output already exists: %s (use --force to replace)" % out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    return in_path, out_path


def _publish(staged: Path, out_path: Path) -> None:
    tmp = out_path.with_name(out_path.name + ".wmt-tmp")
    shutil.copyfile(staged, tmp)
    os.replace(tmp, out_path)


def cmd_scan(args, run_id, state, logs):
    path, _ = _prepare_paths(args.docx, None, False)
    t0 = time.perf_counter()
    manifest = manifest_from_path(path)
    info = mt.scan(str(path))
    displays=mt_right.inventory(path)["rows"]
    state["displays"]=displays
    state["right_counts"]=dict(Counter(r["status"] for r in displays))
    if args.show:
        state["display_preview"]=[{k:r[k]for k in ("id","paragraph","status")} for r in displays[:args.show]]
    state.update({
        "op": "scan", "input": str(path), "input_sha256": sha256_file(path),
        "input_manifest": manifest, "scan": info,
        "candidates": len(manifest["candidates"]),
        "nonascii": sum(1 for c in manifest["candidates"] if c["non_ascii"]),
        "objects": info.get("equation_objects_body", 0),
        "native": info.get("native_omml_equations", 0),
        "ok": True,
    })
    if args.show:
        state["preview"] = [{"id": c["id"], "text": c["text"][:120], "nonascii": c["non_ascii"]}
                            for c in manifest["candidates"][:args.show]]
    logs.append("[scan] candidates=%d nonascii=%d body_objects=%s native=%s"
                % (state["candidates"], state["nonascii"], state["objects"], state["native"]))
    for c in manifest["candidates"][:10]:
        logs.append("  %d: %s" % (c["id"], c["text"][:160]))
    state["elapsed_s"] = round(time.perf_counter() - t0, 2)
    return 0


def cmd_check(args, run_id, state, logs):
    path, _ = _prepare_paths(args.docx, None, False)
    t0 = time.perf_counter()
    info = mt.check_doc(str(path))
    state.update({
        "op": "check", "input": str(path), "input_sha256": sha256_file(path),
        "check": info, "equations": info["equations"], "parsed": info["parsed"],
        "problems_count": len(info["problems"]), "native": info.get("native_omml_equations", 0),
        "check_ok": bool(info.get("ok")),
        "ok": bool(info.get("ok")),
        "errors": _first_errors(info) if not info.get("ok") else [],
    })
    logs.append("[check] equations=%d parsed=%d problems=%d native=%s ok=%s"
                % (state["equations"], state["parsed"], state["problems_count"], state["native"], info.get("ok")))
    for e in state["errors"]:
        logs.append("  " + json.dumps(e, ensure_ascii=False))
    state["elapsed_s"] = round(time.perf_counter() - t0, 2)
    return 0 if state["ok"] else 2


def _do_number(src: Path, out: Path, scheme: str, sync_refs: bool, logs: list[str], display_ids=None, expected=None) -> dict:
    if scheme=="right":
        if sync_refs:raise ValueError("native right numbers do not rewrite text references")
        return mt_right.number(src,out,logs,display_ids,expected)
    if display_ids is not None:raise ValueError("--display-ids requires --scheme right")
    if any(mt_right.native(p) for p in etree.fromstring(_read_docxml(src)).iter(W+"p")):
        raise ValueError("native numbers present; refusing to replace fields with static numbers")
    # number_doc prints only when verbose; keep the runner quiet.
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        stats = mt.number_doc(str(src), str(out), scheme, sync_refs=sync_refs, verbose=False)
    if buf.getvalue():
        logs.append("[number stdout]\n" + buf.getvalue().rstrip())
    logs.append("[number] " + json.dumps(stats, ensure_ascii=False))
    return stats


def cmd_number(args, run_id, state, logs):
    in_path, out_path = _prepare_paths(args.input, args.output, args.force)
    t0 = time.perf_counter()
    before_hash = sha256_file(in_path)
    workdir = Path(tempfile.mkdtemp(prefix="wordmathtype-number-"))
    try:
        staged = workdir / "numbered.docx"
        stats = _do_number(in_path, staged, args.scheme, bool(args.sync_refs), logs,args.display_ids)
        if sha256_file(in_path) != before_hash:
            raise RuntimeError("input changed during numbering")
        _publish(staged, out_path)
        state.update({
            "op": "number", "input": str(in_path), "output": str(out_path),
            "input_sha256": before_hash, "output_sha256": sha256_file(out_path),
            "scheme": args.scheme, "number": stats, "numbering": stats,
            "numbered": stats["display_equations"], "refs_replaced": stats["references_replaced"],
            "refs_skipped": bool(stats.get("references_skipped", False)),
            "ok": True,
        })
        state["elapsed_s"] = round(time.perf_counter() - t0, 2)
        return 0
    finally:
        shutil.rmtree(workdir, ignore_errors=True)


def _conversion_state_common(state, args, in_path, out_path, manifest, selected_ids, mode):
    state.update({
        "op": state.get("op", "convert"), "mode": mode,
        "input": str(in_path), "output": str(out_path),
        "selected_ids": selected_ids, "selected_count": len(selected_ids),
        "input_manifest": manifest, "input_sha256": state.get("input_sha256"),
    })


def cmd_convert(args, run_id, state, logs):
    in_path, out_path = _prepare_paths(args.input, args.output, args.force)
    t0 = time.perf_counter()
    input_sha = sha256_file(in_path)
    manifest = manifest_from_path(in_path)
    all_ids = [c["id"] for c in manifest["candidates"]]
    selected_ids = parse_ids(args.ids, len(all_ids))
    _conversion_state_common(state, args, in_path, out_path, manifest, selected_ids, args.mode)
    state["input_sha256"] = input_sha
    logs.append("[input] %s candidates=%d selected=%d sha256=%s" % (in_path, len(all_ids), len(selected_ids), input_sha))

    if args.sync_refs and not args.number:
        raise ValueError("--sync-refs requires --number")
    if args.number=="right":
        if args.sync_refs:raise ValueError("do not mix right numbering and --sync-refs")
        if len(selected_ids)!=len(all_ids) or mt_right.inventory(in_path)["rows"]:
            raise ValueError("mixed or partial selection: convert first, then scan --show and number --scheme right --display-ids")
    workdir = Path(tempfile.mkdtemp(prefix="wordmathtype-run-"))
    try:
        effective_rc = 1
        first_result = None
        final_stage = None
        failed_ids = []
        pending_ids = []
        converted_count = 0
        mapping_issues = []
        integrity_issues = []
        if not selected_ids:
            # No raw LaTeX targets in this selection: never start Word.
            final_stage = workdir / "nocandidate.docx"
            shutil.copyfile(in_path, final_stage)
            effective_rc = 0
            logs.append("[convert] no raw candidates selected; skipped Word")
        else:
            first_stage = workdir / "converted.docx"
            first_result = convert_pass(in_path, first_stage, selected_ids, workdir, "pass1", logs)
            mapping_issues += first_result.get("mapping_issues", [])
            integrity_issues += first_result.get("integrity_issues", [])
            effective_rc = first_result["rc"]
            if first_result.get("output"):
                final_stage = first_stage
                failed_ids = first_result["failed_ids"]
                pending_ids = first_result["pending_ids"]
                converted_count = first_result["converted"]
            else:
                final_stage = None

        # final mode: one automatic retry of the failed targets only.
        retried_count = 0
        if args.mode == "final" and final_stage is not None and failed_ids:
            retry_stage = workdir / "retry.docx"
            retry_result = convert_pass(final_stage, retry_stage, failed_ids, workdir, "retry", logs)
            mapping_issues += retry_result.get("mapping_issues", [])
            integrity_issues += retry_result.get("integrity_issues", [])
            retried_count = len(failed_ids)
            if retry_result.get("output"):
                # Total successes relative to the original selection.
                converted_count = max(0, len(selected_ids) - len(retry_result["failed_ids"]))
                failed_ids = retry_result["failed_ids"]
                pending_ids = retry_result["pending_ids"]
                final_stage = retry_stage
                effective_rc = retry_result["rc"]
                state["retried"] = retried_count
            else:
                logs.append("[final] retry produced no output; keeping first-pass partial result")
                effective_rc = first_result["rc"] if first_result else 1

        state.update({
            "converted": converted_count, "failed_count": len(failed_ids), "pending_count": len(pending_ids),
            "failed_ids": failed_ids, "pending_ids": pending_ids,
            "integrity_issues": integrity_issues + mapping_issues,
            "first_pass_rc": first_result["rc"] if first_result else effective_rc,
            "converter_rc": effective_rc,
        })
        if first_result is not None:
            state["pass"] = {"cjk_mode": first_result.get("cjk_mode"), "rc": first_result.get("rc"),
                             "selected": len(selected_ids), "failed": len(first_result.get("failed_ids", []))}

        errors = []
        if effective_rc != 0:
            errors.append({"code": "converter_exit", "message": "convert_latex.ps1 exited with code %s" % effective_rc})
            errtext = ""
            if first_result is not None:
                errtext = "\n".join(first_result.get("converter_stdout_tail", []))
            for line in _diag_lines(errtext)[:8]:
                errors.append({"code": "converter", "message": line})
        if failed_ids:
            for cid in failed_ids[:20]:
                errors.append({"code": "target_unconverted", "id": cid})
        for iss in integrity_issues + mapping_issues:
            if isinstance(iss, dict):
                errors.append({"code": iss.get("code", "integrity"), "message": iss.get("message", "")[:400]})
            else:
                errors.append({"code": "integrity", "message": str(iss)[:400]})
        if final_stage is None:
            state["ok"] = False
            state["output"] = None
            state["errors"] = errors or [{"code": "no_output", "message": "conversion did not produce an output"}]
            state["elapsed_s"] = round(time.perf_counter() - t0, 2)
            return 2

        # Standard/final preservation audit (conversion output before numbering).
        if args.mode in ("standard", "final"):
            audit = audit_preservation(in_path, final_stage, manifest, selected_ids, failed_ids)
            state["audit_issues"] = audit
            for iss in audit:
                errors.append({"code": iss["code"], "message": iss["message"]})
                logs.append("[audit] " + json.dumps(iss, ensure_ascii=False))
        state["audit_issues"] = state.get("audit_issues", [])

        # Optional numbering/reference sync; only when explicitly requested.
        numbered_count = None
        if args.number:
            numbered_stage = workdir / "numbered.docx"
            if args.number=="right" and (errors or pending_ids or failed_ids):
                raise ValueError("not numbering a partial or unverified conversion; run conversion separately")
            try:
                expected=None
                if args.number=="right":
                    expected=sum(c["kind"] in ("$$","\\[") for c in manifest["candidates"])
                stats = _do_number(final_stage, numbered_stage, args.number, bool(args.sync_refs), logs,expected=expected)
                final_stage = numbered_stage
                numbered_count = stats["display_equations"]
                state["number"] = {"scheme": args.number,
                                   "equations": stats["display_equations"],
                                   "refs_replaced": stats["references_replaced"],
                                   "refs_skipped": bool(stats.get("references_skipped"))}
                state["numbered"] = numbered_count
                logs.append("[number] scheme=%s equations=%d refs_replaced=%d sync_refs=%s"
                            % (args.number, stats["display_equations"], stats["references_replaced"], bool(args.sync_refs)))
            except Exception as exc:
                if args.number=="right":raise
                errors.append({"code": "number_failed", "message": "%s: %s" % (type(exc).__name__, str(exc)[:300])})
                logs.append("[number] failed: " + traceback.format_exc())

        # Full object/MTEF check on the final stage.
        check_info = None
        try:
            check_info = mt.check_doc(str(final_stage))
        except Exception as exc:
            errors.append({"code": "check_failed", "message": "%s: %s" % (type(exc).__name__, str(exc)[:300])})
            logs.append("[check] failed: " + traceback.format_exc())
        check_ok = bool(check_info and check_info.get("ok"))
        if check_info is not None:
            state["check"] = {"ok": check_ok, "equations": check_info["equations"],
                              "parsed": check_info["parsed"], "problems": len(check_info["problems"]),
                              "native": check_info.get("native_omml_equations", 0)}
            state["check_ok"] = check_ok
            if not check_ok:
                errors.extend(_first_errors(check_info))
            logs.append("[check] ok=%s equations=%s parsed=%s problems=%d native=%s"
                        % (check_ok, check_info["equations"], check_info["parsed"],
                           len(check_info["problems"]), check_info.get("native_omml_equations", 0)))
        else:
            state["check_ok"] = False

        input_unchanged = sha256_file(in_path) == input_sha
        if not input_unchanged:
            errors.append({"code": "input_changed", "message": "input file hash changed during conversion"})
        state["input_unchanged"] = input_unchanged
        state["errors"] = errors

        core_ok = (effective_rc == 0 and not failed_ids and not integrity_issues
                   and not mapping_issues and check_ok and input_unchanged)
        if args.number and "number" not in state:
            core_ok = False
        audit_ok = not state.get("audit_issues", [])
        state["ok"] = bool(core_ok and audit_ok)
        state["exit_code"] = 0 if state["ok"] else 2

        # Publish even a partial conversion when a valid staged docx exists so
        # it can be inspected/continued; ok=false and errors make this explicit.
        _publish(final_stage, out_path)
        state["input_sha256"] = input_sha
        state["output_sha256"] = sha256_file(out_path)
        state["output_unchanged_from_stage"] = True
        if args.number and "number" not in state:
            # Keep the file conversion output on number failure; it is still a
            # valid converted doc, but the requested full workflow failed.
            state["numbered"] = None
        if args.verbose:
            for line in logs:
                print(line)
            state["summary_printed_logs"] = True
        state["elapsed_s"] = round(time.perf_counter() - t0, 2)
        logs.insert(0, "[metadata] op=convert mode=%s ok=%s" % (args.mode, state["ok"]))
        return state["exit_code"]
    finally:
        shutil.rmtree(workdir, ignore_errors=True)


def _load_state(run_id: str):
    p = RUN_DIR / (run_id + ".json")
    if not p.is_file():
        raise ValueError("run state not found: " + run_id)
    return json.loads(p.read_text(encoding="utf-8"))


def _validate_previous_output(state: dict, run_id: str):
    out = state.get("output")
    if not out:
        raise ValueError("run %s has no output document" % run_id)
    p = Path(out)
    if not p.is_file():
        raise ValueError("previous output missing: " + str(p))
    if state.get("output_sha256") and sha256_file(p) != state.get("output_sha256"):
        raise ValueError("previous output changed since run %s; refusing to continue" % run_id)
    return p


def _run_resume(args, run_id, state, logs, kind: str):
    prev = _load_state(args.run)
    source = _validate_previous_output(prev, args.run)
    if kind == "retry":
        ids = list(prev.get("failed_ids") or [])
        if args.ids is not None:
            wanted = set(parse_ids(args.ids, 10**9))
            ids = [i for i in ids if i in wanted]
            if not ids:
                raise ValueError("--ids does not select any failed formula from run " + args.run)
        if not ids:
            raise ValueError("run %s has no failed formulas to retry" % args.run)
    else:
        ids = list(prev.get("pending_ids") or [])
        if not ids:
            raise ValueError("run %s has no pending formulas to continue" % args.run)
    out = Path(args.out).expanduser().resolve() if args.out else source.with_name(source.stem + "." + kind + ".docx")
    if os.path.normcase(str(source)) == os.path.normcase(str(out)):
        raise ValueError("choose a new --out; refusing to overwrite the source")
    if out.exists() and not args.force:
        raise ValueError("output already exists: %s (use --force to replace)" % out)
    out.parent.mkdir(parents=True, exist_ok=True)
    # Use a synthetic convert namespace whose selection is the pending/failed
    # IDs of the previous output.  The IDs are valid for that output because
    # they were recorded from its final manifest.
    state["op"] = kind
    state["parent_run"] = args.run
    state["input"] = str(source)
    state["input_sha256"] = sha256_file(source)
    state["output"] = str(out)
    state["mode"] = args.mode
    state["selection_from_parent"] = ids
    t0 = time.perf_counter()
    # Delegate to cmd_convert through the original input manifest and selected ids.
    # cmd_convert always reparses --ids against the manifest; passing the join
    # form is unambiguous because these are manifest IDs.
    raw_ids = ",".join(str(i) for i in ids)
    synth = argparse.Namespace(input=str(source), output=str(out), ids=raw_ids, mode=args.mode,
                               number=None, sync_refs=False, force=args.force, verbose=args.verbose)
    # cmd_convert sets op to convert; preserve our op and parent afterwards.
    rc = cmd_convert(synth, run_id, state, logs)
    state["op"] = kind
    state["mode"] = args.mode
    state["parent_run"] = args.run
    state["input_from_run"] = args.run
    return rc


def cmd_retry(args, run_id, state, logs):
    return _run_resume(args, run_id, state, logs, "retry")


def cmd_continue(args, run_id, state, logs):
    return _run_resume(args, run_id, state, logs, "continue")


def cmd_log(args):
    try:
        state = _load_state(args.run)
    except Exception as exc:
        print(json.dumps({"ok": False, "error": type(exc).__name__, "message": str(exc)}, ensure_ascii=False))
        return 1
    if args.full:
        p = RUN_DIR / (args.run + ".log")
        if p.is_file():
            print(p.read_text(encoding="utf-8", errors="replace"))
        else:
            print("no text log for " + args.run)
        return 0
    if args.errors is not None:
        print(json.dumps(state.get("errors", [])[:args.errors], ensure_ascii=False, indent=2))
        return 0
    if args.candidates is not None:
        manifest = state.get("input_manifest") or {}
        for c in manifest.get("candidates", [])[:args.candidates]:
            print("%d\t%s" % (c.get("id"), c.get("text", "")))
        return 0
    print(json.dumps(state.get("summary", {}), ensure_ascii=False, separators=(",", ":")))
    return 0


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def build_parser():
    ap = argparse.ArgumentParser(description="word-mathtype unified runner (quiet by default)")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("scan", help="read-only inventory of MathType objects and LaTeX candidates")
    p.add_argument("docx")
    p.add_argument("--show", type=int, default=0, metavar="N", help="include first N candidate previews (explicitly verbose)")
    p.add_argument("--verbose", action="store_true")

    p = sub.add_parser("convert", help="LaTeX -> MathType; default mode=fast")
    p.add_argument("input")
    p.add_argument("output")
    p.add_argument("--ids", help="formula IDs or ranges, e.g. 1,3,5-8; omitted/ALL means every candidate")
    p.add_argument("--mode", choices=["fast", "standard", "final"], default="fast")
    p.add_argument("--number", choices=["sequential", "chapter", "right"], default=None, help="right uses native MathType numbers on a full new conversion")
    p.add_argument("--sync-refs", action="store_true", help="with --number: also rewrite old->new equation references")
    p.add_argument("--force", action="store_true", help="allow replacing an existing output file")
    p.add_argument("--verbose", action="store_true")

    p = sub.add_parser("number", help="number/layout display equations only (does not convert)")
    p.add_argument("input")
    p.add_argument("output")
    p.add_argument("--scheme", choices=["sequential", "chapter", "right"], required=True)
    p.add_argument("--display-ids",help="one-based display IDs from scan --show, e.g. 1,3-5. Only with --scheme right")
    p.add_argument("--sync-refs", action="store_true", help="explicitly also rewrite old->new references")
    p.add_argument("--force", action="store_true")
    p.add_argument("--verbose", action="store_true")

    p = sub.add_parser("check", help="read-only formula object integrity check")
    p.add_argument("docx")
    p.add_argument("--verbose", action="store_true")

    p = sub.add_parser("retry", help="retry failed formulas of a previous run")
    p.add_argument("run")
    p.add_argument("--out", help="output docx (default: <previous-stem>.retry.docx)")
    p.add_argument("--ids", help="retry only these failed output IDs")
    p.add_argument("--mode", choices=["fast", "standard", "final"], default="fast")
    p.add_argument("--force", action="store_true")
    p.add_argument("--verbose", action="store_true")

    p = sub.add_parser("continue", help="incrementally process pending formulas of a partial run")
    p.add_argument("run")
    p.add_argument("--out", help="output docx (default: <previous-stem>.continue.docx)")
    p.add_argument("--mode", choices=["fast", "standard", "final"], default="fast")
    p.add_argument("--force", action="store_true")
    p.add_argument("--verbose", action="store_true")

    p = sub.add_parser("log", help="expand a stored run: errors, manifest candidates, or full text log")
    p.add_argument("run")
    p.add_argument("--errors", nargs="?", const=3, type=int, default=None, metavar="N")
    p.add_argument("--candidates", nargs="?", const=10, type=int, default=None, metavar="N")
    p.add_argument("--full", action="store_true")
    return ap


def main(argv=None):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="backslashreplace")
        sys.stderr.reconfigure(encoding="utf-8", errors="backslashreplace")
    except Exception:
        pass
    args = build_parser().parse_args(argv)
    if args.cmd == "log":
        return cmd_log(args)
    run_id = new_run_id()
    state = {"run": run_id, "op": args.cmd, "ok": False}
    logs = []
    start = time.perf_counter()
    rc = 1
    try:
        if args.cmd == "scan":
            rc = cmd_scan(args, run_id, state, logs)
        elif args.cmd == "check":
            rc = cmd_check(args, run_id, state, logs)
        elif args.cmd == "number":
            rc = cmd_number(args, run_id, state, logs)
        elif args.cmd == "convert":
            rc = cmd_convert(args, run_id, state, logs)
        elif args.cmd == "retry":
            rc = cmd_retry(args, run_id, state, logs)
        elif args.cmd == "continue":
            rc = cmd_continue(args, run_id, state, logs)
        else:
            raise ValueError("unknown command")
    except Exception as exc:  # noqa: BLE001
        state["ok"] = False
        state["exit_code"] = 1
        state["errors"] = state.get("errors", []) + [
            {"code": type(exc).__name__, "message": str(exc)[:500]}
        ]
        logs.append("[error] " + traceback.format_exc())
        rc = 1
    if "elapsed_s" not in state:
        state["elapsed_s"] = round(time.perf_counter() - start, 2)
    state.setdefault("exit_code", 0 if state.get("ok") else rc)
    # For successful/no-op commands, keep rc from command.
    if state.get("ok") and rc == 0:
        state["exit_code"] = 0
    summary = make_summary(state)
    state["summary"] = summary
    try:
        write_state(run_id, state, logs)
    except Exception as exc:  # logging must not hide the result; report compactly.
        summary["ok"] = False
        summary["errs"] = list(summary.get("errs", [])) + ["log_write_failed"]
        print("[run.py] could not write log: " + str(exc), file=sys.stderr)
    if getattr(args, "verbose", False) and logs and not state.get("summary_printed_logs"):
        # cmd_convert already printed verbose logs and cleared the list.
        # For other commands print recorded log lines here.
        text = "\n".join(logs)
        if text:
            print(text)
    if getattr(args, "show", 0):
        # --show is an explicit expansion request, not the default quiet path.
        print(json.dumps(summary, ensure_ascii=False, separators=(",", ":")))
    else:
        print(compact_summary(summary))
    return rc if rc else (0 if state.get("ok") else 2)


if __name__ == "__main__":
    raise SystemExit(main())
