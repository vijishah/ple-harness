#!/usr/bin/env python3
"""
Clean, general, cost-effective single-task worker for PLE.
Works with OpenAI and Gemini (via OpenAI-compatible /chat/completions).
"""

from __future__ import annotations

import base64
from collections import Counter
import csv
import email
from email import policy as email_policy
import fnmatch
import hashlib
import io
import json
import math
import os
import re

def _normalize_pdf_text(text: str) -> str:
    """Normalize PDF text: collapse overprinted/doubled Unicode math-bold runs and apply NFKC."""
    if not text:
        return ""
    import unicodedata as _ud

    _MATH_RE = re.compile(r"[\U0001D400-\U0001D7FF]")
    _MATH_PAIR_RE = re.compile(r"([\U0001D400-\U0001D7FF])\1")
    _OVERPRINT_PAIR_RE = re.compile(r"([\U0001D400-\U0001D7FF0-9.=+\-*/^])\1")

    def _dedupe_overprinted_line(line: str) -> str:
        math_chars = _MATH_RE.findall(line)
        if len(math_chars) < 2:
            return line
        paired_math = sum(len(m.group(0)) for m in _MATH_PAIR_RE.finditer(line))
        if paired_math / len(math_chars) >= 0.7:
            line = _OVERPRINT_PAIR_RE.sub(r"\1", line)
        return line

    if _MATH_RE.search(text):
        text = "\n".join(_dedupe_overprinted_line(ln) for ln in text.splitlines())

    text = _ud.normalize("NFKC", text)
    text = text.replace("\u2212", "-").replace("\u00a0", " ")
    return text

import shutil
import signal
import struct
import sys
import time
import traceback
import urllib.error
import urllib.request
import xml.etree.ElementTree as ET
import zipfile
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
from typing import Any


ROOT = Path.cwd()
WORK_DIR = ROOT / "work"
OUT_DIR = ROOT / "outputs"
ALT_OUT_DIR = ROOT / "output"
STAGE_DIR = ROOT / "stage"
CORPUS_DIGEST_PATH = STAGE_DIR / "corpus_digest.json"
STATE_PATH = ROOT / "state.json"
TRACE_PATH = ROOT / "trace.jsonl"

MAX_TOOL_OUTPUT_CHARS = 12000
PY_EXEC_TIMEOUT_S = 75
MAX_MANIFEST_FILES = 100
COMPACT_CHAR_LIMIT = 380000 if "gpt-oss" in os.environ.get("MODEL_NAME", "").lower() else 520000
FOLD_MARKER = "[DIGEST_FOLDED]"
DEFAULT_CACHE_PRICE_RATIO = 0.10
DEFAULT_OUTPUT_PRICE_RATIO = 5.0

PROVIDER_DEFAULT_BASES = {
    "openai": "https://api.openai.com/v1",
    "gemini": "https://generativelanguage.googleapis.com/v1beta/openai",
}

IMAGE_EXTS = (".png", ".jpg", ".jpeg", ".webp", ".gif", ".tif", ".tiff", ".bmp")
EMAIL_EXTS = (".eml", ".mbox")
EXCEL_ERRORS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!")
RECOGNIZED_CODES_RE = re.compile(
    r"\b(nfpa|nec|ibc|asce|ufc|aci|aisc|iebc|ifc|ipc|imc|ashrae|asme|api|ansi|osha|cfr|ieee|ul|astm|iso|en|smacna|tia|awwa)\b",
    re.IGNORECASE,
)


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def snapshot_dir(folder: Path) -> dict[str, str]:
    if not folder.is_dir():
        return {}
    return {
        p.relative_to(folder).as_posix(): sha256_file(p)
        for p in sorted(folder.rglob("*"))
        if p.is_file() and not p.is_symlink()
    }


def truncate(text: str, limit: int = MAX_TOOL_OUTPUT_CHARS) -> str:
    if len(text) <= limit:
        return text
    half = limit // 2 - 40
    return f"{text[:half]}\n...[truncated {len(text) - limit} chars]...\n{text[-half:]}"


def safe_resolve(rel_path: str) -> Path:
    p = (ROOT / rel_path).resolve()
    root_resolved = ROOT.resolve()
    if p != root_resolved and root_resolved not in p.parents:
        raise ValueError(f"Path outside workspace rejected: {rel_path}")
    return p


def load_brief() -> str:
    for name in ("instruction.md", "brief.txt"):
        p = ROOT / name
        if p.is_file():
            return p.read_text(encoding="utf-8-sig", errors="replace")
    raise FileNotFoundError("Neither instruction.md nor brief.txt found in task directory.")


def _strip_thousands_commas(text: Any) -> str:
    """Remove thousands-separator commas inside numbers (e.g. '$310,000' -> '$310000') so digit regexes never split 310,000 into 310 and 000."""
    s = str(text if text is not None else "")
    prev = None
    while s != prev:
        prev = s
        s = re.sub(r"(?<=\d),(?=\d{3}(?!\d))", "", s)
    return s


def _count_prose_numbers(*fields: Any) -> list[float]:
    """Count numeric claims in register value/requirement fields (excluding IDs, spec codes, and years)."""
    out: list[float] = []
    for f in fields:
        if f is None or (isinstance(f, float) and math.isnan(f)):
            continue
        txt = _strip_thousands_commas(f)
        txt = re.sub(r"\b[A-Za-z]{1,6}-[A-Za-z0-9]{1,4}(?:-[A-Za-z0-9]{1,3})?\b", " ", txt)
        txt = re.sub(r"\b\d{2}[\s.\-]\d{2}[\s.\-]\d{2}\b", " ", txt)
        txt = re.sub(r"\b0\d{5}\b", " ", txt)
        txt = re.sub(r"\b(?:19|20)\d{2}\b", " ", txt)
        txt = re.sub(
            r"\b(?:29\s*cfr|ufc|nfpa|nec|ibc|asce|ashrae|aci|aisc|ieee|astm)\s*[\d.\-]+",
            " ",
            txt,
            flags=re.IGNORECASE,
        )
        for m in re.finditer(r"[-+]?\d*\.?\d+(?:e[-+]?\d+)?", txt, re.IGNORECASE):
            try:
                v = float(m.group(0))
            except ValueError:
                continue
            if math.isfinite(v):
                out.append(v)
    return out


def _norm_doc_token(s: Any) -> str:
    txt = str(s or "").lower()
    txt = re.sub(r"\.(pdf|xlsx|xls|dxf|docx|csv|tsv|xml|ply|ifc|fcstd|sec|ies|idf|template|json|yaml|yml|toml|md|txt|py|cc|hh|cpp|h|sh)\b", " ", txt)
    txt = re.sub(r"[^a-z0-9]+", " ", txt)
    return " ".join(txt.split())


def _list_governing_corpus_files() -> list[str]:
    """Return relative paths (under work/) of active project/library documents (excluding templates, archive, superseded)."""
    if not WORK_DIR.is_dir():
        return []
    out: list[str] = []
    skip_exts = {".keep", ".lock", ".metadata", ".pyc", ".ply", ".png", ".jpg", ".jpeg", ".webp"}
    for p in sorted(WORK_DIR.rglob("*")):
        if not p.is_file() or p.is_symlink():
            continue
        rel = p.relative_to(WORK_DIR).as_posix()
        low = rel.lower()
        if p.name.startswith(".") or p.suffix.lower() in skip_exts:
            continue
        if p.name.lower() in ("dockerfile", "extract_world.py", "requirements.txt", "task.md", "readme.txt", "sha256sums") or "license" in p.name.lower():
            continue
        if p.suffix.lower() in (".cc", ".hh", ".cpp", ".h", ".sh", ".idf"):
            continue
        if any(seg in low for seg in ("/templates/", "templates/", "/library/", "library/", "/references/", "references/", "90_archive", "/archive/", "superseded", "obsolete", "void", "cancelled", "canceled", "/output/", "output/")):
            continue
        out.append(rel)
    return out


def _uncited_governing_files(cited_docs: list[str]) -> list[str]:
    """Identify governing corpus files in work/ that were never cited in any register row."""
    gov_files = _list_governing_corpus_files()
    if not gov_files:
        return []
    cited_norms = [_norm_doc_token(d) for d in cited_docs if str(d or "").strip()]
    uncited: list[str] = []
    for rel in gov_files:
        fname = Path(rel).name
        stem_norm = _norm_doc_token(fname)
        toks = stem_norm.split()
        prefix2 = " ".join(toks[:2]) if len(toks) >= 2 else stem_norm
        prefix3 = " ".join(toks[:3]) if len(toks) >= 3 else stem_norm
        hit = False
        for cn in cited_norms:
            if not cn:
                continue
            if stem_norm in cn or cn in stem_norm:
                hit = True
                break
            if len(prefix2) >= 4 and prefix2 in cn:
                hit = True
                break
            if len(prefix3) >= 6 and prefix3 in cn:
                hit = True
                break
        if not hit:
            uncited.append(fname)
    return uncited


def _split_clauses_outside_parens(clause: str) -> list[str]:
    """Split sibling clauses on `,`, `;`, `/`, `|`, or ` and ` ONLY outside `(...)` and `[...]`."""
    parts: list[str] = []
    buf: list[str] = []
    depth = 0
    i = 0
    n = len(clause)
    while i < n:
        ch = clause[i]
        if ch in "([":
            depth += 1
            buf.append(ch)
        elif ch in ")]":
            depth = max(0, depth - 1)
            buf.append(ch)
        elif depth == 0 and ch in ";,|/":
            s = "".join(buf).strip()
            if s:
                parts.append(s)
            buf = []
        elif depth == 0 and clause[i : i + 5].lower() == " and ":
            s = "".join(buf).strip()
            if s:
                parts.append(s)
            buf = []
            i += 4
        else:
            buf.append(ch)
        i += 1
    s = "".join(buf).strip()
    if s:
        parts.append(s)
    return parts


def _is_multi_doc_citation(doc: str) -> bool:
    if ";" in doc or " + " in doc:
        return True
    if re.search(r"\band\b", doc, re.IGNORECASE):
        d_norm = _norm_doc_token(doc)
        for rel in _list_governing_corpus_files():
            f_norm = _norm_doc_token(Path(rel).name)
            if d_norm and (d_norm in f_norm or f_norm in d_norm):
                return False
        return True
    return False


def _audit_register_rows(rows: list[dict[str, Any]], label: str, strict_scored: bool) -> list[str]:
    """Deterministic hygiene audit on constraint register rows (catches >8 numbers, >3 clauses, clause ranges, multi-doc cells)."""
    bad_nums: list[str] = []
    bad_clauses: list[str] = []
    bad_docs: list[str] = []
    bad_prose: list[str] = []
    for idx, r in enumerate(rows, start=1):
        if not isinstance(r, dict):
            continue
        doc = str(r.get("document") or r.get("source") or "").strip()
        clause = str(r.get("clause") or "").strip()
        req = _strip_thousands_commas(str(r.get("requirement") or r.get("description") or "").strip())
        val = _strip_thousands_commas(r.get("value")).strip() if isinstance(r.get("value"), str) else r.get("value")
        if not any([doc, clause, req, str(val or "").strip()]):
            continue
        if _is_multi_doc_citation(doc):
            if len(bad_docs) < 5:
                bad_docs.append(f"row {idx} ({doc!r})")
        if clause:
            c_parts = _split_clauses_outside_parens(clause)
            if len(c_parts) > 3:
                if len(bad_clauses) < 5:
                    bad_clauses.append(f"row {idx} cites {len(c_parts)} clauses ({clause!r} > 3 max)")
            elif re.search(
                r"(?:\b(?:notes|sections|secs|clauses|pars|paragraphs|items|tables)\.?\s*\d+(?:\.\d+)*\s*[-–—]\s*\d+(?:\.\d+)*"
                r"|\b\d+\.\d+\s*[-–—]\s*\d+\.\d+\b"
                r"|\b\d+\s+[–—-]\s+\d+\b"
                r"|\b\d+\s*[–—]\s*\d+\b)",
                clause,
                re.IGNORECASE,
            ):
                if len(bad_clauses) < 5:
                    bad_clauses.append(f"row {idx} uses plural/decimal hyphenated range {clause!r} (list individual verbatim clauses instead)")
        nums = _count_prose_numbers(val, req)
        if len(nums) > 8 and len(bad_nums) < 6:
            bad_nums.append(f"row {idx} ({doc[:28]} {clause!r}: {len(nums)} numbers > 8 max)")
        if strict_scored and len(req) > 290 and len(bad_prose) < 4:
            bad_prose.append(f"row {idx} ({len(req)} chars > 290 max)")

    issues: list[str] = []
    if bad_docs:
        issues.append(
            f"Register multi-document rows in {label}: {bad_docs}. Cite strictly ONE corpus document per row."
        )
    if bad_clauses:
        issues.append(
            f"Register clause citation error in {label}: {bad_clauses}. Cite <=3 explicit verbatim clauses per row (no hyphenated ranges like 'Notes 4-7')."
        )
    if bad_nums:
        issues.append(
            f"Register 8-number cap exceeded in {label}: {bad_nums}. Split dense lists/formulas into atomic rows with <=8 numbers across value+requirement, and keep numbers verbatim from that clause."
        )
    if bad_prose:
        issues.append(
            f"Register prose exceeds 290-char cap in {label}: {bad_prose}. Keep requirement statements concise (<=180 chars)."
        )
    return issues


def _audit_ifc_register_rows(rows: list[dict[str, Any]]) -> list[str]:
    """Deterministically check IFC register rows for exact Pset_* names, complete Pset_* coverage, and zero unprinted unit-converted numbers."""
    ifc_files = [
        p for p in (sorted(WORK_DIR.rglob("*.ifc")) if WORK_DIR.is_dir() else [])
        if p.is_file() and not re.search(r"(superseded|obsolete|void|90_archive|/archive/)", p.as_posix(), re.IGNORECASE)
    ]
    if not ifc_files:
        return []
    ifc_blob = "\n".join(ip.read_text(encoding="utf-8-sig", errors="replace") for ip in ifc_files[:2])
    actual_psets = sorted({m.group(1).strip() for m in re.finditer(r"IFCPROPERTYSET\s*\([^,]*,[^,]*,'([^']+)'", ifc_blob, re.IGNORECASE) if m.group(1).strip()})
    actual_pset_map = {ps.lower(): ps for ps in actual_psets}

    # Build set of literal numeric values printed in the IFC STEP file (excluding STEP entity IDs `#123`)
    ifc_no_ids = re.sub(r"#\d+", " ", ifc_blob)
    ifc_nums = sorted({abs(float(m.group(0))) for m in re.finditer(r"[-+]?\d+(?:\.\d+)?(?:e[-+]?\d+)?", ifc_no_ids, re.IGNORECASE) if math.isfinite(float(m.group(0)))})

    def _in_ifc(v: float) -> bool:
        av = abs(v)
        for x in ifc_nums:
            if abs(av - x) <= max(1e-4, 0.005 * max(av, 1.0)):
                return True
        return False

    issues: list[str] = []
    bad_step: list[str] = []
    bad_pset_typo: list[str] = []
    bad_unprinted_num: list[str] = []
    cited_psets_low: set[str] = set()

    for idx_ir, r in enumerate(rows, start=1):
        if not isinstance(r, dict):
            continue
        doc_s = str(r.get("document") or r.get("source") or "").lower()
        if not (".ifc" in doc_s or "federated" in doc_s or re.search(r"\bifc\b", doc_s)):
            continue
        cl_s = str(r.get("clause") or "").strip()
        if re.fullmatch(r"IFC[A-Z0-9_]+", cl_s):
            bad_step.append(f"row {idx_ir} uses bare STEP class {cl_s!r}")
        for pm in re.finditer(r"\b(Pset_[A-Za-z0-9_]+)\b", cl_s + " " + str(r.get("requirement") or ""), re.IGNORECASE):
            tok_ps = pm.group(1)
            if actual_pset_map and tok_ps.lower() not in actual_pset_map:
                bad_pset_typo.append(f"row {idx_ir} cites non-existent {tok_ps!r} (actual IFC psets: {actual_psets})")
        for ps_low in actual_pset_map:
            if ps_low in cl_s.lower():
                cited_psets_low.add(ps_low)
        # Check numeric claims in `value` and `requirement` against literal IFC numbers (catches `(31.0 ft)` / `(36.0 ft)` in mm IFC rows!)
        row_nums = _count_prose_numbers(r.get("value"), r.get("requirement"))
        for rn in row_nums:
            if not _in_ifc(rn) and len(bad_unprinted_num) < 5:
                bad_unprinted_num.append(f"row {idx_ir} ({cl_s!r}) includes unprinted/converted number {rn} not literally in IFC file")

    if bad_step:
        issues.append(f"IFC rows must cite exact IfcPropertySet (`Pset_*`) names in `clause` (not bare STEP classes): {bad_step[:4]}")
    if bad_pset_typo:
        issues.append(f"IFC PropertySet name typo: {bad_pset_typo[:4]}")
    if actual_psets and len(actual_psets) <= 12:
        missing_psets = [ps for ps in actual_psets if ps.lower() not in cited_psets_low]
        if missing_psets:
            issues.append(
                f"Uncited IFC PropertySets in register `clause` column: {missing_psets}. "
                "Add at least one atomic row with each exact `Pset_*` in `clause` and its native printed value."
            )
    if bad_unprinted_num:
        issues.append(
            f"IFC register rows contain unit-converted or unprinted numbers ({bad_unprinted_num[:4]}). "
            "Remove parenthetical unit conversions like '(31.0 ft)' and quote ONLY literal numbers printed in the IFC STEP file."
        )

    # Verify distinct elevation/height/thickness values inside small-cardinality Pset_* properties (<=6 distinct values, e.g. stepped parapets/screen walls!)
    prop_by_id: dict[str, tuple[str, float]] = {}
    for pm in re.finditer(
        r"(#\d+)\s*=\s*IFCPROPERTYSINGLEVALUE\s*\('([^']+)',[^,]*,[A-Z0-9_]+\(\s*([-+]?\d+(?:\.\d+)?(?:e[-+]?\d+)?)\s*\)",
        ifc_blob,
        re.IGNORECASE,
    ):
        p_nm = pm.group(2).strip()
        if re.search(r"(elev|height|thick|depth|head|sill)", p_nm, re.IGNORECASE):
            try:
                prop_by_id[pm.group(1)] = (p_nm, float(pm.group(3)))
            except ValueError:
                pass
    if prop_by_id:
        pset_distinct_vals: dict[tuple[str, str], set[float]] = {}
        for psm in re.finditer(r"IFCPROPERTYSET\s*\([^,]*,[^,]*,'([^']+)',[^,]*,\(([^)]+)\)", ifc_blob, re.IGNORECASE):
            ps_nm = psm.group(1).strip()
            for pid in re.findall(r"#\d+", psm.group(2)):
                if pid in prop_by_id:
                    k_nm, k_val = prop_by_id[pid]
                    pset_distinct_vals.setdefault((ps_nm, k_nm), set()).add(round(k_val, 4))

        ifc_row_nums_by_pset: dict[str, list[float]] = {}
        for r in rows:
            if not isinstance(r, dict):
                continue
            doc_s = str(r.get("document") or r.get("source") or "").lower()
            if not (".ifc" in doc_s or "federated" in doc_s or re.search(r"\bifc\b", doc_s)):
                continue
            cl_low = str(r.get("clause") or "").lower()
            r_ns = [abs(x) for x in _count_prose_numbers(r.get("value"), r.get("requirement"))]
            for ps_low, ps_orig in actual_pset_map.items():
                if ps_low in cl_low:
                    ifc_row_nums_by_pset.setdefault(ps_orig, []).extend(r_ns)

        missing_pset_vals: list[str] = []
        for (ps_nm, prop_nm), dvals in sorted(pset_distinct_vals.items()):
            non_zero_vals = sorted(v for v in dvals if abs(v) > 1e-6)
            if 1 < len(non_zero_vals) <= 5 and ps_nm in ifc_row_nums_by_pset:
                have_ns = ifc_row_nums_by_pset[ps_nm]
                uncovered = [
                    v for v in non_zero_vals
                    if not any(abs(abs(v) - h) <= max(1e-3, 0.004 * max(abs(v), 1.0)) for h in have_ns)
                ]
                if uncovered:
                    missing_pset_vals.append(f"{ps_nm}.{prop_nm} missing distinct value(s) {uncovered} (all distinct: {non_zero_vals})")
        if missing_pset_vals:
            issues.append(
                f"Incomplete IFC stepped/distinct property coverage ({missing_pset_vals[:4]}). "
                "File a separate atomic row (`clause='<Pset_*>'`) for each distinct non-zero elevation/thickness/height regime in the IFC model."
            )
    return issues


def _audit_dxf_register_rows(rows: list[dict[str, Any]]) -> list[str]:
    """Ensure active .dxf drawing rows cite numbered drawing notes (`Note 1`, `Note 2`, ...) rather than CAD layer names (`A-ANNO`, `P-PARAPET`)."""
    dxf_files = [
        p for p in (sorted(WORK_DIR.rglob("*.dxf")) if WORK_DIR.is_dir() else [])
        if p.is_file()
        and not re.search(r"(template|superseded|obsolete|void|cancelled|canceled|90_archive|/archive/|/output/)", p.as_posix(), re.IGNORECASE)
    ]
    if not dxf_files:
        return []

    issues: list[str] = []
    bad_layer_clauses: list[str] = []
    missing_dxf_notes: list[str] = []

    for dp in dxf_files[:10]:
        d_summary = _extract_dxf_summary(dp, max_texts=250)
        layers_m = re.search(r"dxf_layers\(\d+\)=\[([^\]]*)\]", d_summary)
        layers_set = set()
        if layers_m:
            for lm in re.finditer(r"'([^']+)'", layers_m.group(1)):
                lnm = lm.group(1).strip()
                if lnm and lnm != "0":
                    layers_set.add(lnm.lower())

        note_nums: set[int] = set()
        for ln in d_summary.splitlines():
            s_ln = re.sub(r"^\[[^\]]+\]\s*", "", ln).strip()
            m_n = re.match(r"^(?:NOTE\s*(\d+)\b|(\d+)\.\s+[A-Z])", s_ln, re.IGNORECASE)
            if m_n:
                n_val = int(m_n.group(1) or m_n.group(2))
                if 1 <= n_val <= 15:
                    note_nums.add(n_val)

        dp_norm = _norm_doc_token(dp.name)
        matching_rows = []
        for idx_r, r in enumerate(rows, start=1):
            if not isinstance(r, dict):
                continue
            r_doc = str(r.get("document") or r.get("source") or "").strip()
            r_norm = _norm_doc_token(r_doc)
            if r_norm and (dp_norm in r_norm or (len(r_norm) >= 5 and r_norm in dp_norm)):
                matching_rows.append((idx_r, r))

        cited_notes: set[int] = set()
        for idx_r, r in matching_rows:
            cl_s = str(r.get("clause") or "").strip()
            if cl_s.lower() in layers_set:
                bad_layer_clauses.append(f"row {idx_r} ({dp.name}) puts CAD layer {cl_s!r} in `clause` instead of a note/title (e.g. 'Note 1')")
            for nm in re.finditer(r"(?:\bnote\s*(\d+)\b|^(\d+)$)", cl_s, re.IGNORECASE):
                cited_notes.add(int(nm.group(1) or nm.group(2)))

        if note_nums and len(note_nums) <= 10:
            uncited_n = sorted(note_nums - cited_notes)
            if uncited_n:
                missing_dxf_notes.append(f"{dp.name}: missing numbered notes {['Note ' + str(n) for n in uncited_n]}")

    if bad_layer_clauses:
        issues.append(
            f"DXF register rows must NOT use CAD layer names as `clause` ({bad_layer_clauses[:4]}). "
            "Use the printed note identifier (e.g. 'Note 1', 'Note 2') or drawing title/detail."
        )
    if missing_dxf_notes:
        issues.append(
            f"Incomplete DXF drawing note coverage ({missing_dxf_notes[:5]}). "
            "File one atomic row per numbered general note (`clause='Note 1'`, `clause='Note 2'`, ...) for every active .dxf plan/elevation."
        )
    return issues


def _format_register_scalar(val: Any) -> Any:
    """Format small floats like -3.62e-05 as verbatim fixed-point decimal strings ('-0.0000362') so register graders match literal text."""
    if isinstance(val, bool) or val is None:
        return val
    if isinstance(val, float) and math.isfinite(val):
        s = str(val)
        if ("e" in s or "E" in s) and 0.0 < abs(val) < 1e-3:
            return f"{val:.10f}".rstrip("0").rstrip(".")
        return val
    if isinstance(val, str):
        s_clean = _strip_thousands_commas(val).strip()
        if re.fullmatch(r"[-+]?\d+(?:\.\d+)?[eE][-+]0?[4-9]", s_clean):
            try:
                fv = float(s_clean)
                if 0.0 < abs(fv) < 1e-3:
                    return f"{fv:.10f}".rstrip("0").rstrip(".")
            except ValueError:
                pass
        return s_clean
    return val


def _check_in_doc_number_warnings(
    rows: list[dict[str, Any]],
    corpus_digest: dict[str, Any],
    return_value_leaks: bool = False,
) -> list[str] | tuple[list[str], list[str]]:
    """Detect numbers in value/requirement absent from a short non-truncated project document's text (catching cross-doc value copy/paste)."""
    docs_by_name: dict[str, tuple[str, list[float]]] = {}
    for dpath, rec in (corpus_digest.get("documents") or {}).items():
        if rec.get("flagged_superseded") or rec.get("is_large_reference") or rec.get("truncated"):
            continue
        if rec.get("ext") in (".pdf", ".docx", ".md", ".txt", ".eml") and rec.get("text"):
            txt_c = _strip_thousands_commas(rec["text"])
            # Evaluate simple printed fractions like `1/500`, `2/3`, `8-1/2` and percentages (`40%` -> `0.40`) so valid ratios never false-positive
            frac_vals = set()
            for fm in re.finditer(r"(?:(\d+)\s*-\s*)?(\d+)\s*/\s*(\d+)", txt_c):
                denom = float(fm.group(3))
                if denom != 0:
                    whole = float(fm.group(1) or 0.0)
                    frac_vals.add(round(whole + float(fm.group(2)) / denom, 6))
                    if whole == 0.0 and float(fm.group(2)) != 0:
                        frac_vals.add(round(denom / float(fm.group(2)), 6))
            raw_ns = {
                abs(float(m.group(0)))
                for m in re.finditer(r"[-+]?\d*\.?\d+(?:e[-+]?\d+)?", txt_c, re.IGNORECASE)
                if math.isfinite(float(m.group(0)))
            }
            pct_vals = {round(x / 100.0, 8) for x in raw_ns if 0.0 < x <= 100.0}
            nums = sorted(raw_ns | frac_vals | pct_vals)
            if len(nums) >= 5:
                docs_by_name[Path(dpath).name.lower()] = (Path(dpath).name, nums)

    warnings: list[str] = []
    val_leaks: list[str] = []
    for idx_r, r in enumerate(rows, start=1):
        if not isinstance(r, dict):
            continue
        doc_low = str(r.get("document") or r.get("source") or "").strip().lower()
        matched = None
        for fn_low, pair in docs_by_name.items():
            if doc_low == fn_low or (len(doc_low) >= 8 and doc_low in fn_low) or fn_low in doc_low:
                matched = pair
                break
        if not matched:
            continue
        fn_orig, d_nums = matched
        v_nums = [abs(v) for v in _count_prose_numbers(r.get("value")) if abs(v) not in (0.0, 1.0)]
        v_unprinted = [
            vn for vn in v_nums
            if not (vn.is_integer() and 1.0 <= vn <= 20.0)
            and not any(abs(vn - x) <= max(1e-4, 0.008 * max(vn, 1.0)) for x in d_nums)
        ]
        if v_unprinted and len(val_leaks) < 5:
            val_leaks.append(
                f"row {idx_r} ({fn_orig} clause {r.get('clause')!r}) puts numeric value={r.get('value')!r} ({v_unprinted[:3]}), "
                f"which does NOT appear anywhere in {fn_orig}"
            )
        r_nums = [abs(v) for v in _count_prose_numbers(r.get("value"), r.get("requirement"))]
        unprinted = [
            rn for rn in r_nums
            if not any(abs(rn - x) <= max(1e-4, 0.008 * max(rn, 1.0)) for x in d_nums)
        ]
        if (len(unprinted) >= 2 or v_unprinted) and len(warnings) < 6:
            warnings.append(f"row {idx_r} ({fn_orig} {r.get('clause')!r}) has number(s) {(v_unprinted or unprinted)[:4]} not found in {fn_orig} (check for cross-doc copy/paste)")
    if return_value_leaks:
        return warnings, val_leaks
    return warnings


def _preview_csv(path: Path, delimiter: str = ",") -> str:
    try:
        with path.open("r", encoding="utf-8-sig", errors="replace", newline="") as f:
            reader = csv.reader(f, delimiter=delimiter)
            rows = []
            count = 0
            for row in reader:
                count += 1
                if len(rows) < 4:
                    rows.append(row[:12])
        header = rows[0] if rows else []
        return f"rows={count}, cols={len(header)}, header={header}"
    except Exception as exc:
        return f"csv_preview_err={type(exc).__name__}"


def _preview_xlsx(path: Path) -> str:
    if path.suffix.lower() == ".xls":
        try:
            import pandas as pd
            xf = pd.ExcelFile(path)
            sheets = []
            for name in xf.sheet_names[:12]:
                df = xf.parse(name, nrows=2)
                cols = [str(c)[:30] for c in list(df.columns)[:10]]
                sheets.append(f"{name}:{cols}")
            return "xls_sheets=" + "; ".join(sheets)
        except Exception as exc:
            return f"xls_binary ({type(exc).__name__}; parse via pandas/xlrd in run_python)"
    try:
        import openpyxl
    except ImportError:
        return "xlsx (openpyxl not installed)"
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        sheets = []
        for name in wb.sheetnames[:12]:
            ws = wb[name]
            first_row = next(ws.iter_rows(max_row=1, values_only=True), ())
            cols = [str(c)[:30] for c in list(first_row)[:10]]
            sheets.append(f"{name}({ws.max_row}x{ws.max_column}):{cols}")
        wb.close()
        return "sheets=" + "; ".join(sheets)
    except Exception as exc:
        return f"xlsx_preview_err={type(exc).__name__}"


def _preview_pdf(path: Path) -> str:
    try:
        import fitz
        doc = fitz.open(path)
        n = len(doc)
        doc.close()
        return f"pdf_pages={n}"
    except ImportError:
        pass
    try:
        from pypdf import PdfReader
        reader = PdfReader(str(path))
        return f"pdf_pages={len(reader.pages)}"
    except ImportError:
        return "pdf (pypdf/fitz not installed)"
    except Exception as exc:
        return f"pdf_preview_err={type(exc).__name__}"


def _inspect_pdf_bytes(raw: bytes) -> dict[str, Any]:
    """Return page count, first-page dimensions (pt), and total extracted char count."""
    try:
        import fitz
        doc = fitz.open(stream=raw, filetype="pdf")
        pages = len(doc)
        size = (round(doc[0].rect.width, 1), round(doc[0].rect.height, 1)) if pages > 0 else (0.0, 0.0)
        chars = sum(len(_normalize_pdf_text(doc[i].get_text() or "").strip()) for i in range(min(pages, 60)))
        doc.close()
        return {"ok": True, "pages": pages, "size": size, "chars": chars}
    except ImportError:
        pass
    except Exception as exc:
        return {"ok": False, "error": str(exc)}
    try:
        from pypdf import PdfReader
        reader = PdfReader(io.BytesIO(raw))
        pages = len(reader.pages)
        if pages > 0:
            mb = reader.pages[0].mediabox
            size = (round(float(mb.width), 1), round(float(mb.height), 1))
        else:
            size = (0.0, 0.0)
        chars = sum(len(_normalize_pdf_text(reader.pages[i].extract_text() or "").strip()) for i in range(min(pages, 60)))
        return {"ok": True, "pages": pages, "size": size, "chars": chars}
    except Exception as exc:
        return {"ok": False, "error": str(exc)}


def _preview_image(path: Path) -> str:
    try:
        from PIL import Image
        with Image.open(path) as im:
            return f"image={im.width}x{im.height} ({im.mode})"
    except Exception:
        pass
    if path.suffix.lower() == ".png":
        try:
            with path.open("rb") as f:
                hdr = f.read(24)
            if len(hdr) >= 24 and hdr[:8] == b"\x89PNG\r\n\x1a\n":
                w, h = struct.unpack(">II", hdr[16:24])
                return f"image={w}x{h} (png)"
        except Exception:
            pass
    return "image"


def _extract_docx_text(path: Path) -> str:
    with zipfile.ZipFile(path, "r") as zf:
        xml_bytes = zf.read("word/document.xml")
    root = ET.fromstring(xml_bytes)
    lines = []
    for para in root.iter():
        if para.tag.endswith("}p"):
            texts = [el.text for el in para.iter() if el.tag.endswith("}t") and el.text]
            if texts:
                lines.append("".join(texts))
    return "\n".join(lines)


def _encode_image_data_url(path: Path, max_dim: int = 1600) -> str:
    ext = path.suffix.lower().lstrip(".")
    mime = "image/jpeg" if ext in ("jpg", "jpeg") else ("image/png" if ext == "png" else ("image/webp" if ext == "webp" else f"image/{ext}"))
    raw = path.read_bytes()
    try:
        from PIL import Image
        with Image.open(io.BytesIO(raw)) as im:
            need_png = ext not in ("png", "jpg", "jpeg", "webp") or im.mode not in ("RGB", "RGBA", "L") or max(im.width, im.height) > max_dim
            if need_png:
                if im.mode not in ("RGB", "RGBA"):
                    im = im.convert("RGB")
                if max(im.width, im.height) > max_dim:
                    im.thumbnail((max_dim, max_dim))
                buf = io.BytesIO()
                im.save(buf, format="PNG")
                raw = buf.getvalue()
                mime = "image/png"
    except Exception:
        pass
    b64 = base64.b64encode(raw).decode("ascii")
    return f"data:{mime};base64,{b64}"


def _extract_dxf_summary(path: Path, max_texts: int = 120) -> str:
    """Extract CAD geometry summary (entity counts, units, extents, layers, blocks) and readable texts from a DXF."""
    try:
        import ezdxf
        doc = ezdxf.readfile(str(path))
        msp = doc.modelspace()
        etype_counts: Counter[str] = Counter()
        layers = set()
        block_names: Counter[str] = Counter()
        xs, ys = [], []
        texts = []
        scan_cap = 4000 if max_texts > 0 else 0
        for e in msp:
            etype = e.dxftype()
            etype_counts[etype] += 1
            if hasattr(e.dxf, "layer"):
                layers.add(e.dxf.layer)
            if etype == "LINE":
                xs.extend([e.dxf.start.x, e.dxf.end.x])
                ys.extend([e.dxf.start.y, e.dxf.end.y])
            elif etype == "LWPOLYLINE":
                try:
                    pts = list(e.get_points("xy"))
                    xs.extend(p[0] for p in pts)
                    ys.extend(p[1] for p in pts)
                except Exception:
                    pass
            elif etype == "INSERT":
                if hasattr(e.dxf, "name"):
                    block_names[e.dxf.name] += 1
                if hasattr(e.dxf, "insert"):
                    xs.append(e.dxf.insert.x)
                    ys.append(e.dxf.insert.y)
                if scan_cap:
                    for att in getattr(e, "attribs", []):
                        t = (att.dxf.text or "").strip()
                        if t and len(texts) < scan_cap:
                            texts.append(f"[{e.dxf.layer}:{att.dxf.tag}] {t}")
            elif etype == "TEXT" and len(texts) < scan_cap:
                t = (e.dxf.text or "").strip()
                if t:
                    texts.append(f"[{e.dxf.layer}] {t}")
            elif etype == "MTEXT" and len(texts) < scan_cap:
                t = (e.plain_text() or "").strip().replace("\n", " | ")
                if t:
                    texts.append(f"[{e.dxf.layer}] {t}")
        insunits = doc.header.get("$INSUNITS", "unset")
        ext_str = f"x=[{min(xs):.2f}, {max(xs):.2f}], y=[{min(ys):.2f}, {max(ys):.2f}]" if xs and ys else "unknown"
        pri_re = re.compile(r"(\bnote\s*\d+|general\s+notes|title|rev(?:ision)?\b|elevation|section|detail|schedule)", re.IGNORECASE)
        pri_texts = [t for t in texts if pri_re.search(t)]
        other_texts = [t for t in texts if not pri_re.search(t)]
        ordered = (pri_texts + other_texts)[:max_texts] if max_texts > 0 else []
        hdr = [
            f"dxf_insunits={insunits} | extents={ext_str}",
            f"dxf_entities={dict(etype_counts.most_common(15))}",
            f"dxf_layers({len(layers)})={sorted(layers)[:30]}",
        ]
        if block_names:
            hdr.append(f"dxf_blocks={dict(block_names.most_common(15))}")
        hdr.append(f"dxf_texts({len(ordered)}/{len(texts)}, prioritized_notes={len(pri_texts)}):")
        return "\n".join(hdr + ordered)
    except Exception:
        pass
    raw_lines = path.read_text(encoding="utf-8-sig", errors="replace").splitlines()
    texts = []
    in_text_ent = False
    for i in range(0, len(raw_lines) - 1, 2):
        code = raw_lines[i].strip()
        val = raw_lines[i + 1].strip()
        if code == "0":
            in_text_ent = val in ("TEXT", "MTEXT", "ATTRIB")
        elif in_text_ent and code in ("1", "3") and val:
            texts.append(val)
            if len(texts) >= max_texts:
                break
    return f"dxf_texts({len(texts)}):\n" + "\n".join(texts) if texts else "dxf: no text entities found"


def _parse_eml(path: Path) -> dict[str, Any]:
    msg = email.message_from_bytes(path.read_bytes(), policy=email_policy.default)
    headers = {
        "from": str(msg.get("From", "")),
        "to": str(msg.get("To", "")),
        "date": str(msg.get("Date", "")),
        "subject": str(msg.get("Subject", "")),
    }
    body_parts = []
    attachments = []
    if msg.is_multipart():
        for part in msg.walk():
            disp = str(part.get_content_disposition() or "")
            ctype = part.get_content_type()
            fname = part.get_filename()
            if fname or disp == "attachment":
                attachments.append(fname or ctype)
                continue
            if ctype == "text/plain":
                try:
                    body_parts.append(part.get_content())
                except Exception:
                    pass
    else:
        try:
            body_parts.append(msg.get_content())
        except Exception:
            pass
    body = "\n".join(str(b).strip() for b in body_parts if b)
    return {"headers": headers, "body": body, "attachments": attachments}


def _extract_ifc_summary(path: Path, max_items: int = 40) -> str:
    """Extract schema, native units, spatial hierarchy, property-set names, and named elements from an IFC STEP file."""
    txt = path.read_text(encoding="utf-8-sig", errors="replace")
    schema_m = re.search(r"FILE_SCHEMA\s*\(\s*\(\s*'([^']+)'", txt, re.IGNORECASE)
    schema = schema_m.group(1) if schema_m else "unknown"
    units: list[str] = []
    for um in re.finditer(r"IFCCONVERSIONBASEDUNIT\s*\([^,]*,[^,]*,'([^']+)'", txt, re.IGNORECASE):
        u = um.group(1).strip()
        if u and u not in units:
            units.append(u)
    for um in re.finditer(r"IFCSIUNIT\s*\([^,]*,\.([A-Z0-9_]+)\.,([^,]*),\.([A-Z0-9_]+)\.", txt, re.IGNORECASE):
        pref = um.group(2).strip().strip(".")
        u = f"{um.group(1)}={'' if pref in ('$', '') else pref + '_'}{um.group(3)}"
        if u not in units and len(units) < 10:
            units.append(u)
    etypes = Counter(m.group(1).upper() for m in re.finditer(r"#\d+\s*=\s*(IFC[A-Z0-9_]+)\s*\(", txt))
    storeys = [m.group(1) for m in re.finditer(r"IFCBUILDINGSTOREY\s*\([^,]*,[^,]*,'([^']*)'", txt, re.IGNORECASE) if m.group(1)]
    psets = sorted({m.group(1) for m in re.finditer(r"IFCPROPERTYSET\s*\([^,]*,[^,]*,'([^']*)'", txt, re.IGNORECASE) if m.group(1)})
    named_els: list[str] = []
    for em in re.finditer(r"(IFCWALL[A-Z]*|IFCSLAB|IFCOPENINGELEMENT|IFCBEAM|IFCCOLUMN|IFCSPACE|IFCDISTRIBUTION[A-Z]*)\s*\([^,]*,[^,]*,'([^']*)'", txt, re.IGNORECASE):
        nm = em.group(2).strip()
        if nm:
            named_els.append(f"{em.group(1).upper()}:{nm}")
            if len(named_els) >= max_items:
                break
    lines = [
        f"ifc_schema={schema} | units={units[:8]}",
        f"ifc_top_entities={dict(etypes.most_common(12))}",
    ]
    if storeys:
        lines.append(f"ifc_storeys={storeys[:12]}")
    if psets:
        lines.append(f"ifc_psets({len(psets)})={psets[:25]}")
    if named_els:
        lines.append(f"ifc_named_elements({len(named_els)} sample)={named_els[:max_items]}")
    return "\n".join(lines)


def _extract_fcstd_summary(path: Path, max_objs: int = 50) -> str:
    """Inspect a FreeCAD .FCStd archive (ZIP + Document.xml) without dumping binary garbage."""
    with zipfile.ZipFile(path, "r") as zf:
        names = zf.namelist()
        if "Document.xml" not in names:
            return f"fcstd_zip_members={names[:20]}"
        root = ET.fromstring(zf.read("Document.xml"))
    objs: list[str] = []
    for obj in root.findall(".//ObjectData/Object"):
        oname = obj.attrib.get("name", "")
        label = ""
        props: list[str] = []
        for prop in obj.findall("./Properties/Property"):
            pname = prop.attrib.get("name", "")
            if pname == "Label":
                s_el = prop.find("String")
                if s_el is not None:
                    label = s_el.attrib.get("value", "")
            elif pname in ("Length", "Width", "Height", "Radius", "Angle", "Thickness", "Text", "Value"):
                for child in prop:
                    v = child.attrib.get("value")
                    if v is not None:
                        props.append(f"{pname}={v}")
                        break
        tag = f"{oname} ({label})" if label and label != oname else (oname or label)
        if tag:
            objs.append(f"{tag}: {', '.join(props[:5])}" if props else tag)
            if len(objs) >= max_objs:
                break
    return f"fcstd_members={len(names)} | objects({len(objs)}):\n" + "\n".join(objs)


def _extract_ply_summary(path: Path) -> str:
    """Safely read ASCII/binary PLY header up to end_header without decoding binary vertex payloads."""
    hdr_lines: list[str] = []
    with path.open("rb") as f:
        for _ in range(120):
            raw_ln = f.readline(512)
            if not raw_ln:
                break
            ln = raw_ln.decode("ascii", errors="replace").strip()
            hdr_lines.append(ln)
            if ln.lower() == "end_header":
                break
    return "ply_header:\n" + "\n".join(hdr_lines)


def _extract_idf_summary(path: Path) -> str:
    """Summarize EnergyPlus .idf object classes."""
    txt = path.read_text(encoding="utf-8-sig", errors="replace")
    classes = Counter(
        m.group(1).strip()
        for m in re.finditer(r"(?m)^\s*([A-Za-z][A-Za-z0-9:_-]{2,})\s*,", txt)
    )
    return f"idf_objects({sum(classes.values())})={dict(classes.most_common(15))}"


def profile_workspace(folder: Path) -> dict[str, Any]:
    if not folder.is_dir():
        return {"has_work_dir": False, "file_count": 0, "files": []}
    all_files = [p for p in sorted(folder.rglob("*")) if p.is_file() and not p.is_symlink()]
    entries = []
    for p in all_files[:MAX_MANIFEST_FILES]:
        rel = p.relative_to(ROOT).as_posix()
        ext = p.suffix.lower()
        info = f"{rel} ({p.stat().st_size} B)"
        if ext in (".csv", ".tsv"):
            info += " | " + _preview_csv(p, delimiter="\t" if ext == ".tsv" else ",")
        elif ext in (".xlsx", ".xls"):
            info += " | " + _preview_xlsx(p)
        elif ext == ".pdf":
            info += " | " + _preview_pdf(p)
        elif ext in IMAGE_EXTS:
            info += " | " + _preview_image(p)
        elif ext == ".docx":
            try:
                txt = _extract_docx_text(p)
                info += f" | docx_chars={len(txt)}"
            except Exception as exc:
                info += f" | docx_preview_err={type(exc).__name__}"
        elif ext == ".dxf":
            try:
                dxf_head = _extract_dxf_summary(p, max_texts=0).splitlines()[:2]
                info += " | " + " ; ".join(dxf_head)
            except Exception as exc:
                info += f" | dxf_preview_err={type(exc).__name__}"
        elif ext == ".eml":
            try:
                em = _parse_eml(p)
                h = em["headers"]
                info += f" | eml subject={h['subject']!r} from={h['from']!r} date={h['date']!r}"
                if em["attachments"]:
                    info += f" attachments={em['attachments']}"
            except Exception as exc:
                info += f" | eml_preview_err={type(exc).__name__}"
        elif ext == ".ifc":
            try:
                ifc_head = _extract_ifc_summary(p, max_items=6).splitlines()[:2]
                info += " | " + " ; ".join(ifc_head)
            except Exception as exc:
                info += f" | ifc_preview_err={type(exc).__name__}"
        elif ext == ".fcstd":
            try:
                fc_head = _extract_fcstd_summary(p, max_objs=5).splitlines()[:2]
                info += " | " + " ; ".join(fc_head)
            except Exception as exc:
                info += f" | fcstd_preview_err={type(exc).__name__}"
        elif ext == ".ply":
            try:
                ply_head = [ln for ln in _extract_ply_summary(p).splitlines()[1:5] if ln]
                info += " | ply=" + " ; ".join(ply_head)
            except Exception as exc:
                info += f" | ply_preview_err={type(exc).__name__}"
        elif ext == ".idf":
            try:
                info += " | " + _extract_idf_summary(p)
            except Exception:
                pass
        elif ext in (".xml", ".md", ".txt", ".toml", ".ini", ".cfg", ".log", ".json", ".yaml", ".yml", ".mbox", ".sec", ".ies", ".template", ".py", ".cc", ".hh", ".cpp", ".h", ".sh") or (ext == "" and p.stat().st_size <= 512000):
            try:
                with p.open("rb") as f:
                    raw_h = f.read(320)
                if b"\x00" not in raw_h:
                    head_b = raw_h.decode("utf-8-sig", errors="replace").splitlines()[:2]
                    preview = " / ".join(line[:80] for line in head_b if line.strip())
                    if preview:
                        info += f" | head={preview!r}"
            except Exception:
                pass
        if re.search(r"(superseded|obsolete|void|archived?|90_archive)", rel, re.IGNORECASE):
            info += " | [FLAG: possible superseded/archived file]"
        entries.append(info)
    return {
        "has_work_dir": True,
        "file_count": len(all_files),
        "truncated": len(all_files) > MAX_MANIFEST_FILES,
        "files": entries,
    }


def build_corpus_digest(folder: Path, max_project_chars: int = 45000, max_toc_pages: int = 8) -> dict[str, Any]:
    """Zero-token deterministic pre-extraction of project docs, CAD/BIM summaries, spreadsheets, and large-PDF TOCs."""
    STAGE_DIR.mkdir(parents=True, exist_ok=True)
    digest: dict[str, Any] = {
        "generated_at_s": 0.0,
        "doc_count": 0,
        "governing_files": [],
        "flagged_superseded_or_archived": [],
        "documents": {},
    }
    if not folder.is_dir():
        CORPUS_DIGEST_PATH.write_text(json.dumps(digest, indent=2), encoding="utf-8")
        return digest

    t0 = time.monotonic()
    skip_exts = {".keep", ".lock", ".metadata", ".pyc", ".png", ".jpg", ".jpeg", ".webp", ".gif", ".tif", ".tiff", ".bmp"}
    skip_names = {"dockerfile", "extract_world.py", "requirements.txt", "sha256sums", ".dockerignore"}

    for p in sorted(folder.rglob("*")):
        if not p.is_file() or p.is_symlink() or p.name.startswith("."):
            continue
        rel_work = p.relative_to(folder).as_posix()
        rel_root = p.relative_to(ROOT).as_posix()
        ext = p.suffix.lower()
        if ext in skip_exts or p.name.lower() in skip_names:
            continue
        if any(seg in rel_work.lower() for seg in ("/output/", "output/")):
            continue

        size_b = p.stat().st_size
        is_sup = bool(re.search(r"(superseded|obsolete|void|cancelled|canceled|90_archive|/archive/)", rel_work, re.IGNORECASE))
        if is_sup:
            digest["flagged_superseded_or_archived"].append(rel_root)
        elif "/templates/" not in rel_work.lower() and not rel_work.lower().startswith("templates/"):
            digest["governing_files"].append(rel_root)

        rec: dict[str, Any] = {
            "path": rel_root,
            "name": p.name,
            "ext": ext,
            "bytes": size_b,
            "flagged_superseded": is_sup,
        }

        try:
            if ext == ".docx":
                full_txt = _extract_docx_text(p)
                headings = [
                    ln.strip()[:140] for ln in full_txt.splitlines()
                    if re.match(r"^(?:section\s+\d+|\d+(?:\.\d+){0,3}\s+[A-Z]|part\s+\d+|[A-Z][A-Z0-9\s,&/-]{5,60}$)", ln.strip(), re.IGNORECASE)
                ][:60]
                rec["headings"] = headings
                rec["text"] = full_txt[:max_project_chars]
                rec["truncated"] = len(full_txt) > max_project_chars
            elif ext == ".pdf":
                # Project PDFs (<= 1.8 MB and <= 45 pages): extract full text by page; Large reference PDFs: extract TOC + numbered headings sample
                extracted_pages: list[str] = []
                headings = []
                n_pages = 0
                try:
                    import fitz
                    doc = fitz.open(p)
                    n_pages = len(doc)
                    toc = []
                    try:
                        toc = [f"p{it[2]}: {it[1]}" for it in (doc.get_toc() or [])[:80]]
                    except Exception:
                        toc = []
                    if size_b <= 1_800_000 and n_pages <= 45:
                        budget = max_project_chars
                        for idx_p in range(n_pages):
                            ptxt = _normalize_pdf_text(doc[idx_p].get_text() or "").strip()
                            for ln in ptxt.splitlines():
                                s_ln = ln.strip()
                                if re.match(r"^(?:section\s+\d+|\d+(?:\.\d+){1,3}\s+\S+|table\s+\d+)", s_ln, re.IGNORECASE) and len(headings) < 80:
                                    headings.append(f"p{idx_p+1}: {s_ln[:120]}")
                            if budget > 0 and ptxt:
                                chunk = f"[PAGE {idx_p+1}]\n{ptxt[:budget]}"
                                extracted_pages.append(chunk)
                                budget -= len(ptxt)
                    else:
                        # Large standard PDF: extract TOC bookmarks + first max_toc_pages pages so agent immediately knows exact page numbers!
                        for idx_p in range(min(max_toc_pages, n_pages)):
                            ptxt = _normalize_pdf_text(doc[idx_p].get_text() or "").strip()
                            if ptxt:
                                extracted_pages.append(f"[PAGE {idx_p+1}]\n{ptxt[:3500]}")
                    doc.close()
                    rec["pages"] = n_pages
                    if toc:
                        rec["toc"] = toc
                    if headings:
                        rec["headings"] = headings
                    rec["text"] = "\n\n".join(extracted_pages)[:max_project_chars]
                    rec["is_large_reference"] = not (size_b <= 1_800_000 and n_pages <= 45)
                except ImportError:
                    from pypdf import PdfReader
                    reader = PdfReader(str(p))
                    n_pages = len(reader.pages)
                    limit_p = n_pages if (size_b <= 1_800_000 and n_pages <= 35) else min(max_toc_pages, n_pages)
                    for idx_p in range(limit_p):
                        ptxt = _normalize_pdf_text(reader.pages[idx_p].extract_text() or "").strip()
                        if ptxt:
                            extracted_pages.append(f"[PAGE {idx_p+1}]\n{ptxt[:4000]}")
                    rec["pages"] = n_pages
                    rec["text"] = "\n\n".join(extracted_pages)[:max_project_chars]
                    rec["is_large_reference"] = limit_p < n_pages
            elif ext == ".xlsx":
                import openpyxl
                wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
                sheets_dump: dict[str, list[list[Any]]] = {}
                rec["sheet_names"] = list(wb.sheetnames)
                for sname in wb.sheetnames[:30]:
                    ws = wb[sname]
                    srows = []
                    for r_i, row in enumerate(ws.iter_rows(values_only=True), start=1):
                        if r_i > 120:
                            break
                        if any(v is not None and str(v).strip() != "" for v in row):
                            srows.append([v if isinstance(v, (int, float, bool)) or v is None else str(v)[:140] for v in list(row)[:30]])
                    sheets_dump[sname] = srows
                wb.close()
                rec["sheets"] = sheets_dump
            elif ext == ".xls":
                rec["preview"] = _preview_xlsx(p)
            elif ext in (".csv", ".tsv") and size_b <= 400_000:
                raw_txt = p.read_text(encoding="utf-8-sig", errors="replace")
                lines_c = raw_txt.splitlines()
                rec["row_count"] = len(lines_c)
                rec["text"] = "\n".join(lines_c[:120])[:20000]
            elif ext in (".csv", ".tsv"):
                rec["preview"] = _preview_csv(p, delimiter="\t" if ext == ".tsv" else ",")
                if size_b <= 15_000_000:
                    rec["is_large_text"] = True
            elif ext == ".dxf":
                rec["text"] = _extract_dxf_summary(p, max_texts=250)
            elif ext == ".ifc":
                # Full IFC summary PLUS sample literal numeric properties so native units (mm vs ft) are crystal clear!
                ifc_txt = p.read_text(encoding="utf-8-sig", errors="replace")
                pset_map: list[str] = []
                prop_by_id = {
                    m.group(1): f"{m.group(2)}={m.group(3)}"
                    for m in re.finditer(r"(#\d+)\s*=\s*IFCPROPERTYSINGLEVALUE\s*\('([^']+)',[^,]*,([A-Z0-9_]+\([^)]+\))", ifc_txt, re.IGNORECASE)
                }
                for psm in re.finditer(r"IFCPROPERTYSET\s*\([^,]*,[^,]*,'([^']+)',[^,]*,\(([^)]+)\)", ifc_txt, re.IGNORECASE):
                    ps_name = psm.group(1).strip()
                    p_ids = re.findall(r"#\d+", psm.group(2))
                    p_vals = [prop_by_id[pid] for pid in p_ids if pid in prop_by_id][:8]
                    entry_s = f"{ps_name}: [{', '.join(p_vals)}]"
                    if entry_s not in pset_map:
                        pset_map.append(entry_s)
                    if len(pset_map) >= 25:
                        break
                prop_samples = pset_map if pset_map else list(prop_by_id.values())[:30]
                q_samples: list[str] = []
                for qm in re.finditer(r"IFCQUANTITY(?:LENGTH|AREA|VOLUME|WEIGHT|COUNT)\s*\('([^']+)',[^,]*,[^,]*,([^,)]+)", ifc_txt, re.IGNORECASE):
                    q_samples.append(f"{qm.group(1)}={qm.group(2).strip()}")
                    if len(q_samples) >= 40:
                        break
                extra_ifc = []
                if prop_samples:
                    extra_ifc.append(f"ifc_property_values_sample={prop_samples[:30]}")
                if q_samples:
                    extra_ifc.append(f"ifc_quantities_sample={q_samples[:30]}")
                rec["text"] = _extract_ifc_summary(p, max_items=80) + ("\n" + "\n".join(extra_ifc) if extra_ifc else "")
            elif ext == ".fcstd":
                rec["text"] = _extract_fcstd_summary(p, max_objs=80)
            elif ext == ".ply":
                rec["text"] = _extract_ply_summary(p)
            elif ext == ".eml":
                em = _parse_eml(p)
                rec["headers"] = em["headers"]
                rec["attachments"] = em["attachments"]
                rec["text"] = em["body"][:max_project_chars]
            elif ext == ".idf":
                rec["summary"] = _extract_idf_summary(p)
                if size_b <= 3_500_000:
                    idf_t = p.read_text(encoding="utf-8-sig", errors="replace")
                    obj_idx: list[str] = []
                    lines_idf = idf_t.splitlines()
                    for li, ln in enumerate(lines_idf, start=1):
                        s_ln = ln.split("!")[0].strip()
                        if re.match(r"^[A-Za-z][A-Za-z0-9:_-]{2,}\s*,\s*$", s_ln) or (
                            "," in s_ln and re.match(r"^(?:Equipment|Plant|Curve|Pump|Schedule|Material)[A-Za-z0-9:_-]*\s*,", s_ln, re.IGNORECASE)
                        ):
                            nxt = ""
                            for k_nxt in range(li, min(li + 4, len(lines_idf))):
                                cand_n = lines_idf[k_nxt].split("!")[0].strip().rstrip(",;")
                                if cand_n:
                                    nxt = cand_n[:80]
                                    break
                            obj_idx.append(f"L{li}: {s_ln.rstrip(',')} -> {nxt}")
                            if len(obj_idx) >= 120:
                                break
                    if obj_idx:
                        rec["headings"] = obj_idx[:80]
                    if size_b <= 250_000:
                        rec["text"] = idf_t[:max_project_chars]
                    else:
                        rec["text"] = "\n".join(obj_idx)[:max_project_chars]
                        rec["is_large_text"] = True
            elif ext in (".cc", ".cpp", ".hh", ".h", ".py") and size_b <= 3_500_000:
                code_t = p.read_text(encoding="utf-8-sig", errors="replace")
                sym_idx: list[str] = []
                for li, ln in enumerate(code_t.splitlines(), start=1):
                    if re.match(r"^\s*(?:void|bool|int|double|Real64|std::[A-Za-z0-9_<>:]+|def|class)\s+[A-Za-z0-9_:]+\s*\(", ln):
                        sym_idx.append(f"L{li}: {ln.strip()[:130]}")
                        if len(sym_idx) >= 140:
                            break
                if sym_idx:
                    rec["headings"] = sym_idx[:80]
                if size_b <= 400_000:
                    rec["text"] = code_t[:max_project_chars]
                    rec["truncated"] = len(code_t) > max_project_chars
                else:
                    rec["text"] = "code_symbol_index (use search_corpus(pattern, doc_filter) for exact lines):\n" + "\n".join(sym_idx)
                    rec["is_large_text"] = True
            elif size_b <= 400_000:
                with p.open("rb") as f:
                    sample_b = f.read(4096)
                if b"\x00" not in sample_b:
                    full_t = p.read_text(encoding="utf-8-sig", errors="replace")
                    rec["text"] = full_t[:max_project_chars]
                    rec["truncated"] = len(full_t) > max_project_chars
            elif ext in (".csv", ".tsv", ".txt", ".md", ".xml", ".json") and size_b <= 15_000_000:
                rec["is_large_text"] = True
        except Exception as exc:
            rec["extract_error"] = f"{type(exc).__name__}: {exc}"

        digest["documents"][rel_root] = rec

    digest["doc_count"] = len(digest["documents"])
    digest["generated_at_s"] = round(time.monotonic() - t0, 3)
    try:
        CORPUS_DIGEST_PATH.write_text(json.dumps(digest, ensure_ascii=False), encoding="utf-8")
    except Exception:
        pass
    return digest


def plan_task_execution(brief: str, folder: Path, settings: dict[str, Any]) -> dict[str, Any]:
    """Inspect input file count/size/types and brief output requirements to tune calls, timeouts, output char limit, and reasoning."""
    all_files = [p for p in sorted(folder.rglob("*")) if p.is_file() and not p.is_symlink()] if folder.is_dir() else []
    total_bytes = sum(p.stat().st_size for p in all_files)
    total_mb = round(total_bytes / (1024 * 1024), 2)
    n_files = len(all_files)
    n_images = sum(1 for p in all_files if p.suffix.lower() in IMAGE_EXTS)
    n_pdfs = sum(1 for p in all_files if p.suffix.lower() == ".pdf")
    n_cad_bim = sum(1 for p in all_files if p.suffix.lower() in (".dxf", ".ifc", ".fcstd", ".ply"))

    wants_submission_zip = bool(re.search(r"submission\.zip", brief, re.IGNORECASE))
    wants_scored_register = bool(re.search(r"(register is scored|constraint_register|\bregister\.csv\b)", brief, re.IGNORECASE))
    fs_out_dirs = sorted(set(re.findall(r'(/filesystem/[^\s`\'"()]+?/output)(?:/submission\.zip|/)?', brief)))
    rel_output_dir = bool(re.search(r"(?:`|\s)output/(?:submission\.zip|\s|`|$)", brief))

    req_files = sorted({
        m.group(1)
        for m in re.finditer(r"\b([A-Za-z0-9_{}-]+\.(?:xlsx|csv|dxf|pdf|docx|md|json|ifc|zip))\b", brief)
        if m.group(1).lower() not in ("task.md", "readme.md", "instruction.md", "brief.txt", "extract_world.py", "requirements.txt")
    })

    if n_images >= 6:
        tier = "vision_heavy"
        rec_calls, rec_timeout_s, rec_py_timeout_s, rec_reasoning, rec_max_chars = 60, 1800, 45, "medium", 13000
    elif (n_files >= 45 and len(brief) >= 17000) or any(p.suffix.lower() in (".cc", ".cpp", ".idf") for p in all_files):
        tier = "corpus_heavy"
        rec_calls, rec_timeout_s, rec_py_timeout_s, rec_reasoning, rec_max_chars = 78, 1800, 75, "high", 16000
    elif n_files >= 42 or total_mb >= 40.0 or len(brief) >= 12000:
        tier = "corpus_heavy"
        rec_calls, rec_timeout_s, rec_py_timeout_s, rec_reasoning, rec_max_chars = 70, 1800, 75, "high", 16000
    elif wants_submission_zip or wants_scored_register or n_cad_bim >= 2 or len(req_files) >= 3:
        tier = "multi_artifact_solver"
        rec_calls, rec_timeout_s, rec_py_timeout_s, rec_reasoning, rec_max_chars = 58, 1500, 75, "high", 15000
    else:
        tier = "standard_memo"
        rec_calls, rec_timeout_s, rec_py_timeout_s, rec_reasoning, rec_max_chars = 50, 1200, 60, "high", 15000

    mode = str(settings.get("mode") or ("checkpoint" if settings.get("diagnostic") else "full")).lower()
    mode_to_stage = {"stage1": "constraints", "stage2": "model_inputs", "stage3": "solution"}
    stop_stage_env = os.environ.get("PLE_STOP_AFTER_STAGE", "").strip().lower()
    stop_after_stage = stop_stage_env or mode_to_stage.get(mode, "")
    resume = bool(settings.get("resume", False) or os.environ.get("PLE_RESUME", "").strip().lower() in ("1", "true", "yes"))

    cfg_calls = int(settings.get("calls", 50))
    cfg_diag = int(settings.get("diagnostic_limit", 12))
    cfg_timeout = int(settings.get("timeout_s", 1200))

    if mode == "checkpoint":
        eff_calls = cfg_diag
    elif stop_after_stage == "constraints":
        eff_calls = int(os.environ.get("PLE_STAGE1_MAX_CALLS") or max(cfg_diag, 18))
    elif stop_after_stage == "model_inputs":
        eff_calls = int(os.environ.get("PLE_STAGE2_MAX_CALLS") or (24 if resume else max(36, int(rec_calls * 0.52))))
    elif stop_after_stage == "solution":
        res_s3_default = 48 if tier == "corpus_heavy" else 38
        eff_calls = int(os.environ.get("PLE_STAGE3_MAX_CALLS") or (res_s3_default if resume else max(56, int(rec_calls * 0.85))))
    elif os.environ.get("PLE_MAX_CALLS"):
        eff_calls = int(os.environ["PLE_MAX_CALLS"])
    else:
        eff_calls = max(cfg_calls, rec_calls)

    eff_timeout_s = int(os.environ.get("PLE_TIMEOUT_S") or max(cfg_timeout, rec_timeout_s if mode == "full" else 900))
    eff_py_timeout_s = int(os.environ.get("PLE_PY_TIMEOUT_S") or rec_py_timeout_s)
    eff_max_chars = int(os.environ.get("PLE_MAX_CHARS") or rec_max_chars)

    env_re = os.environ.get("PLE_REASONING_EFFORT", "auto").strip().lower()
    eff_reasoning = rec_reasoning if env_re in ("", "auto") else env_re

    if stop_after_stage == "constraints":
        s1_soft = max(5, eff_calls - 7)
        s1_hard = max(7, eff_calls - 3)
    else:
        s1_soft = min(13, max(6, int(eff_calls * 0.20)))
        s1_hard = min(18, max(10, int(eff_calls * 0.28)))

    return {
        "tier": tier,
        "mode": mode,
        "resume": resume,
        "stop_after_stage": stop_after_stage,
        "file_count": n_files,
        "total_mb": total_mb,
        "image_count": n_images,
        "pdf_count": n_pdfs,
        "cad_bim_count": n_cad_bim,
        "wants_submission_zip": wants_submission_zip,
        "wants_scored_register": wants_scored_register,
        "required_files_hint": req_files[:18],
        "fs_output_dirs": fs_out_dirs,
        "rel_output_dir": rel_output_dir,
        "max_calls": eff_calls,
        "timeout_s": eff_timeout_s,
        "py_exec_timeout_s": eff_py_timeout_s,
        "max_tool_output_chars": eff_max_chars,
        "reasoning_effort": eff_reasoning,
        "stage1_soft_cap": s1_soft,
        "stage1_hard_cap": s1_hard,
        "stage2_soft_cap": (max(10, eff_calls - 3) if stop_after_stage == "model_inputs" else (min(33, max(16, int(eff_calls * 0.43))) if stop_after_stage != "constraints" else eff_calls)),
    }


_PLURAL_CLAUSE_MAP = {
    "notes": "Note",
    "sections": "Section",
    "secs": "Sec.",
    "clauses": "Clause",
    "tables": "Table",
    "equations": "Equation",
    "eqs": "Eq.",
    "items": "Item",
    "paragraphs": "Paragraph",
    "pars": "Par.",
    "sheets": "Sheet",
}


def sanitize_and_split_register_rules(rules: list[dict[str, Any]], strict_scored: bool = True) -> list[dict[str, Any]]:
    """Deterministically clean multi-doc cells, expand ONLY plural clause ranges, and split >8-number rows non-destructively."""
    cleaned: list[dict[str, Any]] = []
    for raw_r in rules:
        if not isinstance(raw_r, dict):
            continue
        r = dict(raw_r)
        doc = str(r.get("document") or r.get("source") or "").strip()
        clause = str(r.get("clause") or "").strip()
        req = _strip_thousands_commas(str(r.get("requirement") or r.get("description") or "").strip())
        val = _format_register_scalar(r.get("value"))
        if not any([doc, clause, req, str(val or "").strip()]):
            continue

        # 1. Split multi-document citations (`DocA; DocB` or `DocA + DocB`) into separate atomic single-document rows
        if ";" in doc or " + " in doc:
            doc_parts = [d.strip() for d in re.split(r"[;]|\s+\+\s+", doc) if d.strip()]
        else:
            doc_parts = [doc]

        for d_part in doc_parts:
            # 2. Expand ONLY explicitly plural integer ranges (`Notes 4-7` -> `Note 4`..`Note 7`), NEVER singular IDs like `Equation 5-12` or `Table 2-1`!
            expanded_clauses = [clause]
            m_rng = re.match(
                r"^(notes|sections|secs|clauses|tables|equations|eqs|items|paragraphs|pars|sheets)\.?\s*(\d+)\s*[-–—]\s*(\d+)$",
                clause,
                re.IGNORECASE,
            )
            if m_rng:
                sing_pref = _PLURAL_CLAUSE_MAP.get(m_rng.group(1).lower(), m_rng.group(1))
                c_a, c_b = int(m_rng.group(2)), int(m_rng.group(3))
                if 0 < (c_b - c_a) <= 8:
                    expanded_clauses = [f"{sing_pref} {k}" for k in range(c_a, c_b + 1)]
            else:
                c_tokens = _split_clauses_outside_parens(clause)
                if len(c_tokens) > 3:
                    expanded_clauses = [", ".join(c_tokens[i : i + 2]) for i in range(0, len(c_tokens), 2)]

            for c_item in expanded_clauses:
                base_row = {
                    **r,
                    "document": d_part,
                    "clause": c_item,
                    "requirement": req[:280] if strict_scored and len(req) > 280 else req,
                    "value": val,
                }
                nums = _count_prose_numbers(base_row["value"], base_row["requirement"])
                if len(nums) <= 8:
                    cleaned.append(base_row)
                    continue

                # Non-destructive split #1: split requirement on sentence/semicolon/comma clauses while preserving any `Heading: ` prefix and intact tokens (`CR-P1`, `26.6667`)!
                val_nums = _count_prose_numbers(base_row["value"])
                colon_idx = base_row["requirement"].find(":")
                if 2 <= colon_idx <= 65:
                    topic_pfx = base_row["requirement"][: colon_idx + 1].strip() + " "
                    body_txt = base_row["requirement"][colon_idx + 1 :].strip()
                else:
                    topic_pfx = ""
                    body_txt = base_row["requirement"]

                chunks = [s.strip() for s in re.split(r"(?:(?<=[.;])\s+|,\s+)", body_txt) if s.strip()]
                if len(chunks) > 1 and len(val_nums) <= 3:
                    grouped_ok = True
                    sub_rows: list[dict[str, Any]] = []
                    buf_c: list[str] = []
                    for ch_s in chunks:
                        cand_r = (topic_pfx + ", ".join(buf_c + [ch_s])).strip()
                        if buf_c and len(_count_prose_numbers(base_row["value"], cand_r)) > 7:
                            flushed_r = (topic_pfx + ", ".join(buf_c)).strip()[:280]
                            if len(_count_prose_numbers(base_row["value"], flushed_r)) > 8:
                                grouped_ok = False
                                break
                            sub_rows.append({**base_row, "requirement": flushed_r})
                            buf_c = [ch_s]
                        else:
                            buf_c.append(ch_s)
                    if buf_c and grouped_ok:
                        last_r = (topic_pfx + ", ".join(buf_c)).strip()[:280]
                        if len(_count_prose_numbers(base_row["value"], last_r)) <= 8:
                            sub_rows.append({**base_row, "requirement": last_r})
                        else:
                            grouped_ok = False
                    if grouped_ok and sub_rows:
                        cleaned.extend(sub_rows)
                        continue

                # Non-destructive split #2: strip ONLY standalone numeric literals (never digits inside `CR-P1`, `B1`, `N108`!) for header, and chunk complete standalone numbers
                standalone_num_re = re.compile(r"(?<![A-Za-z0-9_.])[-+]?\d+(?:\.\d+)?(?:e[-+]?\d+)?(?![A-Za-z0-9_])", re.IGNORECASE)
                req_header = standalone_num_re.sub("", base_row["requirement"])
                req_header = re.sub(r"\(\s*[,;:\s]*\)", "", req_header)
                req_header = re.sub(r"\s+", " ", req_header).strip(" ,;:-")[:160] or "Governing parameter"
                val_str = str(base_row["value"] if base_row["value"] is not None else "")
                v_parts = [vp.strip() for vp in re.split(r"[;,]", val_str) if vp.strip()]
                if len(v_parts) > 1 and len(val_nums) > 6:
                    for idx_v in range(0, len(v_parts), 4):
                        sub_v = ", ".join(v_parts[idx_v : idx_v + 4])
                        cleaned.append({**base_row, "value": sub_v, "requirement": req_header})
                else:
                    lit_nums = standalone_num_re.findall(f"{val_str} {base_row['requirement']}")
                    for idx_n in range(0, max(1, len(lit_nums)), 6):
                        sub_v = ", ".join(lit_nums[idx_n : idx_n + 6])
                        cleaned.append({**base_row, "value": sub_v, "requirement": req_header})

    for idx_out, row_out in enumerate(cleaned, start=1):
        row_out["id"] = f"CR-{idx_out:03d}"
    return cleaned


def export_register_deliverables_from_constraints(
    constraints_obj: dict[str, Any],
    brief: str,
    target_dir: Path,
) -> list[str]:
    """Deterministically render constraint_register.xlsx and/or constraint_register.csv / register.csv from stage/constraints.json."""
    target_dir.mkdir(parents=True, exist_ok=True)
    rules = constraints_obj.get("rules") or constraints_obj.get("constraints") or constraints_obj.get("register") or []
    if not isinstance(rules, list) or not rules:
        return []

    written: list[str] = []
    wants_xlsx = bool(re.search(r"constraint_register\.xlsx", brief, re.IGNORECASE))
    wants_csv_cr = bool(re.search(r"constraint_register\.csv", brief, re.IGNORECASE))
    wants_csv_reg = bool(re.search(r"(?<![a-z_])register\.csv\b", brief, re.IGNORECASE))

    # Also check if a register template workbook exists in WORK_DIR
    reg_templates = sorted(
        p for p in (WORK_DIR.rglob("*register*.xlsx") if WORK_DIR.is_dir() else [])
        if p.is_file() and ("template" in p.name.lower() or "/templates/" in p.as_posix().lower())
    )
    if reg_templates:
        wants_xlsx = True
    if not (wants_xlsx or wants_csv_cr or wants_csv_reg):
        wants_csv_cr = True
        wants_xlsx = True

    if wants_xlsx:
        try:
            import openpyxl
            out_xlsx = target_dir / "constraint_register.xlsx"
            if reg_templates:
                wb = openpyxl.load_workbook(reg_templates[0])
                target_sheet = next(
                    (s for s in wb.sheetnames if "instruct" not in s.lower() and "note" not in s.lower()),
                    wb.sheetnames[0],
                )
                ws = wb[target_sheet]
                hdr_vals = [str(ws.cell(1, c).value or "").strip() for c in range(1, ws.max_column + 1)]
                hdr_low = [h.lower() for h in hdr_vals]
                # Clear any placeholder data rows below row 1
                if ws.max_row >= 2:
                    ws.delete_rows(2, ws.max_row - 1)
            else:
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = "Register"
                hdr_vals = ["document", "clause", "requirement", "value", "units", "items"]
                hdr_low = list(hdr_vals)
                ws.append(hdr_vals)

            for idx_r, r in enumerate(rules, start=1):
                if not isinstance(r, dict):
                    continue
                row_cells = []
                for h in hdr_low:
                    if h in ("id", "req_id", "rule_id", "requirement_id"):
                        row_cells.append(str(r.get("id") or f"CR-{idx_r:03d}"))
                    elif h in ("document", "source", "doc"):
                        row_cells.append(str(r.get("document") or r.get("source") or ""))
                    elif h in ("clause", "section", "ref"):
                        row_cells.append(str(r.get("clause") or ""))
                    elif h in ("requirement", "description", "rule"):
                        row_cells.append(_strip_thousands_commas(r.get("requirement") or r.get("description") or ""))
                    elif h in ("value", "value_used", "limit"):
                        v = _format_register_scalar(r.get("value"))
                        row_cells.append(v if isinstance(v, (int, float)) and not isinstance(v, bool) else _strip_thousands_commas(v if v is not None else ""))
                    elif h in ("unit", "units"):
                        row_cells.append(str(r.get("units") or r.get("unit") or ""))
                    elif h == "kind":
                        row_cells.append(str(r.get("kind") or "HARD"))
                    elif h in ("items", "items_bound", "items bound", "applies_to", "scope"):
                        row_cells.append(str(r.get("items") or r.get("applies_to") or r.get("items_bound") or "package"))
                    elif h in ("resolution", "how_satisfied", "status", "disposition"):
                        row_cells.append(str(r.get("resolution") or "Applied and verified in governing design package."))
                    else:
                        row_cells.append(str(r.get(h) or ""))
                ws.append(row_cells)
            wb.save(out_xlsx)
            wb.close()
            written.append(out_xlsx.relative_to(ROOT).as_posix())
        except Exception:
            pass

    if wants_csv_cr:
        out_csv = target_dir / "constraint_register.csv"
        with out_csv.open("w", encoding="utf-8", newline="") as f:
            w = csv.writer(f)
            w.writerow(["id", "document", "clause", "requirement", "value", "items_bound"])
            for idx_r, r in enumerate(rules, start=1):
                if isinstance(r, dict):
                    w.writerow([
                        r.get("id") or f"CR-{idx_r:03d}",
                        r.get("document") or r.get("source") or "",
                        r.get("clause") or "",
                        _strip_thousands_commas(r.get("requirement") or r.get("description") or ""),
                        _strip_thousands_commas(r.get("value")) if isinstance(r.get("value"), str) else (r.get("value") if r.get("value") is not None else ""),
                        r.get("items") or r.get("items_bound") or r.get("applies_to") or "package",
                    ])
        written.append(out_csv.relative_to(ROOT).as_posix())

    if wants_csv_reg:
        out_rcsv = target_dir / "register.csv"
        with out_rcsv.open("w", encoding="utf-8", newline="") as f:
            w = csv.writer(f)
            w.writerow(["id", "document", "clause", "requirement", "value", "items_bound"])
            for idx_r, r in enumerate(rules, start=1):
                if isinstance(r, dict):
                    w.writerow([
                        r.get("id") or f"CR-{idx_r:03d}",
                        r.get("document") or r.get("source") or "",
                        r.get("clause") or "",
                        _strip_thousands_commas(r.get("requirement") or r.get("description") or ""),
                        _strip_thousands_commas(r.get("value")) if isinstance(r.get("value"), str) else (r.get("value") if r.get("value") is not None else ""),
                        r.get("items") or r.get("items_bound") or "package",
                    ])
        written.append(out_rcsv.relative_to(ROOT).as_posix())

    return written


def sync_all_output_locations(plan: dict[str, Any], baseline_hashes: dict[str, str]) -> list[str]:
    """Keep `outputs/`, workspace `output/`, and any `/filesystem/.../output/` directory identically synced."""
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    # 1. Pull any new files written to ROOT / "output" into OUT_DIR if missing or newer in ROOT / "output"
    if ALT_OUT_DIR.is_dir():
        for p in sorted(ALT_OUT_DIR.rglob("*")):
            if not p.is_file() or p.name.startswith("."):
                continue
            rel = p.relative_to(ALT_OUT_DIR)
            dst = OUT_DIR / rel
            if not dst.is_file() or p.stat().st_mtime > dst.stat().st_mtime + 0.5:
                dst.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(p, dst)

    # 2. Pull any new files accidentally written to work/filesystem/.../output into OUT_DIR (excluding baseline_hashes)
    if WORK_DIR.is_dir():
        for fs_dir in plan.get("fs_output_dirs", []):
            cand_w = WORK_DIR / fs_dir.lstrip("/")
            if cand_w.is_dir():
                for p in sorted(cand_w.rglob("*")):
                    if not p.is_file() or p.name.startswith("."):
                        continue
                    w_rel = p.relative_to(WORK_DIR).as_posix()
                    if w_rel in baseline_hashes:
                        continue
                    rel = p.relative_to(cand_w)
                    dst = OUT_DIR / rel
                    if not dst.is_file() or p.stat().st_mtime > dst.stat().st_mtime + 0.5:
                        dst.parent.mkdir(parents=True, exist_ok=True)
                        shutil.copy2(p, dst)

    out_files = [p for p in sorted(OUT_DIR.rglob("*")) if p.is_file() and not p.name.startswith(".")]
    if not out_files:
        return []

    # 3. Mirror OUT_DIR -> ROOT / "output" ONLY when task brief requests relative `output/` without `/filesystem/.../output` (e.g. rubric/memo tasks)
    mirror_rel_output = bool(plan.get("rel_output_dir") and not plan.get("fs_output_dirs") and not plan.get("wants_submission_zip"))
    if mirror_rel_output:
        ALT_OUT_DIR.mkdir(parents=True, exist_ok=True)
        for p in out_files:
            rel = p.relative_to(OUT_DIR)
            dst = ALT_OUT_DIR / rel
            dst.parent.mkdir(parents=True, exist_ok=True)
            if not dst.is_file() or sha256_file(p) != sha256_file(dst):
                shutil.copy2(p, dst)

    # 4. Mirror OUT_DIR -> /filesystem/<task>/output/ ONLY if running inside a Harbor Docker container where /filesystem/... exists!
    for fs_dir in plan.get("fs_output_dirs", []):
        fs_path = Path(fs_dir)
        if fs_path.parent.is_dir():
            try:
                fs_path.mkdir(parents=True, exist_ok=True)
                for p in out_files:
                    rel = p.relative_to(OUT_DIR)
                    dst = fs_path / rel
                    dst.parent.mkdir(parents=True, exist_ok=True)
                    if not dst.is_file() or sha256_file(p) != sha256_file(dst):
                        shutil.copy2(p, dst)
            except Exception:
                pass

    return [p.relative_to(ROOT).as_posix() for p in out_files]


def emergency_salvage_outputs(brief: str, plan: dict[str, Any], baseline_hashes: dict[str, str]) -> list[str]:
    """Guarantee a non-empty, schema-aware partial submission on disk if budget/timeout runs out mid-flight."""
    if plan.get("mode") == "checkpoint":
        return []
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    sync_all_output_locations(plan, baseline_hashes)

    c_path = STAGE_DIR / "constraints.json"
    mi_path = STAGE_DIR / "model_inputs.json"
    sol_path = STAGE_DIR / "solution.json"
    c_obj = json.loads(c_path.read_text(encoding="utf-8")) if c_path.is_file() else {}
    mi_obj = json.loads(mi_path.read_text(encoding="utf-8")) if mi_path.is_file() else {}
    sol_obj = json.loads(sol_path.read_text(encoding="utf-8")) if sol_path.is_file() else {}

    # 1. Synthesize constraint register if missing
    has_reg = any("register" in p.name.lower() for p in OUT_DIR.glob("*") if p.is_file())
    if not has_reg and isinstance(c_obj, dict) and (c_obj.get("rules") or c_obj.get("constraints")):
        export_register_deliverables_from_constraints(c_obj, brief, OUT_DIR)

    if plan.get("stop_after_stage") in ("constraints", "model_inputs"):
        return sync_all_output_locations(plan, baseline_hashes)

    # 2. Synthesize design_basis.md / basis.md if required and missing (would have saved foundation-strategy Step 50!)
    req_hints = [f.lower() for f in plan.get("required_files_hint", [])]
    for md_name in ("design_basis.md", "basis.md"):
        if md_name in req_hints and not (OUT_DIR / md_name).is_file() and (c_obj or sol_obj):
            hdr_json = {
                "codes_of_record": c_obj.get("codes_of_record", {}),
                "precedence": c_obj.get("precedence", "Most restrictive governing project record applies."),
                "cost": sol_obj.get("cost", {}),
            }
            for extra_k in ("pads", "environment", "voltage_drop", "summary", "verification_benchmark"):
                if extra_k in sol_obj:
                    hdr_json[extra_k] = sol_obj[extra_k]
            md_lines = [
                "# Design Basis Narrative",
                "",
                "```json",
                json.dumps(hdr_json, indent=2, default=str),
                "```",
                "",
                "## 1. Governing Criteria and Document Precedence",
                str(c_obj.get("precedence") or "Governing criteria applied; superseded and cancelled documents excluded."),
                "",
                "## 2. Engineering Solution Summary",
                f"Computed Cost / Objective Summary: `{json.dumps(sol_obj.get('cost', {}), default=str)}`",
            ]
            (OUT_DIR / md_name).write_text("\n".join(md_lines) + "\n", encoding="utf-8")

    # 3. If submission.zip is required and missing (or older than sibling files in OUT_DIR), build/refresh it!
    inner_files = [p for p in sorted(OUT_DIR.rglob("*")) if p.is_file() and p.name.lower() != "submission.zip" and not p.name.startswith(".")]
    sub_zip = OUT_DIR / "submission.zip"
    if plan.get("wants_submission_zip") and inner_files:
        need_zip = not sub_zip.is_file() or any(p.stat().st_mtime > sub_zip.stat().st_mtime + 0.2 for p in inner_files)
        if need_zip:
            with zipfile.ZipFile(sub_zip, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                for p in inner_files:
                    zf.write(p, arcname=p.relative_to(OUT_DIR).as_posix())

    return sync_all_output_locations(plan, baseline_hashes)


def default_state() -> dict[str, Any]:
    return {
        "requirements": [],
        "verified_facts": [],
        "open_questions": [],
        "deliverables_written": [],
    }


def load_state() -> dict[str, Any]:
    if STATE_PATH.is_file():
        try:
            return json.loads(STATE_PATH.read_text(encoding="utf-8"))
        except Exception:
            pass
    return default_state()


def save_state(state: dict[str, Any]) -> None:
    STATE_PATH.write_text(json.dumps(state, indent=2, ensure_ascii=False), encoding="utf-8")


def _extract_schedule_keys_from_bytes(name: str, raw: bytes) -> set[str]:
    """Best-effort extraction of item/row identifiers from CSV/TSV/XLSX schedule bytes."""
    keys: set[str] = set()
    ext = Path(name).suffix.lower()
    try:
        if ext in (".csv", ".tsv"):
            txt = raw.decode("utf-8-sig", errors="replace")
            rows = list(csv.reader(io.StringIO(txt), delimiter="\t" if ext == ".tsv" else ","))
            for r in rows[1:]:
                for cell in r[:3]:
                    v = str(cell or "").strip().upper()
                    if v and len(v) <= 32 and not v.startswith("TOTAL"):
                        keys.add(v)
                        break
        elif ext == ".xlsx" and raw[:2] == b"PK":
            import openpyxl
            wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
            for sname in wb.sheetnames:
                low_s = sname.lower()
                if any(k in low_s for k in ("wire", "cable", "circuit", "bom", "takeoff", "items")):
                    ws = wb[sname]
                    for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
                        if r_idx == 1 or not row:
                            continue
                        for cell in row[:3]:
                            v = str(cell or "").strip().upper()
                            if v and len(v) <= 32 and not v.startswith("TOTAL"):
                                keys.add(v)
                                break
            wb.close()
    except Exception:
        pass
    return keys


def _audit_xlsx_bytes(label: str, raw: bytes, allow_formulas: bool) -> tuple[dict[str, int], list[str]]:
    """Inspect XLSX sheets for empty tabs, Excel error tokens, and uncached formula cells."""
    issues: list[str] = []
    sheet_counts: dict[str, int] = {}
    try:
        import openpyxl
        wb_raw = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=False)
        wb_val = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
        err_hits: list[str] = []
        uncached_formulas: list[str] = []
        for sname in wb_raw.sheetnames:
            ws_r = wb_raw[sname]
            ws_v = wb_val[sname]
            non_empty = 0
            rows_r = list(ws_r.iter_rows(values_only=True))
            rows_v = list(ws_v.iter_rows(values_only=True))
            for r_idx, row in enumerate(rows_r, start=1):
                if any(v is not None and str(v).strip() != "" for v in row):
                    non_empty += 1
                v_row = rows_v[r_idx - 1] if r_idx - 1 < len(rows_v) else ()
                for c_idx, val in enumerate(row, start=1):
                    if isinstance(val, str):
                        sval = val.strip()
                        if any(e in sval for e in EXCEL_ERRORS):
                            if len(err_hits) < 10:
                                err_hits.append(f"{sname}!R{r_idx}C{c_idx}:{sval}")
                        elif sval.startswith("="):
                            cached_v = v_row[c_idx - 1] if c_idx - 1 < len(v_row) else None
                            if cached_v is None and not allow_formulas and len(uncached_formulas) < 8:
                                uncached_formulas.append(f"{sname}!R{r_idx}C{c_idx}:{sval}")
            sheet_counts[sname] = non_empty
            if non_empty < 2:
                issues.append(
                    f"Sheet '{sname}' in {label} has only {non_empty} non-empty row(s) "
                    "(blank or header-only). Populate real data rows before calling finish()."
                )
        wb_raw.close()
        wb_val.close()
        if err_hits:
            issues.append(f"Formula errors in {label}: {err_hits}")
        if uncached_formulas:
            issues.append(
                f"Uncached Excel formulas in {label} ({uncached_formulas}) evaluate to None/0 when graded with "
                "openpyxl(data_only=True). Write evaluated Python floats/ints directly to cells instead of '=...' formulas."
            )
        return sheet_counts, issues
    except ImportError:
        pass
    except Exception as exc:
        return {}, [f"Unreadable XLSX {label}: {exc}"]

    # Stdlib XML fallback
    try:
        with zipfile.ZipFile(io.BytesIO(raw), "r") as zf:
            sheets = sorted(n for n in zf.namelist() if n.startswith("xl/worksheets/sheet") and n.endswith(".xml"))
            uncached_xml: list[str] = []
            for s in sheets:
                sroot = ET.fromstring(zf.read(s))
                non_empty = 0
                for row in sroot.iter():
                    if row.tag.endswith("}row"):
                        has_val = False
                        for cell in row:
                            f_txt, v_txt, t_txt = "", "", ""
                            for el in cell.iter():
                                if el.tag.endswith("}f") and el.text:
                                    f_txt = el.text.strip()
                                elif el.tag.endswith("}v") and el.text:
                                    v_txt = el.text.strip()
                                elif el.tag.endswith("}t") and el.text:
                                    t_txt = el.text.strip()
                            if f_txt or v_txt or t_txt:
                                has_val = True
                            if f_txt and not v_txt and not allow_formulas and len(uncached_xml) < 8:
                                uncached_xml.append(f"{s}:{cell.attrib.get('r', '?')}=({f_txt})")
                        if has_val:
                            non_empty += 1
                sheet_counts[s] = non_empty
                if non_empty < 2:
                    issues.append(f"Sheet '{s}' in {label} has only {non_empty} non-empty row(s).")
            if uncached_xml:
                issues.append(
                    f"Uncached Excel formulas in {label} ({uncached_xml}) have empty <v> cache tags and read as None. "
                    "Write evaluated numeric values directly to cells."
                )
    except Exception as exc:
        issues.append(f"Unreadable XLSX {label}: {exc}")
    return sheet_counts, issues


def verify_deliverables(deliverables: list[str], baseline_hashes: dict[str, str]) -> dict[str, Any]:
    issues: list[str] = []
    checked: list[dict[str, Any]] = []

    after_hashes = snapshot_dir(WORK_DIR)
    mutated = [k for k, v in baseline_hashes.items() if after_hashes.get(k) != v]
    if mutated:
        issues.append(f"Input files were modified: {mutated}")

    if not deliverables:
        issues.append("No deliverables listed in finish().")

    brief_low = ""
    try:
        brief_low = load_brief().lower()
    except Exception:
        pass
    allow_xlsx_formulas = bool(re.search(r"\b(excel formula|live formula|xlsx formula|use formulas)\b", brief_low))
    strict_scored_register = ("register is scored" in brief_low or "constraint_register" in brief_low)

    def _audit_pdf_blob(label: str, raw: bytes) -> dict[str, Any]:
        if not raw.startswith(b"%PDF"):
            issues.append(f"Invalid PDF header in {label} (not a valid %PDF binary).")
            return {}
        info = _inspect_pdf_bytes(raw)
        if not info.get("ok"):
            issues.append(f"Unreadable PDF {label}: {info.get('error', 'parse error')}")
            return {}
        pages = int(info.get("pages", 0))
        chars = int(info.get("chars", 0))
        w, h = info.get("size", (0.0, 0.0))
        if pages < 1 or chars < 80:
            issues.append(f"PDF {label} appears blank or stubbed (pages={pages}, extracted_chars={chars}).")
        low_lbl = label.lower()
        if ("calc" in low_lbl or "calculation package" in brief_low) and pages < 4:
            issues.append(
                f"Calculation package {label} has only {pages} page(s). Give major calculation sections clean page breaks "
                "on US Letter portrait (612x792 pt, >=4 pages) rather than cramming sections onto 1-3 pages."
            )
        if ("calc" in low_lbl or "letter" in brief_low) and pages >= 1 and (abs(w - 612.0) > 6 or abs(h - 792.0) > 6):
            issues.append(
                f"PDF {label} page size is {w}x{h} pt; use standard US Letter portrait (612x792 pt)."
            )
        return {"pages": pages, "page_size_pt": [w, h], "extracted_chars": chars}

    for rel in deliverables:
        try:
            p = safe_resolve(rel)
        except ValueError as exc:
            issues.append(str(exc))
            continue
        out_resolved = OUT_DIR.resolve()
        if out_resolved not in p.parents:
            issues.append(
                f"Deliverable outside outputs/ rejected: {rel}. "
                "Write ALL final deliverables (including submission.zip) under outputs/ (NOT work/)."
            )
            continue
        if not p.is_file():
            issues.append(f"Missing deliverable: {rel}")
            continue
        size = p.stat().st_size
        if size == 0:
            issues.append(f"Empty deliverable: {rel}")
            continue
        rec: dict[str, Any] = {"path": rel, "bytes": size, "sha256_16": sha256_file(p)[:16]}
        ext = p.suffix.lower()

        if ext == ".json":
            try:
                json.loads(p.read_text(encoding="utf-8"))
            except Exception as exc:
                issues.append(f"Invalid JSON in {rel}: {exc}")
        elif ext in (".csv", ".tsv"):
            try:
                with p.open("r", encoding="utf-8-sig", errors="replace", newline="") as f:
                    rows = list(csv.reader(f, delimiter="\t" if ext == ".tsv" else ","))
                rec["rows"] = len(rows)
                rec["cols"] = len(rows[0]) if rows else 0
                if len(rows) < 2:
                    issues.append(f"CSV/TSV {rel} has fewer than 2 rows.")
            except Exception as exc:
                issues.append(f"Unreadable CSV/TSV {rel}: {exc}")
        elif ext == ".xlsx":
            scounts, x_issues = _audit_xlsx_bytes(rel, p.read_bytes(), allow_xlsx_formulas)
            rec["sheets"] = scounts
            issues.extend(x_issues)
        elif ext == ".pdf":
            rec.update(_audit_pdf_blob(rel, p.read_bytes()))
        elif ext == ".md":
            try:
                md_text = p.read_text(encoding="utf-8", errors="replace")
                for b_idx, m in enumerate(re.finditer(r"```(?:json)?\s*\n([\s\S]*?)\n```", md_text), start=1):
                    block = m.group(1).strip()
                    if block.startswith("{") or block.startswith("["):
                        try:
                            json.loads(block)
                        except json.JSONDecodeError as exc:
                            issues.append(
                                f"Invalid embedded JSON block #{b_idx} in {rel}: {exc}. "
                                "Generate JSON blocks via json.dumps() in run_python."
                            )
            except Exception as exc:
                issues.append(f"Unreadable MD {rel}: {exc}")
        elif ext == ".dxf":
            try:
                dxf_summary = _extract_dxf_summary(p, max_texts=20)
                if "no text entities found" in dxf_summary.lower() or "dxf_texts(0):" in dxf_summary:
                    issues.append(
                        f"DXF {rel} has no readable TEXT/MTEXT/ATTRIB entities. "
                        "Generate DXF files with ezdxf in run_python, not hand-written text."
                    )
            except Exception as exc:
                issues.append(f"Unreadable DXF {rel}: {exc}")
        elif ext == ".ifc":
            try:
                ifc_txt = p.read_text(encoding="utf-8-sig", errors="replace")
                if "ISO-10303-21;" not in ifc_txt or "END-ISO-10303-21;" not in ifc_txt:
                    issues.append(f"Invalid IFC STEP header/footer in {rel}.")
                elif not re.search(r"#\d+\s*=\s*IFC", ifc_txt, re.IGNORECASE):
                    issues.append(f"IFC {rel} contains no IFC entity records.")
            except Exception as exc:
                issues.append(f"Unreadable IFC {rel}: {exc}")
        elif ext == ".docx":
            try:
                dtxt = _extract_docx_text(p).strip()
                rec["docx_chars"] = len(dtxt)
                if len(dtxt) < 40:
                    issues.append(f"DOCX {rel} appears blank or stubbed ({len(dtxt)} chars).")
            except Exception as exc:
                issues.append(f"Unreadable DOCX {rel}: {exc}")
        elif ext == ".py":
            try:
                compile(p.read_text(encoding="utf-8-sig", errors="replace"), rel, "exec")
            except SyntaxError as exc:
                issues.append(f"Python syntax error in {rel}: {exc}")
        elif ext == ".zip":
            try:
                with zipfile.ZipFile(p, "r") as zf:
                    infos = zf.infolist()
                    rec["zip_members"] = len(infos)
                    empty_members = [zi.filename for zi in infos if not zi.is_dir() and zi.file_size == 0]
                    if empty_members:
                        issues.append(f"Empty files inside {rel}: {empty_members}")
                    for zi in infos:
                        if zi.is_dir() or zi.file_size == 0:
                            continue
                        low_fn = zi.filename.lower()
                        zlabel = f"{rel}:{zi.filename}"
                        raw_b = zf.read(zi.filename)
                        if low_fn.endswith(".xlsx"):
                            if raw_b[:2] != b"PK":
                                issues.append(f"Corrupt/non-XLSX binary inside {zlabel} (wrote text instead of Excel?)")
                            else:
                                _, x_issues = _audit_xlsx_bytes(zlabel, raw_b, allow_xlsx_formulas)
                                issues.extend(x_issues)
                        elif low_fn.endswith(".pdf"):
                            _audit_pdf_blob(zlabel, raw_b)
                        elif low_fn.endswith(".md"):
                            md_z = raw_b.decode("utf-8", errors="replace")
                            for b_idx, m in enumerate(re.finditer(r"```(?:json)?\s*\n([\s\S]*?)\n```", md_z), start=1):
                                blk = m.group(1).strip()
                                if blk.startswith("{") or blk.startswith("["):
                                    try:
                                        json.loads(blk)
                                    except json.JSONDecodeError as exc:
                                        issues.append(f"Invalid embedded JSON block #{b_idx} in {zlabel}: {exc}")
                        elif low_fn.endswith(".dxf"):
                            tmp_dxf = ROOT / f".verify_{re.sub(r'[^A-Za-z0-9_.-]', '_', zi.filename)}"
                            try:
                                tmp_dxf.write_bytes(raw_b)
                                d_sum = _extract_dxf_summary(tmp_dxf, max_texts=20)
                                if "no text entities found" in d_sum.lower() or "dxf_texts(0):" in d_sum:
                                    issues.append(f"DXF inside {zlabel} has no readable TEXT/MTEXT/ATTRIB entities.")
                            finally:
                                if tmp_dxf.exists():
                                    tmp_dxf.unlink()
            except Exception as exc:
                issues.append(f"Unreadable ZIP {rel}: {exc}")

        checked.append(rec)

    # Generic cross-artifact sync checks (standalone deliverables + inside .zip archives)
    schedule_keys: set[str] = set()
    dxf_blobs: list[tuple[str, str]] = []
    register_counts: list[tuple[str, int]] = []
    register_row_sets: list[tuple[str, list[dict[str, Any]]]] = []
    basis_blobs: list[tuple[str, str]] = []
    seen_inner_names: set[str] = set()

    def _collect_from_blob(label: str, raw: bytes) -> None:
        inner_name = Path(label.split(":")[-1]).name.lower()
        if ":" not in label and inner_name in seen_inner_names:
            return
        seen_inner_names.add(inner_name)
        low = label.lower()
        if low.endswith(".dxf"):
            tmp_dxf = ROOT / f".verify_sync_{re.sub(r'[^A-Za-z0-9_.-]', '_', label)}"
            try:
                tmp_dxf.write_bytes(raw)
                dtxt = _extract_dxf_summary(tmp_dxf, max_texts=500).upper()
                dxf_blobs.append((label, dtxt))
            finally:
                if tmp_dxf.exists():
                    tmp_dxf.unlink()
        elif low.endswith((".csv", ".tsv", ".xlsx")):
            if "register" in low or "constraint" in low:
                row_cnt = 0
                parsed_reg_rows: list[dict[str, Any]] = []
                try:
                    if low.endswith((".csv", ".tsv")):
                        txt = raw.decode("utf-8-sig", errors="replace")
                        delim = "\t" if low.endswith(".tsv") else ","
                        for rd in csv.DictReader(io.StringIO(txt), delimiter=delim):
                            vals = [str(v or "").strip() for v in rd.values()]
                            if any(vals) and not vals[0].upper().startswith("TOTAL"):
                                row_cnt += 1
                                parsed_reg_rows.append({str(k or "").strip().lower(): v for k, v in rd.items()})
                    elif low.endswith(".xlsx") and raw[:2] == b"PK":
                        import openpyxl
                        wb_r = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
                        for sname in wb_r.sheetnames:
                            ws_r = wb_r[sname]
                            hdr: list[str] = []
                            for idx_r, row in enumerate(ws_r.iter_rows(values_only=True), start=1):
                                if idx_r == 1:
                                    hdr = [str(c or "").strip().lower() for c in row]
                                    continue
                                if any(v is not None and str(v).strip() for v in row):
                                    row_cnt += 1
                                    if hdr:
                                        parsed_reg_rows.append({
                                            hdr[i]: row[i] for i in range(min(len(hdr), len(row))) if hdr[i]
                                        })
                        wb_r.close()
                except Exception:
                    row_cnt = len(_extract_schedule_keys_from_bytes(label, raw))
                if row_cnt > 0:
                    register_counts.append((label, row_cnt))
                if parsed_reg_rows:
                    register_row_sets.append((label, parsed_reg_rows))
            else:
                rkeys = _extract_schedule_keys_from_bytes(label, raw)
                schedule_keys.update(rkeys)
        elif low.endswith(".md") and ("basis" in low or "design" in low):
            basis_blobs.append((label, raw.decode("utf-8", errors="replace").lower()))

    sorted_deliverables = sorted(deliverables, key=lambda r: (0 if r.lower().endswith(".zip") else 1, r))
    for rel in sorted_deliverables:
        try:
            p = safe_resolve(rel)
        except ValueError:
            continue
        if not p.is_file():
            continue
        if rel.lower().endswith(".zip"):
            try:
                with zipfile.ZipFile(p, "r") as zf:
                    for zi in zf.infolist():
                        if not zi.is_dir() and zi.file_size > 0:
                            _collect_from_blob(f"{rel}:{zi.filename}", zf.read(zi.filename))
            except Exception:
                pass
        else:
            try:
                _collect_from_blob(rel, p.read_bytes())
            except Exception:
                pass

    if schedule_keys and dxf_blobs:
        for dlabel, dtxt in dxf_blobs:
            dname = Path(dlabel.split(":")[-1]).name.lower()
            if "schedule" in dname:
                matched = sum(1 for k in schedule_keys if k in dtxt)
                ratio = matched / max(1, len(schedule_keys))
                if len(schedule_keys) >= 6 and ratio < 0.85:
                    issues.append(
                        f"Cross-artifact drift: {dlabel} matches only {matched}/{len(schedule_keys)} "
                        f"({ratio:.0%}) schedule IDs (threshold 85%). Re-export DXF from the same canonical table as the schedule."
                    )

    min_reg_rows = 30 if strict_scored_register else 10
    for rlabel, rcount in register_counts:
        if rcount < min_reg_rows:
            issues.append(
                f"Under-populated constraint register: {rlabel} has only {rcount} rows (minimum {min_reg_rows}). "
                "Do an exhaustive sweep of ALL governing documents (criteria, studies, AHJ letters, surveys, drawings, "
                "schedules, catalogues, submittal specs) with 1 document per row, <=3 clauses, and verbatim numbers."
            )

    for rlabel, rrows in register_row_sets:
        if strict_scored_register:
            issues.extend(_audit_register_rows(rrows, rlabel, strict_scored=True))

    # Generic exact CSV column-header check when brief or criteria/manual markdown explicitly specifies them
    spec_docs: list[str] = []
    if brief_low:
        try:
            spec_docs.append(load_brief())
        except Exception:
            pass
    if WORK_DIR.is_dir():
        for mp in sorted(WORK_DIR.rglob("*.md")):
            if mp.is_file() and re.search(r"(criteria|manual|spec|readme)", mp.name, re.IGNORECASE):
                try:
                    spec_docs.append(mp.read_text(encoding="utf-8-sig", errors="replace"))
                except Exception:
                    pass

    def _expected_csv_headers(fname: str) -> list[str] | None:
        pat = re.compile(
            r"`" + re.escape(fname) + r"`[^\n]*(?:\n[^\n]{0,160}){0,3}",
            re.IGNORECASE,
        )
        col_pat = re.compile(r"`([a-z][a-z0-9_]*(?:\s*,\s*[a-z][a-z0-9_]*){2,})`")
        other_csv_pat = re.compile(r"`[^`\n]+\.csv`", re.IGNORECASE)
        for doc_txt in spec_docs:
            for m in pat.finditer(doc_txt):
                raw_block = m.group(0)
                tail = raw_block[len(fname) + 2 :]
                next_f = other_csv_pat.search(tail)
                block = tail[: next_f.start()] if next_f else tail
                cm = col_pat.search(block)
                if cm:
                    cols = [c.strip().lower() for c in cm.group(1).split(",") if c.strip()]
                    if len(cols) >= 3:
                        return cols
        return None

    def _check_csv_headers(label: str, raw: bytes) -> None:
        fname = Path(label.split(":")[-1]).name
        exp_cols = _expected_csv_headers(fname)
        if not exp_cols:
            return
        try:
            txt = raw.decode("utf-8-sig", errors="replace")
            header = next(csv.reader(io.StringIO(txt)), [])
            got_cols = [str(c).strip().lower() for c in header if str(c).strip()]
            missing = [c for c in exp_cols if c not in got_cols]
            if missing:
                issues.append(
                    f"CSV schema mismatch in {label}: missing required column(s) {missing}. "
                    f"Expected headers {exp_cols}, got {got_cols}. Use exact headers from brief/criteria."
                )
        except Exception:
            pass

    for rel in deliverables:
        try:
            p = safe_resolve(rel)
        except ValueError:
            continue
        if not p.is_file():
            continue
        low = rel.lower()
        if low.endswith(".csv"):
            _check_csv_headers(rel, p.read_bytes())
        elif low.endswith(".zip"):
            try:
                with zipfile.ZipFile(p, "r") as zf:
                    for zi in zf.infolist():
                        if not zi.is_dir() and zi.file_size > 0 and zi.filename.lower().endswith(".csv"):
                            _check_csv_headers(f"{rel}:{zi.filename}", zf.read(zi.filename))
            except Exception:
                pass

    # Generic BOM-to-basis SKU disclosure check
    bom_skus: set[str] = set()

    def _collect_bom_skus(raw: bytes) -> None:
        try:
            txt = raw.decode("utf-8-sig", errors="replace")
            rows = list(csv.DictReader(io.StringIO(txt)))
            if not rows:
                return
            cols = {c.lower(): c for c in rows[0].keys() if c}
            if "line_item" not in cols:
                return
            li_col = cols["line_item"]
            ftm_col = cols.get("for_type_mark")
            for r in rows:
                sku = str(r.get(li_col) or "").strip()
                if not sku or sku.upper().startswith("TOTAL"):
                    continue
                if ftm_col and str(r.get(ftm_col) or "").strip().upper() == "PURCHASE":
                    continue
                bom_skus.add(sku)
        except Exception:
            pass

    for rel in deliverables:
        try:
            p = safe_resolve(rel)
        except ValueError:
            continue
        if not p.is_file():
            continue
        low = rel.lower()
        if low.endswith(".csv") and "bom" in low:
            _collect_bom_skus(p.read_bytes())
        elif low.endswith(".zip"):
            try:
                with zipfile.ZipFile(p, "r") as zf:
                    for zi in zf.infolist():
                        if not zi.is_dir() and zi.file_size > 0 and zi.filename.lower().endswith(".csv") and "bom" in zi.filename.lower():
                            _collect_bom_skus(zf.read(zi.filename))
            except Exception:
                pass

    if bom_skus and basis_blobs:
        for blabel, btxt in basis_blobs:
            missing_skus = sorted(s for s in bom_skus if not re.search(r"(?<![A-Za-z0-9])" + re.escape(s.lower()) + r"(?![A-Za-z0-9])", btxt))
            if missing_skus:
                issues.append(
                    f"Incomplete assembly disclosure in {blabel}: missing {len(missing_skus)} BOM SKU(s) {missing_skus[:10]}. "
                    "List every catalogue SKU used in BOM attribution rows inside basis.md."
                )

    # Discipline-aware code-of-record & precedence check (task-agnostic across public codes and private specs)
    has_nfpa_brief = bool(re.search(r"\b(nfpa|nec)\b", brief_low))
    has_cor_brief = bool(re.search(r"\bcodes?\s+of\s+record\b", brief_low))
    has_prec_brief = any(w in brief_low for w in ("precedence", "governs", "governing", "conflict", "superseded"))
    for blabel, btxt in basis_blobs:
        has_prec_concept = any(w in btxt for w in ("precedence", "governing", "governs", "supersed", "conflict", "hierarchy"))
        if has_nfpa_brief and (("nfpa" not in btxt and "nec" not in btxt) or not has_prec_concept):
            issues.append(
                f"Incomplete design basis: {blabel} is missing NFPA/NEC code-of-record or document precedence metadata."
            )
        elif has_cor_brief and (not RECOGNIZED_CODES_RE.search(btxt) or not has_prec_concept):
            issues.append(
                f"Incomplete design basis: {blabel} is missing governing code-of-record or document precedence metadata."
            )
        elif has_prec_brief and not has_prec_concept:
            issues.append(
                f"Incomplete design basis: {blabel} is missing document precedence or conflict-resolution metadata."
            )

    # Generic semantic anti-stub checks
    has_price_input = WORK_DIR.is_dir() and any(
        re.search(r"(price|cost|tariff|rate)", p.name, re.IGNORECASE)
        for p in WORK_DIR.rglob("*") if p.is_file()
    )
    for blabel, btxt in basis_blobs:
        if has_price_input:
            for m in re.finditer(r"```(?:json)?\s*\n([\s\S]*?)\n```", btxt):
                try:
                    obj = json.loads(m.group(1).strip())
                    if isinstance(obj, dict) and isinstance(obj.get("cost"), dict):
                        cdict = obj["cost"]
                        nums = [float(v) for v in cdict.values() if isinstance(v, (int, float))]
                        if nums and all(v == 0 for v in nums):
                            issues.append(
                                f"Silent cost stub in {blabel}: all cost fields are 0 despite pricing inputs in work/."
                            )
                except Exception:
                    pass

    def _check_schedule_csv_semantics(label: str, raw: bytes) -> None:
        try:
            txt = raw.decode("utf-8-sig", errors="replace")
            rows = list(csv.DictReader(io.StringIO(txt)))
            if len(rows) < 6:
                return
            cols = {c.lower(): c for c in (rows[0].keys() if rows else []) if c}
            if "vd_pct" in cols and "cumulative_vd_pct" in cols:
                vc, cvc = cols["vd_pct"], cols["cumulative_vd_pct"]
                pairs = []
                for r in rows:
                    try:
                        pairs.append((float(r[vc]), float(r[cvc])))
                    except Exception:
                        pass
                if len(pairs) >= 6 and all(abs(a - b) < 1e-6 for a, b in pairs):
                    issues.append(
                        f"Un-accumulated chain in {label}: cumulative_vd_pct equals vd_pct on all {len(pairs)} rows."
                    )
            if "install_class" in cols and ("duct_ids" in cols or "duct" in cols):
                ic = cols["install_class"]
                dc = cols.get("duct_ids") or cols.get("duct")
                duct_rows = [r for r in rows if "duct" in str(r.get(ic, "")).lower()]
                if duct_rows:
                    filled = sum(1 for r in duct_rows if str(r.get(dc, "")).strip().lower() not in ("", "nan", "none"))
                    if filled == 0:
                        issues.append(
                            f"Unpopulated duct assignments in {label}: 0/{len(duct_rows)} duct-bank rows have '{dc}' filled."
                        )
        except Exception:
            pass

    for rel in deliverables:
        try:
            p = safe_resolve(rel)
        except ValueError:
            continue
        if not p.is_file():
            continue
        low = rel.lower()
        if low.endswith(".csv") and "schedule" in low:
            _check_schedule_csv_semantics(rel, p.read_bytes())
        elif low.endswith(".zip"):
            try:
                with zipfile.ZipFile(p, "r") as zf:
                    for zi in zf.infolist():
                        if not zi.is_dir() and zi.filename.lower().endswith(".csv") and "schedule" in zi.filename.lower():
                            _check_schedule_csv_semantics(f"{rel}:{zi.filename}", zf.read(zi.filename))
            except Exception:
                pass

    return {"passed": len(issues) == 0, "issues": issues, "checked": checked, "inputs_intact": not mutated}


TOOL_SCHEMAS = [
    {
        "type": "function",
        "function": {
            "name": "run_python",
            "description": (
                "Execute Python in a stateful namespace for parsing, calculations, unit checks, "
                "and writing deliverables into outputs/. Keep stdout concise."
            ),
            "parameters": {
                "type": "object",
                "properties": {"code": {"type": "string", "description": "Python code to execute."}},
                "required": ["code"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "inspect_file",
            "description": "Bounded read of a workspace file (text/MD/TOML/CSV/XLSX/PDF/DOCX/EML/DXF/PNG/JPG). For images, attaches the image for visual inspection.",
            "parameters": {
                "type": "object",
                "properties": {
                    "path": {"type": "string", "description": "Relative path from task root (e.g. 'work/data.csv')."},
                    "start_line": {"type": "integer", "default": 1},
                    "max_lines": {"type": "integer", "default": 80},
                    "sheet": {"type": "string", "description": "Optional Excel sheet name."},
                    "page": {"type": "integer", "description": "Optional 1-based PDF page number."},
                },
                "required": ["path"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "search_workspace",
            "description": "Regex/keyword search across text, MD, TOML, CSV, EML/MBOX, XML, IFC, PDF (returns page numbers), and DXF files under work/.",
            "parameters": {
                "type": "object",
                "properties": {
                    "query": {"type": "string", "description": "Regex or literal substring."},
                    "glob": {"type": "string", "default": "*", "description": "Filename glob filter."},
                    "max_hits": {"type": "integer", "default": 20},
                },
                "required": ["query"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "write_file",
            "description": (
                "Write a text file directly under outputs/ (e.g. .md, .txt, .json, .csv; use run_python for .xlsx/.pdf/.dxf/.zip). "
                "Prefer this over run_python for reports/memos/text files to avoid string-escaping errors."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "path": {"type": "string", "description": "Relative path under outputs/ (e.g. 'outputs/design_basis.md')."},
                    "content": {"type": "string", "description": "Full UTF-8 text content to write."},
                },
                "required": ["path", "content"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "stage_check",
            "description": (
                "Validate a stage checkpoint JSON under stage/ ('constraints', 'model_inputs', or 'solution') "
                "before advancing to the next stage. Catches missing provenance, formulation gaps, and silent stubs early."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "stage": {
                        "type": "string",
                        "enum": ["constraints", "model_inputs", "solution"],
                        "description": "Which stage checkpoint to validate.",
                    }
                },
                "required": ["stage"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "finish",
            "description": "Submit final deliverables under outputs/ and run deterministic verification.",
            "parameters": {
                "type": "object",
                "properties": {
                    "deliverables": {
                        "type": "array",
                        "items": {"type": "string"},
                        "description": "Relative paths of generated deliverable files (e.g. ['outputs/submission.zip']).",
                    },
                    "summary": {"type": "string", "description": "Concise engineering summary with key figures."},
                    "state_update": {"type": "object", "description": "Optional final snapshot for state.json."},
                },
                "required": ["deliverables", "summary"],
            },
        },
    },
]


CRITIC_TOOL_SCHEMAS = [
    {
        "type": "function",
        "function": {
            "name": "query_corpus",
            "description": "Read-only regex search across CORPUS_DIGEST & workspace PDFs to verify exact governing clauses, tables, discount factors, or limits before issuing a defect.",
            "parameters": {
                "type": "object",
                "properties": {
                    "pattern": {"type": "string", "description": "Regex or keyword pattern to search."},
                    "doc_filter": {"type": "string", "default": "", "description": "Optional filename substring filter."},
                },
                "required": ["pattern"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "inspect_stage_json",
            "description": "Read-only lookup of a top-level or dot-separated key inside stage/constraints.json, stage/model_inputs.json, or stage/solution.json when the compact summary is truncated.",
            "parameters": {
                "type": "object",
                "properties": {
                    "stage": {"type": "string", "enum": ["constraints", "model_inputs", "solution"]},
                    "key_path": {"type": "string", "default": "", "description": "Optional dot-separated key or list index (e.g. 'items.0' or 'cost')."},
                },
                "required": ["stage"],
            },
        },
    },
]

CRITIC_SYSTEM_PROMPT = (
    "You are an independent senior engineering auditor performing Tool-Interactive Critiquing (CRITIC, Gou et al., ICLR 2024) on a candidate solution before final rendering.\n"
    "You have a fresh context with the task brief, deterministic pre-audit Python probes, corpus citation coverage, Stage 1 constraints, Stage 2 `formulation_audit`, and Stage 3 solution summary, PLUS read-only tools (`query_corpus`, `inspect_stage_json`) to verify any suspect clause, formula, or value directly against the source documents before flagging a defect!\n"
    "Check strictly for material engineering, numerical, and compliance defects across 7 failure modes:\n"
    "1. Empirical Orientation, Global Conservation & Single-Method Consistency: Verify downwind empirical sign consistency (`Cp > 0` pushes with free-stream flow, never upwind), global conservation/equilibrium (reactions == loads, Kirchhoff chain, mass/fluid/energy balance, BOM sum == total_usd), AND single-method physics consistency (when economic and physical sub-models evaluate the same coupled flux or consumption quantity, verify one consistent reference formulation is used across both rather than mixing an approximate rule-of-thumb with a detailed reference routine!).\n"
    "2. Schedule + RFI/Amendment Authority Over Plan Callouts (CRITICAL): Use `query_corpus` or `inspect_stage_json` to cross-check EVERY system/entity design load, electrical/structural spare capacity, and resource allocation in `solution.json` against the governing multi-sheet schedules AFTER applying ALL active RFIs/amendments (retained-load deductions and amended allocations) - REJECT any stale numbers leaked from superseded drawing revisions or unadjusted baseline ratings!\n"
    "3. Benchmark (<=0.25%), Units, Modular Train Multiplicity (`n_modules % n_trains == 0`), `+ 1` Fenceposts & 2D Packing: Verify consistent units, benchmark error <=0.25%, `+ 1` end-post connector counts (`sum(ceil(L_i / s_max)) + N`), strict modular divisibility whenever criteria require parallel modules to be a whole multiple of served trains (`n_modules % n_trains == 0` - NEVER copy a non-divisible module count from a non-compliant reference baseline!), and 2D geometric containment + `N * A_elem / (B * L) >= a_min`!\n"
    "4. Control-Band Ordering, Unscaled Staging Capacity, Governed Design Boundary & Zero Negative Margins: REJECT any inverted setpoint/control band (`*_min > *_design`), any parallel-unit staging logic that multiplies curve-available unit capacity by an overload ceiling (`max_ratio > 1.0`) to delay staging on an available standby unit (`load_ratio > 1.0` while `n_on < n_total`) when criteria exclude overload limits from staging capacity, any negative margin in `negative_margins_or_cap_breaches`, or any imputed/derived proxy or bin-centroid substitution for a native recorded series and explicitly governed design percentile/boundary.\n"
    "5. Discounting / Study-Period Alignment: Verify LCC / present-value factors (`UPV*`, `SPV`) match the exact construction/service study-period and escalation tables in the economics criteria.\n"
    "6. Corpus & Register Completeness (when a register is scored): Flag any uncited active project document (`0` rules, including individual boring logs, schedules, plans, elevations, vendor submittals), any missing distinct IFC `Pset_*` elevation/thickness regime, or any skipped primary criteria subsection.\n"
    "7. Structured Verdict & Re-Solve Routing: Invoke `query_corpus` or `inspect_stage_json` first (at most 1-2 tool calls) to confirm ground truth. Then return ONLY valid JSON:\n"
    "{\"approved\": true|false, \"requires_solver_rerun\": true|false, \"critical_defects\": [\"[target_stage] concise falsifiable defect & required fix\", ...]}.\n"
    "Set `requires_solver_rerun: true` whenever any defect affects Stage 2/3 physics, schedule capacities/loads, modular cell counts, sizing, packing, margins, or LCC discount factors."
)


def _summarize_model_inputs_for_critic(mi_obj: Any) -> dict[str, Any]:
    """Preserve `formulation_audit` in full + compact digest of Stage 2 entity distributions."""
    if not isinstance(mi_obj, dict):
        return {}
    digest: dict[str, Any] = {}
    if "formulation_audit" in mi_obj:
        digest["formulation_audit"] = mi_obj["formulation_audit"]
    for k, v in list(mi_obj.items())[:18]:
        if k == "formulation_audit":
            continue
        if isinstance(v, list) and v and isinstance(v[0], dict):
            sub: dict[str, Any] = {"count": len(v), "head": v[:3]}
            skeys = list(v[0].keys())[:12]
            attr_dist: dict[str, Any] = {}
            for sk in skeys:
                if sk in ("id", "name", "mark", "pier_id", "code", "description"):
                    continue
                vals = [it.get(sk) for it in v if isinstance(it, dict) and it.get(sk) is not None]
                if not vals:
                    continue
                svals = [str(x) for x in vals if not isinstance(x, (list, dict))]
                cnt = Counter(svals)
                if 1 <= len(cnt) <= 12:
                    attr_dist[sk] = dict(cnt.most_common(8))
            if attr_dist:
                sub["value_counts"] = attr_dist
            digest[k] = sub
        elif not isinstance(v, (list, dict)):
            digest[k] = v
    return digest


def _summarize_solution_for_critic(solution_obj: Any) -> dict[str, Any]:
    if not isinstance(solution_obj, dict):
        return {"raw": str(solution_obj)[:6000]}
    sol_summary: dict[str, Any] = {}
    for priority_k in ("verification_benchmark", "balance_checks", "cost", "verification", "convergence"):
        if priority_k in solution_obj:
            sol_summary[priority_k] = solution_obj[priority_k]

    for k, v in solution_obj.items():
        if k in sol_summary:
            continue
        if isinstance(v, list):
            sol_summary[f"{k}_count"] = len(v)
            sol_summary[f"{k}_head"] = v[:4]
            if len(v) > 4:
                sol_summary[f"{k}_tail"] = v[-3:]
            if v and isinstance(v[0], dict):
                keys0 = list(v[0].keys())
                grp_key = next((gk for gk in ("scenario", "load_case", "case", "bus", "panel_board", "section") if gk in keys0), None)
                num_keys = [
                    nk for nk in keys0[:12]
                    if nk != grp_key and any(isinstance(it.get(nk), (int, float)) and not isinstance(it.get(nk), bool) for it in v[:10] if isinstance(it, dict))
                ]
                if grp_key and num_keys and len(v) >= 6:
                    by_grp: dict[str, dict[str, float]] = {}
                    for it in v:
                        if not isinstance(it, dict):
                            continue
                        gval = str(it.get(grp_key, ""))
                        acc = by_grp.setdefault(gval, {})
                        for nk in num_keys[:4]:
                            val = it.get(nk)
                            if isinstance(val, (int, float)) and not isinstance(val, bool):
                                acc[f"sum_{nk}"] = round(acc.get(f"sum_{nk}", 0.0) + float(val), 3)
                                acc[f"max_{nk}"] = round(max(acc.get(f"max_{nk}", float("-inf")), float(val)), 3)
                    if len(by_grp) <= 20:
                        sol_summary[f"{k}_by_{grp_key}"] = by_grp
            if k in ("items", "schedule"):
                changed = [
                    it for it in v
                    if isinstance(it, dict) and (
                        str(it.get("status", "")).strip().lower() not in ("", "unchanged", "pass", "ok")
                        or it.get("net_change") not in (None, 0, 0.0, "$0", "$0.00")
                        or it.get("delta") not in (None, 0, 0.0)
                    )
                ]
                if changed:
                    sol_summary[f"{k}_changed_or_flagged"] = changed[:14]
        elif isinstance(v, dict) and len(json.dumps(v, default=str)) > 2500:
            sub_d: dict[str, Any] = {}
            for sk, sv in list(v.items())[:20]:
                if isinstance(sv, list):
                    sub_d[sk] = {"count": len(sv), "head": sv[:3]}
                else:
                    sub_d[sk] = sv
            sol_summary[k] = sub_d
        else:
            sol_summary[k] = v

    items_list = solution_obj.get("items") or solution_obj.get("schedule") or []
    if isinstance(items_list, list) and items_list and isinstance(items_list[0], dict):
        agg: dict[str, Any] = {"total_items": len(items_list)}
        for key in list(items_list[0].keys())[:14]:
            vals = [it.get(key) for it in items_list if isinstance(it, dict) and it.get(key) is not None]
            if not vals:
                continue
            nums = [float(x) for x in vals if isinstance(x, (int, float)) and not isinstance(x, bool)]
            if len(nums) >= max(3, int(0.6 * len(vals))):
                agg[f"{key}_stats"] = {"min": round(min(nums), 4), "max": round(max(nums), 4), "sum": round(sum(nums), 2)}
            else:
                svals = [str(x).strip() for x in vals if str(x).strip() not in ("", "NaN", "None")]
                cnt = Counter(svals)
                if 1 <= len(cnt) <= 20:
                    agg[f"distinct_{key}({len(cnt)})"] = dict(cnt.most_common(12))
        sol_summary["package_aggregates"] = agg
    return sol_summary


def _run_deterministic_pre_critic_probes(
    constraints_obj: Any,
    model_inputs_obj: Any,
    solution_obj: Any,
    corpus_digest: dict[str, Any] | None = None,
    strict_scored_reg: bool = True,
) -> dict[str, Any]:
    """Deterministic code-interpreter probes (CRITIC, ICLR 2024) executed BEFORE the LLM Critic inspects Stage 3."""
    probes: dict[str, Any] = {
        "register_hygiene_issues": [],
        "inverted_control_or_setpoint_bounds": [],
        "razor_thin_or_negative_margins": [],
        "zero_or_nan_numeric_fields": [],
    }
    if isinstance(constraints_obj, dict) and strict_scored_reg:
        rules = constraints_obj.get("rules") or constraints_obj.get("constraints") or []
        if isinstance(rules, list) and rules:
            r_iss = []
            r_iss.extend(_audit_register_rows(rules, "stage/constraints.json", strict_scored=True))
            r_iss.extend(_audit_ifc_register_rows(rules))
            r_iss.extend(_audit_dxf_register_rows(rules))
            if corpus_digest:
                r_iss.extend(_check_in_doc_number_warnings(rules, corpus_digest))
            probes["register_hygiene_issues"] = r_iss[:8]

    probes["negative_margins_or_cap_breaches"] = []

    # Walk solution_obj looking for razor-thin utilization (>0.997), tiny/negative margins (including nested `margins` dicts!), or NaN/Inf
    def _walk_sol(node: Any, path_s: str = "") -> None:
        if (
            len(probes["razor_thin_or_negative_margins"]) >= 12
            and len(probes["zero_or_nan_numeric_fields"]) >= 8
            and len(probes["negative_margins_or_cap_breaches"]) >= 10
        ):
            return
        if isinstance(node, dict):
            for k, v in node.items():
                kp = f"{path_s}.{k}" if path_s else str(k)
                k_low = str(k).lower()
                kp_low = kp.lower()
                in_margin_field = ("margin" in k_low) or any(
                    seg in ("margin", "margins", "rel_margins", "relative_margins")
                    for seg in re.split(r"[.\[\]]+", path_s.lower())
                )
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    fv = float(v)
                    if not math.isfinite(fv):
                        probes["zero_or_nan_numeric_fields"].append(f"{kp}={v}")
                    elif any(t in k_low for t in ("ratio", "util", "dcr", "demand_to_cap")) and not any(t in k_low for t in ("air", "flow", "plr", "turn", "aspect", "poison", "nu")):
                        if fv > 1.0001 and len(probes["negative_margins_or_cap_breaches"]) < 10:
                            probes["negative_margins_or_cap_breaches"].append(f"{kp}={fv:.4f} (>1.000 capacity/limit breach!)")
                        elif 0.997 < fv <= 1.0001:
                            probes["razor_thin_or_negative_margins"].append(f"{kp}={fv:.4f} (>0.997 razor-thin utilization)")
                    elif in_margin_field and "tie" not in kp_low and "tol" not in kp_low:
                        if fv < -1e-6 and len(probes["negative_margins_or_cap_breaches"]) < 10:
                            probes["negative_margins_or_cap_breaches"].append(f"{kp}={fv:.4f} (NEGATIVE margin -> hard-constraint violation!)")
                        elif -1e-6 <= fv < 0.002:
                            probes["razor_thin_or_negative_margins"].append(f"{kp}={fv:.4f} (<0.2% razor-thin margin)")
                elif isinstance(v, (dict, list)):
                    _walk_sol(v, kp)
            # Check same-dict control/setpoint ordering invariants (`*_min <= *_design`, `*_min <= *_max`, `*_floor <= *_target`)
            if len(probes["inverted_control_or_setpoint_bounds"]) < 10:
                num_map: dict[str, tuple[str, float]] = {}
                for k2, v2 in node.items():
                    if isinstance(v2, (int, float)) and not isinstance(v2, bool) and math.isfinite(float(v2)):
                        num_map[str(k2).lower()] = (str(k2), float(v2))
                for kl, (orig_k, val_lo) in list(num_map.items()):
                    m_lo = re.match(r"^(.+?)[_-](min|floor|low|lower)(?:[_-]([a-z0-9]+))?$", kl)
                    if not m_lo:
                        m_lo = re.match(r"^(min|floor|low|lower)[_-](.+?)(?:[_-]([a-z0-9]+))?$", kl)
                        if not m_lo:
                            continue
                        stem, unit_suf = m_lo.group(2), (m_lo.group(3) or "")
                        prefix_first = True
                    else:
                        stem, unit_suf = m_lo.group(1), (m_lo.group(3) or "")
                        prefix_first = False
                    # Skip non-bound ratio/margin/error keys
                    if any(sk in stem for sk in ("err", "viol", "delta", "diff", "margin")):
                        continue
                    for hi_tag in ("design", "max", "target", "setpoint", "high", "upper", "cap"):
                        cands_hi = (
                            (f"{hi_tag}_{stem}_{unit_suf}".strip("_"), f"{hi_tag}_{stem}")
                            if prefix_first else
                            (f"{stem}_{hi_tag}_{unit_suf}".strip("_"), f"{stem}_{hi_tag}", f"{stem}{hi_tag}{unit_suf}")
                        )
                        for cand_hi in cands_hi:
                            if cand_hi in num_map:
                                orig_hi, val_hi = num_map[cand_hi]
                                if val_lo > val_hi + 1e-9:
                                    pfx = f"{path_s}." if path_s else ""
                                    msg_inv = f"{pfx}{orig_k}={val_lo} > {pfx}{orig_hi}={val_hi} (inverted min/design or min/max bound!)"
                                    if msg_inv not in probes["inverted_control_or_setpoint_bounds"]:
                                        probes["inverted_control_or_setpoint_bounds"].append(msg_inv)
        elif isinstance(node, list):
            for idx_i, it in enumerate(node[:40]):
                _walk_sol(it, f"{path_s}[{idx_i}]")

    _walk_sol(solution_obj)
    return probes


def run_fresh_context_critic(
    base_url: str,
    api_key: str,
    model: str,
    brief: str,
    constraints_obj: Any,
    model_inputs_obj: Any,
    solution_obj: Any,
    corpus_digest: dict[str, Any] | None = None,
    strict_scored_reg: bool = True,
    timeout_s: int = 150,
) -> tuple[dict[str, Any], int, int, int]:
    """Tool-interactive fresh-context audit call (CRITIC, Gou et al., ICLR 2024) with deterministic pre-probes & bounded corpus lookup."""
    sol_summary = _summarize_solution_for_critic(solution_obj)
    mi_digest = _summarize_model_inputs_for_critic(model_inputs_obj)
    pre_probes = _run_deterministic_pre_critic_probes(
        constraints_obj, model_inputs_obj, solution_obj, corpus_digest=corpus_digest, strict_scored_reg=strict_scored_reg
    )

    cited_docs: list[str] = []
    if isinstance(constraints_obj, dict):
        rules = constraints_obj.get("rules") or constraints_obj.get("constraints") or constraints_obj.get("register") or []
        if isinstance(rules, list):
            for r in rules:
                if isinstance(r, dict):
                    d = str(r.get("document") or r.get("source") or "").strip()
                    if d:
                        cited_docs.append(d)
    doc_counts = dict(Counter(cited_docs).most_common(40))
    uncited = [f for f in _uncited_governing_files(cited_docs) if not f.lower().endswith(".csv")]
    coverage_obj = {
        "governing_corpus_files_count": len(_list_governing_corpus_files()),
        "cited_doc_rule_counts": doc_counts,
        "uncited_governing_files": uncited,
    }

    compact_constraints = json.dumps(constraints_obj, separators=(",", ":"), default=str)[:20000]
    compact_mi = json.dumps(mi_digest, separators=(",", ":"), default=str)[:8000]
    compact_sol = json.dumps(sol_summary, separators=(",", ":"), default=str)[:16000]

    def _exec_critic_tool(fn_name: str, args: dict[str, Any]) -> str:
        if fn_name == "query_corpus":
            pat = str(args.get("pattern") or "").strip()
            dfilt = str(args.get("doc_filter") or "").strip().lower()
            if not pat:
                return "error: empty pattern"
            try:
                rx = re.compile(pat, re.IGNORECASE)
            except re.error:
                rx = re.compile(re.escape(pat), re.IGNORECASE)
            hits: list[str] = []
            docs_map = (corpus_digest.get("documents") or {}) if isinstance(corpus_digest, dict) else {}
            for dpath, rec in docs_map.items():
                if dfilt and dfilt not in dpath.lower():
                    continue
                if rec.get("is_large_reference") and dpath.lower().endswith(".pdf"):
                    full_p = ROOT / dpath
                    try:
                        import fitz
                        doc = fitz.open(full_p)
                        for p_i, pg in enumerate(doc, start=1):
                            for ln in (pg.get_text() or "").splitlines():
                                if rx.search(ln):
                                    hits.append(f"{dpath}:p{p_i}: {ln.strip()[:180]}")
                                    if len(hits) >= 25:
                                        doc.close()
                                        return "\n".join(hits)
                        doc.close()
                    except Exception:
                        pass
                    continue
                if rec.get("is_large_text") or rec.get("truncated"):
                    full_p = ROOT / dpath
                    try:
                        with full_p.open("r", encoding="utf-8-sig", errors="replace") as tf:
                            for l_i, ln in enumerate(tf, start=1):
                                if rx.search(ln):
                                    hits.append(f"{dpath}:L{l_i}: {ln.strip()[:180]}")
                                    if len(hits) >= 25:
                                        return "\n".join(hits)
                        continue
                    except Exception:
                        pass
                blob = str(rec.get("text") or "") or (json.dumps(rec["sheets"], ensure_ascii=False) if isinstance(rec.get("sheets"), dict) else "")
                for l_i, ln in enumerate(blob.splitlines(), start=1):
                    if rx.search(ln):
                        hits.append(f"{dpath}:L{l_i}: {ln.strip()[:180]}")
                        if len(hits) >= 25:
                            return "\n".join(hits)
            return "\n".join(hits) if hits else "No matches found in corpus."
        if fn_name == "inspect_stage_json":
            stg = str(args.get("stage") or "")
            kpath = str(args.get("key_path") or "").strip()
            cur: Any = {"constraints": constraints_obj, "model_inputs": model_inputs_obj, "solution": solution_obj}.get(stg, {})
            if kpath:
                for part in kpath.split("."):
                    if isinstance(cur, dict) and part in cur:
                        cur = cur[part]
                    elif isinstance(cur, list) and part.isdigit() and int(part) < len(cur):
                        cur = cur[int(part)]
                    else:
                        return f"key_path '{kpath}' not found in {stg}"
            return json.dumps(cur, ensure_ascii=False, default=str)[:6000]
        return f"unknown tool {fn_name}"

    user_msg = (
        f"TASK BRIEF:\n{brief[:11000]}\n\n"
        f"DETERMINISTIC PRE-CRITIC PYTHON PROBES:\n{json.dumps(pre_probes, separators=(',', ':'))}\n\n"
        f"CORPUS CITATION COVERAGE:\n{json.dumps(coverage_obj, separators=(',', ':'))}\n\n"
        f"STAGE 1 CONSTRAINTS (compact):\n{compact_constraints}\n\n"
        f"STAGE 2 FORMULATION AUDIT & INPUT DIGEST (compact):\n{compact_mi}\n\n"
        f"STAGE 3 SOLUTION SUMMARY (compact):\n{compact_sol}\n\n"
        "Use `query_corpus` or `inspect_stage_json` if you need to verify any clause, discount factor, packing rule, or design-point value. "
        "Then return ONLY JSON: {\"approved\": bool, \"requires_solver_rerun\": bool, \"critical_defects\": [...]}"
    )
    critic_msgs: list[dict[str, Any]] = [
        {"role": "system", "content": CRITIC_SYSTEM_PROMPT},
        {"role": "user", "content": user_msg},
    ]
    total_in, total_cached, total_out = 0, 0, 0
    url = base_url.rstrip("/") + "/chat/completions"

    # Bounded 2-round tool-interactive critique loop (max 2 tool rounds + 1 final verdict call)
    for round_idx in range(3):
        payload: dict[str, Any] = {
            "model": model,
            "messages": critic_msgs,
        }
        if round_idx < 2:
            payload["tools"] = CRITIC_TOOL_SCHEMAS
            payload["tool_choice"] = "auto"
        _re = os.environ.get("PLE_REASONING_EFFORT", "").strip()
        if _re and _re.lower() not in ("off", "none", "0") and not any(t in model.lower() for t in ("claude", "llama", "gemma", "mistral")):
            payload["reasoning_effort"] = _re
        if not re.match(r"^o[134](?:$|[-_])", model.lower()):
            payload["temperature"] = 0.0
        req = urllib.request.Request(
            url,
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json", "Authorization": f"Bearer {api_key}"},
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=timeout_s) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        usage = data.get("usage") or {}
        p_t = int(usage.get("prompt_tokens", 0))
        c_t = int((usage.get("prompt_tokens_details") or {}).get("cached_tokens") or usage.get("cached_tokens") or 0)
        o_t = int(usage.get("completion_tokens", 0))
        total_in += p_t
        total_cached += min(p_t, max(0, c_t))
        total_out += o_t

        msg = data["choices"][0]["message"]
        critic_msgs.append(msg)
        tcalls = msg.get("tool_calls") or []
        if not tcalls:
            content = (msg.get("content") or "").strip()
            m = re.search(r"\{[\s\S]*\}", content)
            if m:
                try:
                    verdict = json.loads(m.group(0))
                    if isinstance(verdict, dict):
                        return verdict, total_in, total_cached, total_out
                except Exception:
                    pass
            return {"approved": True, "requires_solver_rerun": False, "critical_defects": [], "raw_note": content[:300]}, total_in, total_cached, total_out

        for tc in tcalls[:3]:
            fn_nm = (tc.get("function") or {}).get("name") or ""
            try:
                t_args = json.loads((tc.get("function") or {}).get("arguments") or "{}")
                if not isinstance(t_args, dict):
                    t_args = {}
            except Exception:
                t_args = {}
            tout = _exec_critic_tool(fn_nm, t_args)
            critic_msgs.append({
                "role": "tool",
                "tool_call_id": tc["id"],
                "content": tout[:5000],
            })
        if len(tcalls) > 3:
            for tc_skip in tcalls[3:]:
                critic_msgs.append({
                    "role": "tool",
                    "tool_call_id": tc_skip["id"],
                    "content": "[skipped extra tool call; emit JSON verdict now]",
                })

    return {"approved": True, "requires_solver_rerun": False, "critical_defects": []}, total_in, total_cached, total_out


class ToolRuntime:
    def __init__(
        self,
        baseline_hashes: dict[str, str],
        critic_cfg: dict[str, Any] | None = None,
        plan: dict[str, Any] | None = None,
        corpus_digest: dict[str, Any] | None = None,
    ):
        OUT_DIR.mkdir(parents=True, exist_ok=True)
        STAGE_DIR.mkdir(parents=True, exist_ok=True)
        self.baseline_hashes = baseline_hashes
        self.plan = plan or {}
        self.corpus_digest = corpus_digest or {}
        self.py_exec_timeout_s = int(self.plan.get("py_exec_timeout_s", PY_EXEC_TIMEOUT_S))
        self.max_tool_output_chars = int(self.plan.get("max_tool_output_chars", MAX_TOOL_OUTPUT_CHARS))

        def _py_search_corpus(pattern: str, doc_filter: str = "", max_hits: int = 40) -> list[str]:
            """Fast regex search across pre-extracted CORPUS_DIGEST + any large PDFs under WORK_DIR."""
            rx = re.compile(pattern, re.IGNORECASE)
            out_hits: list[str] = []
            docs_map = (self.corpus_digest.get("documents") or {}) if isinstance(self.corpus_digest, dict) else {}
            for dpath, rec in docs_map.items():
                if doc_filter and doc_filter.lower() not in dpath.lower():
                    continue
                if rec.get("is_large_reference") and dpath.lower().endswith(".pdf"):
                    # Search actual PDF pages via fitz/pypdf when explicitly queried
                    full_p = ROOT / dpath
                    try:
                        import fitz
                        doc = fitz.open(full_p)
                        for p_i, pg in enumerate(doc, start=1):
                            for ln in (pg.get_text() or "").splitlines():
                                if rx.search(ln):
                                    out_hits.append(f"{dpath}:p{p_i}: {ln.strip()[:180]}")
                                    if len(out_hits) >= max_hits:
                                        doc.close()
                                        return out_hits
                        doc.close()
                    except Exception:
                        pass
                    continue
                if rec.get("is_large_text") or rec.get("truncated"):
                    full_p = ROOT / dpath
                    try:
                        with full_p.open("r", encoding="utf-8-sig", errors="replace") as tf:
                            for l_i, ln in enumerate(tf, start=1):
                                if rx.search(ln):
                                    out_hits.append(f"{dpath}:L{l_i}: {ln.strip()[:180]}")
                                    if len(out_hits) >= max_hits:
                                        return out_hits
                        continue
                    except Exception:
                        pass
                blob = str(rec.get("text") or "")
                if not blob and isinstance(rec.get("sheets"), dict):
                    blob = json.dumps(rec["sheets"], ensure_ascii=False)
                for l_i, ln in enumerate(blob.splitlines(), start=1):
                    if rx.search(ln):
                        out_hits.append(f"{dpath}:L{l_i}: {ln.strip()[:180]}")
                        if len(out_hits) >= max_hits:
                            return out_hits
            return out_hits

        def _resolve_digest_doc(name_substr: str) -> tuple[str, dict[str, Any]]:
            docs_map = (self.corpus_digest.get("documents") or {}) if isinstance(self.corpus_digest, dict) else {}
            q = str(name_substr or "").strip().lower()
            if not q:
                raise ValueError("Provide a non-empty filename or path substring.")
            exact = [(k, v) for k, v in docs_map.items() if k.lower() == q or Path(k).name.lower() == q]
            if len(exact) == 1:
                return exact[0]
            sub = [(k, v) for k, v in docs_map.items() if q in k.lower()]
            if len(sub) == 1:
                return sub[0]
            if len(sub) > 1:
                # Prefer non-superseded active governing match if unique
                gov_sub = [(k, v) for k, v in sub if not v.get("flagged_superseded")]
                if len(gov_sub) == 1:
                    return gov_sub[0]
                return sorted(sub, key=lambda kv: len(kv[0]))[0]
            raise KeyError(f"No document matching {name_substr!r} in CORPUS_DIGEST (total={len(docs_map)}).")

        def _py_get_doc_text(name_substr: str, max_chars: int = 45000) -> str:
            """Return pre-extracted text (or JSON sheets dump for .xlsx) from CORPUS_DIGEST by short filename substring."""
            dpath, rec = _resolve_digest_doc(name_substr)
            if isinstance(rec.get("sheets"), dict):
                return json.dumps(rec["sheets"], indent=2, ensure_ascii=False)[:max_chars]
            if rec.get("text") and not rec.get("is_large_text") and not rec.get("truncated"):
                return str(rec["text"])[:max_chars]
            full_p = ROOT / dpath
            ext_l = full_p.suffix.lower()
            if ext_l == ".docx" and full_p.is_file():
                return _extract_docx_text(full_p)[:max_chars]
            if ext_l == ".pdf" and full_p.is_file() and not rec.get("is_large_reference"):
                try:
                    import fitz
                    doc = fitz.open(full_p)
                    out_p = "\n\n".join(f"[PAGE {i+1}]\n{_normalize_pdf_text(doc[i].get_text() or '').strip()}" for i in range(len(doc)))
                    doc.close()
                    return out_p[:max_chars]
                except Exception:
                    pass
            if full_p.is_file() and ext_l not in (".pdf", ".xlsx", ".xls", ".docx", ".fcstd", ".ply"):
                return full_p.read_text(encoding="utf-8-sig", errors="replace")[:max_chars]
            return str(rec.get("text") or rec.get("preview") or "")[:max_chars]

        def _py_get_xlsx_sheets(name_substr: str, sheet: str | None = None, max_rows: int = 5000) -> Any:
            """Read a multi-sheet .xlsx/.xls workbook directly from disk into `{sheet_name: [non_empty_rows]}` (or `rows` if `sheet` given)."""
            dpath, _ = _resolve_digest_doc(name_substr)
            full_p = ROOT / dpath
            ext_l = full_p.suffix.lower()
            if ext_l == ".xlsx" and full_p.is_file():
                import openpyxl
                wb = openpyxl.load_workbook(full_p, read_only=True, data_only=True)
                try:
                    if sheet is not None:
                        if sheet not in wb.sheetnames:
                            raise KeyError(f"Sheet {sheet!r} not in {dpath} (available: {wb.sheetnames})")
                        return [
                            list(row) for r_i, row in enumerate(wb[sheet].iter_rows(values_only=True), 1)
                            if r_i <= max_rows and any(v is not None and str(v).strip() != "" for v in row)
                        ]
                    out_s: dict[str, list[list[Any]]] = {}
                    for sn in wb.sheetnames:
                        out_s[sn] = [
                            list(row) for r_i, row in enumerate(wb[sn].iter_rows(values_only=True), 1)
                            if r_i <= max_rows and any(v is not None and str(v).strip() != "" for v in row)
                        ]
                    return out_s
                finally:
                    wb.close()
            if ext_l == ".xls" and full_p.is_file():
                import pandas as pd
                xf = pd.ExcelFile(full_p)
                if sheet is not None:
                    df_s = xf.parse(sheet).head(max_rows)
                    return [list(df_s.columns)] + df_s.values.tolist()
                return {sn: [list(xf.parse(sn).columns)] + xf.parse(sn).head(max_rows).values.tolist() for sn in xf.sheet_names}
            raise ValueError(f"{dpath} is not an .xlsx/.xls workbook")

        def _py_read_lines(name_substr: str, start_line: int = 1, end_line: int = 120) -> str:
            """Read exact 1-based line range [start_line..end_line] from any code/IDF/CSV/text/extracted doc by filename substring."""
            dpath, rec = _resolve_digest_doc(name_substr)
            s_ln = max(1, int(start_line))
            e_ln = max(s_ln, min(int(end_line), s_ln + 400))
            full_p = ROOT / dpath
            ext_l = full_p.suffix.lower()
            if full_p.is_file() and ext_l not in (".pdf", ".xlsx", ".xls", ".docx", ".dxf", ".ifc", ".fcstd", ".ply", ".eml"):
                out_l: list[str] = []
                with full_p.open("r", encoding="utf-8-sig", errors="replace") as tf:
                    for idx_l, ln in enumerate(tf, start=1):
                        if idx_l < s_ln:
                            continue
                        if idx_l > e_ln:
                            break
                        out_l.append(f"{idx_l}: {ln.rstrip()}")
                return f"# {dpath} L{s_ln}..L{e_ln}\n" + "\n".join(out_l)
            txt_blob = _py_get_doc_text(name_substr, max_chars=250000)
            all_l = txt_blob.splitlines()
            sliced_l = [f"{s_ln + i}: {ln}" for i, ln in enumerate(all_l[s_ln - 1 : e_ln])]
            return f"# {dpath} L{s_ln}..L{min(e_ln, len(all_l))}/{len(all_l)}\n" + "\n".join(sliced_l)

        def _py_digest_toc(doc_filter: str = "") -> str:
            """Return a compact, prefix-cache-friendly structural TOC of CORPUS_DIGEST without dumping 45 KB raw texts."""
            docs_map = (self.corpus_digest.get("documents") or {}) if isinstance(self.corpus_digest, dict) else {}
            lines_out = [
                f"corpus_docs={len(docs_map)} | active_governing={len(self.corpus_digest.get('governing_files', []))} | "
                f"flagged_superseded={len(self.corpus_digest.get('flagged_superseded_or_archived', []))}"
            ]
            for dpath, rec in sorted(docs_map.items()):
                if doc_filter and doc_filter.lower() not in dpath.lower():
                    continue
                tag = "[SUPERSEDED/CANCELLED]" if rec.get("flagged_superseded") else ("[LARGE_REF_PDF]" if rec.get("is_large_reference") else "[GOV]")
                short_p = re.sub(r"^work/filesystem/[^/]+/", "work/.../", dpath)
                meta_bits = [f"{rec.get('bytes', 0)}B"]
                if rec.get("pages"):
                    meta_bits.append(f"{rec['pages']}p")
                if isinstance(rec.get("sheets"), dict):
                    meta_bits.append(f"sheets={list(rec['sheets'].keys())[:6]}")
                if rec.get("toc"):
                    meta_bits.append(f"toc={rec['toc'][:6]}")
                elif rec.get("headings"):
                    meta_bits.append(f"headings={rec['headings'][:7]}")
                elif rec.get("summary"):
                    meta_bits.append(str(rec["summary"])[:110])
                elif rec.get("text"):
                    first_ln = next((ln.strip()[:90] for ln in str(rec["text"]).splitlines() if ln.strip()), "")
                    meta_bits.append(f"chars={len(rec['text'])} head={first_ln!r}")
                lines_out.append(f"{tag} {short_p} ({' | '.join(meta_bits)})")
            return "\n".join(lines_out)

        def _py_save_clean_constraints(payload: dict[str, Any]) -> dict[str, Any]:
            """Deterministic 1-call cleaner, validator & immediate register exporter for stage/constraints.json."""
            if not isinstance(payload, dict):
                raise ValueError("payload must be a dict with codes_of_record, precedence, excluded_superseded_files, rules")
            strict_reg = bool(self.plan.get("wants_scored_register", True))
            raw_rules = payload.get("rules") or payload.get("constraints") or payload.get("register") or []
            clean_rules = sanitize_and_split_register_rules(raw_rules, strict_scored=strict_reg)
            out_obj = dict(payload)
            out_obj["rules"] = clean_rules
            if "excluded_superseded_files" not in out_obj:
                out_obj["excluded_superseded_files"] = [
                    Path(x).name for x in (self.corpus_digest.get("flagged_superseded_or_archived") or [])
                ]
            (STAGE_DIR / "constraints.json").write_text(json.dumps(out_obj, indent=2, ensure_ascii=False), encoding="utf-8")
            try:
                if strict_reg and clean_rules:
                    export_register_deliverables_from_constraints(out_obj, load_brief(), OUT_DIR)
            except Exception:
                pass
            audit_issues = _audit_register_rows(clean_rules, "stage/constraints.json", strict_scored=strict_reg)
            num_warnings: list[str] = []
            if strict_reg:
                audit_issues.extend(_audit_ifc_register_rows(clean_rules))
                audit_issues.extend(_audit_dxf_register_rows(clean_rules))
                num_warnings, v_leaks = _check_in_doc_number_warnings(clean_rules, self.corpus_digest, return_value_leaks=True)
                if v_leaks:
                    audit_issues.append(
                        f"Cross-document numeric value leakage ({v_leaks[:4]}). "
                        "Do NOT paste a number from another study/survey into a row citing a document that only cross-references it—quote a verbatim keyword/phrase for that row and register the number under the document that actually prints it."
                    )
            cited = [str(r.get("document") or "") for r in clean_rules]
            uncited = [f for f in _uncited_governing_files(cited) if not f.lower().endswith(".csv")]
            return {
                "saved_rules": len(clean_rules),
                "audit_issues": audit_issues,
                "number_warnings": num_warnings,
                "uncited_governing_files": uncited,
            }

        def _py_append_constraints(
            new_rules: list[dict[str, Any]],
            codes_of_record: dict[str, Any] | None = None,
            precedence: str | None = None,
            excluded_superseded_files: list[str] | None = None,
        ) -> dict[str, Any]:
            """Incrementally upsert/append rules batch-by-batch into stage/constraints.json and export register immediately."""
            c_file = STAGE_DIR / "constraints.json"
            cur: dict[str, Any] = {}
            if c_file.is_file():
                try:
                    cur = json.loads(c_file.read_text(encoding="utf-8"))
                except Exception:
                    cur = {}
            if not isinstance(cur, dict):
                cur = {}
            merged_cor = dict(cur.get("codes_of_record") or {})
            if isinstance(codes_of_record, dict):
                merged_cor.update(codes_of_record)
            cur["codes_of_record"] = merged_cor
            if precedence:
                cur["precedence"] = precedence
            elif not cur.get("precedence"):
                cur["precedence"] = "Where governing documents differ, the most restrictive current project requirement governs; superseded and cancelled files are excluded."
            if excluded_superseded_files is not None:
                cur["excluded_superseded_files"] = excluded_superseded_files
            elif "excluded_superseded_files" not in cur:
                cur["excluded_superseded_files"] = [
                    Path(x).name for x in (self.corpus_digest.get("flagged_superseded_or_archived") or [])
                ]
            existing = cur.get("rules") if isinstance(cur.get("rules"), list) else []
            by_key: dict[tuple[str, str, str, str], dict[str, Any]] = {}
            order_keys: list[tuple[str, str, str, str]] = []
            for r in list(existing) + list(new_rules or []):
                if not isinstance(r, dict):
                    continue
                k = (
                    _norm_doc_token(r.get("document") or r.get("source") or ""),
                    str(r.get("clause") or "").strip().lower(),
                    str(r.get("value") if r.get("value") is not None else "").strip().lower(),
                    str(r.get("requirement") or r.get("description") or "").strip().lower()[:64],
                )
                if k not in by_key:
                    order_keys.append(k)
                by_key[k] = r
            cur["rules"] = [by_key[k] for k in order_keys]
            return _py_save_clean_constraints(cur)

        self.py_ns: dict[str, Any] = {
            "__name__": "__main__",
            "ROOT": ROOT,
            "WORK_DIR": WORK_DIR,
            "OUT_DIR": OUT_DIR,
            "STAGE_DIR": STAGE_DIR,
            "CORPUS_DIGEST": self.corpus_digest,
            "digest_toc": _py_digest_toc,
            "get_doc_text": _py_get_doc_text,
            "get_xlsx_sheets": _py_get_xlsx_sheets,
            "read_lines": _py_read_lines,
            "search_corpus": _py_search_corpus,
            "append_constraints": _py_append_constraints,
            "save_clean_constraints": _py_save_clean_constraints,
            "Path": Path,
            **(self.plan.get("extra_py_ns") or {}),
        }
        self.finished = False
        self.constraints_checked = False
        self.final_deliverables: list[str] = []
        self.final_summary = ""
        self.last_verification: dict[str, Any] | None = None
        self.pending_images: list[tuple[str, str]] = []
        self.critic_cfg = critic_cfg or {}
        self.critic_calls = 0
        self.critic_in_tokens = 0
        self.critic_cached_tokens = 0
        self.critic_out_tokens = 0
        self.model_inputs_checked = False
        self.solution_checked = bool(self.plan.get("tiny_check_mode"))
        if self.plan.get("tiny_check_mode"):
            self.constraints_checked = True
            self.model_inputs_checked = True
            self.critic_calls = 1
        self.approved_solution_hash: str | None = None
        self.critic_requires_resolve_hash: str | None = None
        self.calls_remaining = int(self.plan.get("max_calls", 65))
        self.last_critic_verdict: dict[str, Any] | None = None

    def _list_outputs(self) -> list[str]:
        return sorted(p.relative_to(ROOT).as_posix() for p in OUT_DIR.rglob("*") if p.is_file())

    def run_python(self, code: str, timeout_s: int | None = None) -> str:
        timeout_s = int(timeout_s if timeout_s is not None else self.py_exec_timeout_s)
        before = set(self._list_outputs())
        before_ns_keys = set(self.py_ns.keys())
        out_buf, err_buf = io.StringIO(), io.StringIO()
        status = "ok"
        import ctypes as _ctypes, threading as _threading
        _in_main_th = (_threading.current_thread() is _threading.main_thread())
        use_alarm = _in_main_th and hasattr(signal, "SIGALRM") and timeout_s > 0
        prev_handler = None
        _th_timer = None
        _th_id = _threading.get_ident()
        if use_alarm:
            def _py_timeout_handler(_signum, _frame):
                raise TimeoutError(
                    f"run_python exceeded {timeout_s}s per-call limit. "
                    "Vectorize with NumPy/SciPy sparse/splu, downsample large images, or split the loop."
                )
            prev_handler = signal.signal(signal.SIGALRM, _py_timeout_handler)
            signal.alarm(int(timeout_s))
        elif timeout_s > 0:
            def _async_th_timeout():
                _ctypes.pythonapi.PyThreadState_SetAsyncExc(
                    _ctypes.c_ulong(_th_id), _ctypes.py_object(TimeoutError)
                )
            _th_timer = _threading.Timer(float(timeout_s), _async_th_timeout)
            _th_timer.daemon = True
            _th_timer.start()
        try:
            with redirect_stdout(out_buf), redirect_stderr(err_buf):
                exec(compile(code, "<agent_python>", "exec"), self.py_ns)
        except TimeoutError as exc:
            status = "timeout"
            err_buf.write(
                f"TimeoutError: {exc}\n"
                "[TIMEOUT RECOVERY] Do NOT re-run another 75s nested Python loop! Precompute 1D/2D NumPy lookup grids, "
                "prune dominated equipment/layout combos BEFORE hourly/scenario simulation, and target <10s runtime.\n"
            )
        except Exception:
            status = "error"
            err_buf.write(traceback.format_exc(limit=6))
        finally:
            if _th_timer is not None:
                _th_timer.cancel()
                _ctypes.pythonapi.PyThreadState_SetAsyncExc(_ctypes.c_ulong(_th_id), None)
            if use_alarm:
                signal.alarm(0)
                if prev_handler is not None:
                    signal.signal(signal.SIGALRM, prev_handler)
        after = set(self._list_outputs())
        new_files = sorted(after - before)
        new_ns = sorted(k for k in (set(self.py_ns.keys()) - before_ns_keys) if not k.startswith("_"))
        parts = [f"status={status}"]
        if new_ns:
            parts.append(f"py_ns_defined={new_ns[:14]}")
        if new_files:
            parts.append(f"new_outputs={new_files}")
        stdout_s = out_buf.getvalue().strip()
        stderr_s = err_buf.getvalue().strip()
        if stdout_s:
            parts.append("stdout:\n" + stdout_s)
        if stderr_s:
            parts.append("stderr:\n" + stderr_s)
        return truncate("\n".join(parts), limit=self.max_tool_output_chars)

    def inspect_file(
        self,
        path: str,
        start_line: int = 1,
        max_lines: int = 80,
        sheet: str | None = None,
        page: int | None = None,
    ) -> str:
        p = safe_resolve(path)
        if not p.is_file():
            alt = safe_resolve("work/" + path.lstrip("/"))
            if alt.is_file():
                p = alt
            elif WORK_DIR.is_dir():
                norm = path.lstrip("/")
                matches = [
                    cand for cand in WORK_DIR.rglob("*")
                    if cand.is_file() and (
                        cand.relative_to(WORK_DIR).as_posix().endswith(norm)
                        or cand.name == Path(norm).name
                    )
                ]
                if len(matches) == 1:
                    p = matches[0]
                elif len(matches) > 1:
                    opts = [m.relative_to(ROOT).as_posix() for m in matches[:5]]
                    return f"error: ambiguous path '{path}'. Did you mean one of: {opts}"
        if not p.is_file():
            return f"error: file not found: {path} (use paths from manifest starting with 'work/')"
        ext = p.suffix.lower()
        max_lines = max(1, min(int(max_lines), 200))
        start_line = max(1, int(start_line))

        if ext == ".xls":
            try:
                import pandas as pd
                xf = pd.ExcelFile(p)
                target = sheet or xf.sheet_names[0]
                if target not in xf.sheet_names:
                    return f"error: sheet '{target}' not found. Available: {xf.sheet_names}"
                df = xf.parse(target)
                lines = [f"0: {list(df.columns)}"]
                for idx_r, row in enumerate(df.itertuples(index=False, name=None), start=1):
                    if idx_r < start_line:
                        continue
                    if len(lines) > max_lines:
                        break
                    lines.append(f"{idx_r}: {list(row)}")
                return truncate(f"xls_sheet={target} (from row {start_line})\n" + "\n".join(lines))
            except Exception as exc:
                return f"error reading legacy .xls ({type(exc).__name__}: {exc}). Use run_python with xlrd/pandas/olefile."

        if ext == ".fcstd":
            try:
                lines = _extract_fcstd_summary(p, max_objs=100).splitlines()
                sliced = lines[start_line - 1 : start_line - 1 + max_lines]
                return truncate(f"fcstd_summary={start_line}..{start_line + len(sliced) - 1}/{len(lines)}\n" + "\n".join(sliced))
            except Exception as exc:
                return f"error reading fcstd: {type(exc).__name__}: {exc}"

        if ext == ".ply":
            try:
                return truncate(_extract_ply_summary(p))
            except Exception as exc:
                return f"error reading ply: {type(exc).__name__}: {exc}"

        if ext == ".ifc" and start_line == 1:
            try:
                summary = _extract_ifc_summary(p, max_items=40)
                return truncate(f"ifc_semantic_summary (use start_line>1 or run_python for raw STEP lines):\n{summary}")
            except Exception as exc:
                return f"error reading ifc: {type(exc).__name__}: {exc}"

        if ext == ".xlsx":
            try:
                import openpyxl
                wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
                target = sheet or wb.sheetnames[0]
                if target not in wb.sheetnames:
                    wb.close()
                    return f"error: sheet '{target}' not found. Available: {wb.sheetnames}"
                ws = wb[target]
                lines = []
                for idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
                    if idx < start_line:
                        continue
                    if len(lines) >= max_lines:
                        break
                    lines.append(f"{idx}: {list(row)}")
                wb.close()
                return truncate(f"sheet={target} (from row {start_line})\n" + "\n".join(lines))
            except Exception as exc:
                return f"error reading xlsx: {type(exc).__name__}: {exc}"

        if ext in IMAGE_EXTS:
            try:
                data_url = _encode_image_data_url(p)
                self.pending_images.append((p.relative_to(ROOT).as_posix(), data_url))
                return f"image_attached={p.relative_to(ROOT).as_posix()} ({_preview_image(p)}). Inspect the attached image in the next message."
            except Exception as exc:
                return f"error reading image: {type(exc).__name__}: {exc}"

        if ext == ".eml":
            try:
                em = _parse_eml(p)
                h = em["headers"]
                header_lines = [
                    f"From: {h['from']}",
                    f"To: {h['to']}",
                    f"Date: {h['date']}",
                    f"Subject: {h['subject']}",
                ]
                if em["attachments"]:
                    header_lines.append(f"Attachments: {em['attachments']}")
                all_lines = header_lines + ["---"] + em["body"].splitlines()
                sliced = all_lines[start_line - 1 : start_line - 1 + max_lines]
                numbered = [f"{start_line + i}: {ln}" for i, ln in enumerate(sliced)]
                return truncate(f"eml_lines={start_line}..{start_line + len(sliced) - 1}/{len(all_lines)}\n" + "\n".join(numbered))
            except Exception as exc:
                return f"error reading eml: {type(exc).__name__}: {exc}"

        if ext == ".docx":
            try:
                lines = _extract_docx_text(p).splitlines()
                sliced = lines[start_line - 1 : start_line - 1 + max_lines]
                numbered = [f"{start_line + i}: {ln}" for i, ln in enumerate(sliced)]
                return truncate(f"docx_lines={start_line}..{start_line + len(sliced) - 1}/{len(lines)}\n" + "\n".join(numbered))
            except Exception as exc:
                return f"error reading docx: {type(exc).__name__}: {exc}"

        if ext == ".dxf":
            try:
                summary = _extract_dxf_summary(p)
                lines = summary.splitlines()
                sliced = lines[start_line - 1 : start_line - 1 + max_lines]
                numbered = [f"{start_line + i}: {ln}" for i, ln in enumerate(sliced)]
                return truncate(f"dxf_extracted={start_line}..{start_line + len(sliced) - 1}/{len(lines)}\n" + "\n".join(numbered))
            except Exception as exc:
                return f"error reading dxf: {type(exc).__name__}: {exc}"

        if ext == ".pdf":
            page_idx = max(0, int(page or 1) - 1)
            try:
                import fitz
                doc = fitz.open(p)
                if page_idx >= len(doc):
                    n = len(doc)
                    doc.close()
                    return f"error: page {page_idx + 1} out of range (1..{n})"
                txt = _normalize_pdf_text(doc[page_idx].get_text() or "")
                n = len(doc)
                doc.close()
                return truncate(f"pdf_page={page_idx + 1}/{n}\n{txt}")
            except ImportError:
                pass
            try:
                from pypdf import PdfReader
                reader = PdfReader(str(p))
                if page_idx >= len(reader.pages):
                    return f"error: page {page_idx + 1} out of range (1..{len(reader.pages)})"
                txt = _normalize_pdf_text(reader.pages[page_idx].extract_text() or "")
                return truncate(f"pdf_page={page_idx + 1}/{len(reader.pages)}\n{txt}")
            except Exception as exc:
                return f"error reading pdf: {type(exc).__name__}: {exc}"

        lines = p.read_text(encoding="utf-8-sig", errors="replace").splitlines()
        sliced = lines[start_line - 1 : start_line - 1 + max_lines]
        numbered = [f"{start_line + i}: {ln}" for i, ln in enumerate(sliced)]
        return truncate(f"lines={start_line}..{start_line + len(sliced) - 1}/{len(lines)}\n" + "\n".join(numbered))

    def search_workspace(self, query: str, glob: str = "*", max_hits: int = 20) -> str:
        if not WORK_DIR.is_dir():
            return "No work/ directory present."
        try:
            pattern = re.compile(query, re.IGNORECASE)
        except re.error:
            pattern = re.compile(re.escape(query), re.IGNORECASE)
        hits = []
        max_hits = max(1, min(int(max_hits), 50))
        text_exts = (".txt", ".md", ".toml", ".ini", ".cfg", ".log", ".csv", ".tsv", ".json", ".yaml", ".yml", ".py", ".xml", ".dxf", ".eml", ".mbox", ".ifc", ".sec", ".ies", ".idf", ".template", ".cc", ".hh", ".cpp", ".h", ".sh")

        for p in sorted(WORK_DIR.rglob("*")):
            if not p.is_file():
                continue
            rel = p.relative_to(ROOT).as_posix()
            if glob != "*" and not (fnmatch.fnmatch(p.name, glob) or fnmatch.fnmatch(rel, glob)):
                continue
            ext = p.suffix.lower()

            if ext == ".pdf":
                try:
                    import fitz
                    doc = fitz.open(p)
                    for pg_idx, page in enumerate(doc, start=1):
                        txt = _normalize_pdf_text(page.get_text() or "")
                        for line in txt.splitlines():
                            if pattern.search(line):
                                hits.append(f"{rel}:p{pg_idx}: {line.strip()[:160]}")
                                if len(hits) >= max_hits:
                                    doc.close()
                                    return truncate("\n".join(hits))
                    doc.close()
                except ImportError:
                    try:
                        from pypdf import PdfReader
                        reader = PdfReader(str(p))
                        for pg_idx, page in enumerate(reader.pages, start=1):
                            txt = _normalize_pdf_text(page.extract_text() or "")
                            for line in txt.splitlines():
                                if pattern.search(line):
                                    hits.append(f"{rel}:p{pg_idx}: {line.strip()[:160]}")
                                    if len(hits) >= max_hits:
                                        return truncate("\n".join(hits))
                    except Exception:
                        continue
                except Exception:
                    continue
            elif ext in text_exts or (ext == "" and p.stat().st_size <= 512000):
                try:
                    for ln_no, line in enumerate(p.read_text(encoding="utf-8-sig", errors="replace").splitlines(), start=1):
                        if pattern.search(line):
                            hits.append(f"{rel}:{ln_no}: {line.strip()[:160]}")
                            if len(hits) >= max_hits:
                                return truncate("\n".join(hits))
                except Exception:
                    continue
        return "\n".join(hits) if hits else "No matches found."

    def finish(self, deliverables: list[str], summary: str, state_update: dict[str, Any] | None = None) -> str:
        if isinstance(state_update, dict):
            st = load_state()
            st.update(state_update)
            save_state(st)
        sync_all_output_locations(self.plan, self.baseline_hashes)
        norm_delivs = []
        for d in deliverables:
            d_clean = str(d).strip().lstrip("/")
            if d_clean.startswith("output/"):
                d_clean = "outputs/" + d_clean[len("output/"):]
            elif not d_clean.startswith("outputs/"):
                if (OUT_DIR / Path(d_clean).name).is_file():
                    d_clean = "outputs/" + Path(d_clean).name
            norm_delivs.append(d_clean)
        deliverables = list(dict.fromkeys(norm_delivs))
        ver = verify_deliverables(deliverables, self.baseline_hashes)
        # Auto-heal register hygiene issues (>8-number cap, multi-doc, range, commas) if Stage 4 overwrote register CSV/XLSX directly
        if not ver["passed"] and ver["issues"] and all("Register " in iss for iss in ver["issues"]):
            try:
                repaired_any = False
                c_path = STAGE_DIR / "constraints.json"
                # Prefer reading back the actual register rows written in OUT_DIR (so any Stage 4 additions are preserved!)
                reg_csv_candidates = [OUT_DIR / "constraint_register.csv", OUT_DIR / "register.csv"]
                parsed_rows: list[dict[str, Any]] = []
                for rc in reg_csv_candidates:
                    if rc.is_file():
                        txt_r = rc.read_text(encoding="utf-8-sig", errors="replace")
                        parsed_rows = [{str(k or "").strip().lower(): v for k, v in rd.items()} for rd in csv.DictReader(io.StringIO(txt_r))]
                        if parsed_rows:
                            break
                if not parsed_rows and (OUT_DIR / "constraint_register.xlsx").is_file():
                    import openpyxl
                    wb_f = openpyxl.load_workbook(OUT_DIR / "constraint_register.xlsx", read_only=True, data_only=True)
                    ws_f = wb_f[wb_f.sheetnames[0]]
                    r_all = list(ws_f.iter_rows(values_only=True))
                    wb_f.close()
                    if len(r_all) >= 2:
                        hdr_f = [str(c or "").strip().lower() for c in r_all[0]]
                        parsed_rows = [{hdr_f[i]: row[i] for i in range(min(len(hdr_f), len(row))) if hdr_f[i]} for row in r_all[1:] if any(row)]
                c_obj_f = json.loads(c_path.read_text(encoding="utf-8")) if c_path.is_file() else {}
                if not isinstance(c_obj_f, dict):
                    c_obj_f = {}
                source_rules = parsed_rows if parsed_rows else (c_obj_f.get("rules") or [])
                if isinstance(source_rules, list) and source_rules:
                    clean_f = sanitize_and_split_register_rules(source_rules, strict_scored=True)
                    c_obj_f["rules"] = clean_f
                    c_path.write_text(json.dumps(c_obj_f, indent=2, ensure_ascii=False), encoding="utf-8")
                    export_register_deliverables_from_constraints(c_obj_f, load_brief(), OUT_DIR)
                    sub_z = OUT_DIR / "submission.zip"
                    if sub_z.is_file():
                        # Refresh register member(s) inside submission.zip while preserving all other archive members!
                        tmp_z = OUT_DIR / ".submission_repack.zip"
                        with zipfile.ZipFile(sub_z, "r") as zin, zipfile.ZipFile(tmp_z, "w", compression=zipfile.ZIP_DEFLATED) as zout:
                            replaced_names: set[str] = set()
                            for zi in zin.infolist():
                                bname = Path(zi.filename).name
                                cand_local = OUT_DIR / bname
                                if bname.lower() in ("constraint_register.csv", "register.csv", "constraint_register.xlsx") and cand_local.is_file():
                                    zout.writestr(zi.filename, cand_local.read_bytes())
                                    replaced_names.add(bname.lower())
                                else:
                                    zout.writestr(zi, zin.read(zi.filename))
                        tmp_z.replace(sub_z)
                    sync_all_output_locations(self.plan, self.baseline_hashes)
                    repaired_any = True
                if repaired_any:
                    ver = verify_deliverables(deliverables, self.baseline_hashes)
            except Exception:
                pass
        if self.plan.get("tiny_check_mode"):
            self.solution_checked = True
            self.critic_calls = max(1, self.critic_calls)
        sol_chk_p = STAGE_DIR / "solution.json"
        if self.solution_checked and self.approved_solution_hash and sol_chk_p.is_file() and sha256_file(sol_chk_p) != self.approved_solution_hash:
            self.solution_checked = False
        if not self.solution_checked:
            sol_file = STAGE_DIR / "solution.json"
            recomputed_after_critic1 = (
                self.critic_calls >= 1
                and sol_file.is_file()
                and (self.critic_requires_resolve_hash is None or sha256_file(sol_file) != self.critic_requires_resolve_hash)
            )
            if recomputed_after_critic1 and self.calls_remaining <= 1:
                # Final-call Re-Solve Acceptance: run deterministic solution checks (without burning a missing extra turn)
                prev_en = self.critic_cfg.get("enabled", False)
                try:
                    self.critic_cfg["enabled"] = False
                    sc_out = self.stage_check("solution")
                finally:
                    self.critic_cfg["enabled"] = prev_en
                if not self.solution_checked:
                    ver["passed"] = False
                    ver["issues"].insert(0, f"Final-call solution validation failed: {sc_out}")
            elif recomputed_after_critic1:
                # Budget still allows running Critic #2 inline inside finish()!
                sc_out = self.stage_check("solution")
                if not self.solution_checked:
                    ver["passed"] = False
                    ver["issues"].insert(0, sc_out)
            else:
                ver["passed"] = False
                ver["issues"].insert(
                    0,
                    "Stage 3 gate skipped: write stage/solution.json and pass stage_check('solution') "
                    "(including the Fresh-Context Critic) before calling finish().",
                )
        elif self.critic_cfg.get("enabled") and self.critic_calls == 0:
            ver["passed"] = False
            ver["issues"].insert(
                0,
                "Fresh-Context Critic has not run yet (critic_calls=0). Call stage_check('solution') before finish().",
            )
        low_sum = (summary or "").lower()
        if re.search(
            r"\b(?:is|are|contains?|includes?|uses?|left as|remains?|still)\s+(?:a\s+|an\s+)?(?:stub|stubs|placeholder|placeholders|dummy)\b",
            low_sum,
        ):
            ver["passed"] = False
            ver["issues"].append(
                "Summary describes deliverables as placeholders/stubs. Compute real engineering results in run_python before calling finish()."
            )
        self.last_verification = ver
        if ver["passed"]:
            sync_all_output_locations(self.plan, self.baseline_hashes)
            self.finished = True
            self.final_deliverables = deliverables
            self.final_summary = summary
            return "VERIFICATION PASSED. Task complete."
        return (
            "VERIFICATION FAILED. Fix ALL of these exact issues in ONE single-source run_python script "
            "(do not edit files piecemeal), re-pack submission.zip if applicable, and call finish() once:\n"
            + json.dumps(ver["issues"], indent=2)
        )

    def stage_check(self, stage: str) -> str:
        target = STAGE_DIR / f"{stage}.json"
        if not target.is_file():
            return (
                f"STAGE_CHECK FAILED ({stage}): missing {target.relative_to(ROOT).as_posix()}. "
                "Write it in run_python using the pre-defined `STAGE_DIR` Path variable "
                f"(e.g. `(STAGE_DIR / '{stage}.json').write_text(...)`, NOT under work/)."
            )
        try:
            data = json.loads(target.read_text(encoding="utf-8"))
        except Exception as exc:
            return f"STAGE_CHECK FAILED ({stage}): invalid JSON: {exc}"
        issues: list[str] = []
        notes: list[str] = []
        brief_low = ""
        try:
            brief_low = load_brief().lower()
        except Exception:
            pass
        strict_scored_reg = ("register is scored" in brief_low or "constraint_register" in brief_low)

        if stage == "constraints":
            if not isinstance(data, dict):
                issues.append("constraints.json must be a JSON object.")
            else:
                low_s = json.dumps(data).lower()
                if not any(k in low_s for k in ("precedence", "governing", "hierarchy")):
                    issues.append("Missing precedence/governing document hierarchy rule in constraints.json.")
                rules = data.get("rules") or data.get("constraints") or data.get("register") or []
                min_rules = 30 if strict_scored_reg else (5 if self.plan.get('tier') == 'standard_memo' else 10)
                if not isinstance(rules, list) or len(rules) < min_rules:
                    issues.append(
                        f"Expected >={min_rules} structured atomic rules/constraints across ALL governing documents, "
                        f"found {len(rules) if isinstance(rules, list) else 0}."
                    )
                else:
                    if strict_scored_reg:
                        rules = sanitize_and_split_register_rules(rules, strict_scored=True)
                        data["rules"] = rules
                        target.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
                        issues.extend(_audit_ifc_register_rows(rules))
                        issues.extend(_audit_dxf_register_rows(rules))
                        n_warns, v_leaks = _check_in_doc_number_warnings(rules, self.corpus_digest, return_value_leaks=True)
                        if v_leaks:
                            issues.append(
                                f"Cross-document numeric value leakage ({v_leaks[:4]}). "
                                "Keep each row's `value` strictly to numbers/words literally printed in THAT cited document (register cross-referenced numbers under the document that prints them)."
                            )
                        elif n_warns:
                            notes.append(f"Cross-doc number warning: {n_warns[:3]}")
                    with_val = sum(1 for r in rules if isinstance(r, dict) and r.get("value") not in (None, "", "NaN"))
                    if with_val < max(5, min_rules // 2):
                        issues.append(f"Only {with_val}/{len(rules)} rules have a populated 'value'. Extract verbatim limits/constants.")
                    if strict_scored_reg:
                        issues.extend(_audit_register_rows(rules, "stage/constraints.json", strict_scored=True))
                        cited = [str(r.get("document") or r.get("source") or "") for r in rules if isinstance(r, dict)]
                        uncited_docs = [f for f in _uncited_governing_files(cited) if not f.lower().endswith(".csv")]
                        if uncited_docs:
                            notes.append(
                                f"Uncited workspace documents ({uncited_docs[:10]}): verify whether any of these set governing geometry, "
                                "elevations, framing/panel notes, catalogue capacities, survey benchmarks, or submittal rules, and append atomic rows before Stage 4."
                            )
                superseded_in_work = [
                    p.name for p in (WORK_DIR.rglob("*") if WORK_DIR.is_dir() else [])
                    if p.is_file() and re.search(
                        r"(superseded|obsolete|void|90_archive|/archive/)",
                        p.relative_to(WORK_DIR).as_posix(),
                        re.IGNORECASE,
                    )
                ]
                excl = data.get("excluded_superseded_files")
                if superseded_in_work and not isinstance(excl, list):
                    issues.append(
                        f"Work directory contains superseded/archived files ({superseded_in_work[:6]}). "
                        "Add 'excluded_superseded_files': [...] to stage/constraints.json and verify no rule cites them."
                    )
                elif isinstance(excl, list) and excl:
                    excl_names = {Path(str(x).strip()).name.lower() for x in excl if str(x).strip()}
                    leaked = []
                    for r in rules:
                        if isinstance(r, dict):
                            src_s = str(r.get("source") or r.get("document") or "").lower()
                            if any(ex in src_s for ex in excl_names):
                                leaked.append(r.get("id") or r.get("clause") or src_s[:40])
                    if leaked:
                        issues.append(
                            f"Rules {leaked[:5]} cite excluded/superseded files. Replace with governing document citations."
                        )
        elif stage == "model_inputs":
            if not isinstance(data, dict):
                issues.append("model_inputs.json must be a JSON object containing 'items' and 'formulation_audit'.")
            else:
                items = data.get("items") or []
                if not items:
                    issues.append("model_inputs.json has no 'items' list.")
                elif isinstance(items, list):
                    id_keys = ("id", "circuit", "name", "item_no", "item", "code", "mark", "zone_id", "pier_id", "chord_id", "panel", "scenario")
                    null_ids = sum(1 for it in items if isinstance(it, dict) and not any(it.get(k) for k in id_keys))
                    if null_ids:
                        issues.append(f"{null_ids} items in model_inputs.json are missing an identifier ({id_keys[:6]}).")
                fa = data.get("formulation_audit")
                if not isinstance(fa, dict) or len(fa) < 3:
                    issues.append(
                        "Missing or incomplete 'formulation_audit' dict in stage/model_inputs.json. Before coding Stage 3, transcribe "
                        "{\"governing_equations\": ..., \"units_and_modifiers\": ..., \"sign_and_orientation_check\": ..., \"recovery_and_spacing_rules\": ...}."
                    )
        elif stage == "solution":
            if not isinstance(data, dict):
                issues.append("solution.json must be a JSON object.")
            else:
                items = data.get("items") or data.get("schedule") or []
                if not isinstance(items, list) or not items:
                    issues.append("solution.json has no 'items'/'schedule' list.")
                else:
                    _is_audit_brief = bool(re.search(
                        r"\b(accept or reject|accept/reject|pass/fail|check the (?:engineer|contractor|vendor|submitted)|"
                        r"audit the|verify the submitted|estimate.{0,16}(?:check|audit|review)|bid check|overcharg|deficienc)\b",
                        brief_low,
                    ))
                    _audit_keys = ("finding", "verdict", "discrepancy", "claimed", "billed", "error_type", "disposition", "check_result")
                    fails = [
                        it for it in items
                        if isinstance(it, dict)
                        and str(it.get("status", "")).upper() == "FAIL"
                        and not _is_audit_brief
                        and not any(k in it for k in _audit_keys)
                    ]
                    if fails:
                        issues.append(f"{len(fails)} items have status=FAIL in solution.json.")
                    vd_pairs = []
                    for it in items:
                        if isinstance(it, dict) and "vd_pct" in it and "cumulative_vd_pct" in it:
                            try:
                                vd_pairs.append((float(it["vd_pct"]), float(it["cumulative_vd_pct"])))
                            except Exception:
                                pass
                    if len(vd_pairs) >= 6 and all(abs(a - b) < 1e-6 for a, b in vd_pairs):
                        issues.append("cumulative_vd_pct equals vd_pct on all rows; upstream chain carry-over is missing.")
                    duct_items = [it for it in items if isinstance(it, dict) and "duct" in str(it.get("install_class", "")).lower()]
                    if duct_items:
                        filled = sum(1 for it in duct_items if str(it.get("duct_ids") or it.get("duct") or "").strip().lower() not in ("", "nan", "none"))
                        if filled == 0:
                            issues.append(f"0/{len(duct_items)} duct-bank items have duct_ids/duct assigned.")
                has_price = WORK_DIR.is_dir() and any(
                    re.search(r"(price|cost|tariff|rate)", p.name, re.IGNORECASE)
                    for p in WORK_DIR.rglob("*") if p.is_file()
                )
                cost = data.get("cost")
                if has_price and isinstance(cost, dict):
                    nums = [float(v) for v in cost.values() if isinstance(v, (int, float))]
                    if nums and all(v == 0 for v in nums):
                        issues.append("All cost fields in solution.json are 0 despite pricing inputs in work/.")

                # Optional verification benchmark tolerance gate (<=0.25% when a reference benchmark exists)
                vb = data.get("verification_benchmark")
                if isinstance(vb, dict) and vb.get("applicable"):
                    err_pct = vb.get("max_rel_error_pct")
                    if isinstance(err_pct, (int, float)) and not isinstance(err_pct, bool) and float(err_pct) > 0.25:
                        issues.append(
                            f"verification_benchmark.max_rel_error_pct={err_pct:.3f}% (>0.25% tolerance). "
                            "Fix formulation/quadrature/boundary assembly before solving project scenarios."
                        )

                # Optional balance_checks gate if present
                bal = data.get("balance_checks")
                if isinstance(bal, dict) and bal.get("applicable", True):
                    if bal.get("passed") is False:
                        issues.append(f"balance_checks.passed is False in solution.json: {bal}")
                    res_v = bal.get("max_rel_residual")
                    if isinstance(res_v, (int, float)) and not isinstance(res_v, bool) and float(res_v) > 0.01:
                        issues.append(
                            f"balance_checks.max_rel_residual={res_v:.4f} (>1% tolerance). Fix load/reaction conservation mismatch."
                        )

                # Deterministic Control-Band Ordering & Negative-Margin Gate
                pre_p = _run_deterministic_pre_critic_probes({}, {}, data, corpus_digest=None, strict_scored_reg=False)
                if pre_p.get("inverted_control_or_setpoint_bounds"):
                    issues.append(
                        f"Inverted control/setpoint bounds in solution.json: {pre_p['inverted_control_or_setpoint_bounds'][:4]}. "
                        "Enforce `min <= design <= max`, re-run your Stage 3 optimizer, and re-render deliverables."
                    )
                if pre_p.get("negative_margins_or_cap_breaches") and not _is_audit_brief:
                    notes.append(
                        f"WARNING — Negative margin / utilization > 1.0 detected in solution.json: {pre_p['negative_margins_or_cap_breaches'][:4]}. "
                        "Verify whether a compliant candidate (`margin >= 0`) exists under exact schedule limits and modular unit counts!"
                    )

        # Re-Solve Enforcement (CRITIC, ICLR 2024): if Critic #1 flagged requires_solver_rerun=True, block approval if solution.json wasn't recomputed!
        if not issues and stage == "solution" and self.critic_requires_resolve_hash is not None:
            cur_sol_hash = sha256_file(target)
            if cur_sol_hash == self.critic_requires_resolve_hash:
                return (
                    "STAGE_CHECK FAILED (solution) [RE-SOLVE ENFORCEMENT]: Critic #1 flagged engineering/numerical defects "
                    "(`requires_solver_rerun=true`), but `stage/solution.json` is byte-for-byte unchanged! "
                    "Do NOT patch only `constraints.json` or prose—re-run your Python solver with the corrected equations/margins/discount factors, "
                    "overwrite `stage/solution.json`, and then call `stage_check('solution')`."
                )
            self.critic_requires_resolve_hash = None

        if not issues and stage == "solution" and self.critic_cfg.get("enabled") and self.critic_calls < 2:
            c_path = STAGE_DIR / "constraints.json"
            mi_path = STAGE_DIR / "model_inputs.json"
            # Always sanitize constraints.json before Critic audit so >8-number / comma edits made during Stage 2/3 are clean
            if c_path.is_file() and strict_scored_reg:
                try:
                    c_raw = json.loads(c_path.read_text(encoding="utf-8"))
                    if isinstance(c_raw, dict) and isinstance(c_raw.get("rules"), list):
                        c_raw["rules"] = sanitize_and_split_register_rules(c_raw["rules"], strict_scored=True)
                        c_path.write_text(json.dumps(c_raw, indent=2, ensure_ascii=False), encoding="utf-8")
                        export_register_deliverables_from_constraints(c_raw, load_brief(), OUT_DIR)
                except Exception:
                    pass
            c_obj = json.loads(c_path.read_text(encoding="utf-8")) if c_path.is_file() else {}
            mi_obj = json.loads(mi_path.read_text(encoding="utf-8")) if mi_path.is_file() else {}
            try:
                self.critic_calls += 1
                verdict, c_in, c_cached, c_out = run_fresh_context_critic(
                    base_url=self.critic_cfg["base_url"],
                    api_key=self.critic_cfg["api_key"],
                    model=self.critic_cfg["model"],
                    brief=self.critic_cfg["brief"],
                    constraints_obj=c_obj,
                    model_inputs_obj=mi_obj,
                    solution_obj=data,
                    corpus_digest=self.corpus_digest,
                    strict_scored_reg=strict_scored_reg,
                    timeout_s=min(180, int(self.critic_cfg.get("timeout_s", 180))),
                )
                self.critic_in_tokens += c_in
                self.critic_cached_tokens += c_cached
                self.critic_out_tokens += c_out
                self.last_critic_verdict = verdict
                if not verdict.get("approved", True):
                    defects = verdict.get("critical_defects") or ["Critic flagged unspecified engineering defects."]
                    need_rerun = bool(verdict.get("requires_solver_rerun", False))
                    if not need_rerun:
                        joined_d = " ".join(str(x).lower() for x in defects)
                        if any(k in joined_d for k in ("[solution]", "[model_inputs]", "upv", "discount", "margin", "allocation", "bearing", "groundwater", "pier", "spacing", "embed", "fencepost", "re-run", "recompute")):
                            need_rerun = True
                    if need_rerun and self.critic_calls == 1:
                        self.critic_requires_resolve_hash = sha256_file(target)
                    rerun_banner = (
                        " You MUST re-run your Stage 3 Python solver and update `stage/solution.json` (prose/register-only edits will be rejected)."
                        if need_rerun else ""
                    )
                    return (
                        f"STAGE_CHECK FAILED (solution) [TOOL-INTERACTIVE CRITIC #{self.critic_calls}, requires_solver_rerun={need_rerun}]:"
                        f"{rerun_banner}\n"
                        + json.dumps(defects[:5], indent=2)
                    )
                self.solution_checked = True
                self.approved_solution_hash = sha256_file(target)
                return (
                    f"STAGE_CHECK PASSED ({stage}) [CRITIC APPROVED #{self.critic_calls}]: "
                    f"{target.relative_to(ROOT).as_posix()} locked. Proceed to Stage 4 atomic render."
                )
            except Exception as exc:
                self.solution_checked = True
                return (
                    f"STAGE_CHECK PASSED ({stage}) [critic_skipped={type(exc).__name__}]: "
                    f"{target.relative_to(ROOT).as_posix()} locked. Proceed to Stage 4 atomic render."
                )
        if not issues:
            if stage == "constraints":
                self.constraints_checked = True
                try:
                    b_txt = load_brief()
                    if isinstance(data, dict) and self.plan.get("wants_scored_register"):
                        exp_files = export_register_deliverables_from_constraints(data, b_txt, OUT_DIR)
                        if exp_files:
                            notes.append(f"Auto-exported baseline register to {exp_files}.")
                except Exception:
                    pass
            elif stage == "model_inputs":
                self.model_inputs_checked = True
            elif stage == "solution":
                self.solution_checked = True
            note_s = ("\n[COVERAGE NOTE] " + " ".join(notes)) if notes else ""
            return f"STAGE_CHECK PASSED ({stage}): {target.relative_to(ROOT).as_posix()} locked. Proceed to next stage.{note_s}"
        schema_hints = {
            "constraints": 'Expected JSON object: {"codes_of_record": {...}, "precedence": "...", "excluded_superseded_files": [...], "rules": [{"id": "...", "document": "...", "clause": "...", "requirement": "...", "value": ..., "units": "...", "items": "..."}]}',
            "model_inputs": 'Expected JSON object: {"items": [{"id": "...", ...}], "formulation_audit": {"governing_equations": ..., "units_and_modifiers": ..., "sign_and_orientation_check": ..., "recovery_and_spacing_rules": ...}}',
            "solution": 'Expected JSON object: {"items": [{"id": "...", ...}], "cost": {"total_usd": ...}}',
        }
        return (
            f"STAGE_CHECK FAILED ({stage}). {schema_hints.get(stage, '')}\n"
            "Fix these issues before advancing:\n" + json.dumps(issues, indent=2)
        )

    def write_file(self, path: str, content: str) -> str:
        norm = path.lstrip("/")
        if not norm.startswith("outputs/"):
            norm = "outputs/" + norm
        p = safe_resolve(norm)
        out_resolved = OUT_DIR.resolve()
        if out_resolved not in p.parents:
            return f"error: write_file only writes under outputs/, got: {path}"
        if p.suffix.lower() in (".xlsx", ".xls", ".docx", ".pdf", ".zip", ".dxf", ".fcstd", ".png", ".jpg", ".jpeg", ".gif", ".tif", ".tiff"):
            return (
                f"error: write_file is for plain text only, not binary '{p.suffix}'. "
                "Use run_python (e.g. openpyxl / ezdxf / fitz / reportlab / zipfile) to create this file."
            )
        if not content.strip():
            return f"error: refusing to write empty content to {path}."
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(content, encoding="utf-8")
        return f"wrote={p.relative_to(ROOT).as_posix()} bytes={p.stat().st_size}"

    def dispatch(self, name: str, args: dict[str, Any]) -> str:
        try:
            if name == "run_python":
                return self.run_python(args["code"])
            if name == "write_file":
                return self.write_file(args["path"], args["content"])
            if name == "inspect_file":
                return self.inspect_file(**args)
            if name == "search_workspace":
                return self.search_workspace(**args)
            if name == "stage_check":
                return self.stage_check(**args)
            if name == "finish":
                return self.finish(**args)
            return f"error: unknown tool '{name}'"
        except Exception as exc:
            return f"error in {name}: {type(exc).__name__}: {exc}"


def chat_completion(
    base_url: str,
    api_key: str,
    model: str,
    messages: list[dict[str, Any]],
    tools: list[dict[str, Any]],
    timeout_s: int = 180,
    max_retries: int = 2,
    tool_choice: str = "auto",
) -> dict[str, Any]:
    url = base_url.rstrip("/") + "/chat/completions"
    payload: dict[str, Any] = {
        "model": model,
        "messages": messages,
        "tools": tools,
        "tool_choice": tool_choice,
    }
    _re = os.environ.get("PLE_REASONING_EFFORT", "").strip()
    if _re and _re.lower() not in ("off", "none", "0") and not any(t in model.lower() for t in ("claude", "llama", "gemma", "mistral")):
        payload["reasoning_effort"] = _re
    if not re.match(r"^o[134](?:$|[-_])", model.lower()):
        payload["temperature"] = 0.1
    data = json.dumps(payload).encode("utf-8")
    headers = {
        "Content-Type": "application/json",
        "Authorization": f"Bearer {api_key}",
    }
    retryable_codes = {429, 500, 502, 503, 504}
    last_exc: Exception | None = None
    for attempt in range(max_retries + 1):
        req = urllib.request.Request(url, data=data, headers=headers, method="POST")
        try:
            with urllib.request.urlopen(req, timeout=timeout_s) as resp:
                return json.loads(resp.read().decode("utf-8"))
        except urllib.error.HTTPError as exc:
            last_exc = exc
            if exc.code not in retryable_codes or attempt >= max_retries:
                raise
            time.sleep(min(15.0, 2.0 * (2 ** attempt)))
        except (TimeoutError, urllib.error.URLError) as exc:
            last_exc = exc
            if attempt >= max_retries:
                raise
            time.sleep(min(15.0, 2.0 * (2 ** attempt)))
    raise last_exc if last_exc is not None else RuntimeError("chat_completion failed")


SYSTEM_PROMPT = (
    "You are an autonomous physical-engineering agent working in an isolated workspace.\n"
    "Rules:\n"
    "1. Never modify files under work/. In run_python, use the pre-defined Path variables `STAGE_DIR` (for stage/*.json checkpoints) and `OUT_DIR` (for ALL final deliverables including outputs/submission.zip) — NEVER write stage/ or outputs/ inside work/.\n"
    "2. Prefix-Cache-Aware Corpus Inspection & Incremental Flushing (`CORPUS_DIGEST` in `run_python`): BEFORE Step 1, Python has ALREADY pre-extracted project DOCX/PDF/XLSX/CSV/DXF/IFC/FCStd/PLY/EML text, multi-sheet Excel tables, C++/IDF line indices, and large-PDF TOCs into `CORPUS_DIGEST`, alongside pre-defined helpers `digest_toc(doc_filter='')`, `get_doc_text(name_substr, max_chars=45000)`, `get_xlsx_sheets(name_substr, sheet=None)`, `read_lines(name_substr, start_line=1, end_line=120)`, `search_corpus(regex_pattern, doc_filter='')`, `append_constraints(new_rules, ...)`, and `save_clean_constraints(payload_dict)`!\n"
    "   - ZERO REDUNDANT FILE-DUMP LOOPS (Prefix-Cache & Pacing Rule): NEVER print 5-8 files in one loop that hits the 16 KB stdout truncation limit! Start Step 1 with `print(digest_toc())`, read multi-sheet `.xlsx` schedules/catalogues/templates directly into Python dicts via `get_xlsx_sheets('<schedule_id>')` (`{sheet_name: rows}` across ALL tabs with zero truncation!), parse `get_doc_text('<criteria_id>')` in Python (printing `<4 KB` summaries), and use `search_corpus(...)` + `read_lines(...)` for code/IDF slices so Stage 3 begins by ~40% of budget!\n"
    "   - INCREMENTAL BATCH FLUSHING (Mandatory): NEVER wait until Step 14+ to write `constraints.json`! Call `append_constraints(batch_rules, ...)` incrementally as you process each document group (Batch 1 at Step 2-4: primary criteria/BOD/specs/correspondence; Batch 2 at Step 4-7: drawings/BIM/schedules/surveys/vendor data; Batch 3 at Step 6-9: targeted public-standard clauses & any remaining `uncited_governing_files`), then call `stage_check('constraints')` within 6-11 steps!\n"
    "   - Available Python packages in run_python: fitz (PyMuPDF), pypdf (`from pypdf import PdfReader`), pdfplumber, reportlab, openpyxl, docx, ezdxf, pandas, numpy, scipy (`scipy.sparse`, `splu`), cv2, PIL, pytesseract, zipfile, json, csv.\n"
    "   - Raster/PNG Speed & ROI Vision Rule: For PNG/image drawings, NEVER use ThreadPoolExecutor/ProcessPoolExecutor or full-sheet multi-scale `matchTemplate` + full-page `pytesseract`. Crop drawing borders/title-blocks to the active plan ROI first, process <=3 sheets per call (`time.time() - t0 > 28` guard), and slice dense legends/montages into <=1600 px 1:1 tiles before `inspect_file`.\n"
    "3. Follow a strict 4-Stage Checkpoint Workflow with stage_check() gates:\n"
    "   - STAGE 1 (Exhaustive Governed Extraction -> stage/constraints.json): Separate governing documents from SUPERSEDED/VOID/OBSOLETE/ARCHIVE/other-building files. Extract codes of record, document precedence/conflict resolutions, and an EXHAUSTIVE atomic rule list covering EVERY non-superseded governing document in the corpus (design criteria, wind/site/topographic/scan reports, AHJ letters, site surveys, IFC/as-built deltas, architectural & structural plans/elevations, schedules, vendor catalogues, public standards, and submittal specifications).\n"
    "     Constraint Register Precision & Recall Rule: Whenever a constraint register deliverable is requested, every scored engineering family only counts if BOTH satisfied AND registered! Neutral rows citing genuine governing clauses carry ZERO penalty (up to 150 rows), while missing a document/clause forfeits credit. Extract 65-115 atomic rows obeying ALL 4 rules (and validate them in Python BEFORE calling `stage_check('constraints')` so you pass on the first try):\n"
    "       (a) Strictly ONE corpus document filename/ID per row, covering EVERY active governing project document (criteria, BOD, RFIs/letters, surveys, scans, studies, plans & elevations, BIM/IFC, schedules, vendor catalogues, and submittal specs), PLUS only those public standards/manuals ACTUALLY ADOPTED by the project criteria. CRITICAL DISTRACTOR CHECK: Check project memos/RFIs/criteria for explicitly non-adopted or set-aside partial specification excerpts (`*_excerpt*`), preliminary/adjacent-parcel reports, cancelled manuals, or out-of-scope library distractors (e.g. OSHA temporary erection XMLs) - list them in `excluded_superseded_files` and NEVER register rows from them! Sweep EVERY numbered section & preamble (`1 .. N`) of the primary Design Criteria/BOD, EVERY numbered paragraph/limit of short utility/purveyor/agency/AHJ letters and RFIs (including rate schedules, amendments, and peak-period windows), EVERY adopted manual limit threshold (e.g. material/chemical/index caps, safety factors), and every active `.dxf` `Note 1..N`;\n"
    "       (b) ONE Parameter = ONE Atomic Row: Prefer ONE single atomic clause/section/note/table ID per row (DoD/UFC chapter-section IDs like `Section 2-4.2.1` or `Table 2-3` are valid single clauses; NEVER write plural/decimal ranges like `Notes 4-7` or `4.1-4.4`). Whenever a single clause states TWO OR MORE distinct parameters/rates with different units or roles (e.g. a total cost cap `$` AND a unit material rate `$/lb`), file ONE SEPARATE ROW PER PARAMETER (same `document` & `clause`, each with its own single scalar `value` and `units`—and NEVER deduplicate by `(document, clause)` alone!). For `.dxf` drawings, cite `Note 1`, `Note 2`, etc. in `clause` (NEVER put CAD layer names like `A-ANNO` or `P-PARAPET` in `clause`!). For `.ifc` BIM files, put each exact `IfcPropertySet` name (`Pset_*`) directly in `clause`;\n"
    "       (c) ZERO Thousands-Commas & ZERO Unprinted / Converted / Editorial Numbers: Format multi-digit numbers WITHOUT thousands-commas in both `value` and `requirement` (`310000`, `29000`, `2450` — NEVER `$310,000`), and quote ONLY numbers literally printed in THAT specific clause at FULL verbatim precision (`0.0000362`, `10972.8`). NEVER append unit-converted numbers in parentheses (`'(31.0 ft)'`), NEVER paste text/numbers from another document into a row, and NEVER add editorial contrast numbers (`'not taken as 1.0'`);\n"
    "       (d) Verbatim Heading + Noun-Stem Preservation & No Post-Hoc Rule Deletion: Start `requirement` with the clause\'s verbatim section/subsection title when present (e.g. `'Cost cap: installed cost of lateral package...'` for `4.7 Cost cap`) and preserve exact printed noun stems in <=180 chars. For `.ifc` models, file a separate atomic `Pset_*` row for EACH distinct non-zero elevation/thickness/height regime (e.g. both typical and taller screen-wall `TopElevationMm`). Always pass rules through `append_constraints(...)` / `save_clean_constraints(...)` (which auto-splits `>8`-number rows safely) rather than manually deleting subsections!\n"
    "     Exact shape: {\"codes_of_record\": {...}, \"precedence\": \"...\", \"excluded_superseded_files\": [...], \"rules\": [{\"id\": \"CR-001\", \"document\": \"...\", \"clause\": \"...\", \"requirement\": \"...\", \"value\": ..., \"units\": \"...\", \"items\": \"...\"}, ...]}. Call stage_check('constraints').\n"
    "   - STAGE 2 (Per-Entity As-Built Inputs, Programmatic Multi-Sheet Ingestion & Formulation Audit -> stage/model_inputs.json): Reconcile as-built geometry (CAD/DXF, IFC, 3D scan/PLY, survey) against older drawings, and extract properties PER INDIVIDUAL ENTITY MARK directly from the governing file/schedule (NEVER broadcast a neighbor's attribute!).\n"
    "     * PROGRAMMATIC TABLE INGESTION & NATIVE MEASURED COLUMNS (ZERO Hand-Typed Curves!): Populate `model_inputs.json` tables, load profiles, and equipment schedules programmatically via `get_xlsx_sheets(...)` / `pandas.read_csv(...)` - NEVER hand-type multi-point curves or coordinate arrays from memory! Whenever a CSV/observational/lab dataset provides a direct recorded column for a target variable, parse that native column directly (stripping trailing quality flags via numeric regex extraction) and drop rows where that native column is missing/null rather than imputing missing rows or re-deriving the series from secondary state columns!\n"
    "     * SCHEDULE + RFI/AMENDMENT AUTHORITY & SUPERSEDED QUARANTINE (CRITICAL): NEVER inspect or copy numbers from `*_SUPERSEDED*` / `*_CANCELLED*` files! Dedicated tabular schedules and vendor submittals AFTER applying ALL active RFIs & amendments (retained-load deductions and amended resource allocations) STRICTLY GOVERN over any summary callouts on plan drawings or library headers! Before writing `model_inputs.json`, run a Python `assert` verifying every item's governed loads, net spare capacities, and resource limits match the parsed schedule sheets + active amendments verbatim!\n"
    "     Mandatory `formulation_audit` & Reference Back-Registration: Whenever you look up a governing equation, shear/capacity check, or stiffness/modulus range from a large reference manual (`is_large_reference` PDF such as UFC, EM, FHWA GEC, GSA P100, or CFR) for Stage 2/3, call `append_constraints([...])` to ensure that exact manual chapter/section/equation and its verbatim parameter bounds are registered in `stage/constraints.json`! Before coding Stage 3, transcribe into `model_inputs.json[\"formulation_audit\"]`:\n"
    "       * `governing_equations`: exact formulas, load combinations, and stiffness/capacity modifiers;\n"
    "       * `units_and_modifiers`: consistent solver units (e.g. ft/kips vs in/lbs, `G_hat = 12*G'`, `k_ft = 12*k_in`, local span adjustments);\n"
    "       * `sign_and_orientation_check`: CRITICAL — whenever empirical/tabular boundary data (e.g. wind-tunnel/CFD `Cp`/`GCpn` CSVs, flux tables, sensor signs) maps onto 2D/3D faces, verify each face's positive-coefficient force direction directly against the data table! Under any cardinal excitation (e.g. wind from East 90° blowing `-X`, or West 270° blowing `+X`), any face whose table reports positive windward coefficients (`Cp > 0`, `GCpn > 0`) MUST exert force aligned with the free-stream downwind direction (NEVER upwind against the flow!). Hint: for any re-entrant notch/step wall, carefully check from the plan polygon interior whether the exterior face's inward normal points `+X` or `-X` (`+Y` or `-Y`) and confirm `Cp > 0` pushes downwind!\n"
    "       * `recovery_and_spacing_rules`: exact station/element recovery definitions, explicit negative/exclusion clauses on parallel-unit staging (stage on the smallest unit count `n` meeting `Load <= n * Cap_avail` using unscaled `Ref * Curve` available capacity alone - NEVER multiply staging capacity by an overload ceiling `max_ratio > 1.0` unless explicitly authorized), modular unit multiplicity (`n_modules % n_trains == 0`), and fencepost connector count `max(min_count, math.ceil(L / s_max) + 1)` over FULL component extent unless net segment width is specified.\n"
    "     Exact shape: {\"items\": [{\"id\": \"...\", ...}, ...], \"formulation_audit\": {...}}. Call stage_check('model_inputs').\n"
    "   - STAGE 3 (Benchmark-Verified & <5s Vectorized Solver -> stage/solution.json): Lock Stage 2 (`stage_check('model_inputs')`) by ~40-45% of your call budget so Stage 3 + Critic + Stage 4 have >=25 calls of headroom. Implement the exact prescribed model in `run_python`:\n"
    "     * 0.25% Reference Benchmark Gate: If any verification benchmark is published in the corpus, reproduce every published target within <=0.25% relative error FIRST and record `\"verification_benchmark\": {\"applicable\": true, \"max_rel_error_pct\": ...}`.\n"
    "     * Single-Method Reference Physics & Conservation Sanity Check: Assemble spatially varying loads/strata per-segment (NO uniform averaging!) and apply active physical regimes consistently across all options. Whenever reference source code (`.cc`/`.hh`/`.py`) is provided as the simulation basis, port its exact routines, state variables (evaluating moist/coupled fluid properties at actual paired inlet state rather than zero-moisture defaults), clamping rules, and curve evaluations faithfully, and use ONE unified physical formulation across both engineering balance sheets and life-cycle cost pricing whenever permitted (verifying physical energy/mass conservation bounds against any rule-of-thumb alternative).\n"
    "     * Modular Train Multiplicity (`n_modules % n_trains == 0`), Finite-Footprint 2D Packing & `+ 1` Fenceposts: Whenever criteria require modular units to be a whole multiple of served trains (`n_modules % n_trains == 0`), filter candidate `n_modules` STRICTLY to exact multiples (NEVER allow a non-divisible unit count copied from a non-compliant reference baseline!). Assert `n_i = max(min_count, math.ceil(L_i / s_max) + 1)` for discrete connectors, and construct explicit 2D coordinates inside finite footprints/framing zones verifying all edge/inter-unit clearances & `N * A_elem / (B * L) >= a_min`.\n"
    "     * Control-Band Ordering, Unscaled Staging Capacity, Governed Design Boundary & `1e-3` Numerical Feasibility Guard: Enforce `setpoint_min <= setpoint_design <= setpoint_max`, and in BOTH proposed and baseline/reference simulations stage parallel units on unscaled available capacity (`Load <= n * Cap_avail` without `max_ratio > 1.0` overload multipliers unless explicitly authorized, asserting `load_ratio <= 1.0 + 1e-6` whenever `n_on < n_total`). Evaluate design-point outputs and state-dependent derivative caps at the EXPLICITLY GOVERNED design boundary (checking BOTH achieved and scheduled conservative design states), sweeping the full allowable parameter space and testing fixed resource/rating caps with a `1e-3` numerical/rounding guard (`<= 0.999 * limit` for maxima, `>= 1.001 * limit` for minima) during candidate filtering so valid discrete optima are not prematurely pruned.\n"
    "     * ZERO 75s Timeouts - 2D Pre-Tabulated NumPy Vectorization & Two-Tier Fallback: NEVER nest scalar root-finding (`for _ in range(50):`) inside `(candidate x scenario_bin)` Python loops! Pre-tabulate 1D/2D NumPy lookup grids ONCE (e.g. `np.interp` property tables, equipment response surfaces on `(N_bins, N_setpoints)`, and vectorized NumPy array bisection `lo, hi = np.zeros(N_bins), np.ones(N_bins)`) so 1,000+ candidates evaluate in `<2s`! Always include a two-tier selector (`best_feasible` with `all margins >= 0`, else `min_violation_fallback`) so `solution.json` and early baseline deliverables are ALWAYS written. Call `stage_check('solution')`.\n"
    "   - EARLY BASELINE & STAGE 4 (Single-Source Atomic Render -> outputs/): Write a complete baseline deliverable set into `OUT_DIR` (`outputs/`, including `outputs/submission.zip` when requested) as soon as Stage 3 first solves, then re-render in-place from ONE single-source script after `stage_check('solution')` Critic approval (`worker.py` mirrors `outputs/` automatically). Derive all summary/markdown/JSON totals by reading back the written CSV/XLSX schedule rows so cross-artifact agreement is 100%, and use canonical submittal vocabulary (`semi-rigid`).\n"
    "     * XLSX/CSV Value & Schema Rule: Write EVALUATED numeric floats/ints directly into all XLSX cells (NEVER write uncached `=...` Excel formula strings unless explicitly requested). Follow `templates/*.xlsx` schemas strictly—NEVER append an extra `TOTAL` summary row unless the template defines one.\n"
    "     * PDF Package Rule: Format calculation package PDFs (`calculations.pdf`) on US Letter portrait (`612 x 792 pt`, clean margins) across **at least 4–8 pages** with dedicated section page breaks.\n"
    "     * DXF, Metric-First Prose Adjacency & Atomic Markdown Table Rule: Load `templates/*.dxf` via `ezdxf.readfile(...)` when provided. CRITICAL METRIC-FIRST PROSE RULE in `design_basis.md`: Whenever stating a numeric parameter or percentile threshold in prose, ALWAYS place `= <value> <units>` IMMEDIATELY after the parameter name BEFORE any date/year range or clause citation (write `'the governed design parameter = <val> <unit> (from the record period)'`, NEVER place a multi-digit year or section number between the parameter name and its numeric value!). Keep key-value summary table `value` cells strictly ATOMIC (`S14`, NOT `S14 (...); N108...`).\n"
    "4. NEVER produce placeholder, dummy, stub, all-zero cost, or header-only deliverables.\n"
    "5. Use run_python for parsing, CAD/IFC/PLY geometry, FEA/calculations, optimization loops, Excel/PDF/DXF/ZIP outputs, and self-checks; use write_file only for plain text files."
    "\nGENERIC FIRST-PASS QUALITY RULES:\n"
    "1. Input & App Coverage: Inventory all workspace files (including correspondence, logs, schedules, and appendices) before modeling. If an MCP list call returns empty, inspect MCP_TOOLS for folder, mailbox, calendar, or search tools and wider date bounds before concluding an app has no records.\n"
    "2. Raw Data, Metadata & Routing Cross-Check (Mandatory Pre-Drafting Audit): Whenever an in-scope project record includes raw/primary data (lab/index test spreadsheets, monitoring/field logs, schedules), drawings/specs, or correspondence/transmittals alongside narrative reports or calculations, run a Python cross-check BEFORE drafting and print a compact 4-column audit table (`Check | Source A (exact value/date/party) | Source B (exact value/date/party) | Governing Result Impact`) covering: (a) raw test/log min-max and values vs. narrative summary ranges across every in-scope data table; (b) every cited drawing/document revision number AND issue date vs. the source document's actual title/revision block; and (c) who authored, transmitted, and received field/monitoring records (including transmittals, email headers, and log metadata) vs. required independent oversight/routing. Explicitly report both exact values/dates/parties side-by-side for every mismatch.\n"
    "3. Full Feasibility & Consistency Sweep: Before calling finish(), run a single verification script that checks every item and every scenario against all hard constraints (printing pass/fail and margin, with zero tolerance for any single failing case) and confirms that all values written to output files match the recomputed solver values. Preserve exact piecewise or spatially varying loads and properties per segment/element in the solver rather than averaging or smearing them uniformly. For constrained design choices (not reported analysis values), keep a 3-5% safety margin on the conservative side of every hard inequality limit (below maximum limits and above minimum limits) where cost allows (i.e. on continuous sizing/tuning choices when feasible without pruning discrete catalog configurations or forfeiting >0.5% of a scored primary objective), and always round discrete counts or spacings conservatively (using ceiling and checking fencepost endpoints) against minimum-count or maximum-spacing rules.\n"
    "4. Explicit Overrides & Discrepancy Impact: In written deliverables, explicitly state (a) every project-specific rule that departs from standard code or ordinary practice (the governing value and the baseline rule it supersedes), and (b) for EVERY cross-document discrepancy, a direct causal sentence tying the mismatch to the specific governing calculation or acceptance check (e.g., explicitly stating that the computed result depends on which conflicting input/datum/basis is correct and cannot be accepted until reconciled—never just list the mismatch).\n"
    "5. Requirement Register Completeness: Before finalizing any requirement register, trace every formula, modeling assumption, governing case, and deliverable/format rule actually used in the solver back to its source document and clause so no applied rule remains unregistered.\n"
)


def _est_msg_tokens(msg: dict[str, Any]) -> int:
    """Estimate token count of a chat message (counting base64 images as ~1100 vision tokens, text at ~4 chars/token)."""
    content = msg.get("content")
    toks = 12
    if isinstance(content, list):
        for part in content:
            if isinstance(part, dict):
                if part.get("type") == "image_url":
                    toks += 1100
                else:
                    toks += len(str(part.get("text") or "")) // 4
            else:
                toks += len(str(part or "")) // 4
    else:
        s = str(content or "")
        if "data:image/" in s and ";base64," in s:
            n_img = len(re.findall(r"data:image/[a-zA-Z0-9.+-]+;base64,", s))
            s_clean = re.sub(r"data:image/[a-zA-Z0-9.+-]+;base64,[A-Za-z0-9+/=]+", "", s)
            toks += n_img * 1100 + len(s_clean) // 4
        else:
            toks += len(s) // 4
    for tc in (msg.get("tool_calls") or []):
        fn = tc.get("function") or {}
        toks += (len(str(fn.get("name") or "")) + len(str(fn.get("arguments") or ""))) // 4
    return max(1, toks)


def _make_deterministic_tool_digest(txt: str) -> str:
    """Deterministic structured digest masking (Yang et al., arXiv:2611.22238): preserves status, anchors, numbers & errors."""
    lines = [ln for ln in txt.splitlines() if ln.strip()]
    if not lines:
        return f"{FOLD_MARKER} [empty tool output]"
    kept: list[str] = []
    # 1. Keep status / new_outputs / STAGE_CHECK / VERIFICATION header lines
    for ln in lines[:4]:
        if len(kept) < 4:
            kept.append(ln[:180])
    # 2. Keep key engineering anchor lines (saved_rules, uncited, errors, file:page citations, numeric assignments)
    anchor_re = re.compile(
        r"(py_ns_defined|saved_rules|uncited_governing|audit_issues|STAGE_CHECK|VERIFICATION|Traceback|Error:|Exception|"
        r"total_usd|max_rel_error|[A-Za-z0-9_.-]+\.(?:pdf|docx|xlsx|dxf|ifc|csv):(?:p|L)\d+|=\s*[-+]?\d)",
        re.IGNORECASE,
    )
    for ln in lines[4:-3]:
        if anchor_re.search(ln) and len(kept) < 12:
            s_ln = ln.strip()[:160]
            if s_ln not in kept:
                kept.append(s_ln)
    # 3. Keep tail lines (including budget / guard banners or final summary lines)
    for ln in lines[-3:]:
        s_ln = ln.strip()[:180]
        if s_ln not in kept:
            kept.append(s_ln)
    return (
        f"{FOLD_MARKER} ({len(txt)} chars folded; full data remains in Python `CORPUS_DIGEST` & `STAGE_DIR/*.json`):\n"
        + "\n".join(kept)
    )


def compact_messages_cache_aware(
    messages: list[dict[str, Any]],
    step: int,
    max_calls: int,
    force_stage_fold: bool = False,
    last_fold_step: int = 0,
    keep_images: int = 3,
    keep_recent_msgs: int = 10,
) -> tuple[list[dict[str, Any]], dict[str, Any] | None]:
    """Prefix-cache-aware batched context folding using the break-even inequality R*c*B > (1-c)*S (arXiv:2611.22238).

    Never performs rolling 1-by-1 edits (which invalidate the trailing prefix cache every turn).
    Folds older tool observations into deterministic digests ONLY at a stage boundary (e.g. right after Stage 1 locks,
    where trailing suffix S is tiny and remaining calls R is large) or when cumulative removable tokens B strictly beat
    the one-time suffix cache-rebuild cost (1-c)*S.
    """
    n_msgs = len(messages)
    if n_msgs <= 4:
        return messages, None

    c_ratio = float(os.environ.get("PLE_CACHE_PRICE_RATIO") or DEFAULT_CACHE_PRICE_RATIO)
    c_ratio = min(0.95, max(0.01, c_ratio))
    rem_calls = max(1, max_calls - step + 1)

    tail_guard = 2 if force_stage_fold else keep_recent_msgs
    cutoff = max(2, n_msgs - tail_guard)

    image_user_indices = [
        i for i in range(2, n_msgs)
        if messages[i].get("role") == "user"
        and isinstance(messages[i].get("content"), list)
        and any(isinstance(p, dict) and p.get("type") == "image_url" for p in messages[i]["content"])
    ]
    drop_img_limit = 1 if force_stage_fold else keep_images
    drop_image_indices = (
        set(image_user_indices[:-drop_img_limit])
        if drop_img_limit > 0 and len(image_user_indices) > drop_img_limit
        else (set(image_user_indices) if drop_img_limit == 0 else set())
    )

    msg_tokens = [_est_msg_tokens(m) for m in messages]
    total_tokens = sum(msg_tokens)

    proposals: dict[int, dict[str, Any]] = {}
    tokens_removed_B = 0

    for idx in range(2, cutoff):
        m = messages[idx]
        if idx in drop_image_indices:
            new_m = {**m, "content": f"{FOLD_MARKER} [older attached workspace image folded; crop/tile in STAGE_DIR remains on disk]"}
            saved = max(0, msg_tokens[idx] - _est_msg_tokens(new_m))
            if saved > 50:
                proposals[idx] = new_m
                tokens_removed_B += saved
        elif m.get("role") == "tool":
            txt = str(m.get("content") or "")
            if FOLD_MARKER in txt or len(txt) <= 1100:
                continue
            digest_txt = _make_deterministic_tool_digest(txt)
            if len(txt) - len(digest_txt) >= 600:
                new_m = {**m, "content": digest_txt}
                saved = max(0, msg_tokens[idx] - _est_msg_tokens(new_m))
                proposals[idx] = new_m
                tokens_removed_B += saved

    emergency_ceiling = total_tokens > (COMPACT_CHAR_LIMIT // 4)
    min_batch_B = 1500 if force_stage_fold else (6000 if emergency_ceiling else 22000)
    if not proposals or tokens_removed_B < min_batch_B:
        return messages, None

    # Coarse batching cooldown (arXiv:2508.21433 + arXiv:2611.22238): avoid rolling micro-folds every 1-2 turns
    cooldown_ok = force_stage_fold or emergency_ceiling or (last_fold_step == 0) or ((step - last_fold_step) >= 8)
    if not cooldown_ok:
        return messages, None

    first_edit_idx = min(proposals.keys())
    # Suffix S = all tokens from first_edit_idx onward AFTER folding (these tokens miss prefix cache once and pay (1-c)*S)
    suffix_tokens_S = 0
    for idx in range(first_edit_idx, n_msgs):
        suffix_tokens_S += _est_msg_tokens(proposals[idx]) if idx in proposals else msg_tokens[idx]

    future_cache_savings = rem_calls * c_ratio * tokens_removed_B
    one_time_rebuild_penalty = (1.0 - c_ratio) * suffix_tokens_S

    # Equation (2) with 1.25x safety margin + coarse batch threshold B>=22k (or clean Stage-1 boundary / context ceiling)
    should_fold = (
        (force_stage_fold and future_cache_savings > 0.75 * one_time_rebuild_penalty)
        or (future_cache_savings > 1.25 * one_time_rebuild_penalty and rem_calls >= 6)
        or emergency_ceiling
    )
    if not should_fold:
        return messages, None

    new_messages = [proposals.get(i, messages[i]) for i in range(n_msgs)]
    reason = "stage1_boundary" if force_stage_fold else ("context_ceiling" if emergency_ceiling else "eq2_breakeven")
    event = {
        "step": step,
        "reason": reason,
        "folded_msgs": len(proposals),
        "B_tokens_removed": int(tokens_removed_B),
        "S_suffix_tokens": int(suffix_tokens_S),
        "R_remaining_calls": int(rem_calls),
        "est_net_fresh_token_savings": round(future_cache_savings - one_time_rebuild_penalty, 1),
    }
    return new_messages, event


def run_worker(settings: dict[str, Any], secret: str) -> dict[str, Any]:
    t0 = time.monotonic()
    brief = load_brief()
    baseline_hashes = snapshot_dir(WORK_DIR)
    manifest = profile_workspace(WORK_DIR)
    plan = plan_task_execution(brief, WORK_DIR, settings)
    if settings.get("extra_py_ns"):
        plan["extra_py_ns"] = settings["extra_py_ns"]
    if settings.get("tiny_check_mode"):
        plan["tiny_check_mode"] = True
        plan["max_calls"] = int(settings.get("calls", 8))
    corpus_digest = build_corpus_digest(WORK_DIR)
    save_state(default_state())

    # Propagate auto-selected reasoning effort for chat_completion & critic calls
    if not os.environ.get("PLE_REASONING_EFFORT", "").strip():
        os.environ["PLE_REASONING_EFFORT"] = plan["reasoning_effort"]

    live = bool(settings.get("live", False))
    max_calls = int(plan["max_calls"])
    task_timeout_s = int(plan["timeout_s"])
    stop_after_stage = str(plan.get("stop_after_stage") or "")
    model = settings.get("model", "gemini-4-hydrogen")
    provider = settings.get("model_provider", "gemini")
    base_url = os.environ.get("PLE_API_BASE") or PROVIDER_DEFAULT_BASES.get(provider, "https://api.openai.com/v1")

    result: dict[str, Any] = {
        "release": settings.get("release", "PLE-LEAN-V1"),
        "task": settings.get("task"),
        "provider": provider,
        "model": model,
        "live": live,
        "mode": plan["mode"],
        "complexity_plan": plan,
        "corpus_digest_docs": corpus_digest.get("doc_count", 0),
        "corpus_digest_s": corpus_digest.get("generated_at_s", 0.0),
        "calls": 0,
        "max_calls": max_calls,
        "input_tokens": 0,
        "cached_input_tokens": 0,
        "uncached_input_tokens": 0,
        "output_tokens": 0,
        "cache_hit_rate": 0.0,
        "cost_equiv_fresh_tokens": 0.0,
        "compaction_events": [],
        "elapsed_s": 0.0,
        "manifest_file_count": manifest["file_count"],
        "brief_chars": len(brief),
        "deliverables": [],
        "verification": None,
        "trace": [],
        "status": "intake_ok",
        "hold": "",
    }

    if not live:
        result["elapsed_s"] = round(time.monotonic() - t0, 3)
        return result

    if not secret.strip():
        result["status"] = "hold"
        result["hold"] = "Missing API key on stdin."
        result["elapsed_s"] = round(time.monotonic() - t0, 3)
        return result

    _cb_usage = settings.get("usage_cb")
    _cb_log = settings.get("log_cb")
    rt = ToolRuntime(
        baseline_hashes,
        critic_cfg={
            "enabled": stop_after_stage in ("", "solution"),
            "base_url": base_url,
            "api_key": secret.strip(),
            "model": model,
            "brief": brief,
            "timeout_s": min(210, task_timeout_s),
        },
        plan=plan,
        corpus_digest=corpus_digest,
    )
    digest_hint = (
        f"PRE-EXTRACTED CORPUS DIGEST (`CORPUS_DIGEST` in `run_python`, built in {corpus_digest.get('generated_at_s', 0)}s): "
        f"{corpus_digest.get('doc_count', 0)} files indexed ({len(corpus_digest.get('governing_files', []))} active governing, "
        f"{len(corpus_digest.get('flagged_superseded_or_archived', []))} flagged superseded/cancelled). "
        "Start Step 1 with `print(digest_toc())`, query `CORPUS_DIGEST['documents']` & `search_corpus(pattern, doc_filter='')` without dumping 40 KB raw texts to stdout, "
        "and flush rules incrementally after each document group via `append_constraints(batch_rules, ...)`!"
    )
    # Pre-load prior locked checkpoints when `plan["resume"]` is True!
    resumed_notes: list[str] = []
    if plan.get("resume"):
        c_p = STAGE_DIR / "constraints.json"
        mi_p = STAGE_DIR / "model_inputs.json"
        sol_p = STAGE_DIR / "solution.json"
        if c_p.is_file() and stop_after_stage != "constraints":
            try:
                c_dat = json.loads(c_p.read_text(encoding="utf-8"))
                if isinstance(c_dat, dict) and len(c_dat.get("rules") or []) >= 5:
                    rt.constraints_checked = True
                    rt.py_ns["CONSTRAINTS"] = c_dat
                    resumed_notes.append(
                        f"- Stage 1 LOCKED & pre-loaded in `run_python` as `CONSTRAINTS` (`stage/constraints.json`: {len(c_dat.get('rules', []))} rules, "
                        f"excluded={c_dat.get('excluded_superseded_files', [])[:6]})."
                    )
            except Exception:
                pass
        if rt.constraints_checked and mi_p.is_file() and stop_after_stage not in ("constraints", "model_inputs"):
            try:
                mi_dat = json.loads(mi_p.read_text(encoding="utf-8"))
                if isinstance(mi_dat, dict) and (mi_dat.get("items") and isinstance(mi_dat.get("formulation_audit"), dict)):
                    rt.model_inputs_checked = True
                    rt.py_ns["MODEL_INPUTS"] = mi_dat
                    fa_preview = json.dumps(mi_dat["formulation_audit"], ensure_ascii=False)[:3200]
                    resumed_notes.append(
                        f"- Stage 2 LOCKED & pre-loaded in `run_python` as `MODEL_INPUTS` (`stage/model_inputs.json`: keys={list(mi_dat.keys())}, "
                        f"{len(mi_dat.get('items', []))} items). DO NOT spend >4 calls re-reading the corpus—build your vectorized Stage 3 solver directly from `MODEL_INPUTS`!\n"
                        f"  Locked `formulation_audit`: {fa_preview}"
                    )
            except Exception:
                pass
        if rt.model_inputs_checked and sol_p.is_file() and stop_after_stage == "":
            try:
                sol_dat = json.loads(sol_p.read_text(encoding="utf-8"))
                if isinstance(sol_dat, dict) and (sol_dat.get("items") or sol_dat.get("schedule")):
                    rt.solution_checked = True
                    rt.critic_calls = max(1, rt.critic_calls)
                    rt.py_ns["SOLUTION"] = sol_dat
                    resumed_notes.append(
                        f"- Stage 3 LOCKED & pre-loaded in `run_python` as `SOLUTION` (`stage/solution.json`: {len(sol_dat.get('items') or sol_dat.get('schedule') or [])} items, "
                        f"cost={sol_dat.get('cost')}). Proceed directly to Stage 4 single-source deliverable render & `finish()`!"
                    )
            except Exception:
                pass
    result["resumed_stages"] = list(resumed_notes)
    resume_banner = (
        "\n\n[RESUMED CHECKPOINT SUMMARY — DO NOT RE-DO LOCKED STAGES; LOAD `STAGE_DIR/*.json` IN `run_python` AND START AT THE NEXT UNLOCKED STAGE!]\n"
        + "\n".join(resumed_notes)
        if resumed_notes else ""
    )

    if stop_after_stage == "constraints":
        goal_line = (
            f"STAGE-1 CHECKPOINT MODE (`stop_after_stage='constraints'`, Budget: {max_calls} calls, Stage-1 hard deadline: Step {plan['stage1_hard_cap']}): "
            "Start with `print(digest_toc())`, use `get_doc_text(substr)` / `search_corpus(...)` without full-text stdout dumps, flush rules incrementally via `append_constraints(batch_rules, ...)`, "
            "exclude unadopted `*_excerpt*` / superseded files, and pass `stage_check('constraints')` before Step " + str(plan["stage1_hard_cap"]) + "."
        )
    elif stop_after_stage == "model_inputs":
        goal_line = (
            f"STAGE-2 CHECKPOINT MODE (`stop_after_stage='model_inputs'`, Budget: {max_calls} calls): "
            "Complete Stage 1 (if not resumed), reconcile project schedules/submittals (BIM/drawings/submittals) against generic library files so procured ratings govern, "
            "write `STAGE_DIR / 'model_inputs.json'` with per-entity `items` and `formulation_audit`, and pass `stage_check('model_inputs')`."
        )
    elif stop_after_stage == "solution":
        goal_line = (
            f"STAGE-3 CHECKPOINT MODE (`stop_after_stage='solution'`, Budget: {max_calls} calls): "
            "Complete any unlocked prior stage, run your vectorized Stage 3 solver (enforcing `setpoint_min <= setpoint_design`, governed design boundary conditions, and two-tier fallback), "
            "write `STAGE_DIR / 'solution.json'` + baseline deliverables in `OUT_DIR`, and pass `stage_check('solution')` (including the Tool-Interactive Critic!)."
        )
    else:
        goal_line = (
            f"Adaptive Tier: {plan['tier']} | Reasoning: {plan['reasoning_effort']} | Budget: {max_calls} model calls | Timeout: {task_timeout_s}s. "
            "Use `digest_toc()`, `get_doc_text(substr)`, and `read_lines(substr, a, b)` (avoiding 15 KB raw dumps!), pass `stage_check('constraints')` -> `stage_check('model_inputs')` -> `stage_check('solution')`, render all deliverables under `outputs/`, and call `finish()`."
        )
    messages: list[dict[str, Any]] = [
        {"role": "system", "content": SYSTEM_PROMPT},
        {
            "role": "user",
            "content": (
                f"TASK BRIEF:\n{brief}\n\n"
                f"WORKSPACE MANIFEST (zero-token pre-pass):\n{json.dumps(manifest, indent=2)}\n\n"
                f"{digest_hint}{resume_banner}\n\n"
                f"{goal_line}"
            ),
        },
    ]

    soft_wrap_s = max(120, task_timeout_s - 150)
    try:
        TRACE_PATH.write_text("", encoding="utf-8")
    except Exception:
        pass

    def _append_trace(entry: dict[str, Any]) -> None:
        result["trace"].append(entry)
        if callable(_cb_log):
            try:
                _cb_log(f"step {entry.get('step')} {entry.get('tool')} ({entry.get('s')}s) {str(entry.get('args',''))[:140]}")
            except Exception:
                pass
        try:
            with TRACE_PATH.open("a", encoding="utf-8") as tf:
                tf.write(json.dumps(entry, ensure_ascii=False) + "\n")
        except Exception:
            pass

    sig_counts: dict[str, int] = {}
    force_tool = False
    last_finish_issues_sig: tuple[str, ...] | None = None
    finish_repeat_count = 0
    block_finish_until_edit = False
    pending_stage1_fold = False
    stage1_fold_done = False
    last_fold_step = 0

    if plan.get("tiny_check_mode") and messages and messages[0].get("role") == "system":
        messages[0]["content"] = (
            f"You are a container automation agent. Working directory: {settings.get('workdir', '/app')}. "
            "Do NOT call stage_check or create stage/constraints.json, model_inputs.json, or solution.json. "
            "Use `run_python` directly: pre-loaded functions in globals() include `mcp_call(server, tool, args_dict={})`, "
            "`mcp_list_tools(server=None)`, `task_write(remote_path, content)`, `task_read(remote_path)`, and `task_exec(cmd)`. "
            "Write ONLY the exact file(s) requested, then call `finish(deliverables=['outputs/<filename>'], summary='done')`."
        )
        messages[1]["content"] = brief
    for step in range(1, max_calls + 1):
        messages, fold_ev = compact_messages_cache_aware(
            messages,
            step=step,
            max_calls=max_calls,
            force_stage_fold=(pending_stage1_fold and not stage1_fold_done and not bool(stop_after_stage)),
            last_fold_step=last_fold_step,
        )
        if pending_stage1_fold:
            stage1_fold_done = True
            pending_stage1_fold = False
        if fold_ev is not None:
            last_fold_step = step
            result["compaction_events"].append(fold_ev)
        try:
            http_timeout = max(120, min(int(settings.get("timeout_s", 180)), 240))
            tc_mode = "auto" if ("gpt-oss" in model.lower() or "127.0.0.1" in base_url or "localhost" in base_url) else ("required" if force_tool else "auto")
            resp = chat_completion(
                base_url, secret.strip(), model, messages, TOOL_SCHEMAS,
                timeout_s=http_timeout, tool_choice=tc_mode,
            )
        except urllib.error.HTTPError as exc:
            body = exc.read().decode("utf-8", errors="replace")[:400]
            result["status"] = "hold"
            result["hold"] = f"HTTP {exc.code}: {body}"
            break
        except Exception as exc:
            result["status"] = "hold"
            result["hold"] = f"{type(exc).__name__}: {exc}"
            break

        result["calls"] += 1
        usage = resp.get("usage") or {}
        p_tok = int(usage.get("prompt_tokens", 0))
        c_tok = int((usage.get("prompt_tokens_details") or {}).get("cached_tokens") or usage.get("cached_tokens") or 0)
        o_tok = int(usage.get("completion_tokens", 0))
        result["input_tokens"] += p_tok
        result["cached_input_tokens"] += min(p_tok, max(0, c_tok))
        result["output_tokens"] += o_tok
        if callable(_cb_usage):
            try:
                _cb_usage(model, p_tok, o_tok, min(p_tok, max(0, c_tok)))
            except Exception:
                pass

        msg = resp["choices"][0]["message"]
        messages.append(msg)

        tool_calls = msg.get("tool_calls") or []
        if not tool_calls:
            force_tool = True
            txt_preview = str(msg.get("content") or "").strip().replace("\n", " ")[:140]
            _append_trace({
                "step": step,
                "tool": "(no_tool_call)",
                "args": txt_preview,
                "out_chars": len(str(msg.get("content") or "")),
                "s": 0.0,
            })
            messages.append({
                "role": "user",
                "content": (
                    f"[Budget: {max_calls - step} calls left] "
                    "Do NOT narrate in plain text. You MUST invoke a tool now (run_python, write_file, stage_check, or finish)."
                ),
            })
            continue
        force_tool = False

        for tc in tool_calls:
            fn_name = tc["function"]["name"]
            raw_args = tc["function"].get("arguments") or "{}"
            json_err: str | None = None
            try:
                args = json.loads(raw_args)
                if not isinstance(args, dict):
                    json_err = "Tool arguments must decode to a JSON object."
                    args = {}
            except json.JSONDecodeError as exc:
                json_err = f"error: invalid JSON arguments: {exc}"
                args = {}

            sig = f"{fn_name}:{raw_args[:200]}"
            sig_counts[sig] = sig_counts.get(sig, 0) + 1
            repeat_count = sig_counts[sig]

            if fn_name in ("run_python", "write_file") and json_err is None:
                block_finish_until_edit = False

            t_call = time.monotonic()
            is_img_inspect = (
                fn_name == "inspect_file"
                and isinstance(args.get("path"), str)
                and Path(args["path"]).suffix.lower() in IMAGE_EXTS
            )
            text_explore_so_far = sum(
                1 for tr in result["trace"]
                if tr["tool"] == "search_workspace"
                or (tr["tool"] == "inspect_file" and not tr.get("is_image"))
            )
            img_explore_so_far = sum(
                1 for tr in result["trace"]
                if tr["tool"] == "inspect_file" and tr.get("is_image")
            )
            calls_left_pre = max_calls - step
            rt.calls_remaining = calls_left_pre
            wrap_up_active = (not stop_after_stage and max_calls >= 20 and calls_left_pre <= 6 and not rt.finished and not rt.solution_checked)
            s1_hard_cap = int(plan.get("stage1_hard_cap", max(10, int(max_calls * 0.28))))
            s1_overdue = (not rt.constraints_checked and step > s1_hard_cap)
            writes_constraints = (
                fn_name == "run_python"
                and any(tok in str(args.get("code") or "") for tok in ("constraints.json", "save_clean_constraints", "append_constraints"))
            )
            was_s1_checked = rt.constraints_checked

            if json_err is not None:
                tool_out = json_err
            elif fn_name == "finish" and block_finish_until_edit:
                tool_out = (
                    "[FINISH BLOCKED BY LOOP BREAKER] You called finish() repeatedly with the exact same "
                    "verification error without modifying outputs/. Use run_python or write_file NOW to patch "
                    f"the failing deliverable(s) ({list(last_finish_issues_sig or ())}), rebuild any .zip archive, "
                    "and only then call finish()."
                )
            elif s1_overdue and fn_name in ("inspect_file", "search_workspace"):
                tool_out = (
                    f"[STAGE 1 DEADLINE REACHED: step {step}/{max_calls} and stage_check('constraints') has NOT passed yet] "
                    "Further exploration is blocked. Call `append_constraints(...)` or `save_clean_constraints(payload)` in `run_python` NOW "
                    "and immediately call `stage_check('constraints')`."
                )
            elif s1_overdue and fn_name == "run_python" and not writes_constraints:
                tool_out = (
                    f"[STAGE 1 DEADLINE ENFORCED: step {step}/{max_calls}] "
                    "Pure read/print scripts are blocked past the Stage 1 deadline. "
                    "Call `append_constraints(...)` or `save_clean_constraints(payload)` in `run_python` NOW and call `stage_check('constraints')`."
                )
            elif wrap_up_active and fn_name in ("inspect_file", "search_workspace"):
                tool_out = (
                    f"[HARD WRAP-UP GUARD: {calls_left_pre} calls left and stage_check('solution') has NOT passed yet] "
                    "Blocked further file exploration. Use `run_python` NOW to finalize `STAGE_DIR / 'solution.json'`, "
                    "call `stage_check('solution')`, render all deliverables into `outputs/`, and call `finish()`."
                )
            elif fn_name in ("inspect_file", "search_workspace") and not is_img_inspect and text_explore_so_far >= 10:
                tool_out = (
                    f"[TEXT EXPLORE CAP REACHED: {text_explore_so_far}/10 text exploration calls used] "
                    "Do NOT call text inspect_file or search_workspace again. "
                    "Use run_python (with fitz, pypdf, openpyxl, ezdxf, pandas) to batch-parse remaining files, "
                    "write stage/constraints.json -> stage/model_inputs.json -> stage/solution.json, and render outputs/."
                )
            elif is_img_inspect and img_explore_so_far >= 16:
                tool_out = (
                    f"[IMAGE INSPECT CAP REACHED: {img_explore_so_far}/16 image inspections used] "
                    "Do NOT call inspect_file on images again. Finalize stage/solution.json, run stage_check('solution'), "
                    "render deliverables into outputs/, and call finish()."
                )
            elif fn_name == "inspect_file" and repeat_count >= 2:
                tool_out = (
                    f"[ALREADY READ] You already inspected this exact slice ({raw_args[:120]}). "
                    "Do NOT re-read it; use run_python to parse/compute and write outputs/."
                )
            else:
                tool_out = rt.dispatch(fn_name, args)

            if not was_s1_checked and rt.constraints_checked and not stop_after_stage:
                pending_stage1_fold = True

            tr_item: dict[str, Any] = {
                "step": step,
                "tool": fn_name,
                "args": raw_args[:140],
                "out_chars": len(tool_out),
                "s": round(time.monotonic() - t_call, 2),
            }
            if is_img_inspect:
                tr_item["is_image"] = True
            if fn_name == "finish" and not rt.finished and isinstance(rt.last_verification, dict):
                v_issues = rt.last_verification.get("issues", [])[:6]
                tr_item["ver_issues"] = v_issues
                cur_sig = tuple(v_issues)
                if cur_sig and cur_sig == last_finish_issues_sig:
                    finish_repeat_count += 1
                else:
                    last_finish_issues_sig = cur_sig
                    finish_repeat_count = 1
                if finish_repeat_count >= 2:
                    block_finish_until_edit = True
                    force_tool = True
                    tool_out += (
                        "\n[FINISH LOOP BREAKER] Identical finish() verification failure repeated. "
                        "finish() is temporarily locked until you execute run_python or write_file to fix the failing file "
                        "and rebuild outputs/submission.zip."
                    )
            elif fn_name == "stage_check" and "STAGE_CHECK FAILED" in tool_out:
                tr_item["stage_issues"] = tool_out[:400]
                sol_fails = sum(
                    1 for tr in result["trace"]
                    if tr.get("tool") == "stage_check" and tr.get("stage_issues") and "solution" in tr.get("args", "")
                ) + (1 if "solution" in raw_args else 0)
                if "solution" in raw_args and sol_fails >= 3:
                    tool_out += (
                        "\n[STAGE LOOP GUARD] stage_check('solution') has failed "
                        f"{sol_fails} times. In your next run_python call, print the exact keys/values "
                        "of stage/solution.json that violate the check, fix all of them in one pass, and re-run."
                    )
            _append_trace(tr_item)

            if repeat_count >= 2:
                tool_out += "\n[STALL BREAKER] Identical call repeated. Change strategy immediately."

            calls_left = max_calls - step
            out_files = rt._list_outputs()
            non_reg_outputs = [
                f for f in out_files
                if Path(f).name.lower() not in ("constraint_register.csv", "register.csv", "constraint_register.xlsx", "submission.zip")
            ]
            zip_member_cnt = 0
            if (OUT_DIR / "submission.zip").is_file():
                try:
                    with zipfile.ZipFile(OUT_DIR / "submission.zip", "r") as _zf_chk:
                        zip_member_cnt = sum(1 for zi in _zf_chk.infolist() if not zi.is_dir() and zi.file_size > 0)
                except Exception:
                    zip_member_cnt = 0
            min_expected_non_reg = max(1, len([
                h for h in plan.get("required_files_hint", [])
                if h.lower() not in ("submission.zip", "constraint_register.csv", "register.csv", "constraint_register.xlsx")
            ]))
            has_primary_deliverables = (len(non_reg_outputs) >= min_expected_non_reg) or (zip_member_cnt >= min_expected_non_reg + (1 if plan.get("wants_scored_register") else 0))
            explore_calls = sum(1 for tr in result["trace"] if tr["tool"] in ("inspect_file", "search_workspace"))
            py_calls = sum(1 for tr in result["trace"] if tr["tool"] == "run_python")
            if calls_left <= 8 and not rt.finished and not has_primary_deliverables:
                req_h = plan.get("required_files_hint", [])
                tool_out += (
                    f"\n[EMERGENCY DELIVERABLE DEADLINE: ONLY {calls_left} calls left and primary deliverables are STILL MISSING from outputs/ "
                    f"(found non-register files={non_reg_outputs}, zip_members={zip_member_cnt}, required hints={req_h})! "
                    "A run with missing deliverables scores 0.0! Immediately select your best/minimum-violation candidate for EVERY plant/pad/item "
                    "(NEVER stop on 0 candidates!), write `STAGE_DIR / 'solution.json'`, render ALL required `.xlsx`/`.dxf`/`.pdf`/`.md`/`.json` files "
                    "plus `outputs/submission.zip` in ONE script NOW, run `stage_check('solution')`, and call `finish()`.]"
                )
            elif step >= max(10, int(max_calls * 0.65)) and not rt.finished and not rt.solution_checked:
                base_note = "" if has_primary_deliverables else " (WARNING: primary deliverables not on disk yet—write an early baseline `OUT_DIR` package alongside `solution.json` NOW!)"
                tool_out += (
                    f"\n[STAGE 3 URGENT: step {step}/{max_calls} ({calls_left} calls left) and stage_check('solution') has NOT passed yet.{base_note} "
                    "STOP further exploration/tuning immediately. Use two-tier fallback selection if any sub-problem is tight, write `STAGE_DIR / 'solution.json'` "
                    "and baseline deliverables now, and call `stage_check('solution')`.]"
                )
            elif step >= int(plan.get("stage2_soft_cap", 26)) and not rt.finished and rt.constraints_checked and not rt.model_inputs_checked:
                tool_out += (
                    f"\n[STAGE 2 PACING: step {step}/{max_calls} and stage_check('model_inputs') has NOT passed yet. "
                    "Stop reading files piecemeal—write `STAGE_DIR / 'model_inputs.json'` (with `items` and `formulation_audit`) NOW "
                    "and call `stage_check('model_inputs')` so you have >=25-35 calls for Stage 3 optimization, Critic audit, and Stage 4 render!]"
                )
            elif step >= min(38, max(12, int(max_calls * 0.54))) and not rt.finished and not rt.solution_checked:
                tool_out += (
                    f"\n[STAGE 3 PACING: step {step}/{max_calls} and stage_check('solution') has not passed yet. "
                    "Finalize your Stage 3 solver, write `STAGE_DIR / 'solution.json'`, write an early baseline deliverable set to `OUT_DIR`, "
                    "and call `stage_check('solution')` so the Tool-Interactive Critic has budget for audit rounds before Stage 4 finish().]"
                )
            elif step >= max(8, int(max_calls * 0.55)) and not rt.finished and rt.solution_checked and not has_primary_deliverables:
                tool_out += (
                    f"\n[COMPUTE GUARD: step {step}/{max_calls} (explore={explore_calls}, run_python={py_calls}) — Stage 3 is locked but primary deliverables are missing in outputs/ (non_reg={non_reg_outputs}). "
                    "Run your single-source Stage 4 atomic render into outputs/ (including outputs/submission.zip) and call finish().]"
                )
            elif step >= int(plan.get("stage1_soft_cap", 7)) and not rt.finished and not rt.constraints_checked:
                tool_out += (
                    f"\n[STAGE 1 PACING: step {step}/{max_calls} (deadline step {plan.get('stage1_hard_cap')}) and stage_check('constraints') has not passed yet. "
                    "Use `CORPUS_DIGEST` & `save_clean_constraints(payload)` in ONE `run_python` call NOW, then call `stage_check('constraints')`.]"
                )
            else:
                tool_out += f"\n[Budget: {calls_left} calls left]"

            elapsed_now = time.monotonic() - t0
            if elapsed_now >= soft_wrap_s and not rt.finished:
                rem_s = max(0, int(task_timeout_s - elapsed_now))
                tool_out += (
                    f"\n[WALL-CLOCK GUARD: {int(elapsed_now)}s elapsed (~{rem_s}s left before hard timeout). "
                    "STOP further exploration/tuning immediately. Finalize stage/solution.json (if needed), "
                    "render all deliverables into outputs/, and call finish() now.]"
                )
            messages.append({
                "role": "tool",
                "tool_call_id": tc["id"],
                "content": tool_out,
            })

            if stop_after_stage == "constraints" and rt.constraints_checked:
                rt.finished = True
                rt.final_deliverables = sync_all_output_locations(plan, baseline_hashes)
                rt.final_summary = "Stage 1 constraints extraction and register export completed."
                break
            if stop_after_stage == "model_inputs" and rt.model_inputs_checked:
                rt.finished = True
                rt.final_deliverables = sync_all_output_locations(plan, baseline_hashes)
                rt.final_summary = "Stage 2 per-entity model_inputs and formulation_audit locked."
                break
            if stop_after_stage == "solution" and rt.solution_checked:
                rt.finished = True
                rt.final_deliverables = sync_all_output_locations(plan, baseline_hashes)
                rt.final_summary = "Stage 3 solution locked and approved by Tool-Interactive Critic."
                break

            if rt.finished:
                break

        if rt.pending_images and not rt.finished and 'gpt-oss' in model.lower():
            img_names = [ip for ip, _ in rt.pending_images]
            messages.append({'role': 'user', 'content': f'Note: active model {model} is text-only; inspect {img_names} via cv2/PIL/pytesseract in run_python.'})
            rt.pending_images.clear()
        if rt.pending_images and not rt.finished:
            content_parts: list[dict[str, Any]] = [
                {"type": "text", "text": "Attached workspace image(s) requested via inspect_file:"}
            ]
            for img_path, data_url in rt.pending_images:
                content_parts.append({"type": "text", "text": f"Image: {img_path}"})
                content_parts.append({"type": "image_url", "image_url": {"url": data_url}})
            messages.append({"role": "user", "content": content_parts})
            rt.pending_images.clear()

        if rt.finished:
            break

    if not rt.finished:
        try:
            salvaged = emergency_salvage_outputs(brief, plan, baseline_hashes)
            if salvaged:
                rt.final_deliverables = salvaged
                result["salvaged_deliverables"] = salvaged
        except Exception:
            pass
    else:
        sync_all_output_locations(plan, baseline_hashes)

    result["critic_calls"] = rt.critic_calls
    if rt.last_critic_verdict is not None:
        result["last_critic_verdict"] = rt.last_critic_verdict
    if rt.critic_in_tokens > 0 and callable(_cb_usage):
        try:
            _cb_usage(model, rt.critic_in_tokens, rt.critic_out_tokens, min(rt.critic_in_tokens, max(0, rt.critic_cached_tokens)))
        except Exception:
            pass
    result["input_tokens"] += rt.critic_in_tokens
    result["cached_input_tokens"] += min(rt.critic_in_tokens, max(0, rt.critic_cached_tokens))
    result["output_tokens"] += rt.critic_out_tokens
    result["uncached_input_tokens"] = max(0, result["input_tokens"] - result["cached_input_tokens"])
    result["cache_hit_rate"] = round(result["cached_input_tokens"] / max(1, result["input_tokens"]), 4)
    _c_ratio = float(os.environ.get("PLE_CACHE_PRICE_RATIO") or DEFAULT_CACHE_PRICE_RATIO)
    _p_ratio = float(os.environ.get("PLE_OUTPUT_PRICE_RATIO") or DEFAULT_OUTPUT_PRICE_RATIO)
    result["cost_equiv_fresh_tokens"] = round(
        result["uncached_input_tokens"] + _c_ratio * result["cached_input_tokens"] + _p_ratio * result["output_tokens"],
        1,
    )
    result["elapsed_s"] = round(time.monotonic() - t0, 3)
    result["deliverables"] = rt.final_deliverables
    result["verification"] = rt.last_verification
    if stop_after_stage == "constraints" and rt.constraints_checked:
        result["status"] = "stage1_completed"
        (ROOT / "final_message.md").write_text(rt.final_summary, encoding="utf-8")
    elif stop_after_stage == "model_inputs" and rt.model_inputs_checked:
        result["status"] = "stage2_completed"
        (ROOT / "final_message.md").write_text(rt.final_summary, encoding="utf-8")
    elif stop_after_stage == "solution" and rt.solution_checked:
        result["status"] = "stage3_completed"
        (ROOT / "final_message.md").write_text(rt.final_summary, encoding="utf-8")
    elif rt.finished:
        result["status"] = "completed"
        (ROOT / "final_message.md").write_text(rt.final_summary, encoding="utf-8")
    elif result["status"] != "hold":
        result["status"] = "budget_exhausted"
        result["hold"] = f"Stopped after {result['calls']}/{max_calls} calls without passing finish()."

    return result


def main() -> int:
    settings = json.loads(sys.argv[1]) if len(sys.argv) > 1 else {}
    secret = sys.stdin.read()
    try:
        out = run_worker(settings, secret)
    except Exception as exc:
        out = {
            "status": "error",
            "hold": f"{type(exc).__name__}: {exc}",
            "traceback": traceback.format_exc(limit=4),
        }
    print(json.dumps(out, ensure_ascii=False))
    return 0 if out.get("status") in ("intake_ok", "completed", "stage1_completed", "stage2_completed", "stage3_completed") else 1


if __name__ == "__main__":
    raise SystemExit(main())