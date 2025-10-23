# -*- coding: utf-8 -*-
"""
Term-definition extractor for policy & law PDFs (EU + social platforms)
------------------------------------------------------------------------

What it does
------------
- Scans PDF files and extracts candidate pairs ("term" -> "definition")
  using multilingual patterns commonly found in policies and regulations.
- Produces a CSV (and optional XLSX) with: source_file, page, term, definition,
  evidence (short context), pattern_id, confidence, in_def_section.

Install (optional but recommended)
----------------------------------
pip install pandas PyPDF2 pdfplumber

Usage
-----
python term_definition_extractor.py \
  --input_glob "/path/to/pdfs/*.pdf" \
  --out_csv "./out/definitions.csv" \
  --out_xlsx "./out/definitions.xlsx"

Defaults
--------
- input_glob: "/mnt/data/*.pdf"
- out_csv:    "/mnt/data/definitions.csv"
- out_xlsx:   "/mnt/data/definitions.xlsx"

Notes
-----
- The extractor will try `pdfplumber` first and fallback to `PyPDF2`.
- If some PDFs are scanned images (no OCR), text extraction may be empty.
- You may tweak PATTERNS/CONF_BOOSTERS/DEF_SECTION_HINTS below for better recall.
"""

import os
import re
import glob
import argparse
from dataclasses import dataclass, asdict
from typing import List, Tuple
import pandas as pd

# ---------------------- Configuration ----------------------

PATTERNS = [
    # EN explicit definitions
    r"(?:^|\n)[“\"']?([A-Z][A-Za-z0-9 \-_/&()]{1,120}?)[”\"']?\s+(?:means|is defined as|refers to)\s+(.*?)(?:\.\s|;\s|\n|$)",
    # EN colon list style
    r"(?:^|\n)[“\"']?([A-Z][A-Za-z0-9 \-_/&()]{1,120}?)[”\"']?\s*:\s+(.*?)(?:\.\s|;\s|\n|$)",
    # EN bullet/dash
    r"(?:^|\n)[•\-\u2013]\s*[“\"']?([A-Z][A-Za-z0-9 \-_/&()]{1,120}?)[”\"']?\s*[–\-—:]\s+(.*?)(?:\.\s|;\s|\n|$)",
    # PT explicit definitions
    r"(?:^|\n)(?:Entende\-se por|Define\-se por|Refere\-se a)\s+[“\"']?([A-ZÁÂÃÀÇÉÊÍÓÔÕÚÜ][\w \-_/&()]{1,120}?)[”\"']?\s+(.*?)(?:\.\s|;\s|\n|$)",
    r"(?:^|\n)[“\"']?([A-ZÁÂÃÀÇÉÊÍÓÔÕÚÜ][\w \-_/&()]{1,120}?)[”\"']?\s+(?:significa|é definido como|consiste em)\s+(.*?)(?:\.\s|;\s|\n|$)",
    # EN compact "Term — definition" (em/en dash or hyphen)
    r"(?:^|\n)[“\"']?([A-Z][A-Za-z0-9 \-_/&()]{1,120}?)[”\"']?\s*[—–-]\s+(.*?)(?:\.\s|;\s|\n|$)",
]

DEF_SECTION_HINTS = [
    r"\bDefinitions?\b", r"\bKey Terms?\b", r"\bGlossary\b",
    r"\bDefiniç(?:ão|ões)\b", r"\bTermos\s+chave\b", r"\bGlossário\b"
]

CONF_BOOSTERS = [
    "means","is defined as","refers to",
    "significa","é definido como","Entende-se por",
    "definition","glossary","definição","glossário",
    "for the purposes of this","Article 4","in this Regulation"
]

# Penalize generic catch-alls a bit
GENERIC_PENALTY = {"user","children","child","service","services","platform","content"}

# ---------------------- PDF text extraction ----------------------

def load_pdf_text(path: str) -> List[Tuple[int, str]]:
    """
    Returns [(page_number, text)], trying pdfplumber first, then PyPDF2.
    """
    pages: List[Tuple[int, str]] = []

    # Try pdfplumber (more accurate for layout)
    try:
        import pdfplumber  # type: ignore
        with pdfplumber.open(path) as pdf:
            for i, p in enumerate(pdf.pages, start=1):
                try:
                    txt = p.extract_text() or ""
                except Exception:
                    txt = ""
                pages.append((i, txt))
        if pages:
            return pages
    except Exception:
        pass

    # Fallback: PyPDF2
    try:
        import PyPDF2  # type: ignore
        with open(path, "rb") as f:
            reader = PyPDF2.PdfReader(f)
            for i, page in enumerate(reader.pages, start=1):
                try:
                    txt = page.extract_text() or ""
                except Exception:
                    txt = ""
                pages.append((i, txt))
    except Exception:
        return []

    return pages

# ---------------------- Extraction logic ----------------------

@dataclass
class Row:
    source_file: str
    page: int
    term: str
    definition: str
    evidence: str
    pattern_id: int
    confidence: float
    in_def_section: bool

def norm_ws(s: str) -> str:
    return re.sub(r"\s+", " ", s or "").strip()

def clean_term(t: str) -> str:
    t = norm_ws(t).strip("”\"' .;:—–-()")
    return t[:200]

def in_def_section(text: str) -> bool:
    return any(re.search(h, text, flags=re.IGNORECASE) for h in DEF_SECTION_HINTS)

def score(term: str, definition: str, ctx: str, flag: bool) -> float:
    sc = 0.45
    if 1 <= len(term.split()) <= 6:
        sc += 0.12
    if 20 <= len(definition) <= 500:
        sc += 0.18
    hits = sum(1 for w in CONF_BOOSTERS if w.lower() in ctx.lower())
    sc += min(0.18, 0.04 * hits)
    if flag:
        sc += 0.07
    if term.lower() in GENERIC_PENALTY:
        sc -= 0.08
    return max(0.0, min(1.0, sc))

def extract_from_text(text: str, fname: str, page_no: int) -> List[Row]:
    res: List[Row] = []
    flag = in_def_section(text)
    # mitigate hyphenation and join lines
    text = re.sub(r"-\n", "", text)
    text = re.sub(r"\n", " ", text)

    for pid, pat in enumerate(PATTERNS, start=1):
        for m in re.finditer(pat, text, flags=re.IGNORECASE | re.MULTILINE | re.DOTALL):
            term = clean_term(m.group(1))
            definition = norm_ws(m.group(2))
            if len(term) < 2 or len(definition) < 8:
                continue
            if re.match(r"^\d+(\.\d+)*$", term):
                continue  # avoid section numbers like "3.1"
            ev_start = max(0, m.start() - 120)
            ev_end = min(len(text), m.end() + 120)
            ev = norm_ws(text[ev_start:ev_end])
            conf = score(term, definition, ev, flag)
            res.append(Row(os.path.basename(fname), page_no, term, definition, ev[:600], pid, conf, flag))
    return res

def dedupe(rows: List[Row]) -> List[Row]:
    """
    De-duplicate by (term.lower, definition[:90].lower). Keep highest-confidence first.
    """
    out: List[Row] = []
    seen = set()
    rows_sorted = sorted(rows, key=lambda r: (-r.confidence, len(r.term), r.term.lower()))
    for r in rows_sorted:
        key = (r.term.lower(), r.definition[:90].lower())
        if key in seen:
            continue
        seen.add(key)
        out.append(r)
    return out

# ---------------------- Main pipeline ----------------------

def run(input_glob: str, out_csv: str, out_xlsx: str = None) -> pd.DataFrame:
    pdfs = sorted(glob.glob(input_glob))
    all_rows: List[Row] = []

    for pdf in pdfs:
        pages = load_pdf_text(pdf)
        for (pno, txt) in pages:
            if not txt or txt.isspace():
                continue
            all_rows.extend(extract_from_text(txt, pdf, pno))

    all_rows = dedupe(all_rows)
    df = pd.DataFrame([asdict(r) for r in all_rows])
    if not df.empty:
        df["confidence"] = df["confidence"].round(3)
        df = df.sort_values(by=["confidence", "term"], ascending=[False, True])

    # Ensure output dir
    os.makedirs(os.path.dirname(os.path.abspath(out_csv)), exist_ok=True)
    df.to_csv(out_csv, index=False, encoding="utf-8")

    if out_xlsx:
        try:
            df.to_excel(out_xlsx, index=False)
        except Exception:
            pass

    return df

# ---------------------- CLI ----------------------

def parse_args():
    parser = argparse.ArgumentParser(description="Extract term-definition pairs from PDFs.")
    parser.add_argument("--input_glob", type=str, default="/mnt/data/*.pdf",
                        help="Glob for PDFs, e.g., '/mnt/data/*.pdf'")
    parser.add_argument("--out_csv", type=str, default="/mnt/data/definitions.csv",
                        help="Path to save CSV output")
    parser.add_argument("--out_xlsx", type=str, default="/mnt/data/definitions.xlsx",
                        help="Path to save XLSX output (optional)")
    return parser.parse_args()

if __name__ == "__main__":
    args = parse_args()
    df = run(args.input_glob, args.out_csv, args.out_xlsx)
    print(f"[OK] PDFs matched: {len(sorted(glob.glob(args.input_glob)))}")
    print(f"[OK] Rows extracted: {len(df)}")
    print(f"[OK] CSV saved to: {args.out_csv}")
    if args.out_xlsx:
        print(f"[OK] XLSX saved to: {args.out_xlsx}")
