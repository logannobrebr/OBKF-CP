#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Stage 3 (Conceptualization) pipeline
------------------------------------
Reads a spreadsheet of terms/definitions and produces multi-sheet Excel artifacts:
- Concepts
- Hierarchy (parent candidates)
- VerbInventory, VerbsPerTerm
- RelationCandidates
- ObjectProperties_Seed
- DataProperties

Dependencies: pandas (pip install pandas openpyxl xlsxwriter)
Usage:
    python stage3_conceptualization_pipeline.py \
        --input "ontology_terms,definitions, sources.xlsx" \
        --sheet "Sheet3" \
        --output "stage3_conceptualization_artifacts.xlsx"

If your sheet name differs, pass it via --sheet.
"""

import argparse
import re
from collections import Counter
from typing import Optional, List, Tuple

import pandas as pd

RELATION_VERBS = sorted(set([
    "host","share","upload","download","stream","moderate","remove","detect","classify","flag","report",
    "block","ban","verify","age-verify","age-gate","restrict",
    "groom","exploit","abuse","harm","threaten","coerce","harass","solicit","contact","expose","target","surveil",
    "impersonate","manipulate","blackmail","extort",
    "comply","violate","enforce","investigate","prosecute","regulate",
    "protect","safeguard","educate","train","inform","support",
    "include","contain","compose","aggregate",
    "trigger","cause","lead","result"
]))

VERB_TO_RELATION = {
    "host": ["hosts"],
    "share": ["shares"],
    "upload": ["uploads"],
    "download": ["downloads"],
    "stream": ["streams"],
    "moderate": ["moderates"],
    "remove": ["removes"],
    "detect": ["detects"],
    "classify": ["classifies"],
    "flag": ["flags"],
    "report": ["reports","is_reported_by"],
    "block": ["blocks","is_blocked_by"],
    "ban": ["bans","is_banned_by"],
    "verify": ["verifies"],
    "age-verify": ["ageVerifies"],
    "age-gate": ["ageGates"],
    "restrict": ["restricts"],
    "groom": ["grooms"],
    "exploit": ["exploits"],
    "abuse": ["abuses"],
    "harm": ["harms"],
    "threaten": ["threatens"],
    "coerce": ["coerces"],
    "harass": ["harasses"],
    "solicit": ["solicits"],
    "contact": ["contacts","is_contacted_by"],
    "expose": ["exposes"],
    "target": ["targets","is_targeted_by"],
    "surveil": ["surveils"],
    "impersonate": ["impersonates"],
    "manipulate": ["manipulates"],
    "blackmail": ["blackmails"],
    "extort": ["extorts"],
    "comply": ["compliesWith"],
    "violate": ["violates"],
    "enforce": ["enforces"],
    "investigate": ["investigates"],
    "prosecute": ["prosecutes"],
    "regulate": ["regulates","is_regulated_by"],
    "protect": ["protects"],
    "safeguard": ["safeguards"],
    "educate": ["educates"],
    "train": ["trains"],
    "inform": ["informs"],
    "support": ["supports"],
    "include": ["includes","is_included_in"],
    "contain": ["contains","is_contained_in"],
    "compose": ["composes","is_composed_of"],
    "aggregate": ["aggregates","is_aggregated_by"],
    "trigger": ["triggers","is_triggered_by"],
    "cause": ["causes","is_caused_by"],
    "lead": ["leadsTo","is_led_from"],
    "result": ["resultsIn","is_result_of"],
}

IS_A_PATTERNS = [
    r"\\bis a(n)?\\b",
    r"\\btype of\\b",
    r"\\bkind of\\b",
    r"\\bform of\\b",
    r"\\bsubset of\\b",
    r"\\bcategory of\\b",
]

def read_terms_xlsx(path: str, sheet_name: str) -> pd.DataFrame:
    df = pd.read_excel(path, sheet_name=sheet_name)
    colmap = {
        "term": "Preferred Term",
        "alt_terms": "Alternative Terms",
        "definition": "Definition" if "Definition" in df.columns else "Definition and Source",
        "definition_source": "Definition and Source" if "Definition and Source" in df.columns else "",
        "definition_source_link": "Link Document Source" if "Link Document Source" in df.columns else "",
        "example": "Example" if "Example" in df.columns else "Example and Source",
        "example_source": "Example and Source" if "Example and Source" in df.columns else "",
        "example_source_link": "Link Example Source" if "Link Example Source" in df.columns else "",
    }
    out = pd.DataFrame({
        "term": df.get(colmap["term"], "").astype(str).str.strip(),
        "alt_terms": df.get(colmap["alt_terms"], "").astype(str).str.strip(),
        "definition": df.get(colmap["definition"], "").astype(str).str.strip(),
        "definition_source": df.get(colmap["definition_source"], "").astype(str).str.strip(),
        "definition_source_link": df.get(colmap["definition_source_link"], "").astype(str).str.strip(),
        "example": df.get(colmap["example"], "").astype(str).str.strip(),
        "example_source": df.get(colmap["example_source"], "").astype(str).str.strip(),
        "example_source_link": df.get(colmap["example_source_link"], "").astype(str).str.strip(),
    })
    out = out[out["term"].str.len() > 0].reset_index(drop=True)
    return out

def find_parent_candidate(defn: str) -> str:
    s = re.sub(r"\\s+"," ", str(defn).strip())
    for pat in IS_A_PATTERNS:
        m = re.search(pat, s, flags=re.IGNORECASE)
        if m:
            start = m.end()
            window = s[start:start+80]
            stop = re.search(r"\\b(that|which|who|where|when|,|\\.|;| and )\\b", window, flags=re.IGNORECASE)
            if stop: window = window[:stop.start()]
            cand = re.sub(r"^(a|an|the)\\s+", "", window.strip(), flags=re.IGNORECASE)
            tokens = cand.split(); cand = " ".join(tokens[:4])
            if 2 <= len(cand) <= 60: return cand
    return ""

def extract_verbs(text: str):
    low = str(text).lower()
    found = []
    for v in RELATION_VERBS:
        if re.search(r"\\b"+re.escape(v)+r"\\b", low):
            found.append(v)
    return found

def guess_data_properties(defn: str, example: str):
    hay = f"{defn}. {example}".lower()
    hints = [
        ("age", "xsd:integer"), ("date", "xsd:date"), ("time", "xsd:time"),
        ("timestamp", "xsd:dateTime"), ("count", "xsd:integer"), ("number", "xsd:integer"),
        ("url", "xsd:anyURI"), ("hash", "xsd:string"), ("id", "xsd:string"),
        ("identifier", "xsd:string"), ("email", "xsd:string"), ("phone", "xsd:string"),
        ("country", "xsd:string"), ("language", "xsd:string"),
        ("risk score", "xsd:decimal"), ("score", "xsd:decimal"),
        ("status", "xsd:string"), ("name", "xsd:string"), ("title", "xsd:string"),
        ("description", "xsd:string"), ("severity", "xsd:string"),
    ]
    out = []; seen=set()
    for kw, dt in hints:
        if kw in hay:
            prop = kw.replace(" ", "")
            if (prop, dt) not in seen:
                out.append((prop, dt)); seen.add((prop, dt))
    return out

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", required=True, help="Path to input Excel (terms/definitions)")
    ap.add_argument("--sheet", default="Sheet3", help="Worksheet name (default: Sheet3)")
    ap.add_argument("--output", default="stage3_conceptualization_artifacts.xlsx", help="Output Excel workbook")
    args = ap.parse_args()

    df = read_terms_xlsx(args.input, sheet_name=args.sheet)

    concept_rows = []
    hierarchy_rows = []
    verb_rows = []
    rel_rows = []
    data_prop_rows = []

    for _, r in df.iterrows():
        term = r["term"]
        definition = r["definition"]
        example = r["example"]
        source = r["definition_source_link"] or r["definition_source"]
        ex_source = r["example_source_link"] or r["example_source"]

        parent = find_parent_candidate(definition) or ""
        if parent:
            hierarchy_rows.append({
                "ParentCandidate": parent,
                "Child": term,
                "Justification": "Pattern-based extraction from definition (is-a/type-of)."
            })

        verbs = extract_verbs(f"{definition} {example}")
        for v in verbs:
            verb_rows.append({"Term": term, "Verb": v})
        rels = set()
        for v in verbs:
            rels.update(VERB_TO_RELATION.get(v, []))
        for rel in sorted(rels):
            rel_rows.append({
                "Subject": term, "CandidateRelation": rel, "Object": "",
                "Rationale": "Derived from verbs in definition/example."
            })

        for prop, dtype in guess_data_properties(definition or "", example or ""):
            data_prop_rows.append({
                "Property": prop, "Domain": term, "Datatype": dtype,
                "Definition": f"Data attribute of {term} inferred heuristically.", "Example": ""
            })

        concept_rows.append({
            "PreferredLabel": term, "AltLabels": r["alt_terms"],
            "Definition": definition, "Source": source,
            "UsageExample": example, "ExampleSource": ex_source, "Notes": ""
        })

    verb_counts = Counter([x["Verb"] for x in verb_rows])
    verb_inventory = [{"Verb": v, "Frequency": c} for v, c in verb_counts.most_common()]

    # Seed object properties (to be reconciled with RO/BFO in Stage 4)
    obj_seed = [
        {"Property":"hasPart","InverseOrNote":"part_of inverse","Definition":"BFO/RO structural relation placeholder"},
        {"Property":"partOf","InverseOrNote":"inverse of hasPart","Definition":"BFO/RO structural relation placeholder"},
        {"Property":"locatedIn","InverseOrNote":"spatial containment","Definition":"BFO/RO spatial placeholder"},
        {"Property":"participatesIn","InverseOrNote":"process participation","Definition":"BFO/RO participation placeholder"},
        {"Property":"hasParticipant","InverseOrNote":"inverse of participatesIn","Definition":"BFO/RO participation placeholder"},
    ]

    with pd.ExcelWriter(args.output, engine="xlsxwriter") as writer:
        pd.DataFrame(concept_rows).to_excel(writer, index=False, sheet_name="Concepts")
        pd.DataFrame(hierarchy_rows).to_excel(writer, index=False, sheet_name="Hierarchy")
        pd.DataFrame(verb_inventory).to_excel(writer, index=False, sheet_name="VerbInventory")
        pd.DataFrame(verb_rows).to_excel(writer, index=False, sheet_name="VerbsPerTerm")
        pd.DataFrame(rel_rows).to_excel(writer, index=False, sheet_name="RelationCandidates")
        pd.DataFrame(obj_seed).to_excel(writer, index=False, sheet_name="ObjectProperties_Seed")
        pd.DataFrame(data_prop_rows).to_excel(writer, index=False, sheet_name="DataProperties")

if __name__ == "__main__":
    main()
