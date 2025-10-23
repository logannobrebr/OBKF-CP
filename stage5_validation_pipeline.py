#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Stage 5 Validation Pipeline
- Reads Stage 3 & 4 artifacts
- Produces a validation report, SHACL shapes, and issue diagram
Dependencies: pandas, matplotlib
"""

import os, re, datetime
from collections import defaultdict, Counter, deque
import pandas as pd
import matplotlib.pyplot as plt

def main(stage3_xlsx="stage3_conceptualization_artifacts.xlsx",
         stage4_xlsx="stage4_alignment_artifacts_official.xlsx",
         report_xlsx="stage5_validation_report.xlsx",
         shacl_ttl="stage5_shacl_shapes.ttl",
         sparql_rq="stage5_sparql_tests.rq",
         svg_issues="uml_class_diagram_issues.svg"):
    concepts = pd.read_excel(stage3_xlsx, sheet_name="Concepts")
    hier = pd.read_excel(stage3_xlsx, sheet_name="Hierarchy")
    data_props = pd.read_excel(stage3_xlsx, sheet_name="DataProperties")
    class_align = pd.read_excel(stage4_xlsx, sheet_name="ClassAlignment")
    rel_align = pd.read_excel(stage4_xlsx, sheet_name="RelationAlignment")
    data_props_ref = pd.read_excel(stage4_xlsx, sheet_name="DataProperties_Refined")
    domain_range = pd.read_excel(stage4_xlsx, sheet_name="DomainRange_Proposals")

    # Missing info
    missing_def = concepts[concepts["Definition"].astype(str).str.strip().eq("")]
    missing_src = concepts[concepts["DefinitionSource"].astype(str).str.strip().eq("")]

    # Hierarchy graph
    edges = [(str(a), str(b)) for a,b in zip(hier["ParentCandidate"], hier["Child"]) if str(a) and str(b)]
    parents = set(a for a,b in edges)
    children = set(b for a,b in edges)
    roots = sorted(list(parents - children))
    orphans = [c for c in class_align["ClassLabel"] if c not in parents and c not in children]

    adj = defaultdict(list)
    for a,b in edges: adj[a].append(b)
    def find_cycles(adj):
        color = {}; cycles = []
        def dfs(u, stack):
            color[u] = "gray"; stack.append(u)
            for v in adj.get(u, []):
                if color.get(v) == "gray":
                    if v in stack:
                        i = stack.index(v)
                        cycles.append(stack[i:] + [v])
                elif color.get(v) != "black":
                    dfs(v, stack)
            stack.pop(); color[u] = "black"
        for node in list(set(list(adj.keys()) + [x for vals in adj.values() for x in vals])):
            if color.get(node) is None:
                dfs(node, [])
        return cycles
    cycles = find_cycles(adj)

    bfo_by_class = dict(zip(class_align["ClassLabel"], class_align["ProposedBFOType"]))
    bfo_distribution = pd.DataFrame(class_align["ProposedBFOType"].value_counts()).reset_index()
    bfo_distribution.columns = ["ProposedBFOType", "Count"]

    suspicious_edges = []
    for p,c in edges:
        pt = bfo_by_class.get(p, ""); ct = bfo_by_class.get(c, "")
        if "Process" in pt and "Object" in ct:
            suspicious_edges.append({"Parent": p, "ParentType": pt, "Child": c, "ChildType": ct,
                                     "Note": "Process → Object taxonomic edge; review."})
    suspicious_edges_df = pd.DataFrame(suspicious_edges)

    # Write report
    with pd.ExcelWriter(report_xlsx, engine="xlsxwriter") as w:
        pd.DataFrame([{"GeneratedAt": datetime.datetime.now().isoformat(timespec="seconds")}]).to_excel(w, index=False, sheet_name="Metadata")
        missing_def.to_excel(w, index=False, sheet_name="Issues_MissingDefinitions")
        missing_src.to_excel(w, index=False, sheet_name="Issues_MissingSources")
        pd.DataFrame({"RootCandidates": roots}).to_excel(w, index=False, sheet_name="Taxonomy_Roots")
        pd.DataFrame({"Orphans": orphans}).to_excel(w, index=False, sheet_name="Taxonomy_Orphans")
        pd.DataFrame({"Cycles": [ " > ".join(cyc) for cyc in cycles ]}).to_excel(w, index=False, sheet_name="Taxonomy_Cycles")
        bfo_distribution.to_excel(w, index=False, sheet_name="BFO_Distribution")
        suspicious_edges_df.to_excel(w, index=False, sheet_name="BFO_SuspiciousEdges")

    # Minimal SHACL (class label & datatypes)
    BASE = "http://w3id.org/child-protection-bfo#"
    def iriize(label: str) -> str:
        s = re.sub(r"[^A-Za-z0-9]+", " ", str(label)).title().replace(" ", "")
        return s if s else "Unnamed"
    ttl = []
    ttl.append("@prefix sh: <http://www.w3.org/ns/shacl#> .")
    ttl.append("@prefix xsd: <http://www.w3.org/2001/XMLSchema#> .")
    ttl.append(f"@prefix cp: <{BASE}> .")
    ttl.append("@prefix rdfs: <http://www.w3.org/2000/01/rdf-schema#> .")
    ttl.append("")
    for _, row in class_align.iterrows():
        c = row["ClassLabel"]; cname = iriize(c)
        ttl.append(f"cp:{cname}Shape a sh:NodeShape ;")
        ttl.append(f"  sh:targetClass cp:{cname} ;")
        ttl.append(f"  sh:property [ sh:path rdfs:label ; sh:minCount 1 ; sh:message \"Label is required.\"@en ] .")
        ttl.append("")
    for _, row in data_props_ref.iterrows():
        prop = str(row["Property"]).strip(); dt = str(row["Datatype"]).strip()
        if not prop or not dt: continue
        ttl.append(f"cp:{iriize(prop)}Shape a sh:PropertyShape ;")
        ttl.append(f"  sh:path cp:{iriize(prop)} ;")
        ttl.append(f"  sh:datatype {dt} ;")
        ttl.append(f"  sh:message \"Datatype must be {dt}\"@en .")
        ttl.append("")
    with open(shacl_ttl, "w", encoding="utf-8") as f:
        f.write("\n".join(ttl))

    # Issue diagram
    layered=[]; visited=set(); current=roots[:]
    while current:
        layered.append(current); visited.update(current)
        nxt=[]
        for node in current:
            for ch in adj.get(node, []):
                if ch not in visited and ch not in nxt: nxt.append(ch)
        current=nxt
    if orphans: layered.append(orphans)
    pos={}
    for xi, layer in enumerate(layered):
        for yi, n in enumerate(layer):
            pos[n]=(xi, -yi*1.4)
    plt.figure(figsize=(max(14, 3*len(layered)), 12)); ax=plt.gca()
    for n,(x,y) in pos.items():
        ax.add_patch(plt.Rectangle((x-0.6, y-0.35), 1.2, 0.7, fill=False))
        label=(n[:28]+"…") if len(n)>30 else n
        plt.text(x,y,label,ha='center',va='center',fontsize=9)
    for r in roots:
        if r in pos: x,y=pos[r]; plt.scatter([x],[y],s=40)
    for o in orphans:
        if o in pos: x,y=pos[o]; plt.scatter([x],[y],s=40)
    for a,b in edges:
        if a in pos and b in pos:
            x1,y1=pos[a]; x2,y2=pos[b]
            plt.plot([x1+0.6,x2-0.6],[y1,y2],linewidth=1)
    plt.title("Hierarchy issues (roots & orphans highlighted)")
    plt.axis('off'); plt.tight_layout(); plt.savefig(svg_issues, format="svg"); plt.close()

if __name__ == "__main__":
    main()
