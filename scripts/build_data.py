#!/usr/bin/env python3
"""
Survey the RCSB PDB for "multi-temperature" structural datasets.

A multi-temperature set is a group of related PDB entries whose samples were at two or
more distinct temperatures between -20 degC and 121 degC, spanning at least MIN_SPAN_K.
Two methods are surveyed separately:

  xray  - crystallography (X-ray, neutron, electron diffraction): diffrn.ambient_temp,
          the temperature during data collection
  em    - cryo-EM: em_vitrification.chamber_temperature, the sample temperature in the
          plunge-freezer chamber just before vitrification

Grouping levels (see XRAY_LEVELS / EM_LEVELS):
  uniprot  - same UniProt accession(s); mutants and constructs grouped together
  protein  - same protein: no internal sequence differences, any paper   <- default view
  paper    - same UniProt accession(s) AND same primary citation (DOI)
  form     - same protein AND same crystal form (crystallography only)
  ligand   - same protein (and crystal form, for crystallography) AND same bound ligands

Outputs (written to ../docs):
  data.js               - window.PDB_DATA = {...} consumed by index.html
  multitemp_pdb.xlsx    - spreadsheet of sets, members and statistics

Usage:  python build_data.py            (needs: requests, openpyxl)
        PDB_CACHE=cache_prefix python build_data.py   reuses fetched metadata between runs
"""
import datetime as dt
import hashlib
import json
import os
import re
import sys
import time
from collections import Counter, defaultdict

import requests
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------- parameters
# Depositors record whole Kelvin, so -20 degC appears as 253 K (not 253.15): use 253.0.
T_MIN_K = 253.0           # -20 degC
T_MAX_K = 394.15          # 121 degC
MIN_SPAN_K = 5.0          # a set needs max(T) - min(T) >= this
SPAN_SWEEP = [1, 5, 10, 20, 30, 50]   # sensitivity of set counts to MIN_SPAN_K
CELL_TOL = 0.03           # 3% per cell edge for "same crystal form"
TERMINAL_SLACK = 25       # residues at each end of an alignment allowed to differ (tags, linkers)
MIN_OVERLAP = 0.8         # aligned region must cover 80% of the shorter sequence
SEED = 20                 # anchor length used to align two sequences
# "Standard" temperatures: a set whose temperatures all fall in these bands is routine practice, not a designed
# temperature series. Crystallography: room temperature. Cryo-EM: cold-room chamber (~4 degC) or room temperature.
RT_BAND = (291, 301)      # 18-28 degC
COLD_BAND = (275, 281)    # 2-8 degC
STANDARD_BANDS = {"xray": [RT_BAND], "em": [COLD_BAND, RT_BAND]}
EM_DEGC_BELOW = 60        # cryo-EM chamber temperatures below this were entered in degC: add 273.15
BATCH = 200

# (key, set-ID prefix, short label, definition)
LEVEL_UNIPROT = ("uniprot", "U", "Same UniProt (incl. mutants)",
                 "Same UniProt accession(s), so point mutants and different constructs of one protein are grouped; any paper.")
LEVEL_PAPER = ("paper", "R", "Same paper",
               "Same UniProt accession(s) and same primary citation (DOI, else citation title).")
XRAY_LEVELS = [
    LEVEL_UNIPROT,
    ("protein", "P", "Same protein",
     "Same sequence(s) with no internal mutations; terminal tags/truncations allowed; any paper, any crystal form."),
    LEVEL_PAPER,
    ("form", "F", "Same protein + crystal form",
     f"Same protein and same space group, unit-cell edges within {CELL_TOL * 100:g}%."),
    ("ligand", "L", "Same protein + form + ligands",
     "Same protein and crystal form, and the same set of bound ligands (crystallisation additives ignored)."),
]
EM_LEVELS = [
    LEVEL_UNIPROT,
    ("protein", "P", "Same protein",
     "Same sequence(s) with no internal mutations; terminal tags/truncations allowed; any paper."),
    LEVEL_PAPER,
    ("ligand", "L", "Same protein + ligands",
     "Same protein and the same set of bound ligands (buffer components, detergents and lipids ignored)."),
]
DEFAULT_LEVEL = "protein"

# Chemical components treated as buffer/cryo/detergent additives, not "special" ligands.
ADDITIVES = {
    # water, simple ions
    "HOH", "DOD", "NA", "K", "LI", "CS", "RB", "CL", "BR", "IOD", "F", "NH4", "MG", "CA",
    "SO4", "PO4", "PI", "NO3", "SCN", "CO3",
    # buffers and salts
    "ACT", "ACY", "FMT", "CIT", "FLC", "TRS", "EPE", "MES", "MPO", "BTB", "B3P", "CAC", "IMD",
    "TAR", "TLA", "MLI", "MLA", "BCT", "AZI",
    # cryoprotectants, precipitants, solvents
    "GOL", "EDO", "PEG", "PGE", "PG4", "PG5", "PG6", "1PE", "P6G", "2PE", "12P", "15P", "PE4", "PE5",
    "PE8", "P33", "PG0", "7PE", "XPE", "PEU", "MPD", "MRD", "DMS", "IPA", "EOH", "MOH", "BU3", "PGO",
    "PGR", "1BO", "ETF", "TBU", "DIO", "ACN",
    # detergents, reductants, unknowns
    "BOG", "LDA", "C8E", "LMT", "HTG", "SDS", "BME", "DTT", "TCE", "UNX", "UNL",
    "LMN", "Y01", "AJP", "DDQ", "LMU", "UMQ", "DMU", "J40",
    # lipid / acyl-chain fragments commonly modelled in membrane proteins
    "POV", "PCW", "PEE", "3PE", "LBN", "PTY", "CPL", "D10", "D12", "OCT", "HEX", "DD9", "R16", "PLM",
    "MYS", "PEF", "PGW", "LHG", "CDL", "6PL", "P5S", "9PE",
}

SEARCH_URL = "https://search.rcsb.org/rcsbsearch/v2/query"
GRAPHQL_URL = "https://data.rcsb.org/graphql"
HERE = os.path.dirname(os.path.abspath(__file__))
OUT_DIR = os.path.join(HERE, "..", "docs")

DIFFRACTION_METHODS = ["X-RAY DIFFRACTION", "NEUTRON DIFFRACTION", "ELECTRON CRYSTALLOGRAPHY",
                       "FIBER DIFFRACTION", "POWDER DIFFRACTION"]

session = requests.Session()


def post(url, payload, tries=5):
    for i in range(tries):
        try:
            r = session.post(url, json=payload, timeout=120)
            if r.status_code == 204:
                return {}
            r.raise_for_status()
            return r.json()
        except Exception as e:  # network hiccups / rate limits
            if i == tries - 1:
                raise
            print(f"  retry {i + 1} after error: {e}", file=sys.stderr)
            time.sleep(3 * (i + 1))


# ---------------------------------------------------------------- search API
def terminal(attribute, operator, value=None):
    p = {"attribute": attribute, "operator": operator}
    if value is not None:
        p["value"] = value
    return {"type": "terminal", "service": "text", "parameters": p}


Q_ALL = terminal("rcsb_entry_info.structure_determination_methodology", "exact_match", "experimental")
Q_DIFFRACTION = terminal("exptl.method", "in", DIFFRACTION_METHODS)
Q_HAS_TEMP = terminal("diffrn.ambient_temp", "exists")
Q_IN_RANGE = terminal("diffrn.ambient_temp", "range",
                      {"from": T_MIN_K, "to": T_MAX_K, "include_lower": True, "include_upper": True})
Q_EM = terminal("exptl.method", "exact_match", "ELECTRON MICROSCOPY")
Q_EM_TEMP = terminal("em_vitrification.chamber_temperature", "exists")


def count_and_facets(query, facets=None):
    opts = {"paginate": {"start": 0, "rows": 0}, "results_content_type": ["experimental"]}
    if facets:
        opts["facets"] = facets
    d = post(SEARCH_URL, {"query": query, "return_type": "entry", "request_options": opts})
    return d.get("total_count", 0), d.get("facets", [])


def per_year(query):
    _, f = count_and_facets(query, [{
        "name": "yr", "aggregation_type": "date_histogram",
        "attribute": "rcsb_accession_info.initial_release_date",
        "interval": "year", "min_interval_population": 1}])
    return {int(b["label"][:4]): b["population"] for b in f[0]["buckets"]} if f else {}


def xray_histogram():
    _, f = count_and_facets(Q_HAS_TEMP, [{
        "name": "t", "aggregation_type": "histogram", "attribute": "diffrn.ambient_temp",
        "interval": 10, "min_interval_population": 1}])
    counts = [(float(b["label"]), b["population"]) for b in f[0]["buckets"]]
    return {"bin": 10, "start": 0, "end": 440, "counts": [c for c in counts if c[0] < 440]}


def all_ids(query):
    d = post(SEARCH_URL, {"query": query, "return_type": "entry",
                          "request_options": {"return_all_hits": True,
                                              "results_content_type": ["experimental"]}})
    return [x["identifier"] for x in d.get("result_set", [])]


# ---------------------------------------------------------------- data API
GQL = """
query($ids:[String!]!){ entries(entry_ids:$ids){
  rcsb_id
  struct{ title }
  exptl{ method }
  diffrn{ id ambient_temp }
  diffrn_source{ source type }
  em_vitrification{ chamber_temperature }
  em_experiment{ reconstruction_method }
  rcsb_accession_info{ initial_release_date deposit_date }
  rcsb_entry_info{ resolution_combined }
  symmetry{ space_group_name_H_M }
  cell{ length_a length_b length_c angle_alpha angle_beta angle_gamma }
  audit_author{ name }
  rcsb_primary_citation{ title journal_abbrev year pdbx_database_id_DOI pdbx_database_id_PubMed rcsb_authors }
  polymer_entities{
    entity_poly{ rcsb_entity_polymer_type pdbx_seq_one_letter_code_can }
    rcsb_polymer_entity{ pdbx_description }
    rcsb_polymer_entity_container_identifiers{ uniprot_ids }
    rcsb_entity_source_organism{ scientific_name }
  }
  nonpolymer_entities{ pdbx_entity_nonpoly{ comp_id name } }
}}"""


def fetch_entries(ids, tag):
    prefix = os.environ.get("PDB_CACHE")
    cache = f"{prefix}.{tag}.json" if prefix else None
    if cache and os.path.exists(cache):
        with open(cache) as f:
            cached = json.load(f)
        if set(e["rcsb_id"] for e in cached) >= set(ids):
            print(f"  using cached {tag} metadata", file=sys.stderr)
            want = set(ids)
            return [e for e in cached if e["rcsb_id"] in want]
    out = []
    for i in range(0, len(ids), BATCH):
        chunk = ids[i:i + BATCH]
        d = post(GRAPHQL_URL, {"query": GQL, "variables": {"ids": chunk}})
        out.extend(e for e in (d.get("data") or {}).get("entries") or [] if e)
        print(f"  fetched {tag} {min(i + BATCH, len(ids))}/{len(ids)}", file=sys.stderr)
    if cache:
        with open(cache, "w") as f:
            json.dump(out, f)
    return out


def xray_temps(e):
    return [d["ambient_temp"] for d in (e.get("diffrn") or []) if d.get("ambient_temp") is not None], ""


def em_temps(e):
    """Chamber temperatures in K. Values below EM_DEGC_BELOW were entered in degC; other implausible values dropped."""
    temps, notes = [], set()
    for v in e.get("em_vitrification") or []:
        t = v.get("chamber_temperature")
        if t is None:
            continue
        if t < EM_DEGC_BELOW:
            temps.append(t + 273.15)
            notes.add(f"deposited as {t:g}; read as degC")
        elif 250 <= t <= 400:
            temps.append(t)
        else:
            notes.add(f"implausible value {t:g} ignored")
    return temps, "; ".join(sorted(notes))


def norm_entry(e, temps_fn):
    raw_temps, temp_note = temps_fn(e)
    temps = sorted({round(t, 2) for t in raw_temps})
    in_range = [t for t in temps if T_MIN_K <= t <= T_MAX_K]
    cit = e.get("rcsb_primary_citation") or {}
    ents = e.get("polymer_entities") or []
    uniprots, seq_hashes, unmapped, names, orgs, ptypes = set(), set(), set(), [], set(), set()
    for pe in ents:
        ep = pe.get("entity_poly") or {}
        ptypes.add(ep.get("rcsb_entity_polymer_type") or "")
        ids = (pe.get("rcsb_polymer_entity_container_identifiers") or {}).get("uniprot_ids") or []
        seq = ep.get("pdbx_seq_one_letter_code_can") or ""
        h = hashlib.sha1(seq.encode()).hexdigest()[:12] if seq else ""
        if h:
            seq_hashes.add(h)
        if ids:
            uniprots.update(ids)
        elif h:
            unmapped.add(h)
        desc = (pe.get("rcsb_polymer_entity") or {}).get("pdbx_description")
        if desc and desc not in names:
            names.append(desc)
        for o in pe.get("rcsb_entity_source_organism") or []:
            if o.get("scientific_name"):
                orgs.add(o["scientific_name"])
    fallback = "entry:" + e["rcsb_id"]
    uniprot_key = ("|".join(sorted(uniprots)) + ("#" + "|".join(sorted(unmapped)) if unmapped else "")) or fallback
    seq_key = "|".join(sorted(seq_hashes)) or fallback
    seqs = sorted((pe.get("entity_poly") or {}).get("pdbx_seq_one_letter_code_can") or "" for pe in ents)
    ligands, ligand_names = set(), {}
    for np in e.get("nonpolymer_entities") or []:
        c = (np.get("pdbx_entity_nonpoly") or {})
        cid = c.get("comp_id")
        if cid and cid not in ADDITIVES:
            ligands.add(cid)
            ligand_names[cid] = c.get("name") or ""
    sym = (e.get("symmetry") or {}).get("space_group_name_H_M") or ""
    cell = e.get("cell") or {}
    res = (e.get("rcsb_entry_info") or {}).get("resolution_combined") or []
    rel = (e.get("rcsb_accession_info") or {}).get("initial_release_date") or ""
    doi = cit.get("pdbx_database_id_DOI") or ""
    authors = [a["name"] for a in (e.get("audit_author") or []) if a.get("name")]
    sources = sorted({s.get("type") or "" for s in (e.get("diffrn_source") or []) if s.get("type")})
    recon = (e.get("em_experiment") or {}).get("reconstruction_method") or ""
    return {
        "id": e["rcsb_id"],
        "title": (e.get("struct") or {}).get("title") or "",
        "method": "; ".join(sorted({x["method"] for x in e.get("exptl") or [] if x.get("method")})),
        "temps_K": temps,
        "temps_in_range_K": in_range,
        "temp_note": temp_note,
        "resolution": res[0] if res else None,
        "release_date": rel[:10],
        "year": int(rel[:4]) if rel else None,
        "space_group": sym,
        "cell": [cell.get(k) for k in ("length_a", "length_b", "length_c")],
        "protein": "; ".join(names[:3]),
        "organism": "; ".join(sorted(orgs)),
        "uniprot": "; ".join(sorted(uniprots)),
        "polymer_types": "; ".join(sorted(t for t in ptypes if t)),
        "uniprot_key": uniprot_key,
        "seq_key": seq_key,
        "seqs": [s for s in seqs if s],
        "ligands": sorted(ligands),
        "ligand_names": "; ".join(f"{k} ({ligand_names[k].title()})" for k in sorted(ligands)),
        "doi": doi,
        "pubmed": cit.get("pdbx_database_id_PubMed") or "",
        "citation_title": cit.get("title") or "",
        "journal": cit.get("journal_abbrev") or "",
        "citation_year": cit.get("year") or "",
        "first_author": (cit.get("rcsb_authors") or authors or [""])[0],
        "deposition_authors": "; ".join(authors),
        "source": "; ".join(sources) or recon.title(),
    }


# ---------------------------------------------------------------- grouping
def citation_key(r):
    if r["doi"]:
        return "doi:" + r["doi"].lower()
    if r["citation_title"] and r["citation_title"].lower() not in ("to be published", ""):
        return "title:" + r["citation_title"].lower().strip()
    return "unpub:" + (r["deposition_authors"].split(";")[0].strip().lower() or r["id"])


def cells_match(a, b):
    if not all(a) or not all(b):
        return False
    return all(abs(x - y) / max(x, y) <= CELL_TOL for x, y in zip(a, b))


def split_by_cell(key, rows):
    """Split rows into crystal forms: same space group, cell edges within tolerance."""
    groups = []
    for r in rows:
        for g in groups:
            if g[0]["space_group"] == r["space_group"] and cells_match(g[0]["cell"], r["cell"]):
                g.append(r)
                break
        else:
            groups.append([r])
    return [(f"{key}##{i}", g) for i, g in enumerate(groups)]


def span(rows):
    ts = [t for r in rows for t in r["temps_in_range_K"]]
    return (max(ts) - min(ts)) if ts else 0.0


def distinct_temps(rows):
    return sorted({round(t) for r in rows for t in r["temps_in_range_K"]})


def same_core(a, b):
    """True if two sequences are identical apart from terminal tags/truncations (no internal mutations)."""
    if a == b:
        return True
    s, l = (a, b) if len(a) <= len(b) else (b, a)
    if len(s) < 2 * SEED + 2 * TERMINAL_SLACK:
        return False
    mid = len(s) // 2
    seed = s[mid - SEED // 2: mid + SEED // 2]
    p = l.find(seed)
    while p != -1:
        off = p - (mid - SEED // 2)
        lo, hi = max(0, -off), min(len(s), len(l) - off)        # overlap range in s coordinates
        if hi - lo >= MIN_OVERLAP * len(s):
            core = range(lo + TERMINAL_SLACK, hi - TERMINAL_SLACK)
            if all(s[i] == l[i + off] for i in core):
                return True
        p = l.find(seed, p + 1)
    return False


def same_protein(r1, r2):
    a, b = r1["seqs"], r2["seqs"]
    if len(a) != len(b) or not a:
        return r1["seq_key"] == r2["seq_key"]
    unused = list(b)
    for x in a:
        m = next((y for y in unused if same_core(x, y)), None)
        if m is None:
            return False
        unused.remove(m)
    return True


def assign_protein_ids(rows):
    """Cluster entries within each UniProt group into 'same protein' (no internal sequence differences)."""
    for key, g in bucket(rows, lambda r: r["uniprot_key"]):
        reps = []
        for r in sorted(g, key=lambda r: (-sum(len(s) for s in r["seqs"]), r["id"])):
            for i, rep in enumerate(reps):
                if same_protein(rep, r):
                    r["protein_id"] = f"{key}::{i}"
                    break
            else:
                r["protein_id"] = f"{key}::{len(reps)}"
                reps.append(r)


def bucket(rows, keyfn):
    d = defaultdict(list)
    for r in rows:
        d[keyfn(r)].append(r)
    return list(d.items())


def build_groups(rows, crystal_forms):
    rows = sorted(rows, key=lambda r: r["id"])   # greedy clustering below must not depend on API order
    assign_protein_ids(rows)
    groups = {
        "uniprot": bucket(rows, lambda r: r["uniprot_key"]),
        "protein": bucket(rows, lambda r: r["protein_id"]),
        "paper": bucket(rows, lambda r: r["uniprot_key"] + "||" + citation_key(r)),
    }
    if crystal_forms:
        groups["form"] = [kg for k, g in bucket(rows, lambda r: r["protein_id"] + "||" + r["space_group"])
                          for kg in split_by_cell(k, g)]
        groups["ligand"] = [kg for k, g in bucket(rows, lambda r: r["protein_id"] + "||" + r["space_group"] + "||" +
                                                  ",".join(r["ligands"]))
                            for kg in split_by_cell(k, g)]
    else:
        groups["ligand"] = bucket(rows, lambda r: r["protein_id"] + "||" + ",".join(r["ligands"]))
    return groups


def multitemp(groups, min_span):
    return [(k, g) for k, g in groups if len(distinct_temps(g)) >= 2 and span(g) >= min_span]


def summarize_set(set_id, level, rows):
    rows = sorted(rows, key=lambda r: (r["temps_in_range_K"][0] if r["temps_in_range_K"] else 0, r["id"]))
    ts = [t for r in rows for t in r["temps_in_range_K"]]
    dois = sorted({r["doi"] for r in rows if r["doi"]})
    years = [r["year"] for r in rows if r["year"]]
    res = [r["resolution"] for r in rows if r["resolution"]]
    authors = []
    for r in rows:
        if r["first_author"] and r["first_author"] not in authors:
            authors.append(r["first_author"])
    return {
        "set_id": set_id, "level": level,
        "protein": rows[0]["protein"], "organism": rows[0]["organism"], "uniprot": rows[0]["uniprot"],
        "n_entries": len(rows),
        "n_temps": len(distinct_temps(rows)),
        "temps_K": distinct_temps(rows),
        "t_min_C": round(min(ts) - 273.15), "t_max_C": round(max(ts) - 273.15),
        "span_K": round(max(ts) - min(ts), 1),
        "best_resolution": min(res) if res else None,
        "first_year": min(years) if years else None,
        "last_year": max(years) if years else None,
        "space_groups": sorted({r["space_group"] for r in rows if r["space_group"]}),
        "ligands": sorted({lig for r in rows for lig in r["ligands"]}),
        "n_sequences": len({r["seq_key"] for r in rows}),
        "n_papers": len({citation_key(r) for r in rows}),
        "dois": dois,
        "citation": rows[0]["citation_title"], "journal": rows[0]["journal"],
        "first_author": authors[0] if authors else "",
        "authors": authors[:6],
        "entries": [r["id"] for r in rows],
    }


# ---------------------------------------------------------------- per-method survey
def standard_only(rows, bands):
    """True if every distinct temperature in the group falls in one of the method's standard bands."""
    return all(any(lo <= t <= hi for lo, hi in bands) for t in distinct_temps(rows))


VIEWS = {"all": lambda s: True, "genuine": lambda s: not s["std_only"]}


def analyse(key, label, levels, rows, base, yearly_base, hist, crystal_forms):
    """Group rows into multi-temperature sets at each level and assemble the method's statistics.

    Every statistic is computed for two views: "all" sets, and "genuine", which drops sets whose
    temperatures all lie in the method's standard bands (routine practice, not a designed series).
    """
    id_prefix = "E" if key == "em" else ""
    level_keys = [l[0] for l in levels]
    rows_by_id = {r["id"]: r for r in rows}
    groups = build_groups(rows, crystal_forms)
    bands = STANDARD_BANDS[key]
    sets_by_level, sweep = {}, {v: {} for v in VIEWS}
    for level, prefix, _, _ in levels:
        mt = multitemp(groups[level], MIN_SPAN_K)
        mt.sort(key=lambda kg: (-len(distinct_temps(kg[1])), -len(kg[1]), kg[1][0]["protein"]))
        sets_by_level[level] = [{**summarize_set(f"{id_prefix}{prefix}{i + 1:04d}", level, g), "std_only": standard_only(g, bands)}
                                for i, (k, g) in enumerate(mt)]
        for v in VIEWS:
            sweep[v][level] = [{"min_span_K": s, "sets": sum(1 for _, g in multitemp(groups[level], s)
                                                             if v == "all" or not standard_only(g, bands))}
                               for s in SPAN_SWEEP]

    views, yearly_views = {}, {}
    for v, keep in VIEWS.items():
        sets_v = {lvl: [s for s in sets_by_level[lvl] if keep(s)] for lvl in level_keys}
        set_of_v = {lvl: {pid for s in sets_v[lvl] for pid in s["entries"]} for lvl in level_keys}
        views[v] = {
            "n_sets": {lvl: len(sets_v[lvl]) for lvl in level_keys},
            "n_entries": {lvl: len(set_of_v[lvl]) for lvl in level_keys},
            "n_proteins": {lvl: len({s["uniprot"] or s["protein"] for s in sets_v[lvl]}) for lvl in level_keys},
            "n_temps_distribution": {lvl: sorted(Counter(s["n_temps"] for s in sets_v[lvl]).items())
                                     for lvl in level_keys},
        }
        yearly_views[v] = {lvl: (Counter(rows_by_id[p]["year"] for p in set_of_v[lvl]),
                                 Counter(s["first_year"] for s in sets_v[lvl])) for lvl in level_keys}

    yearly, cum = [], Counter()
    for yb in yearly_base:
        y, a = yb["year"], yb["all"]
        yv = {}
        for v in VIEWS:
            yv[v] = {}
            for lvl in level_keys:
                in_sets, new_sets = yearly_views[v][lvl]
                cum[v, lvl] += new_sets.get(y, 0)
                yv[v][lvl] = {"in_sets": in_sets.get(y, 0), "new_sets": new_sets.get(y, 0), "cum_sets": cum[v, lvl],
                              "pct_in_sets": round(100 * in_sets.get(y, 0) / a, 3) if a else 0}
        yearly.append({**yb, "views": yv})

    set_of = {lvl: {pid: s["set_id"] for s in sets_by_level[lvl] for pid in s["entries"]} for lvl in level_keys}
    in_any = {pid for lvl in level_keys for pid in set_of[lvl]}
    return {
        "key": key, "label": label, "levels": levels, "rows_by_id": rows_by_id, "set_of": set_of,
        "summary": {**base, "views": views},
        "yearly": yearly, "hist": hist, "sweep": sweep, "sets": sets_by_level,
        "members": {pid: {"temps_in_range_K": rows_by_id[pid]["temps_in_range_K"],
                          "resolution": rows_by_id[pid]["resolution"],
                          "ligands": rows_by_id[pid]["ligands"],
                          "space_group": rows_by_id[pid]["space_group"],
                          "temp_note": rows_by_id[pid]["temp_note"]} for pid in in_any},
    }


def survey_xray(n_all, yr_all):
    print("Crystallography...", file=sys.stderr)
    n_method, _ = count_and_facets(Q_DIFFRACTION)
    n_temp, _ = count_and_facets(Q_HAS_TEMP)
    n_range, _ = count_and_facets(Q_IN_RANGE)
    yr_method, yr_temp, yr_range = per_year(Q_DIFFRACTION), per_year(Q_HAS_TEMP), per_year(Q_IN_RANGE)
    rows = [norm_entry(e, xray_temps) for e in fetch_entries(all_ids(Q_IN_RANGE), "xray")]
    rows = [r for r in rows if r["temps_in_range_K"]]
    yearly_base = [{"year": y, "all": yr_all[y], "method_all": yr_method.get(y, 0), "has_temp": yr_temp.get(y, 0),
                    "in_range": yr_range.get(y, 0),
                    "pct_main": round(100 * yr_range.get(y, 0) / yr_all[y], 3) if yr_all[y] else 0}
                   for y in sorted(yr_all)]
    base = {"all_pdb": n_all, "method_total": n_method, "has_temp": n_temp, "in_range": n_range,
            "funnel_base": [["All experimental PDB entries", n_all], ["Diffraction-method entries", n_method],
                            ["Temperature recorded", n_temp], ["Collected −20 to 121 °C", n_range]]}
    return analyse("xray", "Crystallography", XRAY_LEVELS, rows, base, yearly_base, xray_histogram(), True)


def survey_em(n_all, yr_all):
    print("Cryo-EM...", file=sys.stderr)
    n_method, _ = count_and_facets(Q_EM)
    yr_method = per_year(Q_EM)
    all_rows = [norm_entry(e, em_temps) for e in fetch_entries(all_ids(Q_EM_TEMP), "em")]
    has_temp = [r for r in all_rows if r["temps_K"]]
    rows = [r for r in has_temp if r["temps_in_range_K"]]
    yr_temp = Counter(r["year"] for r in has_temp)
    yr_range = Counter(r["year"] for r in rows)
    yearly_base = [{"year": y, "all": yr_all[y], "method_all": yr_method.get(y, 0), "has_temp": yr_temp.get(y, 0),
                    "in_range": yr_range.get(y, 0),
                    "pct_main": round(100 * yr_temp.get(y, 0) / yr_method[y], 3) if yr_method.get(y) else 0}
                   for y in sorted(yr_all)]
    bin_k, start, end = 2, 250, 330
    hist = Counter(int((t - start) // bin_k) * bin_k + start for r in has_temp for t in r["temps_K"] if start <= t < end)
    base = {"all_pdb": n_all, "method_total": n_method, "has_temp": len(has_temp), "in_range": len(rows),
            "n_degc_converted": sum(1 for r in all_rows if "degC" in r["temp_note"]),
            "funnel_base": [["All experimental PDB entries", n_all], ["Cryo-EM entries", n_method],
                            ["Vitrification temperature recorded", len(has_temp)],
                            ["Vitrified −20 to 121 °C", len(rows)]]}
    return analyse("em", "Cryo-EM", EM_LEVELS, rows, base, yearly_base,
                   {"bin": bin_k, "start": start, "end": end, "counts": sorted(hist.items())}, False)


# ---------------------------------------------------------------- spreadsheet
HDR_FONT, HDR_FILL = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F4E79")
LINK_FONT = Font(color="0563C1", underline="single")
SHEET_LEVEL = {"uniprot": "SameUniProt", "protein": "SameProtein", "paper": "SamePaper",
               "form": "SameCrystalForm", "ligand": "SameLigand"}
TAG = {"xray": "XRay", "em": "EM"}


def add_sheet(ws, headers, data, widths=None, links=None):
    ws.append(headers)
    for c in ws[1]:
        c.font, c.fill = HDR_FONT, HDR_FILL
        c.alignment = Alignment(vertical="center", wrap_text=True)
    for row in data:
        ws.append(row)
    for col, url_fn in (links or {}).items():
        ci = headers.index(col) + 1
        for r in range(2, ws.max_row + 1):
            cell = ws.cell(r, ci)
            if cell.value:
                cell.hyperlink = url_fn(str(cell.value))
                cell.font = LINK_FONT
    for i, w in enumerate(widths or [], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def write_xlsx(path, results, generated):
    wb = Workbook()
    rcsb = lambda v: f"https://www.rcsb.org/structure/{v}"
    doi_url = lambda v: f"https://doi.org/{v.split(';')[0].strip()}"
    headings = set()

    ws = wb.active
    ws.title = "README"

    def para(text="", heading=False):
        ws.append([text])
        if heading:
            headings.add(ws.max_row)

    para("Multi-temperature structural datasets in the PDB", True)
    para(f"Generated {generated} from the RCSB PDB Search and Data APIs.")
    para()
    para("Definition", True)
    para(f"A multi-temperature set = related PDB entries whose samples were at >= 2 distinct temperatures between "
         f"{T_MIN_K - 273.15:.0f} degC and {T_MAX_K - 273.15:.0f} degC ({T_MIN_K:g} - {T_MAX_K} K), with a temperature "
         f"span of at least {MIN_SPAN_K:g} K.")
    para("Crystallography (sheets XRay_*): temperature during diffraction data collection (diffrn.ambient_temp).")
    para("Cryo-EM (sheets EM_*): sample temperature in the plunge-freezer chamber just before vitrification "
         f"(em_vitrification.chamber_temperature). Values below {EM_DEGC_BELOW} were entered in degC and are converted; "
         "values that are not plausible chamber temperatures are ignored. See the 'Temperature note' column.")
    for res in results:
        para()
        para(f"{res['label']} grouping levels (set ID prefix in brackets)", True)
        pfx = "E" if res["key"] == "em" else ""
        for _, prefix, label, definition in res["levels"]:
            para(f"{label} [{pfx}{prefix}]: {definition}")
    para("Standard-temperature-only sets: sets whose temperatures all lie in routine bands are usually not a designed "
         f"temperature series. Crystallography: all temperatures {RT_BAND[0] - 273.15:.0f}-{RT_BAND[1] - 273.15:.0f} degC "
         "(e.g. 20 vs 25 degC, different labs' room temperature). Cryo-EM: all temperatures "
         f"{COLD_BAND[0] - 273.15:.0f}-{COLD_BAND[1] - 273.15:.0f} degC (cold-room chamber) and/or "
         f"{RT_BAND[0] - 273.15:.0f}-{RT_BAND[1] - 273.15:.0f} degC (e.g. 4 vs 22 degC). They are kept in every sheet and "
         "flagged in the 'Standard temperatures only' column; the Summary and Per_Year sheets report counts with and "
         "without them.")
    para()
    para("Sheets", True)
    para("Summary - headline counts for both methods.  <Method>_Sets_<level> - one row per set.  <Method>_Members - "
         "every entry in any multi-temperature set, with its set ID at each level.  <Method>_Entries - every entry with "
         "a temperature in range.  <Method>_Per_Year - yearly statistics.")
    para()
    para("Ligands treated as additives (ignored when comparing ligands)", True)
    para(", ".join(sorted(ADDITIVES)))
    para()
    para("Caveats", True)
    para("Depositors sometimes leave temperatures blank or enter degC in a Kelvin field; such entries can be missed or "
         "misclassified. 'Same protein' requires no internal sequence differences (terminal tags and truncations are "
         "tolerated), so point mutants are split; 'Same UniProt' groups them. For cryo-EM, different chamber "
         "temperatures are not always a deliberate temperature series.")
    for r in range(1, ws.max_row + 1):
        if r in headings:
            ws.cell(r, 1).font = Font(bold=True, size=14 if r == 1 else 12)
        ws.cell(r, 1).alignment = Alignment(wrap_text=True)
    ws.column_dimensions["A"].width = 140

    summary_rows = []
    for res in results:
        s = res["summary"]
        summary_rows.append([res["label"].upper(), None, None])
        summary_rows += [[m, v, round(100 * v / s["all_pdb"], 3)] for m, v in s["funnel_base"]]
        for v, vname in (("all", "all sets"), ("genuine", "excluding standard-temperature-only sets")):
            sv = s["views"][v]
            for k, _, label, _ in res["levels"]:
                summary_rows.append([f"Entries in multi-T sets - {label} ({vname})", sv["n_entries"][k],
                                     round(100 * sv["n_entries"][k] / s["all_pdb"], 3)])
            for k, _, label, _ in res["levels"]:
                summary_rows.append([f"Number of SETS - {label} ({vname})", sv["n_sets"][k], None])
        summary_rows.append([None, None, None])
    add_sheet(wb.create_sheet("Summary"), ["Metric", "Count", "% of all experimental PDB entries"], summary_rows,
              [70, 14, 34])

    for res in results:
        tag, levels, set_of, rows_by_id = TAG[res["key"]], res["levels"], res["set_of"], res["rows_by_id"]
        is_x = res["key"] == "xray"
        for level, _, _, _ in levels:
            add_sheet(wb.create_sheet(f"{tag}_Sets_{SHEET_LEVEL[level]}"),
                      ["Set ID", "Protein", "Organism", "UniProt", "# entries", "# temperatures", "Temperatures (K)",
                       "Min T (degC)", "Max T (degC)", "Span (K)", "Best resolution (A)", "First year", "Last year",
                       "Standard temperatures only", "Space groups", "Ligands", "# distinct sequences",
                       "# papers", "DOI", "Citation", "Journal", "First authors", "PDB IDs"],
                      [[s["set_id"], s["protein"], s["organism"], s["uniprot"], s["n_entries"], s["n_temps"],
                        ", ".join(f"{t:g}" for t in s["temps_K"]), s["t_min_C"], s["t_max_C"], s["span_K"],
                        s["best_resolution"], s["first_year"], s["last_year"], "Yes" if s["std_only"] else "No",
                        ", ".join(s["space_groups"]),
                        ", ".join(s["ligands"]), s["n_sequences"], s["n_papers"], "; ".join(s["dois"]),
                        s["citation"], s["journal"], "; ".join(s["authors"]), ", ".join(s["entries"])]
                       for s in res["sets"][level]],
                      [10, 40, 24, 16, 10, 12, 26, 11, 11, 9, 12, 10, 10, 14, 16, 24, 12, 10, 28, 60, 20, 30, 60],
                      {"DOI": doi_url})

        def entry_row(r):
            return [r["id"]] + [set_of[k].get(r["id"], "") for k, _, _, _ in levels] + [
                r["title"], r["protein"], r["organism"], r["uniprot"],
                ", ".join(f"{t:g}" for t in r["temps_in_range_K"]),
                ", ".join(f"{t - 273.15:.0f}" for t in r["temps_in_range_K"]), r["temp_note"],
                r["resolution"], r["method"], r["source"]] + (
                [r["space_group"], ", ".join(f"{x:.2f}" for x in r["cell"] if x)] if is_x else []) + [
                r["ligand_names"], r["release_date"], r["doi"], r["pubmed"], r["citation_title"], r["journal"],
                r["first_author"]]

        headers = ["PDB ID"] + [f"Set: {label}" for _, _, label, _ in levels] + [
            "Title", "Protein", "Organism", "UniProt", "T (K)", "T (degC)", "Temperature note", "Resolution (A)",
            "Method", "Source" if is_x else "Reconstruction"] + (["Space group", "Cell a,b,c (A)"] if is_x else []) + [
            "Ligands (additives excluded)", "Release date", "DOI", "PubMed", "Citation", "Journal", "First author"]
        widths = [9] + [12] * len(levels) + [50, 30, 22, 14, 14, 12, 18, 12, 18, 16] + ([14, 22] if is_x else []) + [
            40, 12, 28, 10, 50, 18, 18]
        in_any = {pid for k in set_of for pid in set_of[k]}
        ordered = sorted(rows_by_id.values(), key=lambda r: r["id"])
        add_sheet(wb.create_sheet(f"{tag}_Members"), headers, [entry_row(r) for r in ordered if r["id"] in in_any],
                  widths, {"PDB ID": rcsb, "DOI": doi_url})
        add_sheet(wb.create_sheet(f"{tag}_Entries"), headers, [entry_row(r) for r in ordered],
                  widths, {"PDB ID": rcsb, "DOI": doi_url})
        add_sheet(wb.create_sheet(f"{tag}_Per_Year"),
                  ["Year", "All experimental entries", f"{res['label']} entries", "Temperature recorded",
                   "Temperature in range"] +
                  [f"{h} - {label}{suffix}" for suffix in ("", " (excl. standard-T-only)") for _, _, label, _ in levels
                   for h in ("Entries in sets", "New sets", "% entries")],
                  [[y["year"], y["all"], y["method_all"], y["has_temp"], y["in_range"]] +
                   [y["views"][v][k][f] for v in VIEWS for k, _, _, _ in levels
                    for f in ("in_sets", "new_sets", "pct_in_sets")]
                   for y in res["yearly"]],
                  [8, 22, 20, 20, 20] + [16] * (6 * len(levels)))
    wb.save(path)


def main():
    generated = dt.date.today().isoformat()
    n_all, _ = count_and_facets(Q_ALL)
    yr_all = {y: n for y, n in per_year(Q_ALL).items() if y}
    results = [survey_xray(n_all, yr_all), survey_em(n_all, yr_all)]

    level_meta = lambda levels: [{"key": k, "prefix": p, "label": l, "definition": d} for k, p, l, d in levels]
    data = {
        "params": {"generated": generated, "t_min_K": T_MIN_K, "t_max_K": T_MAX_K, "min_span_K": MIN_SPAN_K,
                   "cell_tol": CELL_TOL, "default_level": DEFAULT_LEVEL, "default_method": "xray",
                   "em_degc_below": EM_DEGC_BELOW, "standard_bands": STANDARD_BANDS},
        "methods": {res["key"]: {"label": res["label"], "levels": level_meta(res["levels"]),
                                 "summary": res["summary"], "yearly": res["yearly"], "hist": res["hist"],
                                 "sweep": res["sweep"], "sets": res["sets"], "members": res["members"]}
                    for res in results},
    }
    os.makedirs(OUT_DIR, exist_ok=True)
    with open(os.path.join(OUT_DIR, "data.js"), "w") as f:
        f.write("window.PDB_DATA = ")
        json.dump(data, f, separators=(",", ":"))
        f.write(";\n")
    write_xlsx(os.path.join(OUT_DIR, "multitemp_pdb.xlsx"), results, generated)
    # Cache-bust: point index.html at this build's data.js so browsers never pair new HTML with stale data.
    index = os.path.join(OUT_DIR, "index.html")
    if os.path.exists(index):
        with open(index) as f:
            html = f.read()
        stamp = dt.datetime.now(dt.timezone.utc).strftime("%Y%m%d%H%M")
        html = re.sub(r'src="data\.js(\?v=\w+)?"', f'src="data.js?v={stamp}"', html)
        with open(index, "w") as f:
            f.write(html)
    for res in results:
        s = res["summary"]
        print(res["label"], {v: s["views"][v]["n_sets"] for v in VIEWS}, file=sys.stderr)


if __name__ == "__main__":
    main()
