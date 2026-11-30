#!/usr/bin/env python
"""Parse the SoS 2026_PRIMARY_ELECTION-<County>.xls precinct exports and compare
them to the precinct-level CSVs already in 2026/counties/.

The xls files all use the "Contest Title" layout: header row of precinct
columns, then one row per (contest, party, candidate) with per-precinct vote
counts.  Contests carry their party in a "(DEM)"/"(REP)" suffix and again in
the Party column; ballot-cast/registered-voter summary rows are recognized and
set aside.

Outputs:
  - one normalized per-county CSV in OpenElections format under
    2026_Primary_Election/parsed/ (20260519__al__primary__<county>__precinct.csv)
  - a comparison report at 2026/primary_spreadsheet_comparison_report.md
    comparing contest/presence/candidate totals and per-precinct cells against
    the existing 2026/counties/ CSVs.

Usage:  uv run --with xlrd --with pandas python parse_2026_primary_spreadsheets.py
        (--report PATH and --outdir PATH to redirect outputs; --county to limit)
"""

import argparse
import csv
import difflib
import glob
import os
import re
import sys
from collections import defaultdict

import pandas as pd

RAW_DIR = "2026_Primary_Election"
EXISTING_DIR = "2026/counties"
ELECTION_DATE = "20260519"

RV_RE = re.compile(r"^REGISTERED VOTERS", re.I)
BC_RE = re.compile(r"^BALLOTS CAST", re.I)
PARTY_SUFFIX_RE = re.compile(r"\s*\((\w+)\)\s*$")
PSEUDO_CANDIDATES = {
    "over votes": "Over Votes",
    "under votes": "Under Votes",
    "write-in": "Write-ins",
    "write-in votes": "Write-ins",
    "write-ins": "Write-ins",
}


def county_slug(county):
    """DeKalb -> dekalb, St. Clair -> st_clair (matches 2026/counties stems)."""
    return county.lower().replace(".", "").replace(" ", "_")


def alnum_key(s):
    """Comparison key: lowercase, punctuation & HTML entities collapsed."""
    s = s.lower().replace("&amp;", " & ")
    s = re.sub(r"[^a-z0-9 ]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def normalize_office(title):
    """Normalize an upper-case contest title to (office, district).

    Returns OpenElections office names for statewide offices; otherwise a
    title-cased version of the contest (local offices, amendments, etc.).
    """
    t = " ".join(title.split()).rstrip(".")
    district = ""
    m = re.search(r"(?:DISTRICT\s+(\d+))|(?:\b(\d+)(?:ST|ND|RD|TH)?\s+(?:CONGRESSIONAL\s+)?DISTRICT\b)", t, re.I)
    if m:
        district = str(int(m.group(1) or m.group(2)))
        t = (t[: m.start()] + t[m.end():]).rstrip(" ,.")

    rules = [
        (r"^PRESIDENT", "President"),
        (r"^UNITED STATES SENATOR", "U.S. Senate"),
        (r"^UNITED STATES REPRESENTATIVE", "U.S. House"),
        (r"^GOVERNOR$", "Governor"),
        (r"^LIEUTENANT GOVERNOR", "Lieutenant Governor"),
        (r"^ATTORNEY GENERAL", "Attorney General"),
        (r"^SECRETARY OF STATE", "Secretary of State"),
        (r"^STATE TREASURER", "State Treasurer"),
        (r"^STATE AUDITOR", "State Auditor"),
        (r"^STATE SENATOR", "State Senate"),
        (r"^STATE REPRESENTATIVE", "State House"),
        (r"^COMMISSIONER OF AGRICULTURE AND INDUSTRIES",
         "Commissioner of Agriculture and Industries"),
        (r"^PUBLIC SERVICE COMMISSION", "Public Service Commission"),
    ]
    office = None
    for pat, name in rules:
        if re.search(pat, t, re.I):
            office = name
            break
    if office == "Public Service Commission":
        m = re.search(r"PLACE\s+(\d+)", t, re.I)
        if m:
            office = f"Public Service Commission, Place {m.group(1)}"
    if office is None:
        office = t.title()
    return office, district


def normalize_office_for_compare(office):
    """Aggressive comparison key for offices on BOTH sides of the comparison.

    Collapses the many cosmetic variants the two sources use ("Place No. 2" vs
    "PL 2", "District 5" vs "Dist 5", "Executive" vs "Exec", spelled-out
    amendment numbers, committee-name typos).
    """
    k = alnum_key(office)
    k = " " + k + " "
    for w, d in (("one", "1"), ("two", "2"), ("three", "3"), ("four", "4"), ("five", "5"),
                 ("six", "6"), ("seven", "7"), ("eight", "8"), ("nine", "9")):
        k = re.sub(rf"\b{w}\b", d, k)
    k = re.sub(r"\bcommissioner(s)?\b", "commission", k)
    k = re.sub(r"\bdistricts?\b", "dist", k)
    k = re.sub(r"\bcount(y|ies)\b", "co", k)
    k = k.replace("rebublican", "republican")
    k = k.replace("execuive", "executive")
    k = k.replace("executive", "exec")
    k = re.sub(r"\bdemocrat(s|ic)?\b", "dem", k)
    k = re.sub(r"\brepublican(s)?\b", "rep", k)
    k = re.sub(r"\bcommittees?\b", "comm", k)
    k = re.sub(r"\bplace\b", "pl", k)
    k = re.sub(r"\bno\b\s*", "", k)
    return re.sub(r"\s+", " ", k).strip()


def parse_xls(path):
    """Parse one county xls into (precinct displays, rows, summary info)."""
    df = pd.read_excel(path, header=None, dtype=object)
    df = df.dropna(axis=1, how="all").dropna(axis=0, how="all")

    headers = [str(x).strip() for x in df.iloc[0, 3:]]
    if df.iloc[0, 0] != "Contest Title":
        raise ValueError(f"unexpected first cell {df.iloc[0, 0]!r} in {path}")

    # Precinct display: SoS uses '_' in place of '.'; drop blank-tail names.
    precincts = [h.replace("_", ".") for h in headers]

    rows = []       # (precinct_idx, office, district, party, candidate, votes)
    skipped = []    # ballot-cast / registered-voter / over-under rows
    n_over_under = 0
    for i in range(1, len(df)):
        title = str(df.iat[i, 0]).strip()
        cand = str(df.iloc[i, 2]).strip() if not pd.isnull(df.iloc[i, 2]) else ""
        votes = df.iloc[i, 3:]
        if RV_RE.match(title) or BC_RE.match(title):
            skipped.append(title)
            continue
        party = str(df.iloc[i, 1]).strip() if not pd.isnull(df.iloc[i, 1]) else ""
        pm = PARTY_SUFFIX_RE.search(title)
        suffix_party = pm.group(1).upper() if pm else ""
        bare_title = PARTY_SUFFIX_RE.sub("", title).strip()
        if not party and suffix_party.upper() in ("DEM", "REP"):
            party = suffix_party.upper()
        office, district = normalize_office(bare_title)
        ck = alnum_key(cand)
        if ck in ("over votes", "under votes"):
            n_over_under += 1
            skipped.append(f"{title}:{cand}")
            continue
        for j, v in enumerate(votes):
            try:
                n = int(round(float(v)))
            except (TypeError, ValueError):
                continue  # blank cell
            rows.append((j, office, district, party, cand, n))
    return precincts, rows, skipped, n_over_under


def load_existing(slug):
    path = os.path.join(EXISTING_DIR, f"{ELECTION_DATE}__al__primary__{slug}__precinct.csv")
    if not os.path.exists(path):
        return None
    with open(path, newline="") as f:
        return list(csv.DictReader(f))


def split_existing_precinct(p):
    """'0004 CENTRAL AL COMM COL' -> ('4', 'CENTRAL AL COMM COL'); also real codes."""
    body = p.strip()
    seq = ""
    m = re.match(r"^(\d{4})\s+(.*)$", body)
    if m:
        seq, body = m.group(1), m.group(2)
    code = ""
    m = re.match(r"^PREC\s+(\d+)\s*-\s*(.*)$", body, re.I)
    if m:
        code = m.group(1)
        name = m.group(2)
    else:
        m = re.match(r"^(\d{1,4})\s+(.*)$", body)
        if m:
            code = str(int(m.group(1)))
            name = m.group(2)
        else:
            name = body
    return seq, code, name.strip()


def xls_precinct_code(name):
    m = re.match(r"^PREC\s+(\d+)\s*-\s*(.*)$", name, re.I)
    if m:
        return m.group(1), m.group(2).strip()
    m = re.match(r"^(\d{1,4})\s+([^0-9].*)$", name)
    if m:
        return str(int(m.group(1))), m.group(2).strip()
    return "", name.strip()


def match_precincts(xls_names, exist_names):
    """One-to-one match of precinct columns; returns {xls_idx: exist_name}."""
    xl = {i: xls_precinct_code(n) for i, n in enumerate(xls_names)}
    ex = {n: split_existing_precinct(n) for n in exist_names}

    # 1) exact code match or exact name match
    matches = {}
    used = set()
    by_code = defaultdict(list)
    by_name = defaultdict(list)
    for n, (_, code, name) in ex.items():
        if code:
            by_code[code].append(n)
        by_name[alnum_key(name)].append(n)
    for i, (code, name) in xl.items():
        cands = []
        if code:
            cands.extend(by_code.get(code, []))
        cands.extend(by_name.get(alnum_key(name), []))
        cands = [c for c in dict.fromkeys(cands) if c not in used]
        if len(cands) == 1:
            matches[i] = cands[0]
            used.add(cands[0])

    # 2) fuzzy name matching for the rest
    rest_xl = [i for i in range(len(xls_names)) if i not in matches]
    ex_pool = [n for n in exist_names if n not in used]
    name_map_x = {i: alnum_key(xls_names[i]) for i in rest_xl}
    name_map_e = {n: alnum_key(split_existing_precinct(n)[2]) for n in ex_pool}
    for i in rest_xl:
        best, best_r = None, 0.0
        for n in ex_pool:
            r = difflib.SequenceMatcher(None, name_map_x[i], name_map_e[n]).ratio()
            if r > best_r:
                best, best_r = n, r
        if best and best_r >= 0.72:
            matches[i] = best
            ex_pool.remove(best)
            used.add(best)
    # 3) final pass: if exactly one name is left unmatched on each side, pair it
    rest_xl = [i for i in range(len(xls_names)) if i not in matches]
    if len(rest_xl) == 1 and len(ex_pool) == 1:
        i = rest_xl[0]
        n = ex_pool[0]
        if difflib.SequenceMatcher(None, alnum_key(xls_names[i]),
                                   alnum_key(split_existing_precinct(n)[2])).ratio() >= 0.5:
            matches[i] = n
            unmatched_x = []
            unmatched_e = []
    unmatched_x = [xls_names[i] for i in range(len(xls_names)) if i not in matches]
    unmatched_e = [n for n in exist_names if n not in used]
    return matches, unmatched_x, unmatched_e


def fuzzy_match_keys(new_keys, exist_keys, threshold=0.82):
    """Match candidate keys one-to-one; returns {nk: ek}, unmatched pairs."""
    matches = {}
    exist_pool = set(exist_keys)
    for nk in new_keys:
        if nk in exist_pool:
            matches[nk] = nk
            exist_pool.discard(nk)
    for nk in [k for k in new_keys if k not in matches]:
        best, best_r = None, 0.0
        for ek in exist_pool:
            r = difflib.SequenceMatcher(None, nk, ek).ratio()
            if r > best_r:
                best, best_r = ek, r
        if best and best_r >= threshold:
            matches[nk] = best
            exist_pool.discard(best)
    return matches, sorted(set(new_keys) - set(matches)), sorted(exist_pool)


def compare_county(county, parsed, exist_rows, precincts):
    """parsed: rows list from parse_xls; exist_rows: csv rows. Returns report dict."""
    # Index new side: totals per contest / per candidate; cells per (pidx, contest, cand)
    new_contest_totals = defaultdict(int)          # (office, district, party) -> votes
    new_cand_totals = defaultdict(lambda: defaultdict(int))   # contest -> candkey -> votes
    new_cells = defaultdict(lambda: defaultdict(int))         # (pidx, contest) -> candkey -> votes
    new_cand_display = {}
    for pidx, office, district, party, cand, votes in parsed:
        ck = alnum_key(cand)
        ck = PSEUDO_CANDIDATES.get(ck, ck)
        contest = (normalize_office_for_compare(office) + ("|d" + district if district else ""),
                   party)
        new_contest_totals[contest] += votes
        new_cand_totals[contest][ck] += votes
        new_cells[(pidx, contest)][ck] += votes
        new_cand_display[ck] = cand

    # Index existing side
    ex_contest_totals = defaultdict(int)
    ex_cand_totals = defaultdict(lambda: defaultdict(int))
    ex_cells = defaultdict(lambda: defaultdict(int))
    ex_cand_display = {}
    for r in exist_rows:
        party = r["party"].strip()
        office = r["office"].strip()
        district = r["district"].strip()
        cand = r["candidate"].strip()
        ck = alnum_key(cand)
        ck = PSEUDO_CANDIDATES.get(ck, ck)
        contest = (normalize_office_for_compare(office) + ("|d" + district if district else ""),
                   party)
        try:
            v = int(float(r["votes"]))
        except ValueError:
            v = 0
        ex_contest_totals[contest] += v
        ex_cand_totals[contest][ck] += v
        # merge key-format variants ("0045 ABSENTEE" vs "ABSENTEE") into one cell key
        ex_cells[(alnum_key(r["precinct"].strip()), contest)][ck] += v
        ex_cand_display[ck] = cand

    # Contest presence
    new_keys = set(new_contest_totals)
    ex_keys = set(ex_contest_totals)
    # party-less vs party-suffixed contests: existing uses REP/DEM on county races;
    # if exact key missing, try (office, "") variant
    def has_key(key):
        return key in ex_keys

    only_new = sorted(k for k in new_keys if k not in ex_keys)
    only_ex = sorted(k for k in ex_keys if k not in new_keys)

    # Fuzzy-pair leftover contests across the two sides (string variants like
    # "State Exec Committee" vs "State Republican Executive Committee"), never
    # pairing contests that disagree on their digit pattern (place/district).
    def digit_pattern(k):
        return re.sub(r"\d+", "N", k)

    pairs, used_e = {}, set()
    for k in only_new:
        best, best_r = None, 0.0
        for e in only_ex:
            if e in used_e or digit_pattern(k[0]) != digit_pattern(e[0]):
                continue
            a, b = k[0], e[0]
            r = difflib.SequenceMatcher(None, a, b).ratio()
            # prefix rule: "President" vs "President DeKalb County Commission"
            if (a.startswith(b) or b.startswith(a)) and r < 0.92:
                r = 0.93
            if r > best_r:
                best, best_r = e, r
        if best is not None and best_r >= 0.92:
            pairs[k] = best
            used_e.add(best)
    only_new = [k for k in only_new if k not in pairs]
    only_ex = [e for e in only_ex if e not in used_e]
    contests_compared = {k: k for k in new_keys & ex_keys}
    contests_compared.update(pairs)

    # ---- candidate totals & per-precinct cells for shared contests --------
    matches, unmatched_x, unmatched_e = match_precincts(
        precincts, sorted({r["precinct"].strip() for r in exist_rows}))
    # an existing precinct counts as covered if another key-format variant matched
    covered = {s for e in matches.values() for s in (alnum_key(e), alnum_key(split_existing_precinct(e)[2]))}
    unmatched_e = [n for n in unmatched_e
                   if alnum_key(n) not in covered
                   and alnum_key(split_existing_precinct(n)[2]) not in covered]
    total_mismatches = []   # (contest, cand_label, new_total|None, ex_total|None)
    cell_mismatches = []    # (contest, cand_label, xls_prec, ex_prec, v_new, v_ex)
    for nk in sorted(contests_compared):
        ek = contests_compared[nk]
        cand_m, new_only, ex_only = fuzzy_match_keys(
            list(new_cand_totals[nk]), list(ex_cand_totals[ek]))
        for ck in new_only:
            total_mismatches.append((nk, new_cand_display.get(ck, ck),
                                     new_cand_totals[nk][ck], None))
        for ek_key in ex_only:
            total_mismatches.append((nk, ex_cand_display.get(ek_key, ek_key),
                                     None, ex_cand_totals[ek][ek_key]))
        for ck, ek_key in cand_m.items():
            nt, et = new_cand_totals[nk][ck], ex_cand_totals[ek][ek_key]
            if nt != et:
                total_mismatches.append((nk, new_cand_display.get(ck, ck), nt, et))
        for x_idx, e_prec in sorted(matches.items()):
            new_c = new_cells[(x_idx, nk)]
            ex_c = ex_cells[(alnum_key(e_prec), ek)]
            for ck, ek_key in cand_m.items():
                v_new = new_c.get(ck, 0)
                v_ex = ex_c.get(ek_key, 0)
                if v_new != v_ex:
                    cell_mismatches.append((nk, new_cand_display.get(ck, ck),
                                            precincts[x_idx], e_prec, v_new, v_ex))
    return {
        "new_contest_totals": new_contest_totals,
        "ex_contest_totals": ex_contest_totals,
        "new_cand_totals": new_cand_totals,
        "ex_cand_totals": ex_cand_totals,
        "new_cand_display": new_cand_display,
        "ex_cand_display": ex_cand_display,
        "only_new": only_new,
        "only_ex": only_ex,
        "pairs": pairs,
        "precinct_matches": matches,
        "unmatched_x": unmatched_x,
        "unmatched_e": unmatched_e,
        "total_mismatches": total_mismatches,
        "cell_mismatches": cell_mismatches,
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--outdir", default=os.path.join(RAW_DIR, "parsed"))
    ap.add_argument("--report", default="2026/primary_spreadsheet_comparison_report.md")
    ap.add_argument("--county")
    ap.add_argument("--no-csvs", action="store_true", help="skip writing parsed CSVs")
    args = ap.parse_args()
    os.makedirs(args.outdir, exist_ok=True)
    cells_dir = os.path.join(os.path.dirname(args.report) or ".", "primary_comparison_cells")
    os.makedirs(cells_dir, exist_ok=True)

    files = sorted(glob.glob(os.path.join(RAW_DIR, "*.xls")))
    report = ["# 2026 SoS precinct spreadsheet vs 2026/counties CSV comparison",
              "",
              "SoS Contest-Title xls files in `2026_Primary_Election/` parsed and compared",
              "against `2026/counties/20260519__al__primary__<county>__precinct.csv`.",
              "Offices are compared on normalized keys; precincts matched by code then",
              "fuzzy name; candidates matched by fuzzed alphanumeric key.",
              "Per-precinct diffs for each county are in `primary_comparison_cells/`.",
              ""]
    grand = {"counties_ok": 0, "counties_with_issues": 0}
    summaries = []

    for path in files:
        county = os.path.basename(path)[len("2026_PRIMARY_ELECTION-"):-4]
        slug = county_slug(county)
        if args.county and slug != args.county:
            continue
        precincts, rows, skipped, n_ou = parse_xls(path)
        exist_rows = load_existing(slug)

        # ---- write parsed CSV ------------------------------------------
        out_rows = []
        disp = {}
        seq = {}
        for pidx, office, district, party, cand, votes in rows:
            disp[pidx] = precincts[pidx]
        # sequential ids: coded precincts numeric-first, uncoded last by name
        order = sorted(range(len(precincts)),
                       key=lambda i: (xls_precinct_code(precincts[i])[0] == "",
                                      int(xls_precinct_code(precincts[i])[0] or 0),
                                      alnum_key(precincts[i])))
        for n, i in enumerate(order, 1):
            seq[i] = f"{n:04d}"
        seen = set()
        for pidx, office, district, party, cand, votes in rows:
            prec = f"{seq[pidx]} {precincts[pidx]}"
            key = (prec, office, district, party, cand)
            if key in seen:
                continue
            seen.add(key)
            out_rows.append([county, prec, office, district, party, cand, votes])
        out_rows.sort(key=lambda r: (r[1], r[2], r[3], r[4], r[5]))
        if not args.no_csvs:
            out_path = os.path.join(args.outdir, f"{ELECTION_DATE}__al__primary__{slug}__precinct.csv")
            with open(out_path, "w", newline="") as f:
                w = csv.writer(f)
                w.writerow(["county", "precinct", "office", "district", "party", "candidate", "votes"])
                w.writerows(out_rows)

        # ---- comparison -------------------------------------------------
        if exist_rows is None:
            report.append(f"## {county}\n\nNo existing county CSV "
                          f"(`{ELECTION_DATE}__al__primary__{slug}__precinct.csv`). "
                          f"Parsed CSV written with {len(out_rows)} rows, "
                          f"{len(precincts)} precincts, {skipped and len(skipped) or 0} summary rows skipped.\n")
            grand.setdefault("no_existing", []).append(county)
            continue

        rep = compare_county(county, rows, exist_rows, precincts)

        n_only_new = len(rep["only_new"])
        n_only_ex = len(rep["only_ex"])
        n_tot_diff = len(rep["total_mismatches"])
        n_unmatched_prec = len(rep["unmatched_x"]) + len(rep["unmatched_e"])
        n_cells = len(rep["cell_mismatches"])
        status = "OK" if (n_only_new == 0 and n_only_ex == 0 and n_tot_diff == 0
                          and n_unmatched_prec == 0 and n_cells == 0) else "DIFFS"
        grand["counties_ok" if status == "OK" else "counties_with_issues"] += 1
        summaries.append((county, status, n_only_new, n_only_ex, n_tot_diff,
                          n_cells, n_unmatched_prec))

        report.append(f"## {county} — {status}")
        report.append(f"Parsed: {len(precincts)} precincts, {len(rows)} vote rows; "
                      f"existing: {len(exist_rows)} rows. "
                      f"(Rows skipped in xls: {len(skipped)} — "
                      f"{len([s for s in skipped if RV_RE.match(s) or BC_RE.match(s)])} summary, "
                      f"{n_ou} over/under)")
        if rep["only_new"]:
            report.append("\n### Contests only in the SoS spreadsheet (missing from existing CSV)")
            for contest in rep["only_new"]:
                cands = rep["new_cand_totals"][contest]
                cd = ", ".join(
                    f"{rep['new_cand_display'].get(k, k)}={v}"
                    for k, v in sorted(cands.items(), key=lambda kv: -kv[1]))
                report.append(f"- {contest[0]} [{contest[1]}]: {cd}")
        if rep["only_ex"]:
            report.append("\n### Contests only in the existing CSV")
            for contest in rep["only_ex"]:
                cands = rep["ex_cand_totals"][contest]
                cd = ", ".join(
                    f"{rep['ex_cand_display'].get(k, k)}={v}"
                    for k, v in sorted(cands.items(), key=lambda kv: -kv[1]))
                report.append(f"- {contest[0]} [{contest[1]}]: {cd}")
        if rep["pairs"]:
            report.append("\n### Contests paired across naming variants (compared)")
            for nk, ek in sorted(rep["pairs"].items()):
                report.append(f"- {nk[0]} [{nk[1]}]  vs  {ek[0]} [{ek[1]}]")
        if rep["total_mismatches"]:
            report.append("\n### Candidate-total mismatches (shared contests)")
            report.append("| contest | party | candidate | new | existing | note |")
            report.append("|---|---|---|---|---|---|")
            for (contest, cand, nt, et) in sorted(rep["total_mismatches"])[:100]:
                if et is None:
                    report.append(f"| {contest[0]} | {contest[1]} | {cand} | {nt} | — | only in new |")
                elif nt is None:
                    report.append(f"| {contest[0]} | {contest[1]} | {cand} | — | {et} | only in existing |")
                else:
                    report.append(f"| {contest[0]} | {contest[1]} | {cand} | {nt} | {et} | Δ{nt-et} |")
            if len(rep["total_mismatches"]) > 100:
                report.append(f"... ({len(rep['total_mismatches']) - 100} more)")
        if rep["unmatched_x"] or rep["unmatched_e"]:
            report.append("\n### Unmatched precincts")
            if rep["unmatched_x"]:
                report.append("- only in SoS spreadsheet: " + "; ".join(rep["unmatched_x"]))
            if rep["unmatched_e"]:
                report.append("- only in existing CSV: " + "; ".join(rep["unmatched_e"]))
        n_cells = len(rep["cell_mismatches"])
        if n_cells:
            report.append(f"\n### Per-precinct vote mismatches on shared contests: {n_cells} rows")
            report.append("| contest | party | candidate | SoS precinct | existing precinct | new | existing |")
            report.append("|---|---|---|---|---|---|---|")
            for (contest, cand, xp, ep, vn, ve) in sorted(rep["cell_mismatches"])[:15]:
                report.append(f"| {contest[0]} | {contest[1]} | {cand} | {xp} | {ep} | {vn} | {ve} |")
            if n_cells > 15:
                report.append(f"... ({n_cells - 15} more; full list in cells CSV)")
        else:
            report.append("\nPer-precinct votes identical for all matched precincts/candidates.")
        report.append("")

        # write full per-precinct diff CSV
        cell_path = os.path.join(cells_dir, f"{slug}__cell_diffs.csv")
        with open(cell_path, "w", newline="") as f:
            w = csv.writer(f)
            w.writerow(["office", "district", "party", "candidate",
                        "sos_precinct", "existing_precinct", "sos_votes", "existing_votes"])
            for (contest, cand, xp, ep, vn, ve) in sorted(rep["cell_mismatches"]):
                w.writerow([contest[0], "", contest[1], cand, xp, ep, vn, ve])

    report.append("---")
    report.append(f"Counties matching exactly: {grand['counties_ok']}; "
                  f"with differences: {grand['counties_with_issues']}.")
    if grand.get("no_existing"):
        report.append(f"Counties with no existing CSV (parsed only): {', '.join(grand['no_existing'])}.")

    # ---- build headline summary and insert after the intro ---------------
    lines = ["## Summary",
             "",
             "| county | status | missing contests (SoS) | extra contests (existing) | candidate-total diffs | per-precinct diffs | unmatched precincts |",
             "|---|---|---|---|---|---|---|"]
    for (county, status, a, b, c, d, u) in summaries:
        lines.append(f"| {county} | {status} | {a} | {b} | {c} | {d} | {u} |")
    n_ok = [s for c_, s, *_ in summaries].count("OK")
    n_diff = len(summaries) - n_ok
    lines.append(f"\n{n_ok} of {len(summaries)} counties match exactly. "
                 f"{n_diff} have differences. Worst affected (per-precinct diffs): "
                 + ", ".join(f"{c} ({d})" for (c, s, a, b, cc, d, u) in sorted(summaries, key=lambda x: -x[5])[:5] if d)
                 + ".")
    idx = report.index("Per-precinct diffs for each county are in `primary_comparison_cells/`.")
    report = report[:idx + 1] + [""] + lines + ["", "---"] + report[idx + 1:]

    with open(args.report, "w") as f:
        f.write("\n".join(report) + "\n")
    print("\n".join(report[-6:]))
    print(f"Report: {args.report}")


if __name__ == "__main__":
    sys.exit(main())