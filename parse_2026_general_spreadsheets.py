#!/usr/bin/env python
import argparse, csv, glob, os, re
import pandas as pd

SRC_DIR = "/Users/dwillis/code/openelections-sources-al/2026/general"
OUT_DIR = "2026/counties"
ELECTION_DATE = "20261103"

RV_RE = re.compile(r"^REGISTERED VOTERS", re.I)
BC_RE = re.compile(r"^BALLOTS CAST", re.I)
PSEUDO_CANDIDATES = {"write-in": "Write-ins", "write-in votes": "Write-ins", "write-ins": "Write-ins"}
OFFICE_MAP = {"REGISTERED VOTERS - TOTAL": "Registered Voters", "BALLOTS CAST - TOTAL": "Ballots Cast", "STRAIGHT PARTY": "Straight Party"}


def county_slug(county):
    return county.lower().replace(".", "").replace(" ", "_")


def normalize_office(title):
    t = " ".join(title.split()).rstrip(".")
    district = ""
    m = re.search(r"(?:DISTRICT\s+(\d+))|(?:\b(\d+)(?:ST|ND|RD|TH)?\s+(?:CONGRESSIONAL\s+)?DISTRICT\b)", t, re.I)
    if m:
        district = str(int(m.group(1) or m.group(2)))
        t = (t[: m.start()] + t[m.end():]).rstrip(" ,.")
    upper = t.upper()
    if upper in OFFICE_MAP:
        return OFFICE_MAP[upper], district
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
        (r"^COMMISSIONER OF AGRICULTURE AND INDUSTRIES", "Commissioner of Agriculture and Industries"),
        (r"^PUBLIC SERVICE COMMISSION", "Public Service Commission"),
    ]
    for pat, name in rules:
        if re.search(pat, upper, re.I):
            office = name
            if office == "Public Service Commission":
                mm = re.search(r"PLACE\s+(\d+)", upper, re.I)
                if mm:
                    office = f"Public Service Commission, Place {mm.group(1)}"
            return office, district
    return t.title(), district


def parse_xls(path):
    df = pd.read_excel(path, header=None, dtype=object)
    df = df.dropna(axis=1, how="all").dropna(axis=0, how="all")
    if str(df.iat[0, 0]).strip() != "Contest Title":
        raise ValueError(f"unexpected first cell {df.iat[0, 0]!r} in {path}")
    headers = [str(x).strip() for x in df.iloc[0, 3:]]
    precincts = headers
    rows = []
    for i in range(1, len(df)):
        title = str(df.iat[i, 0]).strip() if not pd.isnull(df.iat[i, 0]) else ""
        party = str(df.iat[i, 1]).strip() if not pd.isnull(df.iat[i, 1]) else ""
        cand = str(df.iat[i, 2]).strip() if not pd.isnull(df.iat[i, 2]) else ""
        if title == "" and party == "" and cand == "":
            continue
        votes = df.iloc[i, 3:]
        if RV_RE.match(title) or BC_RE.match(title):
            is_rv = bool(RV_RE.match(title))
            office = "Registered Voters" if is_rv else "Ballots Cast"
            candidate = "Registered Voters - Total" if is_rv else "Ballots Cast - Total"
            for j, v in enumerate(votes):
                try:
                    n = int(round(float(v)))
                except (TypeError, ValueError):
                    continue
                rows.append({"precinct": precincts[j], "office": office, "district": "", "party": "", "candidate": candidate, "votes": n})
            continue
        office, district = normalize_office(title)
        ck = cand.strip().lower()
        if ck in PSEUDO_CANDIDATES:
            cand = PSEUDO_CANDIDATES[ck]
        pm = re.search(r"\s*\((\w+)\)\s*$", title)
        if (not party) and pm:
            party = pm.group(1).upper()
        for j, v in enumerate(votes):
            try:
                n = int(round(float(v)))
            except (TypeError, ValueError):
                continue
            rows.append({"precinct": precincts[j], "office": office, "district": district, "party": party, "candidate": cand, "votes": n})
    return precincts, rows


def pretty_county(name):
    name = name.replace("_", " ")
    if name.lower().replace(".", "") == "st clair":
        return "St. Clair"
    return " ".join(w.capitalize() for w in name.split())


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--county", default=None)
    ap.add_argument("--outdir", default=OUT_DIR)
    ap.add_argument("--srcdir", default=SRC_DIR)
    args = ap.parse_args()
    os.makedirs(args.outdir, exist_ok=True)
    files = sorted(glob.glob(os.path.join(args.srcdir, "2026_GENERAL_ELECTION-*.xls")))
    if args.county:
        target = pretty_county(args.county)
        files = [f for f in files if pretty_county(os.path.basename(f).replace("2026_GENERAL_ELECTION-", "").replace(".xls", "")) == target]
    for path in files:
        raw = os.path.basename(path).replace("2026_GENERAL_ELECTION-", "").replace(".xls", "")
        county = pretty_county(raw)
        _, rows = parse_xls(path)
        out_path = os.path.join(args.outdir, f"{ELECTION_DATE}__al__general__{county_slug(county)}__precinct.csv")
        with open(out_path, "w", newline="") as f:
            w = csv.writer(f)
            w.writerow(["county", "precinct", "office", "district", "party", "candidate", "votes"])
            for r in rows:
                w.writerow([county, r["precinct"], r["office"], r["district"], r["party"], r["candidate"], r["votes"]])
        print(f"{county}: {len(rows)} rows -> {out_path}")
    print("done")


if __name__ == "__main__":
    main()
