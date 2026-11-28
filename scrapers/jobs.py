"""
TPB job postings: sales-force build-out (target 330-350 reps) and Louisville plant hiring.

TPB's postings live in ClearCompany (tenant 'tpbi'; found via the clrco.com address in TPB's job-scam
notice). Public feed: GET https://tpbi.clearcompany.com/api/v1/careers/jobs with header API-ShortName: tpbi.
Other ATS types are kept below in case TPB switches.
  Workday:    URL like https://<tenant>.wd1.myworkdayjobs.com/wday/cxs/<tenant>/<site>/jobs  (POST)
  Greenhouse: URL like https://boards-api.greenhouse.io/v1/boards/<board>/jobs               (GET)
  Other:      set ATS="html" and URL to the careers page; tables are read with pandas.

Run:  python -m scrapers.jobs
Output: data/jobs/<date>.csv with category flags; prints counts and new postings vs last run
"""
import re
import pandas as pd
import requests
from .common import get, out_path, DATA, TODAY

ATS = "clearcompany"   # "clearcompany" | "workday" | "greenhouse" | "html"
URL = "https://tpbi.clearcompany.com/api/v1/careers/jobs"
CC_SHORTNAME = "tpbi"

SALES = re.compile(r"territory|sales|account (?:manager|executive|rep)|business manager|tbsm|trade market", re.I)
PLANT = re.compile(r"production|operator|manufactur|quality|qa\b|maintenance|technician|plant|line lead", re.I)

def pull():
    if ATS == "clearcompany":
        js = get(URL, headers={"API-ShortName": CC_SHORTNAME, "Accept": "application/json"}).json()
        return [{"title": j["PositionTitle"].strip(), "location": (j.get("OfficeName") or "").strip(),
                 "department": (j.get("DepartmentName") or "").strip(), "posted": (j.get("OpenDate") or "")[:10],
                 "url": j.get("ApplyUrl"), "id": j.get("Id")} for j in js]
    if ATS == "greenhouse":
        js = get(URL).json()
        return [{"title": j["title"], "location": j.get("location", {}).get("name"),
                 "posted": j.get("updated_at"), "url": j.get("absolute_url")} for j in js["jobs"]]
    if ATS == "workday":
        out, offset = [], 0
        while True:
            r = requests.post(URL, json={"limit": 20, "offset": offset, "searchText": ""}, timeout=30)
            r.raise_for_status()
            posts = r.json().get("jobPostings", [])
            if not posts: break
            out += [{"title": p["title"], "location": p.get("locationsText"),
                     "posted": p.get("postedOn"), "url": p.get("externalPath")} for p in posts]
            offset += 20
        return out
    if ATS == "html":
        tables = pd.read_html(get(URL).text)
        return tables[0].to_dict("records")
    raise SystemExit("Set ATS and URL first (see docstring).")

def main():
    df = pd.DataFrame(pull())
    df["is_sales"] = df.title.str.contains(SALES, na=False)
    df["is_plant"] = df.title.str.contains(PLANT, na=False)
    df["is_louisville"] = df.location.astype(str).str.contains("Louisville", case=False) | \
        df.title.str.contains("Louisville", case=False)
    df.to_csv(out_path("jobs"), index=False)
    print(f"Open postings: {len(df)} | sales: {df.is_sales.sum()} | "
          f"Louisville plant roles: {(df.is_plant & df.is_louisville).sum()}")
    cols = [c for c in ["posted", "title", "location", "department"] if c in df]
    for label, mask in [("Sales roles", df.is_sales), ("Louisville production/QA/maintenance", df.is_plant & df.is_louisville),
                        ("Other", ~df.is_sales & ~(df.is_plant & df.is_louisville))]:
        print(f"\n{label} ({int(mask.sum())}):"); print(df[mask][cols].sort_values(cols[0]).to_string(index=False) if mask.any() else "  none")
    prev = sorted(p for p in (DATA / "jobs").glob("20*.csv") if p.stem != TODAY)
    if prev:
        old = pd.read_csv(prev[-1])
        new = df[~df.title.add(df.location.astype(str)).isin(old.title.add(old.location.astype(str)))]
        print(f"New since {prev[-1].stem}: {len(new)}\n", new[["title", "location"]].to_string(index=False))

if __name__ == "__main__":
    main()
