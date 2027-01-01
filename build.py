"""Build one player-season table from the Historical RAPM workbook.
1 stack player tabs + year   2 team sums of player counting stats
3 sheet standings validation 4 Basketball Reference team stats + SRS
5 save player_team_seasons.csv
Run: python -I build.py SHEET_ID   (ID is optional once raw/sheet.xlsx exists)
Year = season END year. Downloads are cached in raw/.
Any join that changes the row count, or misses a team, stops the run."""
import io, re, sys, time
from collections import Counter
from pathlib import Path
import openpyxl, pandas as pd, requests

SHEET = sys.argv[1] if len(sys.argv) > 1 else ""
MISSING = {1995}  # no 1994-95 tabs in the workbook; empty this if added
YEARS = [y for y in range(1985, 1997) if y not in MISSING]
HERE = Path(__file__).parent
RAW, OUT = HERE / "raw", HERE / "player_team_seasons.csv"
RAW.mkdir(exist_ok=True)
if not SHEET and not (RAW / "sheet.xlsx").exists():
    raise SystemExit("Usage: python -I build.py SHEET_ID")
COUNTS = ["o_poss", "o_pts", "d_poss", "d_pts"]
PCOLS = ["rank", "player", "tm", *COUNTS, "orapm", "drapm", "rapm", "low", "high"]
VCOLS = ["team_name"] + [f"val_{k}_{r}" for k in
         ("sample", "mle", "bayes", "actual") for r in "wl"]
KEY = ["year", "team"]
CODES = {"atlanta": "ATL", "boston": "BOS", "charlotte": "CHH", "chicago": "CHI",
 "cleveland": "CLE", "dallas": "DAL", "denver": "DEN", "detroit": "DET",
 "golden state": "GSW", "houston": "HOU", "indiana": "IND", "kansas city": "KCK",
 "la clippers": "LAC", "la lakers": "LAL", "miami": "MIA", "milwaukee": "MIL",
 "minnesota": "MIN", "new jersey": "NJN", "new york": "NYK", "orlando": "ORL",
 "philadelphia": "PHI", "phoenix": "PHX", "portland": "POR", "sacramento": "SAC",
 "san antonio": "SAS", "seattle": "SEA", "toronto": "TOR", "utah": "UTA",
 "vancouver": "VAN", "washington": "WSB"}
ALIAS = {"WAS": "WSB", "CHA": "CHH", "PHO": "PHX", "GOS": "GSW", "SAN": "SAS",
         "UTH": "UTA", "PHL": "PHI", "KCK": "KCK"}

def code(name):
    """Team name or abbreviation -> one shared code."""
    s = str(name).replace("*", "").strip()
    if re.fullmatch(r"[A-Z]{3}", s):
        return ALIAS.get(s, s)
    s = s.lower().replace("los angeles", "la").replace("l.a.", "la")
    for city, c in CODES.items():
        if s.startswith(city):
            return c
    raise SystemExit(f"Unknown team: {name!r}")

def num(x):
    try:
        return float(str(x).replace(",", "").replace("\u2212", "-").replace("+", ""))
    except ValueError:
        return None

def fetch(url, path):
    if not path.exists():
        r = requests.get(url, timeout=60, headers={"User-Agent": "Mozilla/5.0"})
        if r.status_code != 200:
            raise SystemExit(f"HTTP {r.status_code}: open {url} in a browser, "
                             f"save the page as {path}, then rerun")
        path.write_bytes(r.content)
        time.sleep(4)  # Basketball Reference rate limit
    return path.read_bytes()

def join(left, right, label):
    dup = right.duplicated(KEY)
    if dup.any():
        raise SystemExit(f"{label}: duplicate teams\n{right.loc[dup, KEY]}")
    out = left.merge(right, on=KEY, how="left", validate="m:1", indicator=True)
    miss = out.loc[out["_merge"] != "both", KEY].drop_duplicates()
    if len(out) != len(left) or len(miss):
        raise SystemExit(f"{label}: {len(left)} -> {len(out)} rows, unmatched:\n{miss}")
    print(f"{label}: {len(out)} rows, all teams matched")
    return out.drop(columns="_merge")

# 1. Read every tab and stack the player tabs
data = fetch(f"https://docs.google.com/spreadsheets/d/{SHEET}/export?format=xlsx",
             RAW / "sheet.xlsx")
if data[:2] != b"PK":
    (RAW / "sheet.xlsx").unlink()
    raise SystemExit("Not an Excel file: is link sharing still on?")
players, vals = [], []
for ws in openpyxl.load_workbook(io.BytesIO(data), data_only=True):
    rows = [[c for c in r if c is not None and str(c).strip()]
            for r in ws.iter_rows(values_only=True)]
    p = [r for r in rows if len(r) == 12 and num(r[0]) is not None
         and re.fullmatch(r"[A-Z]{3}", str(r[2]).strip())]
    v = [r for r in rows if len(r) == 9 and num(r[0]) is None
         and all(num(x) is not None for x in r[1:])]
    if not p and not v:
        print(f"{ws.title}: skipped (pooled or no table)")
        continue
    text = " ".join(str(c) for r in rows for c in r)
    found = (re.findall(r"(19\d\d)\s*[\u2013\u2014-]\s*\d\d\s+NBA\s+season", text)
             or re.findall(r"(19\d\d)\s*[\u2013\u2014-]\s*\d\d(?!\d)", text))
    if not found:
        raise SystemExit(f"{ws.title}: no season found")
    year = int(Counter(found).most_common(1)[0][0]) + 1
    print(f"{ws.title}: {year}, {len(p)} players, {len(v)} validation teams")
    if p:
        d = pd.DataFrame(p, columns=PCOLS)
        for c in PCOLS:
            if c not in ("player", "tm"):
                d[c] = d[c].map(num)
        if d["rank"].tolist() != list(range(1, len(d) + 1)):
            raise SystemExit(f"{ws.title}: ranks have gaps, so rows were missed")
        players.append(d.assign(year=year, tab=ws.title))
    if v:
        d = pd.DataFrame(v, columns=VCOLS)
        d[VCOLS[1:]] = d[VCOLS[1:]].map(num)
        vals.append(d.assign(year=year))
for label, group in (("player", players), ("validation", vals)):
    got = sorted(int(d["year"].iloc[0]) for d in group)
    if got != list(YEARS):
        raise SystemExit(f"{label} tabs cover {got}, expected {list(YEARS)} once each")
df = pd.concat(players, ignore_index=True)
df["team"] = df["tm"].map(code)
n = len(df)
print(f"Stacked: {n} rows")

# 2. Team sums of player counting stats
sums = df.groupby(KEY, as_index=False)[COUNTS].sum()
df = join(df, sums.rename(columns={c: f"team_sum_{c}" for c in COUNTS}), "Team sums")

# 3. Standings validation
val = pd.concat(vals, ignore_index=True)
val["team"] = val["team_name"].map(code)
df = join(df, val.drop(columns="team_name"), "Validation")

# 4. Full-season team stats: Basketball Reference data via Sumitro Datta's
# GitHub CSVs, because Basketball Reference blocks scripts (HTTP 403)
DATA = ("https://raw.githubusercontent.com/sumitrodatta/"
        "bball-reference-datasets/master/Data/")
def team_stats(name, pre):
    t = pd.read_csv(io.BytesIO(fetch(DATA + name.replace(" ", "%20"), RAW / name)))
    t = t[t["season"].isin(YEARS) & (t["lg"] == "NBA")
          & (t["team"] != "League Average")].copy()
    t["team"] = t["abbreviation"].map(code)
    t = t.rename(columns={"season": "year"}).drop(columns=["lg", "abbreviation"])
    if pre != "bbr_":
        t = t.drop(columns="playoffs")
    return t.rename(columns={c: pre + c.removeprefix("opp_") if pre == "bbr_opp_"
                             else pre + c for c in t if c not in KEY})
for name, pre in (("Team Summaries.csv", "bbr_"), ("Team Totals.csv", "bbr_tot_"),
                  ("Opponent Totals.csv", "bbr_opp_")):
    df = join(df, team_stats(name, pre), name)

# 5. Final checks and save
bad = df[df["val_actual_w"] != pd.to_numeric(df["bbr_w"])]
print("Sheet vs BBR wins that differ:",
      bad[KEY + ["val_actual_w", "bbr_w"]].drop_duplicates().to_string() if len(bad) else "none")
assert len(df) == n and df["bbr_srs"].notna().all()
df.to_csv(OUT, index=False)
print(f"Saved {len(df)} rows x {df.shape[1]} columns: {OUT}")
