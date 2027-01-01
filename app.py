"""Phone-friendly RAPM table: search, filter by season, tap a header to sort.
Run: streamlit run app.py   (needs player_team_seasons.csv from build.py)
"""
from pathlib import Path
import pandas as pd
import streamlit as st

CSV = Path(__file__).with_name("player_team_seasons.csv")
MAIN = ["player", "year", "team", "rapm", "orapm", "drapm", "rank", "bbr_srs"]

st.set_page_config(page_title="Historical RAPM", layout="wide")
df = pd.read_csv(CSV).sort_values("rapm", ascending=False)

find = st.text_input("Player or team")
years = st.multiselect("Season (end year)", sorted(df["year"].unique()))
show_all = st.toggle("Show all columns")

if find:
    text = df["player"].astype(str) + " " + df["team"].astype(str)
    df = df[text.str.contains(find, case=False, regex=False)]
if years:
    df = df[df["year"].isin(years)]

cols = MAIN + [c for c in df if c not in MAIN] if show_all else MAIN
st.caption(f"{len(df):,} rows")
st.dataframe(df[cols], hide_index=True, height=600, column_config={
    "player": st.column_config.Column(pinned=True),
    "year": st.column_config.NumberColumn(format="%d")})
