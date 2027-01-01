"""Phone hub: one button per table, plus an editable links list.
Run: streamlit run app.py
Add a table: put a CSV in TABLES_DIR, then refresh.
VIEWS (optional): a table's main columns and starting sort.
"""
import os
from pathlib import Path
import pandas as pd
import streamlit as st

DATA = Path(os.environ.get("TABLES_DIR", "/mnt/tb10/claude/tables"))
LINKS = DATA / "settings" / "links.csv"
VIEWS = {"rapm_1985_1996": {"sort": "rapm", "columns": [
    "player", "year", "team", "rapm", "orapm", "drapm", "rank", "bbr_srs"]}}

def table_page(path):
    def page():
        df = pd.read_csv(path)
        view = VIEWS.get(path.stem, {})
        main = view.get("columns", list(df.columns[:8]))
        if "sort" in view:
            df = df.sort_values(view["sort"], ascending=False)
        st.subheader(path.stem)
        find = st.text_input("Search")
        if find:
            text = df.select_dtypes(exclude="number").astype(str)
            df = df[text.apply(lambda c: c.str.contains(
                find, case=False, regex=False)).any(axis=1)]
        if "year" in df:
            years = st.multiselect("Year", sorted(df["year"].unique()))
            if years:
                df = df[df["year"].isin(years)]
        if st.toggle("Show all columns"):
            main = main + [c for c in df if c not in main]
        st.caption(f"{len(df):,} rows")
        config = {main[0]: st.column_config.Column(pinned=True)}
        if "year" in df:
            config["year"] = st.column_config.NumberColumn(format="%d")
        st.dataframe(df[main], hide_index=True, height=600, column_config=config)
    return page

def home():
    st.subheader("Tables")
    for p in tables:
        st.page_link(p)
    st.subheader("Links")
    links = (pd.read_csv(LINKS, dtype=str) if LINKS.exists() else
             pd.DataFrame({"name": ["Router repo"],
                           "url": ["https://github.com/sereday/router"]}))
    for r in links.itertuples():
        st.link_button(r.name, r.url)
    with st.expander("Edit links"):
        new = st.data_editor(links, num_rows="dynamic", hide_index=True)
        if st.button("Save"):
            new.dropna().to_csv(LINKS, index=False)
            st.rerun()

st.set_page_config(page_title="Hub", layout="wide")
tables = [st.Page(table_page(f), title=f.stem, url_path=f.stem)
          for f in sorted(DATA.glob("*.csv"))]
st.navigation([st.Page(home, title="Home", default=True)] + tables).run()
