"""
State registration dashboard (uploaded workbook only, or compare 2 uploaded states).
Open in PyCharm and run: streamlit run app.py
"""

from __future__ import annotations

import shutil
import tempfile
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st

REQUIRED_COLUMNS = [
    "Registration Date",
    "Age",
    "Zip",
    "Retention",
    "Acct Number",
    "Season",
    "Sport",
    "Gender",
    "City",
]


def _load_workbook_path(path: Path) -> Path:
    """Return a readable path; copy to temp if the file is locked (e.g. open in Excel)."""
    try:
        with open(path, "rb"):
            pass
        return path
    except OSError:
        td = Path(tempfile.mkdtemp(prefix="dash_lock_"))
        dest = td / path.name
        shutil.copy2(path, dest)
        return dest


@st.cache_data(show_spinner=False)
def load_registrations(xlsx_path: str, sheet_detail: str) -> pd.DataFrame:
    path = _load_workbook_path(Path(xlsx_path))
    return pd.read_excel(path, sheet_name=sheet_detail, engine="openpyxl")


@st.cache_data(show_spinner=False)
def list_sheet_names(xlsx_path: str) -> list[str]:
    path = _load_workbook_path(Path(xlsx_path))
    return pd.ExcelFile(path, engine="openpyxl").sheet_names


def registration_year(s: pd.Series) -> pd.Series:
    """Compute registration year from Excel serial dates OR date strings."""
    s_num = pd.to_numeric(s, errors="coerce")
    if s_num.notna().mean() >= 0.5:
        dt = pd.to_datetime(s_num, unit="D", origin="1899-12-30", errors="coerce")
    else:
        dt = pd.to_datetime(s, errors="coerce")
    return dt.dt.year


def age_group(age: pd.Series) -> pd.Series:
    a = pd.to_numeric(age, errors="coerce")
    bins = [0, 5, 7, 9, 11, 13, 100]
    labels = ["<=5", "6-7", "8-9", "10-11", "12-13", "14+"]
    return pd.cut(a, bins=bins, labels=labels, right=True)


def preprocess(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()

    for col in REQUIRED_COLUMNS:
        if col not in out.columns:
            out[col] = pd.NA

    out["RegYear"] = registration_year(out["Registration Date"])
    out["AgeGroup"] = age_group(out["Age"])

    raw_zip = out["Zip"]
    z_num = pd.to_numeric(raw_zip, errors="coerce")

    zip_clean = pd.Series(pd.NA, index=out.index, dtype="object")
    mask_num = z_num.notna() & (z_num > 0)
    zip_clean.loc[mask_num] = z_num.loc[mask_num].apply(lambda x: f"{int(round(float(x))):05d}"[-5:])

    # Fallback for strings like "78701-1234" or "STATE 78701"
    digits = raw_zip.astype(str).str.replace(r"\D+", "", regex=True)
    mask_str = zip_clean.isna() & digits.notna() & digits.str.len().between(1, 5)
    zip_clean.loc[mask_str] = digits.loc[mask_str].str.zfill(5)

    out["ZipClean"] = zip_clean

    out["Retention"] = pd.to_numeric(out["Retention"], errors="coerce")
    out["Acct Number"] = out["Acct Number"].astype(str)
    return out


def persist_uploaded_file(uploaded, key_prefix: str) -> str:
    sig_key = f"upload_sig_{key_prefix}"
    path_key = f"upload_path_{key_prefix}"
    sig = (uploaded.name, uploaded.size)
    if st.session_state.get(sig_key) != sig:
        td = Path(tempfile.mkdtemp(prefix=f"upload_{key_prefix}_"))
        tmp_path = td / uploaded.name
        tmp_path.write_bytes(uploaded.getvalue())
        st.session_state[path_key] = str(tmp_path)
        st.session_state[sig_key] = sig
    return st.session_state[path_key]


def choose_load_path(path_in: str, uploaded, key_prefix: str) -> str | None:
    if uploaded is not None:
        return persist_uploaded_file(uploaded, key_prefix)
    if path_in and Path(path_in).is_file():
        return path_in
    return None


@st.cache_data(show_spinner=False)
def choose_best_detail_sheet(xlsx_path: str, sheet_names: list[str]) -> str:
    """
    Auto-pick the row-level registrations sheet by scoring header column matches.
    """
    if not sheet_names:
        raise ValueError("No sheets found in workbook.")

    best_sheet = sheet_names[0]
    best_score = -1

    # Score a reasonable number of sheets for performance
    candidates = sheet_names[:80]
    path = _load_workbook_path(Path(xlsx_path))

    for s in candidates:
        try:
            head = pd.read_excel(path, sheet_name=s, nrows=0, engine="openpyxl")
            cols = set(map(str, head.columns.tolist()))
            score = sum(1 for c in REQUIRED_COLUMNS if c in cols)
            if score > best_score:
                best_score = score
                best_sheet = s
        except Exception:
            continue

    return best_sheet


def apply_filters(df: pd.DataFrame, seasons, sports, genders, age_groups, cities, zips) -> pd.DataFrame:
    m = pd.Series(True, index=df.index)
    if seasons:
        m &= df["Season"].isin(seasons)
    if sports:
        m &= df["Sport"].isin(sports)
    if genders:
        m &= df["Gender"].isin(genders)
    if age_groups:
        m &= df["AgeGroup"].astype(str).isin(age_groups)
    if cities:
        m &= df["City"].isin(cities)
    if zips:
        m &= df["ZipClean"].isin(zips)
    return df.loc[m]


def retention_by_year(df: pd.DataFrame) -> pd.DataFrame:
    g = (
        df.dropna(subset=["RegYear"])
        .groupby("RegYear", as_index=False)
        .agg(Registrations=("Acct Number", "count"), RetentionRate=("Retention", "mean"))
    )
    g["RetentionRate"] = (g["RetentionRate"] * 100).round(2)
    return g.sort_values("RegYear")


def yoy_retention_metrics(rate_df: pd.DataFrame) -> tuple[float | None, float | None, float | None]:
    if len(rate_df) < 2:
        return None, None, None
    last = rate_df.iloc[-1]
    prev = rate_df.iloc[-2]
    r_curr = float(last["RetentionRate"])
    r_prev = float(prev["RetentionRate"])
    return r_curr, r_prev, round(r_curr - r_prev, 2)


def draw_dashboard(df: pd.DataFrame, title_suffix: str) -> None:
    with st.sidebar:
        st.header("Filters")
        seasons = st.multiselect("Season", sorted(df["Season"].dropna().astype(str).unique()))
        sports = st.multiselect("Sport", sorted(df["Sport"].dropna().astype(str).unique()))
        genders = st.multiselect("Gender", sorted(df["Gender"].dropna().astype(str).unique()))
        age_opts = sorted(df["AgeGroup"].dropna().astype(str).unique())
        age_sel = st.multiselect("Age group", age_opts)
        top_n_zip = st.slider("Top N zip codes (tables)", 5, 40, 15)
        top_n_city = st.slider("Top N cities (tables)", 5, 40, 15)
        cities_pick = st.multiselect("City (optional filter)", sorted(df["City"].dropna().astype(str).unique()))
        zips_pick = st.multiselect("Zip (optional filter)", sorted(df["ZipClean"].dropna().astype(str).unique()))

    filtered = apply_filters(df, seasons, sports, genders, age_sel, cities_pick, zips_pick)
    rate_df = retention_by_year(filtered)
    r_curr, _r_prev, delta_pp = yoy_retention_metrics(rate_df)

    st.subheader(f"KPI snapshot ({title_suffix})")
    m1, m2, m3, m4 = st.columns(4)
    with m1:
        st.metric("Registrations (filtered)", f"{len(filtered):,}")
    with m2:
        st.metric(
            "Retention rate (filtered)",
            f"{filtered['Retention'].mean() * 100:.2f}%" if filtered["Retention"].notna().any() else "-",
        )
    with m3:
        if r_curr is not None:
            st.metric(
                "Latest year retention",
                f"{r_curr:.2f}%",
                delta=f"{delta_pp:+.2f} pp vs prior year" if delta_pp is not None else None,
            )
        else:
            st.metric("Latest year retention", "-")
    with m4:
        st.metric("Unique accounts (filtered)", f"{filtered['Acct Number'].nunique():,}")

    st.subheader("Year-to-year retention rate")
    if rate_df.empty:
        st.info("No rows with a valid registration year after filters.")
    else:
        fig_line = px.line(
            rate_df,
            x="RegYear",
            y="RetentionRate",
            markers=True,
            title="Customer retention rate by registration year",
            labels={"RegYear": "Registration year", "RetentionRate": "Retention %"},
        )
        fig_line.update_layout(yaxis=dict(range=[0, max(100, rate_df["RetentionRate"].max() * 1.1)]))
        st.plotly_chart(fig_line, use_container_width=True)
        st.dataframe(rate_df, use_container_width=True, hide_index=True)

    st.subheader("Location size: zip code and city")
    c1, c2 = st.columns(2)
    with c1:
        zip_counts = (
            filtered.dropna(subset=["ZipClean"])
            .groupby("ZipClean", as_index=False)
            .agg(Registrations=("Acct Number", "count"), UniqueAccounts=("Acct Number", "nunique"))
            .sort_values("Registrations", ascending=False)
            .head(top_n_zip)
        )
        st.markdown("**Top zip codes by volume**")
        st.dataframe(zip_counts, use_container_width=True, hide_index=True)
        if not zip_counts.empty:
            st.plotly_chart(
                px.bar(zip_counts.iloc[::-1], x="Registrations", y="ZipClean", orientation="h"),
                use_container_width=True,
            )

    with c2:
        city_counts = (
            filtered.dropna(subset=["City"])
            .groupby("City", as_index=False)
            .agg(Registrations=("Acct Number", "count"), UniqueAccounts=("Acct Number", "nunique"))
            .sort_values("Registrations", ascending=False)
            .head(top_n_city)
        )
        st.markdown("**Top cities by volume**")
        st.dataframe(city_counts, use_container_width=True, hide_index=True)
        if not city_counts.empty:
            st.plotly_chart(
                px.bar(city_counts.iloc[::-1], x="Registrations", y="City", orientation="h"),
                use_container_width=True,
            )

    st.subheader("Granularity: sport, age group, gender")
    g1, g2, g3 = st.columns(3)
    with g1:
        sport_break = (
            filtered.groupby("Sport", as_index=False)
            .agg(Registrations=("Acct Number", "count"))
            .sort_values("Registrations", ascending=False)
        )
        st.dataframe(sport_break, use_container_width=True, hide_index=True)
    with g2:
        age_break = (
            filtered.dropna(subset=["AgeGroup"])
            .groupby("AgeGroup", as_index=False)
            .agg(Registrations=("Acct Number", "count"))
            .sort_values("Registrations", ascending=False)
        )
        st.dataframe(age_break, use_container_width=True, hide_index=True)
    with g3:
        gen_break = (
            filtered.groupby("Gender", as_index=False)
            .agg(Registrations=("Acct Number", "count"))
            .sort_values("Registrations", ascending=False)
        )
        st.dataframe(gen_break, use_container_width=True, hide_index=True)

    st.subheader("Sports mix (pie)")
    pie_df = (
        filtered.groupby("Sport", as_index=False)
        .agg(Registrations=("Acct Number", "count"))
        .query("Registrations > 0")
    )
    if pie_df.empty:
        st.info("No data for pie chart with current filters.")
    else:
        fig_pie = px.pie(
            pie_df,
            names="Sport",
            values="Registrations",
            title="Location sports breakdown (share of registrations)",
            hole=0.35,
        )
        fig_pie.update_traces(textposition="inside", textinfo="percent+label")
        st.plotly_chart(fig_pie, use_container_width=True)


def main() -> None:
    st.set_page_config(page_title="State Data Dashboard", layout="wide")
    st.title("State registration dashboard")
    st.caption("Upload any state workbook OR upload two and compare · retention · zip/city · sport/age/gender")

    with st.sidebar:
        mode = st.selectbox(
            "Mode",
            ["Uploaded (Any State)", "Both (Compare 2 States)"],
            index=0,
        )
        st.header("Data source")

    if mode == "Uploaded (Any State)":
        with st.sidebar:
            uploaded = st.file_uploader("Upload workbook", type=["xlsx"], key="up_any")
            path_in = st.text_input("Optional local path instead", value="", key="path_any")

        load_path = choose_load_path(path_in, uploaded, "any_state")
        if not load_path:
            st.warning("Upload a workbook (or provide a valid path) to continue.")
            st.stop()

        sheets = list_sheet_names(load_path)
        best_sheet = choose_best_detail_sheet(load_path, sheets)

        with st.sidebar:
            selected_sheet = st.selectbox(
                "Detail sheet",
                sheets,
                index=sheets.index(best_sheet) if best_sheet in sheets else 0,
                help="Pick the sheet that contains row-level registrations.",
            )
            custom_state = st.text_input("State label", value="Uploaded State")

        raw = load_registrations(load_path, selected_sheet)
        df = preprocess(raw)
        df["State"] = custom_state.strip() or "Uploaded State"
        label = f"{df['State'].iloc[0]} ({selected_sheet})"
        draw_dashboard(df, label)
        return

    # Both (Compare 2 States)
    with st.sidebar:
        st.subheader("State A")
        up_a = st.file_uploader("Upload workbook (A)", type=["xlsx"], key="up_a")
        path_a = st.text_input("Optional local path (A)", value="", key="path_a")
        label_a = st.text_input("State label (A)", value="State A", key="label_a")

        st.divider()

        st.subheader("State B")
        up_b = st.file_uploader("Upload workbook (B)", type=["xlsx"], key="up_b")
        path_b = st.text_input("Optional local path (B)", value="", key="path_b")
        label_b = st.text_input("State label (B)", value="State B", key="label_b")

    load_a = choose_load_path(path_a, up_a, "state_a")
    load_b = choose_load_path(path_b, up_b, "state_b")

    if not load_a or not load_b:
        st.info("Upload both workbooks (A and B) to begin comparing.")
        st.stop()

    sheets_a = list_sheet_names(load_a)
    sheets_b = list_sheet_names(load_b)
    best_a = choose_best_detail_sheet(load_a, sheets_a)
    best_b = choose_best_detail_sheet(load_b, sheets_b)

    with st.sidebar:
        sheet_a = st.selectbox("Detail sheet (A)", sheets_a, index=sheets_a.index(best_a) if best_a in sheets_a else 0)
        sheet_b = st.selectbox("Detail sheet (B)", sheets_b, index=sheets_b.index(best_b) if best_b in sheets_b else 0)

    raw_a = load_registrations(load_a, sheet_a)
    raw_b = load_registrations(load_b, sheet_b)
    df_a = preprocess(raw_a)
    df_b = preprocess(raw_b)

    df_a["State"] = label_a.strip() or "State A"
    df_b["State"] = label_b.strip() or "State B"

    # Show comparison + each state dashboard (keeps your visuals basically the same)
    tab_cmp, tab_a, tab_b = st.tabs(["Comparison", df_a["State"].iloc[0], df_b["State"].iloc[0]])

    with tab_cmp:
        st.subheader("Retention comparison (overlay)")
        rate_a = retention_by_year(df_a).assign(State=df_a["State"].iloc[0])
        rate_b = retention_by_year(df_b).assign(State=df_b["State"].iloc[0])
        overlay = pd.concat([rate_a, rate_b], ignore_index=True)

        if overlay.empty:
            st.info("Not enough data to plot retention comparison.")
        else:
            fig = px.line(
                overlay,
                x="RegYear",
                y="RetentionRate",
                color="State",
                markers=True,
                title="Customer retention rate comparison by registration year",
                labels={"RegYear": "Registration year", "RetentionRate": "Retention %"},
            )
            fig.update_layout(yaxis=dict(range=[0, max(100, overlay["RetentionRate"].max() * 1.1)]))
            st.plotly_chart(fig, use_container_width=True)

        c1, c2, c3 = st.columns(3)
        rA_curr, _, _ = yoy_retention_metrics(rate_a)
        rB_curr, _, _ = yoy_retention_metrics(rate_b)
        with c1:
            st.metric(df_a["State"].iloc[0], f"{rA_curr:.2f}%" if rA_curr is not None else "-")
        with c2:
            st.metric(df_b["State"].iloc[0], f"{rB_curr:.2f}%" if rB_curr is not None else "-")
        with c3:
            if rA_curr is not None and rB_curr is not None:
                st.metric("A - B (pp)", f"{(rA_curr - rB_curr):+.2f} pp")
            else:
                st.metric("A - B (pp)", "-")

    with tab_a:
        draw_dashboard(df_a, f"{df_a['State'].iloc[0]} ({sheet_a})")

    with tab_b:
        draw_dashboard(df_b, f"{df_b['State'].iloc[0]} ({sheet_b})")


if __name__ == "__main__":
    main()
