"""
State registration dashboard (TX, CA, both, or uploaded workbook).
Open in PyCharm and run: streamlit run app.py
"""

from __future__ import annotations

import shutil
import tempfile
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st

STATE_CONFIG = {
    "Texas": {
        "default_xlsx": Path.home() / "OneDrive" / "Desktop" / "TX Data 2023-2026.xlsx",
        "sheet_detail": "TX 2023-2026",
    },
    "California": {
        "default_xlsx": Path.home() / "OneDrive" / "Desktop" / "CA Data 2023-2026.xlsx",
        "sheet_detail": "CA 2023-2026",
    },
}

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
    """Registration Date is stored as Excel serial floats in these workbooks."""
    return pd.to_datetime(s, unit="D", origin="1899-12-30", errors="coerce").dt.year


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

    z = pd.to_numeric(out["Zip"], errors="coerce")
    out["ZipClean"] = z.map(
        lambda x: f"{int(round(float(x))):05d}"[-5:] if pd.notna(x) and float(x) > 0 else pd.NA
    )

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


def choose_default_sheet(sheet_names: list[str]) -> str:
    preferred = [s for s in sheet_names if "202" in s and any(x in s.lower() for x in ["tx", "ca", "data"])]
    if preferred:
        return preferred[0]
    return sheet_names[0]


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
    st.caption("TX + CA + uploaded state support · retention · zip/city · sport/age/gender")

    with st.sidebar:
        mode = st.selectbox(
            "Location",
            ["Texas", "California", "Both (TX+CA)", "Uploaded (Any State)"],
            index=0,
        )
        st.header("Data source")

    frames: list[pd.DataFrame] = []
    label = mode

    if mode in ("Texas", "California"):
        cfg = STATE_CONFIG[mode]
        default_xlsx = cfg["default_xlsx"]
        default = str(default_xlsx) if default_xlsx.is_file() else ""
        with st.sidebar:
            path_in = st.text_input("Path to workbook", value=default, key=f"path_{mode}")
            uploaded = st.file_uploader("Or upload workbook", type=["xlsx"], key=f"up_{mode}")
        load_path = choose_load_path(path_in, uploaded, mode.lower())
        if not load_path:
            st.warning(f"Provide a file path or upload the {mode} workbook.")
            st.stop()
        raw = load_registrations(load_path, cfg["sheet_detail"])
        df = preprocess(raw)
        df["State"] = mode
        frames.append(df)

    elif mode == "Both (TX+CA)":
        loaded_any = False
        for state_name in ("Texas", "California"):
            cfg = STATE_CONFIG[state_name]
            default_xlsx = cfg["default_xlsx"]
            default = str(default_xlsx) if default_xlsx.is_file() else ""
            with st.sidebar:
                st.markdown(f"**{state_name} source**")
                path_in = st.text_input("Path", value=default, key=f"path_both_{state_name}")
                uploaded = st.file_uploader(
                    "Or upload workbook",
                    type=["xlsx"],
                    key=f"up_both_{state_name}",
                )
            load_path = choose_load_path(path_in, uploaded, f"both_{state_name.lower()}")
            if not load_path:
                continue
            try:
                raw = load_registrations(load_path, cfg["sheet_detail"])
                df = preprocess(raw)
                df["State"] = state_name
                frames.append(df)
                loaded_any = True
            except Exception as exc:
                st.warning(f"Skipping {state_name}: {exc}")

        if not loaded_any:
            st.warning("Upload at least one workbook (TX and/or CA), or provide valid paths.")
            st.stop()

    else:  # Uploaded (Any State)
        with st.sidebar:
            uploaded = st.file_uploader("Upload any state workbook", type=["xlsx"], key="up_any")
            path_in = st.text_input("Optional local path instead", value="", key="path_any")

        load_path = choose_load_path(path_in, uploaded, "any_state")
        if not load_path:
            st.warning("Upload a workbook (or provide a valid path) to continue.")
            st.stop()

        sheets = list_sheet_names(load_path)
        default_sheet = choose_default_sheet(sheets)
        with st.sidebar:
            selected_sheet = st.selectbox(
                "Detail sheet",
                sheets,
                index=sheets.index(default_sheet),
                help="Pick the sheet that contains row-level registrations.",
            )
            custom_state = st.text_input("State label", value="Uploaded State")

        raw = load_registrations(load_path, selected_sheet)
        df = preprocess(raw)
        df["State"] = custom_state.strip() or "Uploaded State"
        frames.append(df)
        label = f"{df['State'].iloc[0]} ({selected_sheet})"

    combined = pd.concat(frames, ignore_index=True)
    draw_dashboard(combined, label)


if __name__ == "__main__":
    main()