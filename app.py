"""
IMR Portfolio Dashboard (Streamlit).

Run:
    streamlit run app.py

Reads data/consolidated.parquet (built by `python src/parser.py`). Lets
leadership scan the health of ~59 RO plants and their membrane modules at a
glance, flag bad modules with tunable rules, and export replacement candidates.

This is descriptive visualisation, not predictive maintenance. Readings are raw:
feed temperature / pressure / TDS are NOT recorded, so values are trended and
flagged as-is, never normalised. The UI says so where it matters.
"""

from __future__ import annotations

import io
from pathlib import Path

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

from src.health import add_flags, load_config, plant_summary
from src.parser import ingest, load_consolidated

DATA_DIR = Path("data")
INPUT_DIR = Path("input")
CONFIG_PATH = Path("config.yaml")

st.set_page_config(page_title="IMR Portfolio Dashboard", page_icon="💧",
                   layout="wide")

STATUS_COLOR = {"green": "#2ecc71", "amber": "#f1c40f", "red": "#e74c3c"}
NORMALISE_CAVEAT = (
    "⚠️ Readings are **raw**. Feed temperature, pressure and TDS are not "
    "recorded in the source files, so values are **not normalised** — treat "
    "trends as indicative, not as salt-passage / normalised-flow."
)


# --------------------------------------------------------------------------- #
# Data loading (cached)
# --------------------------------------------------------------------------- #

@st.cache_data(show_spinner=False)
def get_data() -> pd.DataFrame:
    return load_consolidated(DATA_DIR)


def client_of(plant_name: str) -> str:
    """Crude client grouping = leading word(s) of the tab name."""
    name = str(plant_name).strip()
    first = name.split("(")[0].strip()
    return first.split()[0].title() if first else name


@st.cache_data(show_spinner=False)
def compute(df: pd.DataFrame, config_key: tuple) -> pd.DataFrame:
    """Add flag columns. config_key makes the cache react to slider edits."""
    config = dict(config_key)
    cfg = {
        "conductivity": {
            "relative_multiple": config["relative_multiple"],
            "worst_quartile": config["worst_quartile"],
            "absolute_ceiling": config["absolute_ceiling"],
        },
        "flow": {"relative_fraction": config["relative_fraction"]},
        "colour_breakthrough": True,
        "bypassed_is_flag": config["bypassed_is_flag"],
        "age_watch_months": config["age_watch_months"],
        "plant_status": {"amber_pct": config["amber_pct"], "red_pct": config["red_pct"]},
    }
    out = add_flags(df, cfg)
    out["client"] = out["plant_name"].map(client_of)
    return out


def to_excel_bytes(df: pd.DataFrame, sheet_name: str = "export") -> bytes:
    buf = io.BytesIO()
    safe = df.copy()
    # Excel can't store tz-aware datetimes; drop any tz just in case.
    for col in safe.select_dtypes(include=["datetimetz"]).columns:
        safe[col] = safe[col].dt.tz_localize(None)
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        safe.to_excel(writer, index=False, sheet_name=sheet_name[:31])
    return buf.getvalue()


def export_buttons(df: pd.DataFrame, basename: str, key: str) -> None:
    c1, c2 = st.columns(2)
    c1.download_button("⬇️ CSV", df.to_csv(index=False).encode(),
                       file_name=f"{basename}.csv", mime="text/csv", key=f"csv_{key}")
    c2.download_button("⬇️ Excel", to_excel_bytes(df),
                       file_name=f"{basename}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       key=f"xlsx_{key}")


# --------------------------------------------------------------------------- #
# Sidebar — ingestion, settings panel, filters
# --------------------------------------------------------------------------- #

def sidebar_settings() -> dict:
    st.sidebar.header("⚙️ Settings")
    st.sidebar.caption(
        "These thresholds are **tunable operating choices, not physics**. "
        "Flagging is *relative* — each module is compared to the median of its "
        "own stage on its own plant.")
    base = load_config(CONFIG_PATH)
    c = base["conductivity"]

    rel_mult = st.sidebar.slider(
        "High-cond: × median", 1.0, 5.0, float(c["relative_multiple"]), 0.1,
        help="Flag if conductivity exceeds this multiple of its stage median.")
    worst_q = st.sidebar.checkbox(
        "…AND in worst 25% of stage", value=bool(c["worst_quartile"]))
    use_ceiling = st.sidebar.checkbox("Use absolute ceiling (µS/cm)",
                                      value=c["absolute_ceiling"] is not None)
    ceiling = None
    if use_ceiling:
        default_ceil = int(c["absolute_ceiling"]) if c["absolute_ceiling"] else 3000
        ceiling = st.sidebar.number_input("Ceiling µS/cm", 100, 30000,
                                          default_ceil, 100)

    frac = st.sidebar.slider(
        "Low-flow: < fraction of median", 0.1, 1.0,
        float(base["flow"]["relative_fraction"]), 0.05)
    age_watch = st.sidebar.slider("Age-watch (months)", 12, 180,
                                  int(base["age_watch_months"]), 6)
    bypass_flag = st.sidebar.checkbox("Count bypassed as flagged",
                                      value=bool(base["bypassed_is_flag"]))

    st.sidebar.markdown("**Plant traffic light** (share of modules flagged)")
    amber = st.sidebar.slider("Amber ≥ %", 1, 50, int(base["plant_status"]["amber_pct"]))
    red = st.sidebar.slider("Red ≥ %", amber, 80, int(base["plant_status"]["red_pct"]))

    return {
        "relative_multiple": rel_mult,
        "worst_quartile": worst_q,
        "absolute_ceiling": ceiling,
        "relative_fraction": frac,
        "age_watch_months": age_watch,
        "bypassed_is_flag": bypass_flag,
        "amber_pct": amber,
        "red_pct": red,
    }


# --------------------------------------------------------------------------- #
# Views
# --------------------------------------------------------------------------- #

def view_overview(month_df: pd.DataFrame, cfg_dict: dict) -> None:
    st.subheader("Portfolio overview — scan every plant at a glance")
    cfg = _cfg_obj(cfg_dict)
    summ = plant_summary(month_df, cfg)
    summ = summ.sort_values(["status", "pct_flagged"],
                            key=lambda s: s.map({"red": 0, "amber": 1, "green": 2})
                            if s.name == "status" else s,
                            ascending=[True, False])

    n_red = int((summ.status == "red").sum())
    n_amber = int((summ.status == "amber").sum())
    n_green = int((summ.status == "green").sum())
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Plants", len(summ))
    k2.metric("🔴 Red", n_red)
    k3.metric("🟡 Amber", n_amber)
    k4.metric("🟢 Green", n_green)

    display = summ[["status", "plant_name", "zone", "modules", "n_high_cond",
                    "n_low_flow", "n_colour", "n_bypassed", "pct_flagged",
                    "avg_conductivity", "avg_flow"]].rename(columns={
        "status": "🚦", "plant_name": "Plant", "zone": "Zone",
        "modules": "Modules", "n_high_cond": "High-cond", "n_low_flow": "Low-flow",
        "n_colour": "Colour", "n_bypassed": "Bypassed", "pct_flagged": "% flagged",
        "avg_conductivity": "Avg µS/cm", "avg_flow": "Avg L/hr"})

    def colour_row(row):
        c = STATUS_COLOR.get(
            {"🟢": "green", "🟡": "amber", "🔴": "red"}.get(row["🚦"], ""), "")
        return [f"background-color: {c}33" if c else ""] * len(row)

    display = display.copy()
    display["🚦"] = display["🚦"].map({"green": "🟢", "amber": "🟡", "red": "🔴"})
    st.dataframe(display.style.apply(colour_row, axis=1),
                 use_container_width=True, hide_index=True, height=560)
    st.caption("Traffic light = share of modules flagged high-conductivity OR "
               "low-flow. Sort any column by clicking its header.")
    export_buttons(summ, "portfolio_overview", "overview")


def view_heatmap(month_df: pd.DataFrame, plant_id: str) -> None:
    st.subheader("Module heatmap — bad modules light up")
    dfp = month_df[month_df.plant_id == plant_id].copy()
    if dfp.empty:
        st.info("No modules for this plant/month.")
        return

    metric = st.radio("Colour by", ["Conductivity (µS/cm)", "Flow (L/hr)"],
                      horizontal=True, key="hm_metric")
    is_cond = metric.startswith("Conductivity")
    value_col = "conductivity" if is_cond else "flow_lph"
    colorscale = "Reds" if is_cond else "Blues_r"  # high cond = red; low flow = red-ish

    stages = sorted(dfp.stage.dropna().unique())
    max_n = dfp.groupby("stage").size().max()

    z, text, custom, y_labels = [], [], [], []
    for s in stages:
        rows = dfp[dfp.stage == s].sort_values("module_no")
        zr, tr, cr = [], [], []
        for _, m in rows.iterrows():
            val = m[value_col]
            zr.append(float(val) if pd.notna(val) else None)
            label = f"{int(m.module_no)}"
            if m.bypassed:
                label += "⏸"
            elif m.flag_colour:
                label += "🎨"
            tr.append(label)
            cr.append([
                int(m.module_no),
                "—" if pd.isna(m.flow_lph) else f"{m.flow_lph:.0f}",
                "—" if pd.isna(m.conductivity) else f"{m.conductivity:.0f}",
                "—" if pd.isna(m.age_months) else int(m.age_months),
                m.colour or "—",
                "yes" if m.bypassed else "no",
            ])
        pad = max_n - len(zr)
        zr += [None] * pad
        tr += [""] * pad
        cr += [[None] * 6] * pad
        z.append(zr); text.append(tr); custom.append(cr)
        y_labels.append(f"Stage {int(s)}")

    fig = go.Figure(go.Heatmap(
        z=z, text=text, texttemplate="%{text}", textfont={"size": 11},
        customdata=custom, colorscale=colorscale, y=y_labels,
        hovertemplate=(
            "Module %{customdata[0]}<br>"
            "Flow: %{customdata[1]} L/hr<br>"
            "Cond: %{customdata[2]} µS/cm<br>"
            "Age: %{customdata[3]} mo<br>"
            "Colour: %{customdata[4]}<br>"
            "Bypassed: %{customdata[5]}<extra></extra>"),
        colorbar={"title": "µS/cm" if is_cond else "L/hr"},
        xgap=2, ygap=2,
    ))
    fig.update_xaxes(showticklabels=False)
    fig.update_layout(height=120 + 90 * len(stages), margin=dict(l=60, r=20, t=20, b=20))
    st.plotly_chart(fig, use_container_width=True)
    st.caption("Each cell is a module (number shown). ⏸ = bypassed/offline, "
               "🎨 = colour breakthrough. Hover for full readings. "
               "Higher conductivity → deeper red.")


def view_plant_detail(month_df: pd.DataFrame, plant_id: str) -> None:
    st.subheader("Plant detail — raw rows with flags")
    dfp = month_df[month_df.plant_id == plant_id].copy()
    cols = ["stage", "module_no", "install_date", "age_months", "flow_lph",
            "conductivity", "colour", "bypassed", "flag_high_cond",
            "flag_low_flow", "flag_colour", "flag_age_watch"]
    show = dfp[cols].sort_values(["stage", "module_no"])
    st.dataframe(show, use_container_width=True, hide_index=True, height=420)
    export_buttons(dfp, f"plant_{plant_id}_detail", "detail")


def view_candidates(month_df: pd.DataFrame) -> None:
    st.subheader("Replacement candidates — worst modules first")
    st.caption("Replaces the manual 'Membrane Required' judgement in the MIS tab "
               "with computed numbers. This is the procurement feed.")
    cand = month_df[month_df.flagged].copy()
    cand = cand.sort_values(["flag_high_cond", "severity", "conductivity"],
                            ascending=[False, False, False])

    def reasons(r):
        out = []
        if r.flag_high_cond: out.append("high-cond")
        if r.flag_low_flow: out.append("low-flow")
        if r.flag_colour: out.append("colour")
        if r.flag_bypassed: out.append("bypassed")
        return ", ".join(out)

    cand["reasons"] = cand.apply(reasons, axis=1)
    cols = ["plant_name", "zone", "stage", "module_no", "conductivity",
            "cond_median", "severity", "flow_lph", "age_months", "colour",
            "bypassed", "reasons"]
    show = cand[cols].rename(columns={
        "plant_name": "Plant", "zone": "Zone", "stage": "Stage",
        "module_no": "Mod", "conductivity": "µS/cm", "cond_median": "Stage med.",
        "severity": "× median", "flow_lph": "L/hr", "age_months": "Age mo",
        "colour": "Colour", "bypassed": "Bypass", "reasons": "Why flagged"})
    st.write(f"**{len(cand)}** flagged modules.")
    st.dataframe(show.round({"× median": 2, "µS/cm": 0, "Stage med.": 0, "L/hr": 0}),
                 use_container_width=True, hide_index=True, height=460)
    export_buttons(cand[cols], "replacement_candidates", "cand")


def view_trends(full_df: pd.DataFrame, plant_id: str) -> None:
    st.subheader("Trends over months")
    months = sorted(full_df.month.unique())
    if len(months) < 2:
        st.info("Trend view activates once **≥2 months** are ingested. "
                "Drop another monthly .xlsx into `input/` and re-run ingestion.")
        return
    st.info(NORMALISE_CAVEAT)

    dfp = full_df[full_df.plant_id == plant_id]
    per_month = (dfp.groupby("month")
                 .agg(avg_cond=("conductivity", "mean"),
                      avg_flow=("flow_lph", "mean")).reset_index())
    c1, c2 = st.columns(2)
    c1.plotly_chart(px.line(per_month, x="month", y="avg_cond", markers=True,
                            title="Avg conductivity (µS/cm)"), use_container_width=True)
    c2.plotly_chart(px.line(per_month, x="month", y="avg_flow", markers=True,
                            title="Avg flow (L/hr)"), use_container_width=True)

    mods = sorted(dfp.module_no.dropna().unique())
    if mods:
        mod = st.selectbox("Track a single module", mods, key="trend_mod")
        dm = dfp[dfp.module_no == mod].groupby(["month", "stage"]).agg(
            cond=("conductivity", "mean"), flow=("flow_lph", "mean")).reset_index()
        f = go.Figure()
        f.add_scatter(x=dm.month, y=dm.cond, name="Cond µS/cm", mode="lines+markers")
        f.add_scatter(x=dm.month, y=dm.flow, name="Flow L/hr", mode="lines+markers",
                      yaxis="y2")
        f.update_layout(title=f"Module {mod} over time",
                        yaxis=dict(title="µS/cm"),
                        yaxis2=dict(title="L/hr", overlaying="y", side="right"))
        st.plotly_chart(f, use_container_width=True)


def view_age(scope_df: pd.DataFrame) -> None:
    st.subheader("Module age vs conductivity")
    st.caption("Surfaces whether the oldest modules are the bad ones — an "
               "already-available, genuinely useful insight.")
    d = scope_df.dropna(subset=["age_months", "conductivity"]).copy()
    if d.empty:
        st.info("No age/conductivity data in scope.")
        return
    fig = px.scatter(d, x="age_months", y="conductivity", color="zone",
                     hover_data=["plant_name", "stage", "module_no", "flow_lph"],
                     opacity=0.6, labels={"age_months": "Age (months)",
                                          "conductivity": "Conductivity µS/cm"})
    st.plotly_chart(fig, use_container_width=True)


# --------------------------------------------------------------------------- #
# Helpers
# --------------------------------------------------------------------------- #

def _cfg_obj(cfg_dict: dict) -> dict:
    return {
        "conductivity": {
            "relative_multiple": cfg_dict["relative_multiple"],
            "worst_quartile": cfg_dict["worst_quartile"],
            "absolute_ceiling": cfg_dict["absolute_ceiling"],
        },
        "flow": {"relative_fraction": cfg_dict["relative_fraction"]},
        "colour_breakthrough": True,
        "bypassed_is_flag": cfg_dict["bypassed_is_flag"],
        "age_watch_months": cfg_dict["age_watch_months"],
        "plant_status": {"amber_pct": cfg_dict["amber_pct"], "red_pct": cfg_dict["red_pct"]},
    }


# --------------------------------------------------------------------------- #
# Main
# --------------------------------------------------------------------------- #

def main() -> None:
    st.title("💧 IMR Portfolio Dashboard")
    st.caption("Descriptive health view of industrial RO membrane modules. "
               "Not predictive maintenance — no ML, no normalised flow.")

    df = get_data()
    if df.empty:
        st.warning("No consolidated dataset found in `data/`.")
        st.write("Drop monthly `.xlsx` files in `input/`, then build the dataset:")
        st.code("python src/parser.py", language="bash")
        if INPUT_DIR.exists() and list(INPUT_DIR.glob("*.xlsx")):
            if st.button("▶️ Run ingestion now"):
                with st.spinner("Parsing workbooks…"):
                    ingest(INPUT_DIR, DATA_DIR)
                get_data.clear()
                st.rerun()
        return

    cfg_dict = sidebar_settings()
    flagged = compute(df, tuple(sorted(cfg_dict.items())))

    # Top filters
    months = sorted(flagged.month.unique())
    f1, f2, f3 = st.columns([1, 1, 2])
    month = f1.selectbox("Month", months, index=len(months) - 1)
    zones = ["(all)"] + sorted(flagged.zone.dropna().unique())
    zone = f2.selectbox("Zone", zones)
    clients = ["(all)"] + sorted(flagged.client.dropna().unique())
    client = f3.selectbox("Client", clients)

    scope = flagged.copy()
    if zone != "(all)":
        scope = scope[scope.zone == zone]
    if client != "(all)":
        scope = scope[scope.client == client]
    month_df = scope[scope.month == month]

    tabs = st.tabs(["🏭 Overview", "🔥 Heatmap", "📋 Plant detail",
                    "🛒 Replacement list", "📈 Trends", "⏳ Age"])

    with tabs[0]:
        view_overview(month_df, cfg_dict)

    # Plant picker shared by heatmap / detail / trends
    plant_options = (month_df[["plant_id", "plant_name"]]
                     .drop_duplicates().sort_values("plant_name"))
    plant_label_to_id = dict(zip(plant_options.plant_name, plant_options.plant_id))

    with tabs[1]:
        if plant_label_to_id:
            sel = st.selectbox("Plant", list(plant_label_to_id), key="hm_plant")
            view_heatmap(month_df, plant_label_to_id[sel])
        else:
            st.info("No plants in current filter.")
    with tabs[2]:
        if plant_label_to_id:
            sel = st.selectbox("Plant", list(plant_label_to_id), key="dt_plant")
            view_plant_detail(month_df, plant_label_to_id[sel])
        else:
            st.info("No plants in current filter.")
    with tabs[3]:
        view_candidates(month_df)
    with tabs[4]:
        if plant_label_to_id:
            sel = st.selectbox("Plant", list(plant_label_to_id), key="tr_plant")
            view_trends(scope, plant_label_to_id[sel])
        else:
            st.info("No plants in current filter.")
    with tabs[5]:
        view_age(month_df)

    st.divider()
    st.caption(NORMALISE_CAVEAT)


if __name__ == "__main__":
    main()
