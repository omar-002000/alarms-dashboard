# app.py — Alarms Dashboard (Enhanced)
import time
from datetime import datetime
import hashlib
import io
import numpy as np
import pandas as pd
import altair as alt
import streamlit as st

# Optional auto-rerun
try:
    from streamlit_autorefresh import st_autorefresh
    AUTORF_AVAILABLE = True
except Exception:
    AUTORF_AVAILABLE = False

st.set_page_config(page_title="Alarms Dashboard", layout="wide", initial_sidebar_state="expanded")
st.write(":white_check_mark: App booted at", datetime.now().strftime("%H:%M:%S"))

# ---------------- Constants ----------------
SEVERITY_ORDER = ["critical", "major", "minor", "warning", "info"]
SEVERITY_EMOJI = {
    "critical": "🟥",
    "major":    "🟧",
    "minor":    "🟨",
    "warning":  "🟦",
    "info":     "🟩",
}
DEFAULT_COLUMNS = [
    "severity","neId","neName","fdn","probableCause","alarmName",
    "alarmType","numberOfOccurrences","firstTimeDetected","lastTimeDetected","lastTimeCleared"
]
EPOCH_COLS = ["firstTimeDetected","lastTimeDetected","lastTimeCleared"]
DEFAULT_EXCEL_PATH = "streamlit_data_augmented.xlsx"  # place next to app.py

# ---------------- Helpers ----------------
def _to_dt_maybe_epoch_ms(s):
    if pd.isna(s):
        return pd.NaT
    try:
        val = float(s)
        if val > 10_000_000_000:  # epoch ms
            return pd.to_datetime(int(val), unit="ms", errors="coerce")
        return pd.to_datetime(int(val), unit="s", errors="coerce")
    except Exception:
        return pd.to_datetime(s, errors="coerce")

def make_unique_columns(df: pd.DataFrame) -> pd.DataFrame:
    if not df.columns.duplicated().any():
        return df
    counts = {}
    new_cols = []
    for c in df.columns:
        if c in counts:
            counts[c] += 1
            new_cols.append(f"{c}_{counts[c]}")
        else:
            counts[c] = 0
            new_cols.append(c)
    df.columns = new_cols
    return df

def preprocess(df: pd.DataFrame) -> pd.DataFrame:
    # Ensure expected columns
    for col in DEFAULT_COLUMNS:
        if col not in df.columns:
            df[col] = np.nan

    # Normalize severity
    df["severity"] = df["severity"].astype(str).str.lower()
    df["severity"] = pd.Categorical(df["severity"], categories=SEVERITY_ORDER, ordered=True)

    # Parse timestamps
    for c in EPOCH_COLS:
        df[c] = df[c].apply(_to_dt_maybe_epoch_ms)

    # Numeric coercions
    df["numberOfOccurrences"] = pd.to_numeric(df["numberOfOccurrences"], errors="coerce").fillna(0).astype(int)

    # Derived fields
    df["isActive"] = df["lastTimeCleared"].isna()

    # Age in hours (if uncleared: now - first; if cleared: lastCleared - first)
    now = pd.Timestamp.now(tz=None)
    age_hours = []
    for i, row in df.iterrows():
        start = row["firstTimeDetected"]
        if pd.isna(start):
            age_hours.append(np.nan)
            continue
        end = row["lastTimeCleared"] if not pd.isna(row["lastTimeCleared"]) else now
        delta = (end - start).total_seconds() / 3600.0 if (not pd.isna(end) and not pd.isna(start)) else np.nan
        age_hours.append(delta)
    df["ageHours"] = age_hours

    # Aging buckets
    bins = [-np.inf, 1, 6, 24, 72, np.inf]
    labels = ["≤1h", "1–6h", "6–24h", "1–3d", ">3d"]
    df["ageBucket"] = pd.cut(df["ageHours"], bins=bins, labels=labels, include_lowest=True)

    # Active too long (SLA example): active and age > 6h
    df["breach"] = (df["isActive"]) & (df["ageHours"] > 6)

    # Severity badge
    df["severityBadge"] = df["severity"].astype(str).map(SEVERITY_EMOJI).fillna("⬜") + " " + df["severity"].astype(str)

    df = make_unique_columns(df)
    return df

def _hash_bytes(b: bytes) -> str:
    return hashlib.sha256(b).hexdigest()

@st.cache_data(ttl=300, show_spinner=True)
def _read_excel_bytes_cached(xlsx_bytes: bytes):
    bio = io.BytesIO(xlsx_bytes)
    df = pd.read_excel(bio, engine="openpyxl")
    return df

@st.cache_data(ttl=300, show_spinner=True)
def load_excel_by_path(path: str) -> pd.DataFrame:
    t0 = time.time()
    with open(path, "rb") as f:
        raw = f.read()
    df = _read_excel_bytes_cached(raw)
    df = make_unique_columns(df)
    df = preprocess(df)
    st.write(f":zap: Loaded Excel from path in {time.time()-t0:.2f}s")
    return df

@st.cache_data(ttl=300, show_spinner=True)
def load_excel_by_upload(upload) -> pd.DataFrame:
    t0 = time.time()
    raw = upload.getvalue()
    _ = _hash_bytes(raw)  # content hash for caching
    df = _read_excel_bytes_cached(raw)
    df = make_unique_columns(df)
    df = preprocess(df)
    st.write(f":zap: Loaded Excel from upload in {time.time()-t0:.2f}s")
    return df

# Utility: export to Excel (in-memory)
def to_excel_bytes(df: pd.DataFrame, sheet_name="Sheet1") -> bytes:
    bio = io.BytesIO()
    with pd.ExcelWriter(bio, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)
    bio.seek(0)
    return bio.read()

# ---------------- Sidebar ----------------
st.sidebar.title("🔧 Controls")

data_mode = st.sidebar.radio("Data Source", ["Use bundled augmented Excel", "Upload Excel (.xlsx)"], index=0)
uploaded = None
if data_mode == "Upload Excel (.xlsx)":
    uploaded = st.sidebar.file_uploader("Upload .xlsx", type=["xlsx"])

st.sidebar.markdown("---")
st.sidebar.subheader("⏱️ Refresh")

if "manual_refresh" not in st.session_state:
    st.session_state["manual_refresh"] = 0

c1, c2 = st.sidebar.columns(2)
with c1:
    if st.button("⟳ Update now"):
        st.session_state["manual_refresh"] += 1
        st.toast("Refreshing…", icon="🔄")
with c2:
    auto_refresh_sec = st.number_input("Auto-refresh (s)", min_value=0, max_value=3600, value=0, step=5)

rescue_mode = st.sidebar.checkbox("🛟 Rescue mode (disable charts)", value=False)
show_debug = st.sidebar.checkbox("Show timing debug", value=False)

if auto_refresh_sec and AUTORF_AVAILABLE:
    st_autorefresh(interval=auto_refresh_sec * 1000, key="autorun")

# ---------------- Load data ----------------
t_load0 = time.time()
if data_mode == "Upload Excel (.xlsx)" and uploaded is not None:
    df = load_excel_by_upload(uploaded)
else:
    df = load_excel_by_path(DEFAULT_EXCEL_PATH)
t_load1 = time.time()
if show_debug:
    st.info(f"Data loaded in {t_load1 - t_load0:.2f}s, rows={len(df):,}")

# ---------------- Presets (Save/Load filter states) ----------------
st.sidebar.markdown("---")
st.sidebar.subheader("🎛️ Presets")
if "presets" not in st.session_state:
    st.session_state["presets"] = {}

preset_name = st.sidebar.text_input("Preset name", placeholder="e.g., Critical Active")
save_preset = st.sidebar.button("Save current filters as preset")
selected_preset = st.sidebar.selectbox("Load preset", ["(none)"] + list(st.session_state["presets"].keys()))
load_preset = st.sidebar.button("Load selected preset")

# ---------------- Filters ----------------
st.sidebar.markdown("---")
st.sidebar.subheader("🧭 Filters")

sev_opts = [s for s in SEVERITY_ORDER if s in df["severity"].astype(str).unique().tolist()]
type_opts = sorted(df["alarmType"].dropna().astype(str).unique().tolist())

# Default filters
default_sev = sev_opts
default_type = type_opts
min_dt = df["firstTimeDetected"].min()
max_dt = df["firstTimeDetected"].max()
default_dates = (min_dt.date() if pd.notna(min_dt) else datetime.utcnow().date(),
                 max_dt.date() if pd.notna(max_dt) else datetime.utcnow().date())
occ_max = int(df["numberOfOccurrences"].max())

# If loading a preset, override defaults
if load_preset and selected_preset != "(none)":
    p = st.session_state["presets"][selected_preset]
    default_sev = p.get("sev", default_sev)
    default_type = p.get("atype", default_type)
    default_dates = p.get("dates", default_dates)
    occ_defaults = p.get("occ_range", (0, max(occ_max, 1)))
    default_active = p.get("active_only", False)
    default_search = p.get("search", "")
else:
    occ_defaults = (0, max(occ_max, 1))
    default_active = False
    default_search = ""

sev_sel = st.sidebar.multiselect("Severity", options=sev_opts, default=default_sev)
type_sel = st.sidebar.multiselect("Alarm Type", options=type_opts, default=default_type)
date_range = st.sidebar.date_input("Detected between", value=default_dates)
occ_range = st.sidebar.slider("Occurrences range", 0, max(occ_max, 1), occ_defaults)
active_only = st.sidebar.checkbox("Active only (uncleared)", value=default_active)
search_text = st.sidebar.text_input("Search (NE/FDN/Cause/Name)", value=default_search, placeholder="e.g., PO5-Node-3 or Link Down")

if save_preset and preset_name:
    st.session_state["presets"][preset_name] = {
        "sev": sev_sel, "atype": type_sel, "dates": date_range,
        "occ_range": occ_range, "active_only": active_only, "search": search_text
    }
    st.sidebar.success(f"Saved preset: {preset_name}")

# Apply filters
t_filter0 = time.time()
mask = pd.Series(True, index=df.index)
if sev_sel:
    mask &= df["severity"].astype(str).isin(sev_sel)
if type_sel:
    mask &= df["alarmType"].astype(str).isin(type_sel)
if isinstance(date_range, (list, tuple)) and len(date_range) == 2:
    start_ts = pd.Timestamp(date_range[0])
    end_ts = pd.Timestamp(date_range[1]) + pd.Timedelta(days=1)
    mask &= df["firstTimeDetected"].between(start_ts, end_ts)
mask &= df["numberOfOccurrences"].between(occ_range[0], occ_range[1])
if active_only:
    mask &= df["isActive"]
if search_text:
    s = search_text.strip().lower()
    cols = ["neName", "neId", "fdn", "probableCause", "alarmName"]
    any_col = pd.Series(False, index=df.index)
    for c in cols:
        any_col |= df[c].astype(str).str.lower().str.contains(s, na=False)
    mask &= any_col

df_f = make_unique_columns(df[mask].copy())
t_filter1 = time.time()
if show_debug:
    st.info(f"Filtering took {t_filter1 - t_filter0:.2f}s, filtered rows={len(df_f):,}")

# ---------------- KPIs ----------------
st.title("📊 Alarms Dashboard (Excel)")

k1, k2, k3, k4, k5, k6 = st.columns(6)
total_alarms = len(df_f)
active_alarms = int(df_f["isActive"].sum())
avg_occ = float(df_f["numberOfOccurrences"].mean()) if total_alarms else 0.0
unique_ne = df_f["neName"].nunique()
top_sev = df_f["severity"].dropna().astype(str).mode()
top_sev = top_sev.iloc[0] if not top_sev.empty else "—"
if total_alarms:
    dmin, dmax = df_f["firstTimeDetected"].min(), df_f["firstTimeDetected"].max()
    days = max(1, (dmax - dmin).days + 1)
else:
    days = 1
freq_per_day = total_alarms / days

k1.metric("Total alarms", f"{total_alarms:,}")
k2.metric("Active alarms", f"{active_alarms:,}")
k3.metric("Avg occurrences", f"{avg_occ:.2f}")
k4.metric("Distinct NEs", f"{unique_ne:,}")
k5.metric("Most common severity", str(top_sev).capitalize())
k6.metric("Alarms / day", f"{freq_per_day:.1f}")

# ---------------- Anomaly detection (mean + 2σ per day) ----------------
if not df_f.empty:
    per_day = df_f.assign(day=df_f["firstTimeDetected"].dt.date).groupby("day").size().rename("count").reset_index()
    mu = per_day["count"].mean()
    sigma = per_day["count"].std(ddof=0)
    thresh = mu + 2 * sigma if not np.isnan(sigma) else np.inf
    anomaly_days = per_day.loc[per_day["count"] > thresh, "day"].tolist()
else:
    anomaly_days, per_day, mu, sigma, thresh = [], pd.DataFrame(), np.nan, np.nan, np.nan

# ---------------- Charts (can be disabled) ----------------
if not rescue_mode:
    st.markdown("### 📈 Visual Insights")
    chart_opts = st.radio("Trend granularity", ["day", "week", "hour"], horizontal=True, index=0)
    add_rolling = st.checkbox("Overlay rolling average (7 units)", value=True)

    tab1, tab2, tab3, tab4 = st.tabs([
        "Heatmap (hour × day)",
        "Trend by Severity",
        "Top Causes (Horizontal Bar)",
        "Anomaly Days"
    ])

    # Heatmap
    with tab1:
        if not df_f.empty:
            hm = (
                df_f.assign(day=df_f["firstTimeDetected"].dt.date,
                            hour=df_f["firstTimeDetected"].dt.hour)
                    .groupby(["day", "hour"])
                    .size()
                    .reset_index(name="count")
            )
            hm = make_unique_columns(hm)
            chart = alt.Chart(hm).mark_rect().encode(
                x=alt.X("hour:O", title="Hour of Day"),
                y=alt.Y("day:T", title="Date"),
                color=alt.Color("count:Q", title="Alarms"),
                tooltip=["day:T", "hour:O", "count:Q"]
            ).properties(height=420)
            st.altair_chart(chart, use_container_width=True)
        else:
            st.info("No data for selected filters.")

    # Trend by Severity with granularity
    with tab2:
        if not df_f.empty:
            if chart_opts == "day":
                grp_col = df_f["firstTimeDetected"].dt.date.rename("bucket")
            elif chart_opts == "week":
                grp_col = df_f["firstTimeDetected"].dt.to_period("W").apply(lambda p: p.start_time.date()).rename("bucket")
            else:
                # hour
                grp_col = df_f["firstTimeDetected"].dt.floor("H").rename("bucket")

            daily = (
                df_f.assign(bucket=grp_col)
                    .groupby(["bucket", "severity"])
                    .size()
                    .reset_index(name="count")
            )
            daily = make_unique_columns(daily)

            base = alt.Chart(daily).encode(
                x=alt.X("bucket:T", title=chart_opts.capitalize()),
                y=alt.Y("count:Q", title="Alarms"),
                color=alt.Color("severity:N", sort=SEVERITY_ORDER, title="Severity"),
                tooltip=["bucket:T", "severity:N", "count:Q"]
            )

            line = base.mark_line(point=True)
            if add_rolling:
                # rolling average per severity
                daily_sorted = daily.sort_values("bucket")
                daily_sorted["roll"] = (
                    daily_sorted.groupby("severity")["count"]
                    .transform(lambda s: s.rolling(7, min_periods=1).mean())
                )
                roll_chart = alt.Chart(daily_sorted).mark_line(strokeDash=[4,3]).encode(
                    x="bucket:T", y=alt.Y("roll:Q", title="Alarms (rolling)"),
                    color="severity:N"
                )
                st.altair_chart((line + roll_chart).properties(height=420), use_container_width=True)
            else:
                st.altair_chart(line.properties(height=420), use_container_width=True)
        else:
            st.info("No data for selected filters.")

    # Top causes bar
    with tab3:
        if not df_f.empty:
            cat_col = "probableCause" if df_f["probableCause"].notna().any() else "alarmName"
            top = (
                df_f[cat_col]
                .astype(str)
                .value_counts()
                .head(15)
                .rename_axis(cat_col)
                .reset_index(name="count")
            )
            top = make_unique_columns(top)
            chart = alt.Chart(top).mark_bar().encode(
                y=alt.Y(f"{cat_col}:N", sort="-x", title="Probable Cause" if cat_col=="probableCause" else "Alarm Name"),
                x=alt.X("count:Q", title="Count"),
                tooltip=[f"{cat_col}:N", "count:Q"]
            ).properties(height=480)
            st.altair_chart(chart, use_container_width=True)
        else:
            st.info("No data for selected filters.")

    # Anomaly days chart
    with tab4:
        if not df_f.empty and len(per_day) > 0:
            per_day["isAnomaly"] = per_day["day"].isin(anomaly_days)
            chart = alt.Chart(per_day).mark_bar().encode(
                x=alt.X("day:T", title="Day"),
                y=alt.Y("count:Q", title="Total alarms"),
                color=alt.Color("isAnomaly:N", title="Anomaly", scale=alt.Scale(domain=[True, False], range=["crimson", "steelblue"])),
                tooltip=["day:T", "count:Q", "isAnomaly:N"]
            ).properties(height=320)
            rule = alt.Chart(pd.DataFrame({"y": [thresh]})).mark_rule(strokeDash=[4,3]).encode(y="y:Q")
            st.altair_chart((chart + rule), use_container_width=True)
            st.caption(f"Anomaly threshold = mean({mu:.1f}) + 2σ({(0 if np.isnan(sigma) else sigma):.1f}) ≈ {thresh:.1f}")
        else:
            st.info("No data for anomaly detection.")

else:
    st.warning("🛟 Rescue mode is ON — charts disabled to speed up loading.")

# ---------------- Drill-down: pick an NE or FDN ----------------
st.markdown("### 🔎 Drill-down")
left, right = st.columns([2, 3])

with left:
    entities = sorted(df_f["neName"].dropna().unique().tolist())
    f_entity = st.selectbox("NE name (drill-down)", ["(none)"] + entities, index=0)
    fdns = sorted(df_f["fdn"].dropna().unique().tolist())
    f_fdn = st.selectbox("FDN (alternative drill-down)", ["(none)"] + fdns, index=0)

with right:
    if f_entity != "(none)":
        sub = df_f[df_f["neName"] == f_entity].copy()
    elif f_fdn != "(none)":
        sub = df_f[df_f["fdn"] == f_fdn].copy()
    else:
        sub = pd.DataFrame()

    if not sub.empty:
        cA, cB, cC, cD = st.columns(4)
        cA.metric("Rows", f"{len(sub):,}")
        cB.metric("Active", f"{int(sub['isActive'].sum()):,}")
        cC.metric("Avg age (h)", f"{sub['ageHours'].mean():.1f}")
        cD.metric("Critical", f"{int((sub['severity']=='critical').sum()):,}")

        # small per-cause bar
        cause_top = (
            sub["probableCause"].astype(str)
            .value_counts().head(10)
            .rename_axis("probableCause").reset_index(name="count")
        )
        cause_chart = alt.Chart(cause_top).mark_bar().encode(
            x=alt.X("count:Q", title="Count"),
            y=alt.Y("probableCause:N", sort="-x", title="Probable Cause"),
            tooltip=["probableCause:N","count:Q"]
        ).properties(height=260)
        st.altair_chart(cause_chart, use_container_width=True)

        # time trend for this entity
        trend = (
            sub.assign(day=sub["firstTimeDetected"].dt.date)
               .groupby("day").size().reset_index(name="count")
        )
        line = alt.Chart(trend).mark_line(point=True).encode(
            x=alt.X("day:T", title="Date"),
            y=alt.Y("count:Q", title="Alarms"),
            tooltip=["day:T","count:Q"]
        ).properties(height=220)
        st.altair_chart(line, use_container_width=True)
    else:
        st.info("Select an NE name or an FDN to see drill-down.")

# ---------------- Pivot summary (severity × alarmType) ----------------
st.markdown("### 🧮 Pivot Summary (Severity × Alarm Type)")
if not df_f.empty:
    pivot = pd.pivot_table(
        df_f,
        index="severity", columns="alarmType",
        values="fdn", aggfunc="count", fill_value=0, observed=False
    ).reindex(SEVERITY_ORDER, axis=0)
    pivot["Total"] = pivot.sum(axis=1)
    pivot.loc["Total"] = pivot.sum(axis=0)

    st.dataframe(pivot, use_container_width=True)
    # Exports
    colx, coly = st.columns(2)
    with colx:
        st.download_button(
            "⬇️ Download filtered CSV",
            data=df_f[DEFAULT_COLUMNS + ["ageHours","ageBucket","breach","severityBadge"]].to_csv(index=False).encode("utf-8"),
            file_name="alarms_filtered.csv",
            mime="text/csv"
        )
    with coly:
        st.download_button(
            "⬇️ Download pivot (Excel)",
            data=to_excel_bytes(pivot.reset_index(), sheet_name="pivot"),
            file_name="alarms_pivot.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
else:
    st.info("No data to summarize.")

# ---------------- Table ----------------
st.markdown("### 📄 Filtered Alarms")
table_cols = [c for c in DEFAULT_COLUMNS + ["ageHours","ageBucket","breach","severityBadge"] if c in df_f.columns]
# reorder a bit for readability
preferred_order = ["severityBadge","severity","neName","neId","fdn","probableCause","alarmName",
                   "alarmType","numberOfOccurrences","firstTimeDetected","lastTimeDetected","lastTimeCleared",
                   "isActive","ageHours","ageBucket","breach"]
table_cols = [c in preferred_order and c or None for c in preferred_order if c in df_f.columns] or table_cols

st.dataframe(
    df_f[preferred_order] if set(preferred_order).issubset(df_f.columns) else df_f[table_cols],
    use_container_width=True,
    hide_index=True
)

st.caption(f"Last updated: {datetime.now():%Y-%m-%d %H:%M:%S}")
