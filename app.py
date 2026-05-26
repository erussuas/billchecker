"""
Bill Completeness Checker
Identifies missing and misrouted bills by comparing EnergyCap R-03, R-11, and GEM exports.
"""

import streamlit as st
import pandas as pd
import numpy as np
from io import BytesIO
import re
from datetime import date
from dateutil.relativedelta import relativedelta

st.set_page_config(
    page_title="Bill Completeness Checker",
    page_icon="📋",
    layout="wide",
)

# ─── Styling ──────────────────────────────────────────────────────────────────
st.markdown("""
<style>
    .main .block-container { padding-top: 1.5rem; padding-bottom: 2rem; }
    div[data-testid="stMetric"] { background: #f8f9fa; border-radius: 8px; padding: 0.75rem 1rem; }
    .stTabs [data-baseweb="tab"] { font-size: 14px; }
    h1 { font-size: 1.6rem !important; }
    h2 { font-size: 1.2rem !important; }
    .window-badge {
        display: inline-block;
        background: #eff6ff;
        color: #1d4ed8;
        border: 1px solid #bfdbfe;
        border-radius: 6px;
        padding: 4px 12px;
        font-size: 13px;
        font-weight: 600;
        margin-bottom: 0.75rem;
    }
</style>
""", unsafe_allow_html=True)

# ─── Constants ─────────────────────────────────────────────────────────────────
MONTHLY_COMMODITIES = [
    "electric", "electricity", "natural gas", "nat gas", "gas", "naturalgas", "elec"
]

QUARTER_MONTHS = {
    "Q1 (Jan–Mar)": [1, 2, 3],
    "Q2 (Apr–Jun)": [4, 5, 6],
    "Q3 (Jul–Sep)": [7, 8, 9],
    "Q4 (Oct–Dec)": [10, 11, 12],
}

# ─── Helpers ──────────────────────────────────────────────────────────────────

def norm_commodity(v: str) -> str:
    return re.sub(r"[^a-z ]", "", str(v).lower()).strip()


def is_monthly(commodity: str) -> bool:
    nc = norm_commodity(commodity)
    return any(m in nc for m in MONTHLY_COMMODITIES)


def find_col(df: pd.DataFrame, candidates: list) -> str | None:
    norm = {re.sub(r"[\s_\-]", "", c).lower(): c for c in df.columns}
    for cand in candidates:
        key = re.sub(r"[\s_\-]", "", cand).lower()
        if key in norm:
            return norm[key]
    return None


def month_key(d) -> str | None:
    if pd.isnull(d):
        return None
    try:
        return pd.Timestamp(d).strftime("%Y-%m")
    except Exception:
        return None


def months_between(start, end) -> list:
    try:
        s = pd.Timestamp(start).replace(day=1)
        e = pd.Timestamp(end).replace(day=1)
    except Exception:
        return []
    months = []
    cur = s
    while cur <= e:
        months.append(cur.strftime("%Y-%m"))
        cur += relativedelta(months=1)
    return months


def window_months(mode: str, year: int | None, quarter: str | None) -> set | None:
    """
    Returns the set of YYYY-MM strings in scope, or None (= no filter, all months).
    mode: "Full data" | "Full year" | "Specific quarter"
    """
    if mode == "Full data" or year is None:
        return None
    if mode == "Full year":
        return {f"{year}-{m:02d}" for m in range(1, 13)}
    # Specific quarter
    qmonths = QUARTER_MONTHS.get(quarter, [])
    return {f"{year}-{m:02d}" for m in qmonths}


def window_label(mode: str, year: int | None, quarter: str | None) -> str:
    if mode == "Full data":
        return "All data"
    if mode == "Full year":
        return f"Full year {year}"
    return f"{quarter} {year}"


def find_header_row(uploaded_file, max_scan: int = 30) -> int:
    """
    Scan the first max_scan rows and return the index of the row that looks
    most like a header (most non-empty, non-numeric string cells).
    Returns 0 if nothing better is found.
    """
    name = uploaded_file.name.lower()
    uploaded_file.seek(0)
    try:
        if name.endswith(".csv"):
            # Read raw lines, score each
            import io
            raw = uploaded_file.read().decode("utf-8", errors="replace")
            uploaded_file.seek(0)
            lines = raw.splitlines()
            best_row, best_score = 0, -1
            for i, line in enumerate(lines[:max_scan]):
                cells = line.split(",")
                score = sum(
                    1 for c in cells
                    if c.strip() and not c.strip().lstrip("-").replace(".", "").isdigit()
                )
                if score > best_score:
                    best_score, best_row = score, i
            return best_row
        else:
            # Excel: use openpyxl to peek at rows
            from openpyxl import load_workbook
            uploaded_file.seek(0)
            wb = load_workbook(uploaded_file, read_only=True, data_only=True)
            ws = wb.active
            best_row, best_score = 0, -1
            for i, row in enumerate(ws.iter_rows(max_row=max_scan, values_only=True)):
                score = sum(
                    1 for c in row
                    if c is not None and isinstance(c, str) and c.strip()
                )
                if score > best_score:
                    best_score, best_row = score, i
            wb.close()
            uploaded_file.seek(0)
            return best_row
    except Exception:
        uploaded_file.seek(0)
        return 0


def read_upload(uploaded_file) -> pd.DataFrame | None:
    if uploaded_file is None:
        return None
    name = uploaded_file.name.lower()
    try:
        header_row = find_header_row(uploaded_file, max_scan=30)
        uploaded_file.seek(0)
        if name.endswith(".csv"):
            df = pd.read_csv(uploaded_file, header=header_row, low_memory=False)
        else:
            engine = "xlrd" if name.endswith(".xls") else "openpyxl"
            df = pd.read_excel(uploaded_file, header=header_row, engine=engine)
        df.columns = [str(c).strip() for c in df.columns]
        # Drop completely empty rows and columns
        df = df.dropna(how="all").reset_index(drop=True)
        df = df.loc[:, df.columns.str.strip() != ""]
        return df
    except Exception as e:
        st.error(f"Error reading {uploaded_file.name}: {e}")
        return None


def to_excel_bytes(dfs: dict) -> bytes:
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for sheet, df in dfs.items():
            df.to_excel(writer, sheet_name=sheet[:31], index=False)
    return buf.getvalue()


# ─── Analysis ─────────────────────────────────────────────────────────────────

def run_analysis(
    r03: pd.DataFrame,
    r11: pd.DataFrame,
    gem: pd.DataFrame | None,
    scope_months: set | None,        # None = all months; set of YYYY-MM = restrict
):
    # ── Detect R-11 columns ──────────────────────────────────────────────────
    col_meter     = find_col(r11, ["meter code","metercode","meter id","meterid"])
    col_account   = find_col(r11, ["account","account code","acct","accountcode"])
    col_site      = find_col(r11, ["site","site name","sitename","building","location","facility"])
    col_commodity = find_col(r11, ["commodity","commodity type","fuel","utility","type","energy type"])
    col_start     = find_col(r11, ["bill start","billstart","start date","startdate","period start","from","begin date"])
    col_end       = find_col(r11, ["bill end","billend","end date","enddate","period end","to"])

    missing_cols = [n for n, c in {"Meter Code": col_meter, "Bill Start": col_start}.items() if c is None]
    if missing_cols:
        st.error(f"R-11 is missing required columns: {', '.join(missing_cols)}. "
                 f"Detected columns: {list(r11.columns)}")
        return None

    # ── Detect R-03 columns ──────────────────────────────────────────────────
    r03_col_meter   = find_col(r03, ["meter code","metercode","meter id","meterid"])
    r03_col_account = find_col(r03, ["account","account code","acct","accountcode"])
    r03_col_site    = find_col(r03, ["site","site name","sitename","building","location","facility"])
    r03_col_start   = find_col(r03, ["start date","startdate","meter start","activation","open date",
                                      "begin date","account begin","acct begin"])
    r03_col_end     = find_col(r03, ["end date","enddate","meter end","deactivation","close date","inactive date"])

    if r03_col_meter is None:
        st.warning("R-03: could not detect Meter Code column. Skipping R-03 date range logic.")

    # ── Parse dates ──────────────────────────────────────────────────────────
    for col in [col_start, col_end]:
        if col:
            r11[col] = pd.to_datetime(r11[col], errors="coerce", dayfirst=False)

    if r03_col_meter:
        for col in [r03_col_start, r03_col_end]:
            if col:
                r03[col] = pd.to_datetime(r03[col], errors="coerce", dayfirst=False)

    # ── Build R-03 lookup ────────────────────────────────────────────────────
    r03_map = {}
    if r03_col_meter:
        for _, row in r03.iterrows():
            mc = str(row[r03_col_meter]).strip()
            if mc:
                r03_map[mc] = row

    # ── Build per-meter bill index from R-11 ─────────────────────────────────
    today = pd.Timestamp(date.today())
    meter_info = {}

    for _, row in r11.iterrows():
        mc        = str(row[col_meter]).strip() if col_meter else ""
        if not mc or mc in ("nan", ""):
            continue
        commodity = str(row[col_commodity]).strip() if col_commodity else ""
        site      = str(row[col_site]).strip()      if col_site      else ""
        account   = str(row[col_account]).strip()   if col_account   else ""
        start     = row[col_start] if col_start else pd.NaT
        end       = row[col_end]   if col_end   else pd.NaT

        if mc not in meter_info:
            meter_info[mc] = {
                "commodity": commodity, "site": site, "account": account,
                "bills": [], "months": set()
            }

        meter_info[mc]["bills"].append({"start": start, "end": end})

        bill_months = []
        if pd.notna(start) and pd.notna(end):
            bill_months = months_between(start, end)
        elif pd.notna(start):
            mk = month_key(start)
            if mk:
                bill_months = [mk]

        # Apply scope filter when indexing actual bills
        for m in bill_months:
            if scope_months is None or m in scope_months:
                meter_info[mc]["months"].add(m)

    # ── GEM index: meter -> month -> qty ─────────────────────────────────────
    gem_index = {}
    if gem is not None and len(gem) > 0:
        g_meter = find_col(gem, ["san","meter code","metercode","account id","siteaccountnumber"])
        g_month = find_col(gem, ["month","period","bill month","reporting month","date","year month"])
        g_qty   = find_col(gem, ["quantity for emissions","quantity","mwh","kwh","use","native use","amount"])

        if g_meter and g_month:
            gem["_month_parsed"] = pd.to_datetime(gem[g_month], errors="coerce", dayfirst=False)
            for _, row in gem.iterrows():
                mc  = str(row[g_meter]).strip()
                d   = row["_month_parsed"]
                qty = float(row[g_qty]) if g_qty and pd.notna(row[g_qty]) else 0.0
                if not mc or pd.isnull(d):
                    continue
                mk = month_key(d)
                if mk and (scope_months is None or mk in scope_months):
                    gem_index.setdefault(mc, {})[mk] = gem_index.get(mc, {}).get(mk, 0) + qty

    # ── Missing bills ─────────────────────────────────────────────────────────
    missing_rows    = []
    other_fuel_rows = []

    for mc, info in meter_info.items():
        if not is_monthly(info["commodity"]):
            dates = [b["start"] for b in info["bills"] if pd.notna(b["start"])]
            dates.sort()
            other_fuel_rows.append({
                "Meter Code": mc,
                "Account":    info["account"],
                "Site":       info["site"],
                "Commodity":  info["commodity"],
                "First Bill": dates[0].strftime("%Y-%m") if dates else "",
                "Last Bill":  dates[-1].strftime("%Y-%m") if dates else "",
                "Bill Count": len(info["bills"]),
            })
            continue

        # Determine expected date range for this meter
        r03row      = r03_map.get(mc)
        range_start = None
        range_end   = None

        if r03row is not None:
            if r03_col_start and pd.notna(r03row.get(r03_col_start)):
                range_start = r03row[r03_col_start]
            if r03_col_end and pd.notna(r03row.get(r03_col_end)):
                range_end = r03row[r03_col_end]
            else:
                range_end = today   # still active

        bill_dates = sorted([b["start"] for b in info["bills"] if pd.notna(b["start"])])
        if range_start is None and bill_dates:
            range_start = bill_dates[0]
        if range_end is None and bill_dates:
            range_end = bill_dates[-1]

        if range_start is None:
            continue
        if range_end is None:
            range_end = today

        # Intersect expected months with the chosen scope window
        expected = months_between(range_start, range_end)
        if scope_months is not None:
            expected = [m for m in expected if m in scope_months]

        for mk in expected:
            if mk not in info["months"]:
                gem_qty  = gem_index.get(mc, {}).get(mk)
                priority = "High" if gem_qty is not None else "Medium"
                missing_rows.append({
                    "Priority":      priority,
                    "Meter Code":    mc,
                    "Account":       info["account"],
                    "Site":          info["site"],
                    "Commodity":     info["commodity"],
                    "Missing Month": mk,
                    "GEM Qty (MWh)": round(gem_qty, 3) if gem_qty is not None else "",
                    "Source":        "GEM + gap" if gem_qty is not None else "Gap only",
                })

    # ── Misrouted bills ───────────────────────────────────────────────────────
    misrouted_rows = []
    seen_flags     = set()

    def add_flag(flag, meter, account, site, commodity, period):
        # Respect scope for time-based flags
        if scope_months is not None and period not in ("Multiple", "") and period not in scope_months:
            return
        key = f"{flag}|{meter}|{account}|{period}"
        if key not in seen_flags:
            seen_flags.add(key)
            misrouted_rows.append({
                "Flag Type":   flag,
                "Meter Code":  meter,
                "Account":     account,
                "Site (R-11)": site,
                "Commodity":   commodity,
                "Period":      period,
            })

    # 1. Account mismatch R-11 vs R-03
    if r03_col_account and col_account:
        for _, row in r11.iterrows():
            start_val = row[col_start] if col_start else pd.NaT
            period    = pd.Timestamp(start_val).strftime("%Y-%m") if pd.notna(start_val) else ""
            # Scope filter
            if scope_months is not None and period and period not in scope_months:
                continue
            mc    = str(row[col_meter]).strip() if col_meter else ""
            acc11 = str(row[col_account]).strip()
            r03row = r03_map.get(mc)
            if r03row is not None:
                acc03 = str(r03row.get(r03_col_account, "")).strip()
                if acc11 and acc03 and acc11 != acc03 and acc03 not in ("nan", ""):
                    add_flag(
                        "Account mismatch R-11 vs R-03",
                        mc, f"{acc11} (R-11) vs {acc03} (R-03)",
                        str(row[col_site]).strip() if col_site else "",
                        str(row[col_commodity]).strip() if col_commodity else "",
                        period,
                    )

    # 2. Duplicate account across sites (scope: bills within window)
    if col_account and col_site:
        r11_scoped = r11.copy()
        if scope_months is not None and col_start:
            r11_scoped["_mk"] = r11_scoped[col_start].apply(month_key)
            r11_scoped = r11_scoped[r11_scoped["_mk"].isin(scope_months)]
        acct_sites   = r11_scoped.groupby(col_account)[col_site].nunique()
        dup_accounts = acct_sites[acct_sites > 1].index.tolist()
        for acc in dup_accounts:
            subset = r11_scoped[r11_scoped[col_account] == acc]
            sites  = subset[col_site].dropna().unique().tolist()
            mc     = str(subset[col_meter].iloc[0]).strip() if col_meter else ""
            comm   = str(subset[col_commodity].iloc[0]).strip() if col_commodity else ""
            add_flag(
                "Duplicate account across sites",
                mc, str(acc), " / ".join(str(s) for s in sites), comm, "Multiple"
            )

    # 3. GEM has data where EnergyCap has no bill
    if gem_index:
        for mc, months in gem_index.items():
            info = meter_info.get(mc, {})
            for mk in months:
                if mk not in info.get("months", set()):
                    add_flag(
                        "GEM gap vs EnergyCap activity",
                        mc, info.get("account", ""), info.get("site", ""),
                        info.get("commodity", ""), mk
                    )

    missing_df   = pd.DataFrame(missing_rows)
    misrouted_df = pd.DataFrame(misrouted_rows)
    fuels_df     = pd.DataFrame(other_fuel_rows)

    # Sort missing: High first, then by month
    if not missing_df.empty:
        priority_order = {"High": 0, "Medium": 1, "Low": 2}
        missing_df["_pri_sort"] = missing_df["Priority"].map(priority_order)
        missing_df = missing_df.sort_values(["_pri_sort", "Missing Month"]).drop(columns="_pri_sort")

    return missing_df, misrouted_df, fuels_df


# ─── UI ───────────────────────────────────────────────────────────────────────

st.title("📋 Bill Completeness Checker")
st.caption("Identify missing and misrouted bills by comparing EnergyCap R-03, R-11, and GEM exports.")

tab_upload, tab_missing, tab_misrouted, tab_fuels = st.tabs([
    "📁 Upload & Run",
    "🔴 Missing Bills",
    "🔀 Misrouted Bills",
    "🔥 Other Fuels",
])

# ══════════════════════════════════════════════════════════════════════════════
# TAB 1 — UPLOAD & RUN
# ══════════════════════════════════════════════════════════════════════════════
with tab_upload:
    st.markdown("### Step 1 — Upload files")
    col1, col2, col3 = st.columns(3)

    with col1:
        st.markdown("**R-03 — Meter/Account Setup** *(required)*")
        r03_file = st.file_uploader("Upload R-03", type=["csv","xlsx","xls"], key="r03", label_visibility="collapsed")
        if r03_file:
            st.success(f"✓ {r03_file.name}")

    with col2:
        st.markdown("**R-11 — Bill Data** *(required)*")
        r11_file = st.file_uploader("Upload R-11", type=["csv","xlsx","xls"], key="r11", label_visibility="collapsed")
        if r11_file:
            st.success(f"✓ {r11_file.name}")

    with col3:
        st.markdown("**GEM — Emissions Export** *(optional)*")
        gem_file = st.file_uploader("Upload GEM", type=["csv","xlsx","xls"], key="gem", label_visibility="collapsed")
        if gem_file:
            st.success(f"✓ {gem_file.name}")

    st.markdown("---")
    st.markdown("### Step 2 — Select analysis window")

    current_year = date.today().year
    year_options = list(range(current_year, current_year - 10, -1))

    w1, w2, w3 = st.columns([2, 2, 2])

    with w1:
        window_mode = st.selectbox(
            "Time window",
            ["Full data", "Full year", "Specific quarter"],
            help=(
                "**Full data** — analyse all months in the uploaded files.\n\n"
                "**Full year** — restrict to all 12 months of a chosen year.\n\n"
                "**Specific quarter** — restrict to one quarter in a chosen year."
            ),
        )

    with w2:
        sel_year = st.selectbox(
            "Year",
            year_options,
            disabled=(window_mode == "Full data"),
            help="Ignored when 'Full data' is selected.",
        )

    with w3:
        sel_quarter = st.selectbox(
            "Quarter",
            list(QUARTER_MONTHS.keys()),
            disabled=(window_mode != "Specific quarter"),
            help="Only used when 'Specific quarter' is selected.",
        )

    # Compute scope and show a confirmation badge
    scope = window_months(window_mode, sel_year, sel_quarter)
    label = window_label(window_mode, sel_year, sel_quarter)
    st.markdown(f'<div class="window-badge">📅 Analysis window: {label}</div>', unsafe_allow_html=True)

    st.markdown("---")
    st.markdown("### Step 3 — Run analysis")

    can_run = r03_file is not None and r11_file is not None
    if not can_run:
        st.info("Upload R-03 and R-11 to enable the analysis.")

    if st.button("▶ Run Analysis", disabled=not can_run, type="primary"):
        with st.spinner("Reading files and detecting gaps…"):
            r03 = read_upload(r03_file)
            r11 = read_upload(r11_file)
            gem = read_upload(gem_file) if gem_file else None

            if r03 is not None and r11 is not None:
                result = run_analysis(r03, r11, gem, scope_months=scope)
                if result:
                    missing_df, misrouted_df, fuels_df = result
                    st.session_state["missing_df"]   = missing_df
                    st.session_state["misrouted_df"] = misrouted_df
                    st.session_state["fuels_df"]     = fuels_df
                    st.session_state["window_label"] = label
                    st.session_state["ran"] = True
                    st.success(
                        f"Done — **{len(missing_df)}** missing bills | "
                        f"**{len(misrouted_df)}** misrouting flags | "
                        f"**{len(fuels_df)}** non-monthly meters  ·  "
                        f"Window: **{label}**"
                    )

    st.markdown("---")
    with st.expander("ℹ️ How it works"):
        st.markdown("""
**Missing bills** — for each electricity and natural gas meter, the tool
calculates an expected month range (using R-03 activation/deactivation dates
for active meters, or bill history for inactive ones) and flags every month
with no bill present in R-11.

- **High priority** — GEM also carries an estimate for that meter/month (strong
  evidence a real bill exists somewhere).
- **Medium priority** — gap found in R-11 with no GEM signal (billing may have lapsed).

The **analysis window** restricts which months are checked:
- **Full data** — every month present in the data.
- **Full year** — only the 12 months of the selected year.
- **Specific quarter** — only the 3 months of the selected quarter and year.

**Misrouted bills** — three checks:
1. Account number in R-11 differs from R-03 for the same meter.
2. Same account number appears billed to more than one site.
3. GEM has emissions data for a meter/month where R-11 has nothing (possible
   bill entered to a different account).

**Other fuels** — diesel, propane, fuel oil, etc. are listed separately.
Monthly gap analysis is **not applied** to these; they are provided for manual review.
""")

    with st.expander("📄 Expected column names (flexible detection)"):
        st.markdown("""
The tool auto-detects columns — exact names don't need to match, as long as they're close.

| File | Columns needed |
|------|---------------|
| R-11 | Meter Code, Account, Site, Commodity, Bill Start, Bill End |
| R-03 | Meter Code, Account, Site, Start Date, End Date |
| GEM  | SAN / Meter Code, Month / Period, Quantity / MWh |
""")


# ══════════════════════════════════════════════════════════════════════════════
# TAB 2 — MISSING BILLS
# ══════════════════════════════════════════════════════════════════════════════
with tab_missing:
    if not st.session_state.get("ran"):
        st.info("Run the analysis first.")
    else:
        df: pd.DataFrame = st.session_state["missing_df"]
        wlabel = st.session_state.get("window_label", "")
        st.markdown(f'<div class="window-badge">📅 Window: {wlabel}</div>', unsafe_allow_html=True)

        if df.empty:
            st.success("No missing bills detected for this window.")
        else:
            high = len(df[df["Priority"] == "High"])
            med  = len(df[df["Priority"] == "Medium"])
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("🔴 High priority", high, help="GEM has an estimate — bill very likely exists")
            m2.metric("🟡 Medium priority", med, help="Gap in EnergyCap, no GEM signal")
            m3.metric("Total missing", len(df))
            m4.metric("Meters affected", df["Meter Code"].nunique())

            st.markdown("---")

            f1, f2, f3, f4 = st.columns([2, 2, 2, 3])
            sites       = ["All"] + sorted(df["Site"].dropna().unique().tolist())
            commodities = ["All"] + sorted(df["Commodity"].dropna().unique().tolist())
            priorities  = ["All", "High", "Medium"]
            sel_site    = f1.selectbox("Site", sites, key="ms_site")
            sel_comm    = f2.selectbox("Commodity", commodities, key="ms_comm")
            sel_pri     = f3.selectbox("Priority", priorities, key="ms_pri")
            sel_meter   = f4.text_input("Meter code contains…", key="ms_meter")

            fdf = df.copy()
            if sel_site  != "All": fdf = fdf[fdf["Site"] == sel_site]
            if sel_comm  != "All": fdf = fdf[fdf["Commodity"] == sel_comm]
            if sel_pri   != "All": fdf = fdf[fdf["Priority"] == sel_pri]
            if sel_meter:          fdf = fdf[fdf["Meter Code"].str.contains(sel_meter, case=False, na=False)]

            st.dataframe(
                fdf.reset_index(drop=True),
                use_container_width=True,
                hide_index=True,
                column_config={
                    "Priority":      st.column_config.TextColumn("Priority", width="small"),
                    "GEM Qty (MWh)": st.column_config.NumberColumn("GEM Qty (MWh)", format="%.3f"),
                }
            )
            st.caption(f"Showing {len(fdf):,} of {len(df):,} records")

            st.download_button(
                "⬇ Download missing bills (Excel)",
                data=to_excel_bytes({"Missing Bills": fdf}),
                file_name=f"missing_bills_{wlabel.replace(' ','_')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )


# ══════════════════════════════════════════════════════════════════════════════
# TAB 3 — MISROUTED BILLS
# ══════════════════════════════════════════════════════════════════════════════
with tab_misrouted:
    if not st.session_state.get("ran"):
        st.info("Run the analysis first.")
    else:
        df: pd.DataFrame = st.session_state["misrouted_df"]
        wlabel = st.session_state.get("window_label", "")
        st.markdown(f'<div class="window-badge">📅 Window: {wlabel}</div>', unsafe_allow_html=True)

        if df.empty:
            st.success("No misrouting flags detected for this window.")
        else:
            counts = df["Flag Type"].value_counts()
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Account mismatches",  counts.get("Account mismatch R-11 vs R-03", 0))
            m2.metric("Duplicate accounts",   counts.get("Duplicate account across sites", 0))
            m3.metric("GEM gap signals",       counts.get("GEM gap vs EnergyCap activity", 0))
            m4.metric("Total flags",           len(df))

            st.markdown("---")

            flag_options = ["All"] + sorted(df["Flag Type"].unique().tolist())
            sel_flag = st.selectbox("Filter by flag type", flag_options, key="mr_flag")
            fdf = df if sel_flag == "All" else df[df["Flag Type"] == sel_flag]

            st.dataframe(fdf.reset_index(drop=True), use_container_width=True, hide_index=True)
            st.caption(f"Showing {len(fdf):,} of {len(df):,} records")

            st.markdown("""
**Flag descriptions:**
- **Account mismatch R-11 vs R-03** — the account number recorded in a bill (R-11) differs from what R-03 says the meter belongs to. Likely a data entry error.
- **Duplicate account across sites** — same account number appears under multiple sites. One of those entries is likely wrong.
- **GEM gap vs EnergyCap activity** — GEM has an emissions entry for a meter/month where R-11 has no bill. The bill may have been entered to a different meter or account.
""")

            st.download_button(
                "⬇ Download misrouting flags (Excel)",
                data=to_excel_bytes({"Misrouted Bills": fdf}),
                file_name=f"misrouted_bills_{wlabel.replace(' ','_')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )


# ══════════════════════════════════════════════════════════════════════════════
# TAB 4 — OTHER FUELS
# ══════════════════════════════════════════════════════════════════════════════
with tab_fuels:
    if not st.session_state.get("ran"):
        st.info("Run the analysis first.")
    else:
        df: pd.DataFrame = st.session_state["fuels_df"]
        wlabel = st.session_state.get("window_label", "")
        st.markdown(f'<div class="window-badge">📅 Window: {wlabel}</div>', unsafe_allow_html=True)

        st.info(
            "These meters use commodities with irregular billing cycles (diesel, propane, "
            "fuel oil, etc.). Monthly gap analysis is **not applied** — listed here for manual review."
        )

        if df.empty:
            st.success("No non-monthly commodity meters found.")
        else:
            m1, m2 = st.columns(2)
            m1.metric("Non-monthly meters", len(df))
            m2.metric("Commodity types", df["Commodity"].nunique())

            st.dataframe(df.reset_index(drop=True), use_container_width=True, hide_index=True)

            st.download_button(
                "⬇ Download other fuels list (Excel)",
                data=to_excel_bytes({"Other Fuels": df}),
                file_name=f"other_fuel_meters_{wlabel.replace(' ','_')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

# ─── Footer ───────────────────────────────────────────────────────────────────
st.markdown("---")
st.caption("Bill Completeness Checker · EnergyCap × GEM · v1.1")
