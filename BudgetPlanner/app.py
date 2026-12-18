"""
app.py - Budget Management Assistant Main Application
Run with: streamlit run app.py
"""

import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from io import BytesIO
import datetime
import json
import re

import db

# ── Page config ──────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Budget Management Assistant",
    page_icon="💰",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Initialise DB on first run
db.init_db()
db.ensure_default_import_profiles()

# ── Sidebar navigation ───────────────────────────────────────────────────────
st.sidebar.title("💰 Budget Management Assistant")
st.sidebar.markdown("---")
page = st.sidebar.radio(
    "Navigate",
    ["🏠 1. Dashboard", "📁 2. Projects", "📋 3. Budget Planning", "📥 4. Actuals", "🔮 5. Manual Forecast Adjustment", "⚠️ 6. Financial risk", "🔗 7. Task Mappings", "📤 8. Export", "🧭 9. Operating Guide"],
)


def select_project(label="Select project", state_key="selected_project_name"):
    projects = db.get_projects()
    if not projects:
        st.warning("No projects yet. Go to **📁 2. Projects** to create one.")
        return None, None

    names = [p["name"] for p in projects]
    if state_key not in st.session_state or st.session_state[state_key] not in names:
        st.session_state[state_key] = names[0]

    _idx = names.index(st.session_state[state_key])
    chosen = st.selectbox(label, names, index=_idx, key=f"{state_key}__widget")
    st.session_state[state_key] = chosen

    proj = next(p for p in projects if p["name"] == chosen)
    return proj["id"], proj


CATEGORIES = ["Labour", "Materials", "Travel", "External Services", "Software", "Hardware", "Overhead", "Other"]


def guess_column(df_columns, candidates):
    """Return the first matching column name using case-insensitive contains checks."""
    lowered = {str(c).strip().lower(): c for c in df_columns}
    for key in candidates:
        if key in lowered:
            return lowered[key]
    for key in candidates:
        for raw in df_columns:
            if key in str(raw).strip().lower():
                return raw
    return "(none)"


def parse_amount(value):
    """Parse amounts coming from Excel/CSV with commas, spaces, or currency symbols."""
    if pd.isna(value):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    if not text:
        return None
    text = text.replace("EUR", "").replace("€", "").replace(" ", "")
    text = text.replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return None


def default_plan_column_key(column_label, explicit_key=""):
    """Create a stable internal key for custom plan columns."""
    if explicit_key:
        base = explicit_key.lower()
    else:
        norm = " ".join(re.sub(r"[^a-z0-9]+", " ", str(column_label or "").strip().lower()).split())
        helper_map = {
            "mcr": "mcr",
            "project mcr": "mcr",
            "project no": "project_no",
            "project number": "project_no",
            "rg type": "rg_type",
            "resource group type": "rg_type",
            "resource group": "resource_group",
            "hourly rate": "rate_per_hour",
            "rate": "rate_per_hour",
            "hours annually": "hours_annually",
            "annual hours": "hours_annually",
            "hours annual": "hours_annually",
            "hours year": "hours_annually",
            "yearly hours": "hours_annually",
            "total": "total",
            "total annual": "total",
            "annual total": "total",
            "total annual cost": "total",
            "annual cost": "total",
        }
        if norm in helper_map:
            return helper_map[norm]
        base = "custom_" + re.sub(r"[^a-z0-9]+", "_", str(column_label or "").strip().lower()).strip("_")
    return re.sub(r"_+", "_", base).strip("_")


def parse_date(value):
    """Normalize various date inputs to YYYY-MM-DD; fall back to today's date."""
    if pd.isna(value):
        return str(datetime.date.today())
    ts = pd.to_datetime(value, errors="coerce")
    if pd.isna(ts):
        return str(datetime.date.today())
    return str(ts.date())


def normalize_category(raw_value):
    """Map imported category names into the app's standard category list."""
    if pd.isna(raw_value):
        return "Other"
    text = str(raw_value).strip()
    if not text:
        return "Other"

    # direct match first
    for cat in CATEGORIES:
        if text.lower() == cat.lower():
            return cat

    t = text.lower()
    if any(k in t for k in ["labor", "labour", "person", "salary", "fte", "headcount"]):
        return "Labour"
    if any(k in t for k in ["material", "component", "part", "bom"]):
        return "Materials"
    if any(k in t for k in ["travel", "trip", "hotel", "flight"]):
        return "Travel"
    if any(k in t for k in ["service", "consult", "supplier", "subcontract"]):
        return "External Services"
    if any(k in t for k in ["software", "license", "licence", "subscription", "saas"]):
        return "Software"
    if any(k in t for k in ["hardware", "equipment", "device", "machine"]):
        return "Hardware"
    if any(k in t for k in ["overhead", "admin", "indirect"]):
        return "Overhead"
    return "Other"


def _norm_key_tokens(value):
    return " ".join(re.sub(r"[^a-z0-9]+", " ", str(value or "").strip().lower()).split())


def _project_mcr_preference_score(col_key, col_label):
    rank_map = {
        "custom project mcr": 6,
        "project mcr": 5,
        "project no": 4,
        "project number": 3,
        "prj mcr number": 2,
        "mcr number": 1,
    }
    nk = _norm_key_tokens(col_key)
    nl = _norm_key_tokens(col_label)
    return max(rank_map.get(nk, 0), rank_map.get(nl, 0))


def _is_project_mcr_like_column(col_meta):
    norm_key = _norm_key_tokens(col_meta.get("col_key"))
    norm_label = _norm_key_tokens(col_meta.get("col_label"))
    if _project_mcr_preference_score(col_meta.get("col_key"), col_meta.get("col_label")) > 0:
        return True
    return (
        ("mcr" in norm_key and "number" in norm_key)
        or ("mcr" in norm_label and "number" in norm_label)
        or ("project" in norm_key and "number" in norm_key)
        or ("project" in norm_label and "number" in norm_label)
        or norm_key.endswith("project no")
        or norm_label.endswith("project no")
        or ("project" in norm_label and "mcr" in norm_label)
    )


def _canonical_project_mcr(raw_value):
    txt = str(raw_value or "").strip()
    if not txt:
        return ""
    match = re.search(r"([A-Za-z]{2,}-\d+_\d+)", txt)
    return match.group(1) if match else txt


def _looks_like_excel_month_header(column_name):
    txt = str(column_name or "").strip()
    if not txt:
        return False
    if re.fullmatch(r"\d{4}-\d{2}", txt):
        return True
    if re.fullmatch(r"[A-Za-z]{3}[ -]\d{2}", txt):
        return True
    return False


def _infer_excel_currency_columns(df):
    currency_columns = []
    for _col in df.columns:
        if not pd.api.types.is_numeric_dtype(df[_col]):
            continue
        _label = str(_col or "").strip()
        _norm = _norm_key_tokens(_label)
        if not _label:
            continue
        if "%" in _label or "pct" in _norm or "percent" in _norm or "share" in _norm:
            continue
        if _norm in {"id", "task id", "risk id", "mapping id", "row count"}:
            continue
        if any(_norm.endswith(_suffix) for _suffix in [" id", " count", " rows", " number"]):
            continue
        if (
            "€" in _label
            or _looks_like_excel_month_header(_label)
            or any(_token in _norm for _token in [
                "budget",
                "actual",
                "forecast",
                "eac",
                "etc",
                "variance",
                "amount",
                "cost",
                "plan",
                "prognosis",
                "covered",
                "mitigation",
                "remaining",
                "exposure",
                "gap",
                "value",
                "rate per hour",
                "hourly rate",
                "total",
            ])
        ):
            currency_columns.append(_label)
    return currency_columns


def _apply_excel_currency_format(_ws, _df, currency_columns=None, currency_format='€ #,##0.00', width_min=12, width_max=50):
    from openpyxl.utils import get_column_letter

    _currency_columns = set(currency_columns or _infer_excel_currency_columns(_df))
    _col_names = [str(_c) for _c in _df.columns]
    _col_widths = {idx: len(_col_names[idx - 1]) for idx in range(1, len(_col_names) + 1)}

    for _col_idx, _col_name in enumerate(_col_names, start=1):
        _header_cell = _ws.cell(row=1, column=_col_idx)
        _col_widths[_col_idx] = max(_col_widths[_col_idx], len(str(_header_cell.value or "")))
        if _col_name not in _currency_columns:
            continue
        for _row_idx in range(2, len(_df) + 2):
            _data_cell = _ws.cell(row=_row_idx, column=_col_idx)
            if isinstance(_data_cell.value, (int, float)) and not isinstance(_data_cell.value, bool):
                _data_cell.number_format = currency_format

    for _row in _ws.iter_rows():
        for _cell in _row:
            if _cell.value is None:
                continue
            _col_widths[_cell.column] = max(_col_widths.get(_cell.column, 0), len(str(_cell.value)))

    for _col_idx, _width in _col_widths.items():
        _ws.column_dimensions[get_column_letter(_col_idx)].width = min(max(_width + 2, width_min), width_max)


def _select_best_project_mcr_col(plan_cols, plan_tasks, text_values_map, value_map):
    candidates = [c for c in plan_cols if _is_project_mcr_like_column(c)]
    if not candidates:
        return None

    best_key = None
    best_score = None
    for idx, col in enumerate(candidates):
        col_key = col.get("col_key")
        non_empty = 0
        mcr_like = 0
        for task in plan_tasks:
            task_id = int(task["id"])
            raw = str(text_values_map.get((task_id, col_key), "") or "").strip()
            if not raw:
                raw = str(value_map.get((task_id, col_key), "") or "").strip()
            if not raw:
                continue
            non_empty += 1
            if re.search(r"([A-Za-z]{2,}-\d+_\d+)", raw):
                mcr_like += 1

        score = (
            mcr_like,
            non_empty,
            _project_mcr_preference_score(col.get("col_key"), col.get("col_label")),
            -idx,
        )
        if best_score is None or score > best_score:
            best_score = score
            best_key = col_key

    return best_key


def render_table_view(df, key_prefix, filter_columns=None, total_columns=None, show_totals=True, hide_index=True, currency_columns=None):
    """Render dataframe with optional filters, numeric column totals, and Euro currency formatting."""
    if df is None or df.empty:
        st.info("No rows to display.")
        return

    view_df = df.copy()

    if filter_columns:
        with st.expander("Filter table", expanded=False):
            for col in filter_columns:
                if col not in view_df.columns:
                    continue
                values = sorted(view_df[col].dropna().astype(str).unique().tolist())
                if len(values) <= 1 or len(values) > 100:
                    continue
                selected = st.multiselect(
                    f"{col}",
                    values,
                    default=values,
                    key=f"{key_prefix}_filter_{col}",
                )
                view_df = view_df[view_df[col].astype(str).isin(selected)]

    if total_columns is None:
        total_columns = [c for c in view_df.columns if pd.api.types.is_numeric_dtype(view_df[c])]
    else:
        total_columns = [c for c in total_columns if c in view_df.columns]

    display_df = view_df.copy()
    if show_totals and total_columns and not view_df.empty:
        total_row = {c: "" for c in view_df.columns}
        label_col = view_df.columns[0]
        total_row[label_col] = "TOTAL"
        for c in total_columns:
            total_row[c] = pd.to_numeric(view_df[c], errors="coerce").fillna(0).sum()
        display_df = pd.concat([view_df, pd.DataFrame([total_row])], ignore_index=True)

    # Apply Euro currency formatting to specified columns
    column_config = {}
    if currency_columns:
        for col in currency_columns:
            if col in display_df.columns:
                column_config[col] = st.column_config.NumberColumn(col, format="€ %,.0f")

    st.dataframe(display_df, use_container_width=True, hide_index=hide_index, column_config=column_config if column_config else None)


def _project_month_sequence(project_row):
    try:
        proj_start_date = datetime.date.fromisoformat(project_row.get("start_date") or "")
        proj_end_date = datetime.date.fromisoformat(project_row.get("end_date") or "")
    except (TypeError, ValueError):
        proj_start_date = datetime.date.today().replace(day=1)
        proj_end_date = proj_start_date

    months = []
    cur = proj_start_date.replace(day=1)
    end_month = proj_end_date.replace(day=1)
    while cur <= end_month:
        months.append(cur.strftime("%Y-%m"))
        if cur.month == 12:
            cur = cur.replace(year=cur.year + 1, month=1)
        else:
            cur = cur.replace(month=cur.month + 1)
    return months


def _projection_rolling_future(history, future_count):
    values = [float(v or 0.0) for v in history]
    if future_count <= 0:
        return []
    if not values:
        return [0.0 for _ in range(future_count)]
    monthly_avg = sum(values) / len(values)
    return [max(0.0, monthly_avg) for _ in range(future_count)]


def _projection_trend_stats(history):
    values = [float(v or 0.0) for v in history]
    n = len(values)
    if n < 4:
        return {"usable": False, "reason": "insufficient history", "r2": None, "slope": 0.0, "volatility": None}

    avg_abs = sum(abs(v) for v in values) / n
    nonzero_months = sum(1 for v in values if abs(v) > 0.000001)
    if avg_abs <= 0.000001 or nonzero_months < 2:
        return {"usable": False, "reason": "sparse history", "r2": None, "slope": 0.0, "volatility": None}

    x_mean = (n - 1) / 2.0
    y_mean = sum(values) / n
    denom = sum((i - x_mean) ** 2 for i in range(n))
    if denom == 0:
        return {"usable": False, "reason": "insufficient history", "r2": None, "slope": 0.0, "volatility": None}

    slope = sum((i - x_mean) * (values[i] - y_mean) for i in range(n)) / denom
    intercept = y_mean - slope * x_mean
    fitted = [intercept + slope * i for i in range(n)]
    sst = sum((v - y_mean) ** 2 for v in values)
    sse = sum((v - p) ** 2 for v, p in zip(values, fitted))
    r2 = 1.0 if sst <= 0.000001 else max(0.0, 1.0 - (sse / sst))
    volatility = float(pd.Series(values).std(ddof=0) / avg_abs)

    if abs(slope) <= avg_abs * 0.05:
        return {"usable": False, "reason": "flat history", "r2": r2, "slope": slope, "volatility": volatility}
    if r2 < 0.55:
        return {"usable": False, "reason": "weak trend fit", "r2": r2, "slope": slope, "volatility": volatility}
    if volatility > 1.25:
        return {"usable": False, "reason": "volatile history", "r2": r2, "slope": slope, "volatility": volatility}

    return {"usable": True, "reason": "trend used", "r2": r2, "slope": slope, "volatility": volatility}


def _projection_trend_signal(history):
    stats = _projection_trend_stats(history)
    r2 = stats.get("r2")
    reason = stats.get("reason") or ""
    if r2 is None:
        return f"Ignored - {reason}"
    action = "Used" if stats.get("usable") else "Ignored"
    return f"{action} - {reason} (R2 {r2:.2f})"


def _projection_linear_future(history, future_count):
    values = [float(v or 0.0) for v in history]
    if future_count <= 0:
        return []
    if len(values) < 2:
        return _projection_rolling_future(values, future_count)

    stats = _projection_trend_stats(values)
    if not stats.get("usable"):
        return _projection_rolling_future(values, future_count)

    slope = float(stats.get("slope") or 0.0)
    monthly_avg = sum(values) / len(values)
    cap = max(max(values), monthly_avg) * 1.5
    floor = 0.0
    last_level = values[-1]
    future_values = []
    for i in range(future_count):
        projected = last_level + (slope * 0.5 * (i + 1))
        if cap > 0:
            projected = min(projected, cap)
        future_values.append(max(floor, projected))
    return future_values


def _projection_recommended_future(history, future_count):
    values = [float(v or 0.0) for v in history]
    if future_count <= 0:
        return []
    rolling = _projection_rolling_future(values, future_count)
    trend_stats = _projection_trend_stats(values)
    if not trend_stats.get("usable"):
        return rolling

    linear = _projection_linear_future(values, future_count)
    blended = []
    for roll_val, trend_val in zip(rolling, linear):
        blended_val = (0.85 * roll_val) + (0.15 * trend_val)
        blended.append(max(0.0, blended_val))
    return blended


def _projection_future_values(history, future_count, method):
    if method == "Linear trend":
        return _projection_linear_future(history, future_count)
    if method == "Rolling average":
        return _projection_rolling_future(history, future_count)
    return _projection_recommended_future(history, future_count)


def _projection_confidence(history):
    values = [float(v or 0.0) for v in history]
    if not values:
        return "Low"
    nonzero_months = sum(1 for v in values if abs(v) > 0.000001)
    avg_abs = sum(abs(v) for v in values) / len(values)
    if len(values) >= 4 and nonzero_months >= 2:
        if avg_abs <= 0.000001:
            return "Low"
        volatility = pd.Series(values).std(ddof=0) / avg_abs
        return "High" if volatility <= 0.75 else "Medium"
    if len(values) >= 3 and nonzero_months >= 1:
        return "Medium"
    return "Low"


PROJECTION_LOGIC = {
    "Recommended hybrid": "Completed actuals + future months from completed-month average, with a small damped trend adjustment only when trend fit is credible. Weak, sparse, flat, or volatile trends fall back to rolling average. Zeros included, current month ignored.",
    "Rolling average": "Completed actuals + future months at the average of all completed project months. Zero months are included and current month is ignored.",
    "Linear trend": "Completed actuals + future months from a quality-gated, damped, non-negative linear trend. Weak or volatile trend fits fall back to rolling average. Zero months are included and current month is ignored.",
}

# ════════════════════════════════════════════════════════════════════════════
# 1. DASHBOARD
# ════════════════════════════════════════════════════════════════════════════
if page == "🏠 1. Dashboard":
    st.title("🏠 1. Dashboard")
    st.caption("Reference: 1.1 Project Summary | 1.2 Budget vs Actuals vs EAC | 1.3 Monthly Actuals vs. Plan | 1.4 Plan vs Actual by Project No. | 1.5 Actuals by Project MCR | 1.6 Cross-check Task Names | 1.7 Financial Risks Summary | 1.8 Task Deviation Pareto | 1.9 Plan vs. Actuals by Organization | 1.10 Plan vs. Actuals by Task | 1.11 Projection based on YTD Actuals | 1.12 MCR Task Management Summary")
    st.markdown("Overview by project and by month, with Labour vs Other split.")

    projects = db.get_projects()
    if not projects:
        st.info("No projects yet. Head to **📁 2. Projects** to get started.")
    else:
        _all_project_names = [p["name"] for p in projects]
        _default_dash_projects = [
            n for n in st.session_state.get("dash_global_project_filter", _all_project_names)
            if n in _all_project_names
        ]
        if not _default_dash_projects:
            _default_dash_projects = list(_all_project_names)

        _selected_dash_projects = st.multiselect(
            "Projects",
            _all_project_names,
            default=_default_dash_projects,
            key="dash_global_project_filter",
            help="Global Dashboard filter applied to sections 1.1 to 1.12. You can select one or multiple projects.",
        )

        projects = [p for p in projects if p["name"] in set(_selected_dash_projects)]
        if not projects:
            st.warning("Select at least one project to display Dashboard sections.")
            st.stop()

        rows = []
        _missing_eac_cache_projects = []
        for p in projects:
            s = db.get_project_summary(p["id"])
            # Read exact cached components from section 5.1 display logic when available.
            _eac_components = db.get_section_5_1_eac_components_cache(p["id"])
            if _eac_components is None:
                _missing_eac_cache_projects.append(p["name"])
                _forecast_eac = 0.0
                _residual_financial_risk = 0.0
                _total_eac = 0.0
            else:
                _forecast_eac = float(_eac_components.get("forecast_eac") or 0.0)
                _residual_financial_risk = float(_eac_components.get("residual_financial_risk") or 0.0)
                _total_eac = float(_eac_components.get("total_eac") or 0.0)
            rag = "🟢" if (_total_eac - s["actual"]) <= 0 else "🔴"
            rows.append({
                "RAG": rag,
                "Project": p["name"],
                "Status": p["status"],
                "Budget (€)": s["planned"],
                "Actuals (€)": s["actual"],
                "Forecast EAC (€)": _forecast_eac,
                "Residual Financial Risk (€)": _residual_financial_risk,
                "Total EAC (€)": _total_eac,
                "Variance (€)": _total_eac - s["planned"],  # Positive means over budget, negative means underspend
            })

        df = pd.DataFrame(rows)
        if _missing_eac_cache_projects:
            st.warning(
                "EAC sync pending for: "
                + ", ".join(_missing_eac_cache_projects)
                + ". Open section 5.1 once to compute and sync exact EAC totals."
            )
        st.caption(
            "Dashboard Total EAC uses the section 5.1 cached total. It follows one equation everywhere: "
            "Total EAC = Forecast EAC + Residual Financial Risk."
        )

        with st.expander("📊 1.1 Project Summary", expanded=True):
            # KPI cards
            col1, col2, col3, col4, col5 = st.columns(5)
            col1.metric("Total Projects", len(projects))
            col2.metric("Total Budget", f"€ {df['Budget (€)'].sum():,.0f}")
            col3.metric("Total Actuals", f"€ {df['Actuals (€)'].sum():,.0f}")
            col4.metric("Total EAC", f"€ {df['Total EAC (€)'].sum():,.0f}")
            variance_total = df["Variance (€)"].sum()
            col5.metric(
                "Total Variance",
                f"€ {variance_total:,.0f}",
                delta=f"€ {variance_total:,.0f}",
                delta_color="inverse",
            )

            render_table_view(
                df,
                key_prefix="dashboard_projects",
                filter_columns=["Project", "Status", "RAG"],
                total_columns=["Budget (€)", "Actuals (€)", "Forecast EAC (€)", "Residual Financial Risk (€)", "Total EAC (€)", "Variance (€)"],
                show_totals=True,
                hide_index=True,
                currency_columns=["Budget (€)", "Actuals (€)", "Forecast EAC (€)", "Residual Financial Risk (€)", "Total EAC (€)", "Variance (€)"],
            )

        st.markdown("---")
        with st.expander("📉 1.2 Budget vs Actuals vs EAC", expanded=True):
            fig = go.Figure()
            fig.add_trace(go.Bar(name="Budget", x=df["Project"], y=df["Budget (€)"], marker_color="#4C78A8"))
            fig.add_trace(go.Bar(name="Actuals", x=df["Project"], y=df["Actuals (€)"], marker_color="#F58518"))
            fig.add_trace(go.Bar(name="Forecast EAC", x=df["Project"], y=df["Forecast EAC (€)"], marker_color="#72B7B2"))
            fig.add_trace(go.Bar(name="Residual Financial Risk", x=df["Project"], y=df["Residual Financial Risk (€)"], marker_color="#B279A2"))
            fig.add_trace(go.Bar(name="Total EAC", x=df["Project"], y=df["Total EAC (€)"], marker_color="#E45756"))
            fig.update_layout(barmode="group", title="Budget vs Actuals vs Total EAC", height=400)
            st.plotly_chart(fig, use_container_width=True)

        st.markdown("---")
        with st.expander("📅 1.3 Monthly Actuals vs. Plan", expanded=True):
            monthly_rows = []
            plan_rows = []

            def _plan_cost_type(_raw_cost_type):
                _txt = str(_raw_cost_type or "").strip().lower()
                return "Labour" if "lab" in _txt else "Other"

            for p in projects:
                actuals = db.get_actuals(p["id"])
                for a in actuals:
                    try:
                        month = pd.to_datetime(a.get("date"), errors="coerce")
                        if pd.isna(month):
                            continue
                        month_str = month.strftime("%Y-%m")
                    except Exception:
                        continue
                    cat = normalize_category(a.get("category", "Other"))
                    cost_type = "Labour" if cat == "Labour" else "Other"
                    monthly_rows.append({
                        "Project": p["name"],
                        "Month": month_str,
                        "MCR Project": _canonical_project_mcr(a.get("project_no")) or "(blank)",
                        "Cost Type": cost_type,
                        "Amount": float(a.get("amount", 0) or 0),
                    })

                plan_tasks = db.get_plan_tasks(p["id"])
                if plan_tasks:
                    plan_vmap = db.get_plan_values_for_project(p["id"])
                    plan_tvmap = db.get_plan_text_values_for_project(p["id"])
                    plan_cols = db.get_plan_columns(p["id"])
                    plan_mcr_col = _select_best_project_mcr_col(plan_cols, plan_tasks, plan_tvmap, plan_vmap)
                    for t in plan_tasks:
                        tid = int(t.get("id") or 0)
                        p_cost_type = _plan_cost_type(t.get("cost_type"))
                        _plan_mcr_val = ""
                        if plan_mcr_col:
                            _plan_mcr_val = str(plan_tvmap.get((tid, plan_mcr_col), "") or "").strip()
                            if not _plan_mcr_val:
                                _plan_mcr_val = str(plan_vmap.get((tid, plan_mcr_col), "") or "").strip()
                        _plan_mcr_val = _canonical_project_mcr(_plan_mcr_val) or "(blank)"
                        for (task_id, col_key), val in plan_vmap.items():
                            if int(task_id) != tid:
                                continue
                            if not re.match(r"^\d{4}-\d{2}$", str(col_key or "")):
                                continue
                            plan_rows.append(
                                {
                                    "Project": p["name"],
                                    "Month": str(col_key),
                                    "MCR Project": _plan_mcr_val,
                                    "Cost Type": p_cost_type,
                                    "Amount": float(val or 0.0),
                                }
                            )

            if monthly_rows:
                monthly_df = pd.DataFrame(monthly_rows)
                plan_df_all = pd.DataFrame(plan_rows) if plan_rows else pd.DataFrame(columns=["Project", "Month", "MCR Project", "Cost Type", "Amount"])

                _mcr_options_13 = sorted(
                    set(monthly_df.get("MCR Project", pd.Series(dtype=str)).astype(str).tolist())
                    | set(plan_df_all.get("MCR Project", pd.Series(dtype=str)).astype(str).tolist())
                )
                _selected_mcrs_13 = st.multiselect(
                    "Filter by MCR Project",
                    options=_mcr_options_13,
                    default=_mcr_options_13,
                    key="dash_monthly_mcr_filter",
                )
                if _selected_mcrs_13:
                    monthly_df = monthly_df[monthly_df["MCR Project"].astype(str).isin(_selected_mcrs_13)].copy()
                    plan_df_all = plan_df_all[plan_df_all["MCR Project"].astype(str).isin(_selected_mcrs_13)].copy()

                monthly_agg = (
                    monthly_df.groupby(["Month", "Cost Type"], as_index=False)["Amount"]
                    .sum()
                    .sort_values("Month")
                )

                plan_agg = pd.DataFrame(columns=["Month", "Cost Type", "Amount"])
                if not plan_df_all.empty:
                    plan_agg = (
                        plan_df_all.groupby(["Month", "Cost Type"], as_index=False)["Amount"]
                        .sum()
                        .sort_values("Month")
                    )

                labour_total = monthly_agg[monthly_agg["Cost Type"] == "Labour"]["Amount"].sum()
                other_total = monthly_agg[monthly_agg["Cost Type"] == "Other"]["Amount"].sum()
                total_actual = labour_total + other_total
                labour_plan_total = plan_agg[plan_agg["Cost Type"] == "Labour"]["Amount"].sum() if not plan_agg.empty else 0.0
                other_plan_total = plan_agg[plan_agg["Cost Type"] == "Other"]["Amount"].sum() if not plan_agg.empty else 0.0
                total_plan = labour_plan_total + other_plan_total

                c1, c2, c3 = st.columns(3)
                c1.metric("Labour Actuals (all months)", f"€ {labour_total:,.0f}")
                c2.metric("Other Actuals (all months)", f"€ {other_total:,.0f}")
                c3.metric("Total Actuals (all months)", f"€ {total_actual:,.0f}")

                c4, c5, c6 = st.columns(3)
                c4.metric("Labour Plan (all months)", f"€ {labour_plan_total:,.0f}")
                c5.metric("Other Plan (all months)", f"€ {other_plan_total:,.0f}")
                c6.metric("Total Plan (all months)", f"€ {total_plan:,.0f}")

                fig_month = px.bar(
                    monthly_agg,
                    x="Month",
                    y="Amount",
                    color="Cost Type",
                    barmode="stack",
                    title="Monthly Actuals vs. Plan (Labour + Other)",
                    color_discrete_map={"Labour": "#4C78A8", "Other": "#F58518"},
                )

                _actual_month_total = (
                    monthly_agg.groupby("Month", as_index=False)["Amount"].sum().rename(columns={"Amount": "Monthly Actuals"})
                )
                if not plan_agg.empty:
                    _plan_month_total = (
                        plan_agg.groupby("Month", as_index=False)["Amount"].sum().rename(columns={"Amount": "Monthly Plan"})
                    )
                else:
                    _plan_month_total = pd.DataFrame(columns=["Month", "Monthly Plan"])

                _month_union = sorted(set(_actual_month_total["Month"].astype(str).tolist()) | set(_plan_month_total["Month"].astype(str).tolist()))
                _cmp_df = pd.DataFrame({"Month": _month_union})
                _cmp_df = _cmp_df.merge(_actual_month_total, on="Month", how="left")
                _cmp_df = _cmp_df.merge(_plan_month_total, on="Month", how="left")
                _cmp_df["Monthly Actuals"] = pd.to_numeric(_cmp_df["Monthly Actuals"], errors="coerce").fillna(0.0)
                _cmp_df["Monthly Plan"] = pd.to_numeric(_cmp_df["Monthly Plan"], errors="coerce").fillna(0.0)

                fig_month.add_trace(
                    go.Scatter(
                        x=_cmp_df["Month"],
                        y=_cmp_df["Monthly Plan"],
                        mode="lines+markers",
                        name="Monthly Plan",
                        line={"color": "#E45756", "width": 3},
                        marker={"size": 6},
                    )
                )

                _month_ticks = _month_union
                fig_month.update_layout(
                    xaxis={
                        "tickmode": "array",
                        "tickvals": _month_ticks,
                        "ticktext": _month_ticks,
                        "tickangle": -45,
                    }
                )
                st.plotly_chart(fig_month, use_container_width=True)

                monthly_agg_table = (
                    monthly_df.groupby(["Month", "MCR Project", "Cost Type"], as_index=False)["Amount"]
                    .sum()
                    .sort_values(["Month", "MCR Project"])
                )

                monthly_pivot = (
                    monthly_agg_table.pivot_table(index=["Month", "MCR Project"], columns="Cost Type", values="Amount", aggfunc="sum", fill_value=0)
                    .reset_index()
                    .sort_values(["Month", "MCR Project"])
                )
                if "Labour" not in monthly_pivot.columns:
                    monthly_pivot["Labour"] = 0.0
                if "Other" not in monthly_pivot.columns:
                    monthly_pivot["Other"] = 0.0
                monthly_pivot["Total"] = monthly_pivot["Labour"] + monthly_pivot["Other"]

                st.markdown("**1.3.1 Monthly Actuals Table (€):**")
                render_table_view(
                    monthly_pivot.rename(columns={"Labour": "Labour (€)", "Other": "Other (€)", "Total": "Total (€)"}),
                    key_prefix="dashboard_monthly",
                    filter_columns=["Month", "MCR Project"],
                    total_columns=["Labour (€)", "Other (€)", "Total (€)"],
                    show_totals=True,
                    hide_index=True,
                    currency_columns=["Labour (€)", "Other (€)", "Total (€)"],
                )
            else:
                st.info("No actuals available yet for monthly dashboard view.")

        st.markdown("---")
        with st.expander("📈 1.4 Plan vs Actual by Project No. (monthly)", expanded=False):
            st.caption(
                "Shows monthly actuals stacked by Project No. with final-month markers for the PF and Penske C-Hub budget totals. "
                "Project No. corresponds to the MCR identifier (for example BM-00110021_002). "
                "The Penske C-Hub marker is stacked on top of the PF budget marker."
            )

            _cmp_pmap = {p["name"]: p for p in projects}
            _cmp_proj_name = st.selectbox(
                "Project",
                list(_cmp_pmap.keys()),
                key="dash_plan_actual_project_sel",
            )
            _cmp_proj = _cmp_pmap[_cmp_proj_name]

            _cmp_tasks = db.get_plan_tasks(_cmp_proj["id"])
            _cmp_actuals = db.get_actuals(_cmp_proj["id"])
            if not _cmp_tasks and not _cmp_actuals:
                st.info("No plan or actual data found for this project.")
            else:
                _cmp_vmap = db.get_plan_values_for_project(_cmp_proj["id"])
                _cmp_tvmap = db.get_plan_text_values_for_project(_cmp_proj["id"])
                _cmp_cols = db.get_plan_columns(_cmp_proj["id"])

                def _cmp_canonical_project_no(_raw):
                    _txt = _canonical_project_mcr(_raw)
                    return _txt if _txt else "Unmapped Project No."

                def _cmp_task_label(_raw):
                    _txt = str(_raw or "").strip()
                    return _txt if _txt else "(Unmapped Task)"

                _cmp_mcr_col = _select_best_project_mcr_col(
                    _cmp_cols,
                    _cmp_tasks,
                    _cmp_tvmap,
                    _cmp_vmap,
                )

                _cmp_all_tasks = sorted(
                    {
                        _cmp_task_label(_t.get("task_name")) for _t in _cmp_tasks
                    }
                    | {
                        _cmp_task_label(_a.get("task_name")) for _a in _cmp_actuals
                    }
                )
                _sel_tasks = st.multiselect(
                    "Filter Tasks",
                    _cmp_all_tasks,
                    default=_cmp_all_tasks,
                    key=f"dash_plan_actual_task_filter__{_cmp_proj['id']}",
                )

                try:
                    _cs = datetime.date.fromisoformat(_cmp_proj.get("start_date") or "")
                    _ce = datetime.date.fromisoformat(_cmp_proj.get("end_date") or "")
                except Exception:
                    _cs = datetime.date.today().replace(day=1)
                    _ce = _cs.replace(year=_cs.year + 1)

                _cmp_months = []
                _cur = _cs.replace(day=1)
                while _cur <= _ce.replace(day=1):
                    _cmp_months.append(_cur.strftime("%Y-%m"))
                    if _cur.month == 12:
                        _cur = _cur.replace(year=_cur.year + 1, month=1)
                    else:
                        _cur = _cur.replace(month=_cur.month + 1)

                _plan_rows = []
                for _t in _cmp_tasks:
                    _tid = int(_t["id"])
                    _task_name = _cmp_task_label(_t.get("task_name"))
                    _pno = ""
                    if _cmp_mcr_col:
                        _pno = str(_cmp_tvmap.get((_tid, _cmp_mcr_col), "") or "").strip()
                        if not _pno:
                            _pno = str(_cmp_vmap.get((_tid, _cmp_mcr_col), "") or "").strip()
                    _pno = _cmp_canonical_project_no(_pno)
                    for _m in _cmp_months:
                        _plan_rows.append(
                            {
                                "Task": _task_name,
                                "Task ID": _tid,
                                "Project No.": _pno,
                                "Month": _m,
                                "Plan (\u20ac)": float(_cmp_vmap.get((_tid, _m), 0.0) or 0.0),
                            }
                        )

                _act_rows = []
                for _a in _cmp_actuals:
                    _dt = pd.to_datetime(_a.get("date"), errors="coerce")
                    if pd.isna(_dt):
                        continue
                    _m = _dt.strftime("%Y-%m")
                    if _m not in _cmp_months:
                        continue
                    _task_name = _cmp_task_label(_a.get("task_name"))
                    _pno = _cmp_canonical_project_no(_a.get("project_no"))
                    _act_rows.append(
                        {
                            "Task": _task_name,
                            "Project No.": _pno,
                            "Month": _m,
                            "Actual (\u20ac)": float(_a.get("amount", 0.0) or 0.0),
                        }
                    )

                _plan_df = pd.DataFrame(_plan_rows)
                _act_df = pd.DataFrame(_act_rows)

                if not _sel_tasks:
                    _plan_df = _plan_df.iloc[0:0].copy()
                    _act_df = _act_df.iloc[0:0].copy()
                else:
                    _sel_tasks_set = set(_sel_tasks)
                    if not _plan_df.empty:
                        _plan_df = _plan_df[_plan_df["Task"].isin(_sel_tasks_set)].copy()
                    if not _act_df.empty:
                        _act_df = _act_df[_act_df["Task"].isin(_sel_tasks_set)].copy()

                _cmp_all_pnos = sorted(
                    set(_plan_df["Project No."].astype(str).unique().tolist()) if not _plan_df.empty else set()
                    | set(_act_df["Project No."].astype(str).unique().tolist()) if not _act_df.empty else set()
                )
                _sel_pnos = st.multiselect(
                    "Filter Project No.",
                    _cmp_all_pnos,
                    default=_cmp_all_pnos,
                    key=f"dash_plan_actual_project_no_filter__{_cmp_proj['id']}",
                )
                _sel_pnos_set = set(_sel_pnos)
                if not _sel_pnos:
                    _plan_df = _plan_df.iloc[0:0].copy()
                    _act_df = _act_df.iloc[0:0].copy()
                else:
                    if not _plan_df.empty:
                        _plan_df = _plan_df[_plan_df["Project No."].isin(_sel_pnos_set)].copy()
                    if not _act_df.empty:
                        _act_df = _act_df[_act_df["Project No."].isin(_sel_pnos_set)].copy()

                if _plan_df.empty:
                    _plan_task_agg = pd.DataFrame(columns=["Task", "Project No.", "Month", "Plan (\u20ac)"])
                else:
                    _plan_task_agg = _plan_df.groupby(["Task", "Project No.", "Month"], as_index=False)["Plan (\u20ac)"].sum()

                if _act_df.empty:
                    _act_task_agg = pd.DataFrame(columns=["Task", "Project No.", "Month", "Actual (\u20ac)"])
                else:
                    _act_task_agg = _act_df.groupby(["Task", "Project No.", "Month"], as_index=False)["Actual (\u20ac)"].sum()

                _cmp_table_df = _plan_task_agg.merge(
                    _act_task_agg,
                    on=["Task", "Project No.", "Month"],
                    how="outer",
                ).fillna(0.0)
                _cmp_df = _cmp_table_df.groupby(["Project No.", "Month"], as_index=False)[["Plan (\u20ac)", "Actual (\u20ac)"]].sum()
                if _cmp_df.empty:
                    st.info("No comparable monthly plan/actual data found for the selected task filter.")
                else:
                    _cmp_df["Variance (\u20ac)"] = _cmp_df["Plan (\u20ac)"] - _cmp_df["Actual (\u20ac)"]
                    _cmp_df = _cmp_df.sort_values(["Project No.", "Month"]).reset_index(drop=True)
                    _cmp_table_df["Variance (\u20ac)"] = _cmp_table_df["Plan (\u20ac)"] - _cmp_table_df["Actual (\u20ac)"]
                    _cmp_table_df = _cmp_table_df.sort_values(["Project No.", "Task", "Month"]).reset_index(drop=True)

                    _view_df = _cmp_df.copy()
                    _view_table_df = _cmp_table_df.copy()

                    if _view_df.empty:
                        st.info("No rows for selected Project No. filter.")
                    else:
                        _month_order = _cmp_months  # always show all project months on x-axis
                        _pf_budget_mcrs = {
                            "BM-00110021_002",
                            "BM-00110021_003",
                            "BM-00110021_004",
                            "BM-00110021_005",
                        }
                        _summary_mcr_scope = {str(_m) for _m in _sel_pnos_set if str(_m).strip()}
                        _summary_is_pf_scope = _summary_mcr_scope == _pf_budget_mcrs
                        _summary_scope_label = "PF" if _summary_is_pf_scope else "Selected Project No."
                        _summary_scope_title = f"{_summary_scope_label} Forecast EAC gap analysis"
                        _penske_chub_mcrs = {"BM-00112873_001"}

                        _actual_stacked = (
                            _view_df.groupby(["Month", "Project No."], as_index=False)["Actual (\u20ac)"]
                            .sum()
                            .rename(columns={"Actual (\u20ac)": "Amount"})
                        )
                        _actual_visible_pnos = set(
                            _actual_stacked.loc[_actual_stacked["Amount"] > 0, "Project No."].astype(str).tolist()
                        )
                        _actual_stacked = _actual_stacked[
                            _actual_stacked["Project No."].astype(str).isin(_actual_visible_pnos)
                        ].copy()
                        _actual_stacked["Series"] = "Actual \u2013 " + _actual_stacked["Project No."].astype(str)

                        _plan_total = (
                            _view_df.groupby("Month", as_index=False)["Plan (\u20ac)"]
                            .sum()
                            .rename(columns={"Plan (\u20ac)": "Amount"})
                        )
                        _plan_total["Project No."] = "(total plan)"
                        _plan_total["Series"] = "Total Plan"

                        # Use full filtered actuals for monthly totals (including zero/negative corrections),
                        # not only the visibly stacked subsets.
                        _actual_total = (
                            _act_df.groupby("Month", as_index=False)["Actual (\u20ac)"]
                            .sum()
                            .rename(columns={"Actual (\u20ac)": "Actual Total (\u20ac)"})
                        )

                        _cum_df = (
                            _plan_total[["Month", "Amount"]]
                            .rename(columns={"Amount": "Plan Total (\u20ac)"})
                            .merge(_actual_total, on="Month", how="outer")
                            .fillna(0.0)
                        )
                        _cum_df["Month"] = pd.Categorical(_cum_df["Month"], categories=_month_order, ordered=True)
                        _cum_df = _cum_df.sort_values("Month").reset_index(drop=True)
                        _cum_df["Plan Cum (\u20ac)"] = _cum_df["Plan Total (\u20ac)"].cumsum()
                        _cum_df["Actual Cum (\u20ac)"] = _cum_df["Actual Total (\u20ac)"].cumsum()

                        _current_ym = datetime.date.today().strftime("%Y-%m")

                        # Build Forecast EAC monthly values using the same section 5.1 foundations:
                        # task-name mappings, special non-expandable MCR handling, and override precedence.
                        import db_task_mappings
                        import db_forecast_overrides

                        _eac_mcr_scope = {str(_m) for _m in _sel_pnos_set}
                        _mcrs_without_task_match = {"BM-00110021_004", "BM-00110021_005"}

                        _task_mappings = db_task_mappings.get_all_task_mappings(_cmp_proj["id"])
                        _task_mapping_exact = {
                            (m["actual_task_name"], m["actual_mcr"]): m["plan_task_name"]
                            for m in _task_mappings if m["actual_mcr"]
                        }
                        _task_mapping_catchall = {
                            m["actual_task_name"]: m["plan_task_name"]
                            for m in _task_mappings if not m["actual_mcr"]
                        }

                        _task_mcr_lookup = {}
                        _plan_task_ids_by_mcr = {}
                        _task_names_by_mcr = {}
                        _task_plan_by_mcr_task_rg = {}
                        _task_plan_by_task_rg = {}
                        for _t in _cmp_tasks:
                            _tid = int(_t["id"])
                            _tn = _cmp_task_label(_t.get("task_name"))
                            _rg_plan = str(_t.get("resource_group") or "").strip()
                            _mcr_val = ""
                            if _cmp_mcr_col:
                                _mcr_val = str(_cmp_tvmap.get((_tid, _cmp_mcr_col), "") or "").strip()
                                if not _mcr_val:
                                    _mcr_val = str(_cmp_vmap.get((_tid, _cmp_mcr_col), "") or "").strip()
                            _mcr_val = _cmp_canonical_project_no(_mcr_val)
                            if not _mcr_val:
                                _mcr_val = "(blank)"

                            if _tn and _tn not in _task_mcr_lookup:
                                _task_mcr_lookup[_tn] = _mcr_val
                            _plan_task_ids_by_mcr.setdefault(_mcr_val, set()).add(_tid)
                            _task_names_by_mcr.setdefault(_mcr_val, set()).add(_tn)
                            if _tn:
                                _task_plan_by_mcr_task_rg.setdefault((_mcr_val, _tn.lower(), _rg_plan.lower()), _tn)
                                _task_plan_by_task_rg.setdefault((_tn.lower(), _rg_plan.lower()), _tn)

                        _monthly_by_key = {}  # (MCR, task) -> month -> amount
                        _monthly_by_mcr = {}  # MCR -> month -> amount
                        _mapped_actual_task_names_by_mcr = {}
                        for _a in _cmp_actuals:
                            _dt = pd.to_datetime(_a.get("date"), errors="coerce")
                            if pd.isna(_dt):
                                continue
                            _ym = _dt.strftime("%Y-%m")
                            if _ym not in _cmp_months or _ym >= _current_ym:
                                continue

                            _amt = float(_a.get("amount", 0.0) or 0.0)
                            _task_name_raw = str(_a.get("task_name") or "").strip()
                            _rg_raw = str(_a.get("resource_group") or "").strip()
                            _mcr_from_actual = _cmp_canonical_project_no(_a.get("project_no"))
                            _task_name_key = (
                                _task_mapping_exact.get((_task_name_raw, _mcr_from_actual))
                                or _task_plan_by_mcr_task_rg.get((_mcr_from_actual, _task_name_raw.lower(), _rg_raw.lower()))
                                or _task_mapping_catchall.get(_task_name_raw)
                                or _task_plan_by_task_rg.get((_task_name_raw.lower(), _rg_raw.lower()))
                                or _task_name_raw
                                or "(unmapped task)"
                            )
                            if _mcr_from_actual:
                                _mapped_actual_task_names_by_mcr.setdefault(_mcr_from_actual, set()).add(str(_task_name_key or "").lower())

                            if _mcr_from_actual in _mcrs_without_task_match:
                                if _mcr_from_actual in (_eac_mcr_scope | _pf_budget_mcrs):
                                    _monthly_by_mcr.setdefault(_mcr_from_actual, {}).setdefault(_ym, 0.0)
                                    _monthly_by_mcr[_mcr_from_actual][_ym] = _monthly_by_mcr[_mcr_from_actual][_ym] + _amt
                            else:
                                _mcr_key = _mcr_from_actual or _task_mcr_lookup.get(_task_name_key, "(blank)")
                                if _mcr_key in (_eac_mcr_scope | _pf_budget_mcrs):
                                    _key = (_mcr_key, _task_name_key)
                                    _monthly_by_key.setdefault(_key, {})[_ym] = _monthly_by_key.get(_key, {}).get(_ym, 0.0) + _amt

                        _all_overrides = db_forecast_overrides.get_all_forecast_overrides(_cmp_proj["id"])
                        _mcr_has_task0 = {
                            str(_mcr)
                            for _mcr, _ids in _plan_task_ids_by_mcr.items()
                            if 0 in _ids
                        }
                        _mcr_overrides = {}
                        _task_overrides = {}
                        _ignored_mcr_level_override_mcrs = set()
                        for _ov in _all_overrides:
                            _ov_month = str(_ov.get("month_year") or "")
                            if _ov_month not in _cmp_months or _ov_month < _current_ym:
                                continue
                            _ov_mcr = _cmp_canonical_project_no(_ov.get("mcr"))
                            if _ov_mcr not in (_eac_mcr_scope | _pf_budget_mcrs):
                                continue
                            _ov_amount = float(_ov.get("override_amount", 0.0) or 0.0)
                            _ov_task_id_raw = _ov.get("task_id")
                            if _ov_task_id_raw is None:
                                _ov_task_id = -1
                            else:
                                _ov_task_id = int(_ov_task_id_raw)
                            # Backward compatibility: historical MCR-level rows may be persisted as 0.
                            if _ov_task_id == 0 and _ov_mcr not in _mcr_has_task0:
                                _ov_task_id = -1
                            if _ov_task_id == -1:
                                # MCR-level overrides are only valid for non-expandable MCRs.
                                if _ov_mcr in _mcrs_without_task_match:
                                    _mcr_overrides[(_ov_mcr, _ov_month)] = _ov_amount
                                elif _ov_mcr in _summary_mcr_scope:
                                    _ignored_mcr_level_override_mcrs.add(_ov_mcr)
                            else:
                                _task_overrides[(_ov_mcr, _ov_task_id, _ov_month)] = _ov_amount

                        _eac_month_values = {}
                        for _m in _cmp_months:
                            _month_total = 0.0
                            for _mcr in _eac_mcr_scope:
                                if _m < _current_ym:
                                    if _mcr in _mcrs_without_task_match:
                                        _mcr_month_total = float(_monthly_by_mcr.get(_mcr, {}).get(_m, 0.0) or 0.0)
                                    else:
                                        _mcr_month_total = 0.0
                                        for _tn in _task_names_by_mcr.get(_mcr, set()):
                                            _mcr_month_total += float(_monthly_by_key.get((_mcr, _tn), {}).get(_m, 0.0) or 0.0)
                                else:
                                    if (_mcr, _m) in _mcr_overrides:
                                        _mcr_month_total = float(_mcr_overrides.get((_mcr, _m), 0.0) or 0.0)
                                    else:
                                        _mcr_month_total = 0.0
                                        for _tid in _plan_task_ids_by_mcr.get(_mcr, set()):
                                            _base_val = float(_cmp_vmap.get((_tid, _m), 0.0) or 0.0)
                                            _mcr_month_total += float(_task_overrides.get((_mcr, _tid, _m), _base_val) or 0.0)
                                _month_total += _mcr_month_total
                            _eac_month_values[_m] = _month_total

                        _eac_monthly = pd.DataFrame({"Month": _month_order})
                        _eac_monthly["Forecast EAC Monthly (\u20ac)"] = _eac_monthly["Month"].astype(str).map(lambda _m: _eac_month_values.get(_m, 0.0))
                        _eac_monthly["Forecast EAC Cum (\u20ac)"] = pd.to_numeric(_eac_monthly["Forecast EAC Monthly (\u20ac)"], errors="coerce").fillna(0.0).cumsum()

                        _risk_bundle = db.compute_project_financial_risk_monthly(_cmp_proj["id"], _cmp_months)
                        _risk_mappings_for_project = db.list_financial_risk_mappings(_cmp_proj["id"])
                        _risk_rows_for_project = db.list_financial_risks(_cmp_proj["id"])
                        _risk_row_by_id = {int(_r.get("id") or 0): _r for _r in _risk_rows_for_project}
                        _selected_covered_by_risk = {}
                        _rmit_covered_by_risk_chart = {}
                        for _risk_mapping in _risk_mappings_for_project:
                            _risk_id = int(_risk_mapping.get("risk_id") or 0)
                            _risk_row = _risk_row_by_id.get(_risk_id, {})
                            _risk_link_type = str(_risk_row.get("link_type") or "standalone").strip().lower()
                            if _risk_link_type == "existing_task":
                                _origin_mcr = _cmp_canonical_project_no(_risk_row.get("linked_mcr"))
                                if _origin_mcr in _summary_mcr_scope:
                                    _rmit_covered_by_risk_chart[_risk_id] = _rmit_covered_by_risk_chart.get(_risk_id, 0.0) + float(_risk_mapping.get("covered_amount") or 0.0)

                            _mitigation_status = str(_risk_mapping.get("mitigation_status") or "planned").strip().lower() or "planned"
                            if _mitigation_status == "implemented":
                                _mitigation_status = "approved"
                            elif _mitigation_status == "included_in_plan":
                                _mitigation_status = "planned"
                            if _mitigation_status != "approved":
                                continue
                            _mapped_mcr = _cmp_canonical_project_no(_risk_mapping.get("mapped_mcr"))
                            if _mapped_mcr in _summary_mcr_scope:
                                _selected_covered_by_risk[_risk_id] = _selected_covered_by_risk.get(_risk_id, 0.0) + float(_risk_mapping.get("covered_amount") or 0.0)

                        _risk_monthly_vals = {_m: 0.0 for _m in _cmp_months}
                        _project_start_month = _cmp_months[0] if _cmp_months else ""
                        _project_end_month = _cmp_months[-1] if _cmp_months else ""
                        for _risk_row in _risk_bundle.get("risk_rows", []):
                            _risk_id = int(_risk_row.get("id") or 0)
                            _initial_amount = float(_risk_row.get("total_initial_amount") or 0.0)
                            _selected_covered_amount = min(float(_selected_covered_by_risk.get(_risk_id, 0.0) or 0.0), _initial_amount)
                            _selected_remaining_amount = max(_initial_amount - _selected_covered_amount, 0.0)
                            _month_identified = str(_risk_row.get("month_identified_ym") or "")
                            if _selected_remaining_amount <= 0.000001 or not _month_identified or not _cmp_months or _month_identified > _project_end_month:
                                continue
                            _spread_start = _month_identified if _month_identified >= _project_start_month else _project_start_month
                            _spread_months = [_m for _m in _cmp_months if _m >= _spread_start]
                            if not _spread_months:
                                continue
                            _base_risk_amount = round(_selected_remaining_amount / len(_spread_months), 2)
                            for _risk_month in _spread_months[:-1]:
                                _risk_monthly_vals[_risk_month] = _risk_monthly_vals.get(_risk_month, 0.0) + _base_risk_amount
                            _last_risk_amount = round(_selected_remaining_amount - (_base_risk_amount * (len(_spread_months) - 1)), 2)
                            _risk_monthly_vals[_spread_months[-1]] = _risk_monthly_vals.get(_spread_months[-1], 0.0) + _last_risk_amount
                        _risk_monthly = pd.DataFrame({"Month": _month_order})
                        _risk_monthly["Financial Risks Monthly (\u20ac)"] = _risk_monthly["Month"].astype(str).map(lambda _m: _risk_monthly_vals.get(_m, 0.0))
                        _risk_monthly["Financial Risks Cum (\u20ac)"] = pd.to_numeric(_risk_monthly["Financial Risks Monthly (\u20ac)"], errors="coerce").fillna(0.0).cumsum()

                        _rmit_total_coverage_chart = float(sum(float(_v or 0.0) for _v in _rmit_covered_by_risk_chart.values()))

                        _chart_df = _actual_stacked.copy()
                        _chart = px.bar(
                            _chart_df,
                            x="Month",
                            y="Amount",
                            color="Series",
                            barmode="stack",
                            category_orders={"Month": _month_order},
                            height=620,
                            title="Monthly Actuals by Project No. vs Budget Targets",
                        )
                        _month_x_map = {str(_m): float(_i) for _i, _m in enumerate(_month_order)}
                        _rmit_line_x = []
                        _rmit_line_y = []

                        def _month_x(_month):
                            return _month_x_map.get(str(_month), float(len(_month_x_map) - 1))

                        for _tr in _chart.data:
                            _bar_months = [str(_x) for _x in _tr.x]
                            _tr.customdata = [[_m] for _m in _bar_months]
                            _tr.x = [_month_x(_x) for _x in _bar_months]
                            _tr.hovertemplate = f"Month: %{{customdata[0]}}<br>Project No.: {_tr.name}<br>Amount: € %{{y:,.0f}}<extra></extra>"
                            _tr.marker.line.width = 0
                            _tr.offsetgroup = "actual"

                        def _fmt_million_eur(_amount):
                            return f"€ {float(_amount or 0.0) / 1_000_000:.2f}M"

                        _endpoint_labels = []

                        if not _cum_df.empty:
                            _budget_marker_x = str(_cum_df["Month"].iloc[-1])
                            _pf_budget_mcrs = {
                                "BM-00110021_002",
                                "BM-00110021_003",
                                "BM-00110021_004",
                                "BM-00110021_005",
                            }
                            _penske_chub_mcrs = {"BM-00112873_001"}
                            _budget_totals_by_pno = _view_df.groupby("Project No.", as_index=True)["Plan (€)"].sum()
                            _pf_budget_total = float(_budget_totals_by_pno.loc[_budget_totals_by_pno.index.astype(str).isin(_pf_budget_mcrs)].sum()) if not _budget_totals_by_pno.empty else 0.0
                            _penske_chub_budget_total = float(_budget_totals_by_pno.loc[_budget_totals_by_pno.index.astype(str).isin(_penske_chub_mcrs)].sum()) if not _budget_totals_by_pno.empty else 0.0
                            _penske_chub_budget_stacked_total = _pf_budget_total + _penske_chub_budget_total

                            if abs(_pf_budget_total) > 0.000001:
                                _chart.add_trace(
                                    go.Scatter(
                                        x=[_month_x(_budget_marker_x)],
                                        y=[_pf_budget_total],
                                        mode="markers",
                                        name="PF Budget total",
                                        legendgroup="pf_budget",
                                        marker={"size": 18, "symbol": "diamond-wide", "color": "#2F3A45", "line": {"width": 2, "color": "#FFFFFF"}},
                                        customdata=[[_budget_marker_x]],
                                        hovertemplate="PF Budget total<br>Month: %{customdata[0]}<br>Amount: € %{y:,.0f}<extra></extra>",
                                    )
                                )
                                _endpoint_labels.append(("pf", "pf_budget", _budget_marker_x, _pf_budget_total, _pf_budget_total, "#2F3A45"))
                            if abs(_penske_chub_budget_total) > 0.000001:
                                _chart.add_trace(
                                    go.Scatter(
                                        x=[_month_x(_budget_marker_x)],
                                        y=[_penske_chub_budget_stacked_total],
                                        mode="markers",
                                        name="Penske C-Hub budget total",
                                        legendgroup="penske_budget",
                                        marker={"size": 18, "symbol": "diamond-wide", "color": "#54A24B", "line": {"width": 2, "color": "#FFFFFF"}},
                                        customdata=[[_budget_marker_x, _pf_budget_total, _penske_chub_budget_total]],
                                        hovertemplate=(
                                            "Penske C-Hub budget total<br>"
                                            "Month: %{customdata[0]}<br>"
                                            "Penske amount: € %{customdata[2]:,.0f}<br>"
                                            "Stacked budget target: € %{y:,.0f}<extra></extra>"
                                        ),
                                    )
                                )
                                _endpoint_labels.append(("penske", "penske_budget", _budget_marker_x, _penske_chub_budget_stacked_total, _penske_chub_budget_total, "#54A24B"))
                        _cum_actual_df = _cum_df[_cum_df["Month"].astype(str) < _current_ym]
                        _chart.add_trace(
                            go.Scatter(
                                x=[_month_x(_m) for _m in _cum_actual_df["Month"].astype(str)],
                                y=_cum_actual_df["Actual Cum (\u20ac)"],
                                mode="lines+markers",
                                name="Cumulative Actual",
                                line={"dash": "solid", "width": 3, "color": "#0B6E4F"},
                                marker={"size": 6},
                                customdata=_cum_actual_df["Month"].astype(str),
                                hovertemplate="Cumulative Actual<br>Month: %{customdata}<br>Amount: € %{y:,.0f}<extra></extra>",
                            )
                        )
                        if not _cum_actual_df.empty:
                            _actual_ytd_avg = float(
                                pd.to_numeric(_cum_actual_df["Actual Total (€)"], errors="coerce")
                                .fillna(0.0)
                                .mean()
                            )
                            _last_actual_month = str(_cum_actual_df.iloc[-1]["Month"])
                            _last_actual_cum = float(pd.to_numeric(_cum_actual_df.iloc[-1]["Actual Cum (€)"], errors="coerce") or 0.0)
                            _future_trend_months = [_m for _m in _month_order if str(_m) > _last_actual_month]
                            if _future_trend_months:
                                _trend_x = [_last_actual_month]
                                _trend_y = [_last_actual_cum]
                                _trend_avg_values = [0.0]
                                for _future_month in _future_trend_months:
                                    _trend_x.append(str(_future_month))
                                    _trend_y.append(float(_trend_y[-1]) + _actual_ytd_avg)
                                    _trend_avg_values.append(_actual_ytd_avg)
                                _trend_customdata = list(zip(_trend_x, _trend_avg_values))
                                _chart.add_trace(
                                    go.Scatter(
                                        x=[_month_x(_m) for _m in _trend_x],
                                        y=_trend_y,
                                        mode="lines",
                                        name="Cumulative Actual Trend (YTD avg)",
                                        legendgroup="actual_trend",
                                        line={"dash": "dash", "width": 3, "color": "#0B6E4F"},
                                        customdata=_trend_customdata,
                                        hovertemplate=(
                                            "Cumulative Actual Trend<br>"
                                            "Month: %{customdata[0]}<br>"
                                            "YTD average monthly actual: € %{customdata[1]:,.0f}<br>"
                                            "Projected cumulative actual: € %{y:,.0f}<extra></extra>"
                                        ),
                                    )
                                )
                                _endpoint_labels.append(("actual_trend", "actual_trend", _trend_x[-1], _trend_y[-1], _trend_y[-1], "#0B6E4F"))
                        _eac_plan_months = _eac_monthly[_eac_monthly["Month"].astype(str) >= _current_ym].copy()
                        if not _eac_plan_months.empty:
                            _eac_line_x = _eac_plan_months["Month"].astype(str).tolist()
                            _eac_line_y = _eac_plan_months["Forecast EAC Cum (\u20ac)"].tolist()
                            if not _cum_actual_df.empty:
                                _anchor_x = str(_cum_actual_df.iloc[-1]["Month"])
                                _anchor_y = float(pd.to_numeric(_cum_actual_df.iloc[-1]["Actual Cum (\u20ac)"], errors="coerce") or 0.0)
                                _eac_line_x = [_anchor_x] + _eac_line_x
                                _eac_line_y = [_anchor_y] + _eac_line_y
                            _chart.add_trace(
                                go.Scatter(
                                    x=[_month_x(_m) for _m in _eac_line_x],
                                    y=_eac_line_y,
                                    mode="lines+markers",
                                    name="Forecast EAC",
                                    legendgroup="eac",
                                    line={"dash": "dash", "width": 3, "color": "#C75000"},
                                    marker={"size": 6, "symbol": "diamond-open"},
                                    customdata=_eac_line_x,
                                    hovertemplate="Forecast EAC<br>Month: %{customdata}<br>Amount: € %{y:,.0f}<extra></extra>",
                                )
                            )

                            _rmit_line_x = list(_eac_line_x)
                            _rmit_line_y = []
                            if _rmit_line_x:
                                _rmit_start_y = float(_eac_line_y[0])
                                _rmit_end_y = float(_eac_line_y[-1]) - _rmit_total_coverage_chart
                                _rmit_steps = max(len(_rmit_line_x) - 1, 1)
                                _rmit_line_y = [
                                    _rmit_start_y + ((_rmit_end_y - _rmit_start_y) * (_idx / _rmit_steps))
                                    for _idx in range(len(_rmit_line_x))
                                ]
                            _chart.add_trace(
                                go.Scatter(
                                    x=[_month_x(_m) for _m in _rmit_line_x],
                                    y=_rmit_line_y,
                                    mode="lines+markers",
                                    name="Risk-mitigated Forecast EAC",
                                    legendgroup="rmit",
                                    line={"dash": "dashdot", "width": 3, "color": "#F28E2B"},
                                    marker={"size": 6, "symbol": "circle-open"},
                                    customdata=_rmit_line_x,
                                    hovertemplate="Risk-mitigated Forecast EAC<br>Month: %{customdata}<br>Amount: € %{y:,.0f}<extra></extra>",
                                )
                            )

                            _risk_plan_months = _risk_monthly[_risk_monthly["Month"].astype(str) >= _current_ym].copy()
                            if not _risk_plan_months.empty:
                                _risk_line_x = _risk_plan_months["Month"].astype(str).tolist()
                                _risk_line_y = (
                                    _cum_df[_cum_df["Month"].astype(str) >= _current_ym]["Plan Cum (\u20ac)"].to_numpy()
                                    + _risk_plan_months["Financial Risks Cum (\u20ac)"].to_numpy()
                                ).tolist()
                                if not _cum_actual_df.empty:
                                    _anchor_x = str(_cum_actual_df.iloc[-1]["Month"])
                                    _anchor_plan = float(pd.to_numeric(_cum_df.loc[_cum_df["Month"].astype(str) == _anchor_x, "Plan Cum (\u20ac)"], errors="coerce").fillna(0.0).sum())
                                    _anchor_risk = float(pd.to_numeric(_risk_monthly.loc[_risk_monthly["Month"].astype(str) == _anchor_x, "Financial Risks Cum (\u20ac)"], errors="coerce").fillna(0.0).sum())
                                    _risk_line_x = [_anchor_x] + _risk_line_x
                                    _risk_line_y = [_anchor_plan + _anchor_risk] + _risk_line_y
                                _chart.add_trace(
                                    go.Scatter(
                                        x=[_month_x(_m) for _m in _risk_line_x],
                                        y=_risk_line_y,
                                        mode="lines+markers",
                                        name="Plan incl. remaining financial risks",
                                        legendgroup="risk",
                                        line={"dash": "dot", "width": 3, "color": "#8E44AD"},
                                        marker={"size": 6, "symbol": "x-open"},
                                        customdata=_risk_line_x,
                                        hovertemplate="Plan incl. remaining financial risks<br>Month: %{customdata}<br>Amount: € %{y:,.0f}<extra></extra>",
                                    )
                                )

                        _chart.update_layout(
                            legend_title_text="Series",
                            legend={"groupclick": "togglegroup"},
                            xaxis_title="Month",
                            yaxis_title="Amount (\u20ac)",
                            bargap=0.2,
                            bargroupgap=0.08,
                            xaxis={
                                "tickmode": "array",
                                "tickvals": [_month_x(_m) for _m in _month_order],
                                "ticktext": _month_order,
                                "tickangle": -45,
                                "range": [-0.5, max(len(_month_order) - 0.1, 0.5)],
                            },
                        )

                        _label_key_prefix = f"dash_14_endpoint_label_{_cmp_proj['id']}"
                        _label_position_defaults = {
                            "pf": (0.18, 2),
                            "penske": (0.18, -2),
                            "actual_trend": (0.18, 3),
                            "eac": (0.18, -1),
                            "risk": (0.18, 1),
                            "rmit": (0.18, -3),
                        }
                        _label_offsets = dict(_label_position_defaults)
                        with st.expander("Endpoint label positions", expanded=False):
                            _offset_cols = st.columns(6)
                            for _offset_col, (_offset_key, _offset_label) in zip(
                                _offset_cols,
                                [
                                    ("pf", "PF"),
                                    ("penske", "Penske"),
                                    ("actual_trend", "Actual Trend"),
                                    ("eac", "Forecast EAC"),
                                    ("risk", "Risk"),
                                    ("rmit", "Risk-mitigated"),
                                ],
                            ):
                                _default_x, _default_y = _label_position_defaults[_offset_key]
                                with _offset_col:
                                    _label_offsets[_offset_key] = (
                                        st.slider(
                                            f"{_offset_label} X",
                                            min_value=0.00,
                                            max_value=0.60,
                                            value=_default_x,
                                            step=0.02,
                                            key=f"{_label_key_prefix}_{_offset_key}_x_months",
                                        ),
                                        st.slider(
                                            f"{_offset_label} Y offset (%)",
                                            min_value=-10,
                                            max_value=10,
                                            value=_default_y,
                                            step=1,
                                            key=f"{_label_key_prefix}_{_offset_key}_y_pct",
                                        ),
                                    )

                        _label_y_values = [float(_y) for *_unused, _y, _amount, _color in _endpoint_labels]
                        if _eac_line_y:
                            _eac_final = _eac_line_y[-1]
                            _eac_final_x = _eac_line_x[-1]
                            _label_y_values.append(float(_eac_final))
                        if _risk_line_y:
                            _risk_final = _risk_line_y[-1]
                            _risk_final_x = _risk_line_x[-1]
                            _label_y_values.append(float(_risk_final))
                        if _rmit_line_y:
                            _rmit_final = _rmit_line_y[-1]
                            _rmit_final_x = _rmit_line_x[-1]
                            _label_y_values.append(float(_rmit_final))
                        _label_y_span = max(_label_y_values) - min(_label_y_values) if _label_y_values else 0.0
                        _label_y_unit = _label_y_span / 100 if abs(_label_y_span) > 0.000001 else 1.0

                        def _add_endpoint_label(_label_key, _legendgroup, _x, _y, _amount, _color):
                            _label_x_offset, _label_y_offset = _label_offsets.get(_label_key, _label_position_defaults[_label_key])
                            _label_y = float(_y) + (_label_y_offset * _label_y_unit)
                            _chart.add_trace(
                                go.Scatter(
                                    x=[_month_x(_x) + _label_x_offset],
                                    y=[_label_y],
                                    mode="text",
                                    text=[_fmt_million_eur(_amount)],
                                    textposition="middle right",
                                    textfont={"size": 12, "color": _color},
                                    name=f"{_legendgroup} endpoint label",
                                    legendgroup=_legendgroup,
                                    showlegend=False,
                                    hoverinfo="skip",
                                )
                            )

                        for _label_key, _legendgroup, _x, _y, _amount, _color in _endpoint_labels:
                            _add_endpoint_label(_label_key, _legendgroup, _x, _y, _amount, _color)
                        if _eac_line_y:
                            _add_endpoint_label("eac", "eac", _eac_final_x, _eac_final, _eac_final, "#C75000")
                        if _risk_line_y:
                            _add_endpoint_label("risk", "risk", _risk_final_x, _risk_final, _risk_final, "#8E44AD")
                        if _rmit_line_y:
                            _add_endpoint_label("rmit", "rmit", _rmit_final_x, _rmit_final, _rmit_final, "#F28E2B")
                        _chart_config = {"displayModeBar": True}
                        st.plotly_chart(_chart, use_container_width=True, config=_chart_config)

                        _pf_plan_items = []
                        _pf_mitigation_rows = db.list_financial_risk_mappings(_cmp_proj["id"])
                        _pf_risk_rows = db.list_financial_risks(_cmp_proj["id"])
                        _pf_status_order = ["approved", "planned", "identified", "cancelled"]
                        _pf_status_labels = {
                            "approved": "Approved",
                            "planned": "Planned",
                            "identified": "Identified",
                            "cancelled": "Cancelled",
                        }
                        _pf_org_col_key = None
                        for _cm in _cmp_cols:
                            _k_norm = str(_cm.get("col_key") or "").strip().lower().replace("_", " ")
                            _l_norm = str(_cm.get("col_label") or "").strip().lower().replace("_", " ")
                            if (
                                "organisation" in _k_norm
                                or "organization" in _k_norm
                                or "organisation" in _l_norm
                                or "organization" in _l_norm
                            ):
                                _pf_org_col_key = _cm.get("col_key")
                                break

                        def _pf_norm_mitigation_status(_status_raw):
                            _status = str(_status_raw or "planned").strip().lower() or "planned"
                            if _status == "implemented":
                                return "approved"
                            if _status == "included_in_plan":
                                return "planned"
                            if _status in {"identified", "planned", "approved", "cancelled"}:
                                return _status
                            return "planned"

                        def _pf_format_mitigation_statuses(_status_values):
                            _status_set = {str(_s or "").strip().lower() for _s in _status_values if str(_s or "").strip()}
                            if not _status_set:
                                return ""
                            _ordered = [
                                _pf_status_labels[_s]
                                for _s in _pf_status_order
                                if _s in _status_set
                            ]
                            _remaining = sorted(_status_set - set(_pf_status_order))
                            _ordered.extend(str(_s).title() for _s in _remaining)
                            return ", ".join(_ordered)

                        def _pf_cost_type_label(_raw_cost_type):
                            _txt = str(_raw_cost_type or "").strip().lower()
                            return "Labour costs" if "lab" in _txt else "Other cost"

                        def _pf_merge_csv_values(_values, _default=""):
                            _clean = sorted({str(_v).strip() for _v in _values if str(_v).strip()})
                            return ", ".join(_clean) if _clean else _default

                        _pf_risk_by_id = {int(_r.get("id") or 0): _r for _r in _pf_risk_rows}
                        _pf_mitigation_coverage_by_origin_task = {}
                        _pf_mitigation_coverage_by_origin_mcr = {}
                        for _mit in _pf_mitigation_rows:
                            _risk_id = int(_mit.get("risk_id") or 0)
                            _risk_row = _pf_risk_by_id.get(_risk_id, {})
                            _risk_link_type = str(_risk_row.get("link_type") or "standalone").strip().lower()
                            if _risk_link_type != "existing_task":
                                continue
                            _origin_mcr = _cmp_canonical_project_no(_risk_row.get("linked_mcr"))
                            _origin_task = str(_risk_row.get("linked_task_name") or "").strip()
                            _covered_amount = float(_mit.get("covered_amount") or 0.0)
                            _status_norm = _pf_norm_mitigation_status(_mit.get("mitigation_status"))
                            if _origin_mcr:
                                _pf_mitigation_coverage_by_origin_mcr.setdefault(
                                    _origin_mcr,
                                    {"amount": 0.0, "approved_amount": 0.0, "approved_planned_amount": 0.0, "statuses": []},
                                )
                                _pf_mitigation_coverage_by_origin_mcr[_origin_mcr]["amount"] += _covered_amount
                                if _status_norm == "approved":
                                    _pf_mitigation_coverage_by_origin_mcr[_origin_mcr]["approved_amount"] += _covered_amount
                                    _pf_mitigation_coverage_by_origin_mcr[_origin_mcr]["approved_planned_amount"] += _covered_amount
                                elif _status_norm == "planned":
                                    _pf_mitigation_coverage_by_origin_mcr[_origin_mcr]["approved_planned_amount"] += _covered_amount
                                _pf_mitigation_coverage_by_origin_mcr[_origin_mcr]["statuses"].append(_status_norm)
                            if _origin_mcr and _origin_task:
                                _task_key = (_origin_mcr.lower(), _origin_task.lower())
                                _pf_mitigation_coverage_by_origin_task.setdefault(
                                    _task_key,
                                    {"amount": 0.0, "approved_amount": 0.0, "approved_planned_amount": 0.0, "statuses": []},
                                )
                                _pf_mitigation_coverage_by_origin_task[_task_key]["amount"] += _covered_amount
                                if _status_norm == "approved":
                                    _pf_mitigation_coverage_by_origin_task[_task_key]["approved_amount"] += _covered_amount
                                    _pf_mitigation_coverage_by_origin_task[_task_key]["approved_planned_amount"] += _covered_amount
                                elif _status_norm == "planned":
                                    _pf_mitigation_coverage_by_origin_task[_task_key]["approved_planned_amount"] += _covered_amount
                                _pf_mitigation_coverage_by_origin_task[_task_key]["statuses"].append(_status_norm)

                        for _t in _cmp_tasks:
                            _tid = int(_t["id"])
                            _tn = _cmp_task_label(_t.get("task_name"))
                            _rg = str(_t.get("resource_group") or "").strip() or "(blank)"
                            _cost_type = _pf_cost_type_label(_t.get("cost_type"))
                            _organization = ""
                            if _pf_org_col_key:
                                _organization = str(_cmp_tvmap.get((_tid, _pf_org_col_key), "") or "").strip()
                                if not _organization:
                                    _organization = str(_cmp_vmap.get((_tid, _pf_org_col_key), "") or "").strip()
                            _organization = _organization or "(blank)"
                            _mcr_val = ""
                            if _cmp_mcr_col:
                                _mcr_val = str(_cmp_tvmap.get((_tid, _cmp_mcr_col), "") or "").strip()
                                if not _mcr_val:
                                    _mcr_val = str(_cmp_vmap.get((_tid, _cmp_mcr_col), "") or "").strip()
                            _mcr_val = _cmp_canonical_project_no(_mcr_val)
                            if _mcr_val in _summary_mcr_scope:
                                _pf_plan_items.append(
                                    {
                                        "Project MCR #": _mcr_val,
                                        "Task": _tn,
                                        "Cost type": _cost_type,
                                        "Organization": _organization,
                                        "Resource group": _rg,
                                        "__task_id": _tid,
                                    }
                                )

                        _pf_analysis_rows = []
                        _pf_plan_items_df = pd.DataFrame(_pf_plan_items)
                        _n_completed_months = len([_m for _m in _cmp_months if _m < _current_ym])
                        if _summary_mcr_scope and not _pf_plan_items_df.empty:
                            for _mcr in sorted(_summary_mcr_scope):
                                _mcr_items = _pf_plan_items_df[_pf_plan_items_df["Project MCR #"] == _mcr].copy()
                                if _mcr_items.empty:
                                    continue

                                if _mcr in _mcrs_without_task_match:
                                    _plan_total = 0.0
                                    for _tid in _mcr_items["__task_id"].astype(int).tolist():
                                        for _m in _cmp_months:
                                            _plan_total += float(_cmp_vmap.get((_tid, _m), 0.0) or 0.0)

                                    _actual_ytd = sum(float(_monthly_by_mcr.get(_mcr, {}).get(_m, 0.0) or 0.0) for _m in _cmp_months if _m < _current_ym)
                                    _future_eac = 0.0
                                    for _m in _cmp_months:
                                        if _m < _current_ym:
                                            continue
                                        if (_mcr, _m) in _mcr_overrides:
                                            _future_eac += float(_mcr_overrides.get((_mcr, _m), 0.0) or 0.0)
                                        else:
                                            for _tid in _mcr_items["__task_id"].astype(int).tolist():
                                                _base = float(_cmp_vmap.get((_tid, _m), 0.0) or 0.0)
                                                _future_eac += float(_task_overrides.get((_mcr, _tid, _m), _base) or 0.0)
                                    _eac_total = _actual_ytd + _future_eac
                                    _avg_monthly_actual = _actual_ytd / _n_completed_months if _n_completed_months > 0 else 0.0
                                    _prognosis_ytd = _avg_monthly_actual * len(_cmp_months)
                                    _mcr_mit = _pf_mitigation_coverage_by_origin_mcr.get(
                                        _mcr,
                                        {"amount": 0.0, "approved_amount": 0.0, "approved_planned_amount": 0.0, "statuses": []},
                                    )
                                    _pf_analysis_rows.append(
                                        {
                                            "Project MCR #": _mcr,
                                            "Driver": "(MCR-level aggregate)",
                                            "Cost type": _pf_merge_csv_values(_mcr_items["Cost type"].tolist(), "(multiple)"),
                                            "Organization": _pf_merge_csv_values(_mcr_items["Organization"].tolist(), "(multiple)"),
                                            "Resource group": "(multiple)",
                                            "Budget (€)": _plan_total,
                                            "YTD Actual (€)": _actual_ytd,
                                            "Prognosis (YTD actuals) (€)": _prognosis_ytd,
                                            "Forecast EAC (€)": _eac_total,
                                            "Risk mitigation coverage (€)": float(_mcr_mit.get("amount", 0.0) or 0.0),
                                            "Risk mitigation coverage approved (€)": float(_mcr_mit.get("approved_amount", 0.0) or 0.0),
                                            "Risk mitigation coverage approved+planned (€)": float(_mcr_mit.get("approved_planned_amount", 0.0) or 0.0),
                                            "Risk mitigation implementation status": _pf_format_mitigation_statuses(_mcr_mit.get("statuses", [])),
                                            "Overshoot (€)": _eac_total - _plan_total,
                                        }
                                    )
                                else:
                                    _task_groups = _mcr_items.groupby("Task", dropna=False)
                                    for _task_name, _task_group in _task_groups:
                                        _task_name = str(_task_name or "").strip() or "(unmapped task)"
                                        _task_ids = sorted({int(_tid) for _tid in _task_group["__task_id"].tolist()})
                                        _cost_type_label = _pf_merge_csv_values(_task_group["Cost type"].tolist(), "(blank)")
                                        _organization_label = _pf_merge_csv_values(_task_group["Organization"].tolist(), "(blank)")
                                        _rg_label = ", ".join(sorted({str(_rg).strip() for _rg in _task_group["Resource group"].tolist() if str(_rg).strip()})) or "(blank)"
                                        _plan_total = 0.0
                                        _future_eac = 0.0
                                        for _tid in _task_ids:
                                            for _m in _cmp_months:
                                                _base = float(_cmp_vmap.get((_tid, _m), 0.0) or 0.0)
                                                _plan_total += _base
                                                if _m >= _current_ym:
                                                    _future_eac += float(_task_overrides.get((_mcr, _tid, _m), _base) or 0.0)
                                        _actual_ytd = sum(float(_monthly_by_key.get((_mcr, _task_name), {}).get(_m, 0.0) or 0.0) for _m in _cmp_months if _m < _current_ym)
                                        _eac_total = _actual_ytd + _future_eac
                                        if abs(_plan_total) > 0.000001 or abs(_eac_total) > 0.000001:
                                            _avg_monthly_actual = _actual_ytd / _n_completed_months if _n_completed_months > 0 else 0.0
                                            _prognosis_ytd = _avg_monthly_actual * len(_cmp_months)
                                            _task_mit = _pf_mitigation_coverage_by_origin_task.get(
                                                (_mcr.lower(), _task_name.lower()),
                                                {"amount": 0.0, "approved_amount": 0.0, "approved_planned_amount": 0.0, "statuses": []},
                                            )
                                            _pf_analysis_rows.append(
                                                {
                                                    "Project MCR #": _mcr,
                                                    "Driver": _task_name,
                                                    "Cost type": _cost_type_label,
                                                    "Organization": _organization_label,
                                                    "Resource group": _rg_label,
                                                    "Budget (€)": _plan_total,
                                                    "YTD Actual (€)": _actual_ytd,
                                                    "Prognosis (YTD actuals) (€)": _prognosis_ytd,
                                                    "Forecast EAC (€)": _eac_total,
                                                    "Risk mitigation coverage (€)": float(_task_mit.get("amount", 0.0) or 0.0),
                                                    "Risk mitigation coverage approved (€)": float(_task_mit.get("approved_amount", 0.0) or 0.0),
                                                    "Risk mitigation coverage approved+planned (€)": float(_task_mit.get("approved_planned_amount", 0.0) or 0.0),
                                                    "Risk mitigation implementation status": _pf_format_mitigation_statuses(_task_mit.get("statuses", [])),
                                                    "Overshoot (€)": _eac_total - _plan_total,
                                                }
                                            )

                        _selected_actual_mcrs = set()
                        for _a in _cmp_actuals:
                            _dt = pd.to_datetime(_a.get("date"), errors="coerce")
                            if pd.isna(_dt):
                                continue
                            _ym = _dt.strftime("%Y-%m")
                            if _ym not in _cmp_months:
                                continue
                            _mcr_from_actual = _cmp_canonical_project_no(_a.get("project_no"))
                            if _mcr_from_actual in _summary_mcr_scope:
                                _selected_actual_mcrs.add(_mcr_from_actual)

                        _selected_plan_mcrs = set(_pf_plan_items_df["Project MCR #"].astype(str).unique().tolist()) if not _pf_plan_items_df.empty else set()
                        _actual_only_mcrs = sorted(_summary_mcr_scope & _selected_actual_mcrs - _selected_plan_mcrs)
                        for _mcr in _actual_only_mcrs:
                            _actual_ytd = 0.0
                            for _a in _cmp_actuals:
                                _dt = pd.to_datetime(_a.get("date"), errors="coerce")
                                if pd.isna(_dt):
                                    continue
                                _ym = _dt.strftime("%Y-%m")
                                if _ym in _cmp_months and _ym < _current_ym and _cmp_canonical_project_no(_a.get("project_no")) == _mcr:
                                    _actual_ytd += float(_a.get("amount", 0.0) or 0.0)
                            _future_eac = sum(float(_mcr_overrides.get((_mcr, _m), 0.0) or 0.0) for _m in _cmp_months if _m >= _current_ym)
                            _eac_total = _actual_ytd + _future_eac
                            if abs(_actual_ytd) > 0.000001 or abs(_future_eac) > 0.000001:
                                _avg_monthly_actual = _actual_ytd / _n_completed_months if _n_completed_months > 0 else 0.0
                                _prognosis_ytd = _avg_monthly_actual * len(_cmp_months)
                                _mcr_mit = _pf_mitigation_coverage_by_origin_mcr.get(
                                    _mcr,
                                    {"amount": 0.0, "approved_amount": 0.0, "approved_planned_amount": 0.0, "statuses": []},
                                )
                                _pf_analysis_rows.append(
                                    {
                                        "Project MCR #": _mcr,
                                        "Driver": "(Actuals without matching plan)",
                                        "Cost type": "",
                                        "Organization": "",
                                        "Resource group": "(actuals only)",
                                        "Budget (€)": 0.0,
                                        "YTD Actual (€)": _actual_ytd,
                                        "Prognosis (YTD actuals) (€)": _prognosis_ytd,
                                        "Forecast EAC (€)": _eac_total,
                                        "Risk mitigation coverage (€)": float(_mcr_mit.get("amount", 0.0) or 0.0),
                                        "Risk mitigation coverage approved (€)": float(_mcr_mit.get("approved_amount", 0.0) or 0.0),
                                        "Risk mitigation coverage approved+planned (€)": float(_mcr_mit.get("approved_planned_amount", 0.0) or 0.0),
                                        "Risk mitigation implementation status": _pf_format_mitigation_statuses(_mcr_mit.get("statuses", [])),
                                        "Overshoot (€)": _eac_total,
                                    }
                                )

                        _data_quality_notes = []
                        _plan_only_mcrs = sorted(_summary_mcr_scope & _selected_plan_mcrs - _selected_actual_mcrs)
                        if _actual_only_mcrs:
                            _data_quality_notes.append(
                                {
                                    "Severity": "Warning",
                                    "Project MCR #": ", ".join(_actual_only_mcrs),
                                    "Issue": "Actuals exist but no matching plan rows were found in the selected scope.",
                                    "Suggested action": "Check the Project No. column in Budget Planning or add/fix mappings in Section 7 Task Mappings.",
                                }
                            )
                        if _plan_only_mcrs:
                            _data_quality_notes.append(
                                {
                                    "Severity": "Info",
                                    "Project MCR #": ", ".join(_plan_only_mcrs),
                                    "Issue": "Plan rows exist but no actuals were found in the selected period/scope.",
                                    "Suggested action": "Confirm whether actuals have been imported and whether their Project no. values match the plan MCR.",
                                }
                            )
                        _weak_match_mcrs = []
                        for _mcr in sorted(_summary_mcr_scope - _mcrs_without_task_match):
                            _plan_names = {str(_n or "").lower() for _n in _task_names_by_mcr.get(_mcr, set()) if str(_n or "").strip()}
                            _mapped_names = {str(_n or "").lower() for _n in _mapped_actual_task_names_by_mcr.get(_mcr, set()) if str(_n or "").strip()}
                            if _plan_names and _mapped_names and not (_plan_names & _mapped_names):
                                _weak_match_mcrs.append(_mcr)
                        if _weak_match_mcrs:
                            _data_quality_notes.append(
                                {
                                    "Severity": "Warning",
                                    "Project MCR #": ", ".join(_weak_match_mcrs),
                                    "Issue": "Actual task names do not align with plan task names after applying available mappings.",
                                    "Suggested action": "Review Section 7 Task Mappings. If task-level matching is not reliable for this MCR, consider MCR-level aggregation in pass 2.",
                                }
                            )
                        if _ignored_mcr_level_override_mcrs:
                            _data_quality_notes.append(
                                {
                                    "Severity": "Info",
                                    "Project MCR #": ", ".join(sorted(_ignored_mcr_level_override_mcrs)),
                                    "Issue": "MCR-level forecast overrides were found for task-level MCRs and are not applied in section 1.4.",
                                    "Suggested action": "Use task-level forecast overrides or enable MCR-level aggregation once pass 2 settings are implemented.",
                                }
                            )

                        _pf_analysis_df = pd.DataFrame(_pf_analysis_rows).rename(columns={"Overshoot (€)": "Gap (Forecast EAC vs Budget)"})
                        with st.expander(f"Management summary: {_summary_scope_title}", expanded=False):
                            _scope_mcr_text = ", ".join(sorted(_summary_mcr_scope)) if _summary_mcr_scope else "No Project No. selected"
                            st.caption(
                                f"Scope: Global project {_cmp_proj_name}; Project No.: {_scope_mcr_text}; months {_cmp_months[0]} to {_cmp_months[-1]}. "
                                "Forecast EAC uses completed-month actuals plus future plan/forecast overrides, excluding residual financial risk."
                            )
                            if _pf_analysis_df.empty:
                                st.info("No budget/Forecast EAC rows available for the selected Project No. scope.")
                            else:
                                _gap_col = "Gap (Forecast EAC vs Budget) (€)"
                                _gap_pct_col = "Gap (Forecast EAC vs Budget) (%)"
                                _driver_contrib_col = "Driver Contribution (%)"
                                if _gap_col not in _pf_analysis_df.columns:
                                    if "Overshoot (€)" in _pf_analysis_df.columns:
                                        _pf_analysis_df[_gap_col] = _pf_analysis_df["Overshoot (€)"]
                                    else:
                                        _pf_analysis_df[_gap_col] = (
                                            pd.to_numeric(_pf_analysis_df.get("Forecast EAC (€)", 0.0), errors="coerce").fillna(0.0)
                                            - pd.to_numeric(_pf_analysis_df.get("Budget (€)", 0.0), errors="coerce").fillna(0.0)
                                        )
                                _pf_analysis_df[_gap_col] = pd.to_numeric(_pf_analysis_df[_gap_col], errors="coerce").fillna(0.0)
                                _pf_analysis_df["Budget (€)"] = pd.to_numeric(_pf_analysis_df["Budget (€)"], errors="coerce").fillna(0.0)
                                _pf_analysis_df["Forecast EAC (€)"] = pd.to_numeric(_pf_analysis_df["Forecast EAC (€)"], errors="coerce").fillna(0.0)
                                _pf_analysis_df["Prognosis (YTD actuals) (€)"] = pd.to_numeric(_pf_analysis_df["Prognosis (YTD actuals) (€)"], errors="coerce").fillna(0.0)
                                _pf_analysis_df["Risk mitigation coverage (€)"] = pd.to_numeric(_pf_analysis_df.get("Risk mitigation coverage (€)", 0.0), errors="coerce").fillna(0.0)
                                _pf_analysis_df["Risk mitigation coverage approved (€)"] = pd.to_numeric(_pf_analysis_df.get("Risk mitigation coverage approved (€)", 0.0), errors="coerce").fillna(0.0)
                                _pf_analysis_df["Risk mitigation coverage approved+planned (€)"] = pd.to_numeric(_pf_analysis_df.get("Risk mitigation coverage approved+planned (€)", 0.0), errors="coerce").fillna(0.0)

                                def _pf_to_float(_value):
                                    try:
                                        if _value is None:
                                            return 0.0
                                        if isinstance(_value, str) and not _value.strip():
                                            return 0.0
                                        return float(_value)
                                    except Exception:
                                        return 0.0

                                def _pf_driver_key_from_row(_row):
                                    return (
                                        str(_row.get("Project MCR #") or "").strip(),
                                        str(_row.get("Driver") or "").strip(),
                                        str(_row.get("Resource group") or "").strip(),
                                    )

                                def _pf_driver_key_label(_key):
                                    _mcr, _driver, _rg = _key
                                    return f"{_mcr} | {_driver} | {_rg or '(blank)'}"

                                _pf_driver_group_rows = db.get_driver_groups(_cmp_proj["id"])
                                _pf_driver_group_member_rows = db.get_project_driver_group_members(_cmp_proj["id"])
                                _pf_driver_group_name_by_id = {
                                    int(_g.get("id") or 0): str(_g.get("group_name") or "").strip()
                                    for _g in _pf_driver_group_rows
                                    if int(_g.get("id") or 0) > 0
                                }
                                _pf_driver_group_members_by_group_id = {}
                                _pf_driver_group_id_by_key = {}
                                for _member in _pf_driver_group_member_rows:
                                    _group_id = int(_member.get("group_id") or 0)
                                    _key = (
                                        str(_member.get("project_mcr") or "").strip(),
                                        str(_member.get("driver_name") or "").strip(),
                                        str(_member.get("resource_group") or "").strip(),
                                    )
                                    _pf_driver_group_members_by_group_id.setdefault(_group_id, []).append(_key)
                                    _pf_driver_group_id_by_key[_key] = _group_id

                                _pf_source_rows = []
                                for _source_idx, _source_row in _pf_analysis_df.reset_index(drop=True).iterrows():
                                    _row_dict = _source_row.to_dict()
                                    _row_key = _pf_driver_key_from_row(_row_dict)
                                    _row_dict["__driver_key"] = _row_key
                                    _row_dict["__source_index"] = int(_source_idx)
                                    _row_dict["__row_type"] = "driver"
                                    _row_dict["__group_id"] = int(_pf_driver_group_id_by_key.get(_row_key, 0) or 0)
                                    _row_dict["__group_name"] = _pf_driver_group_name_by_id.get(int(_row_dict["__group_id"] or 0), "")
                                    _pf_source_rows.append(_row_dict)
                                _pf_source_df = pd.DataFrame(_pf_source_rows)

                                _pf_metric_columns = [
                                    "Budget (€)",
                                    "YTD Actual (€)",
                                    "Prognosis (YTD actuals) (€)",
                                    "Forecast EAC (€)",
                                    "Risk mitigation coverage (€)",
                                    "Risk mitigation coverage approved (€)",
                                    "Risk mitigation coverage approved+planned (€)",
                                    _gap_col,
                                ]
                                _pf_metric_rows = []
                                _pf_display_rows = []
                                if not _pf_source_df.empty:
                                    _pf_source_row_by_key = {
                                        _pf_driver_key_from_row(_row): _row
                                        for _row in _pf_source_df.to_dict("records")
                                    }
                                    _pf_group_summary_rows = []
                                    _pf_used_keys = set()
                                    for _group in _pf_driver_group_rows:
                                        _group_id = int(_group.get("id") or 0)
                                        _group_name = str(_group.get("group_name") or "").strip()
                                        _member_keys = [
                                            _key
                                            for _key in _pf_driver_group_members_by_group_id.get(_group_id, [])
                                            if _key in _pf_source_row_by_key
                                        ]
                                        if not _member_keys:
                                            continue
                                        _member_rows = [_pf_source_row_by_key[_key] for _key in _member_keys]
                                        _summary_row = {
                                            "Project MCR #": "Grouping row",
                                            "Driver": _group_name,
                                            "Cost type": _pf_merge_csv_values([_r.get("Cost type", "") for _r in _member_rows], "multiple"),
                                            "Organization": _pf_merge_csv_values([_r.get("Organization", "") for _r in _member_rows], "multiple"),
                                            "Resource group": "multiple",
                                            "__row_type": "group",
                                            "__group_id": _group_id,
                                            "__group_name": _group_name,
                                            "__member_keys": _member_keys,
                                        }
                                        for _metric_col in _pf_metric_columns:
                                            _summary_row[_metric_col] = sum(_pf_to_float(_r.get(_metric_col, 0.0)) for _r in _member_rows)
                                        _summary_row["Risk mitigation implementation status"] = _pf_format_mitigation_statuses(
                                            [
                                                _part.strip()
                                                for _row in _member_rows
                                                for _part in str(_row.get("Risk mitigation implementation status") or "").split(",")
                                                if _part.strip()
                                            ]
                                        )
                                        _pf_group_summary_rows.append(_summary_row)
                                        _pf_used_keys.update(_member_keys)

                                    _pf_ungrouped_rows = [
                                        _row
                                        for _row in _pf_source_df.to_dict("records")
                                        if _pf_driver_key_from_row(_row) not in _pf_used_keys
                                    ]
                                    _pf_group_summary_rows = sorted(_pf_group_summary_rows, key=lambda _r: _pf_to_float(_r.get(_gap_col, 0.0)), reverse=True)
                                    _pf_ungrouped_rows = sorted(_pf_ungrouped_rows, key=lambda _r: _pf_to_float(_r.get(_gap_col, 0.0)), reverse=True)
                                    _pf_metric_rows = list(_pf_group_summary_rows) + list(_pf_ungrouped_rows)
                                    for _group_row in _pf_group_summary_rows:
                                        _pf_display_rows.append(_group_row)
                                        for _member_key in _group_row.get("__member_keys", []):
                                            _member_row = dict(_pf_source_row_by_key[_member_key])
                                            _member_row["__row_type"] = "member"
                                            _pf_display_rows.append(_member_row)
                                    _pf_display_rows.extend(_pf_ungrouped_rows)

                                _pf_metric_df = pd.DataFrame(_pf_metric_rows)
                                _pf_display_df = pd.DataFrame(_pf_display_rows)
                                _pf_row_type_label = {
                                    "group": "Group",
                                    "member": "Member",
                                    "driver": "Driver",
                                }
                                _pf_display_df["Row type"] = _pf_display_df.get("__row_type", "driver").map(
                                    lambda _v: _pf_row_type_label.get(str(_v or "driver").strip().lower(), "Driver")
                                )
                                _prognosis_gap_col = "Gap (Prognosis (YTD actuals) vs Budget) (€)"
                                _pf_analysis_df[_prognosis_gap_col] = _pf_analysis_df["Prognosis (YTD actuals) (€)"] - _pf_analysis_df["Budget (€)"]
                                _pf_analysis_df["Risk-mitigated Forecast EAC (€)"] = _pf_analysis_df["Forecast EAC (€)"] - _pf_analysis_df["Risk mitigation coverage (€)"]
                                _risk_mitigated_gap_col = "Gap (Risk-mitigated Forecast EAC vs Budget)"
                                _pf_analysis_df[_risk_mitigated_gap_col] = _pf_analysis_df["Risk-mitigated Forecast EAC (€)"] - _pf_analysis_df["Budget (€)"]
                                for _group_df in (_pf_metric_df, _pf_display_df):
                                    _group_df[_prognosis_gap_col] = _group_df["Prognosis (YTD actuals) (€)"] - _group_df["Budget (€)"]
                                    _group_df["Risk-mitigated Forecast EAC (€)"] = _group_df["Forecast EAC (€)"] - _group_df["Risk mitigation coverage (€)"]
                                    _group_df[_risk_mitigated_gap_col] = _group_df["Risk-mitigated Forecast EAC (€)"] - _group_df["Budget (€)"]
                                    _group_df[_gap_pct_col] = _group_df.apply(
                                        lambda _r: (float(_r[_gap_col]) / float(_r["Budget (€)"]) * 100.0) if abs(float(_r["Budget (€)"])) > 0.000001 else (100.0 if float(_r[_gap_col]) > 0 else (-100.0 if float(_r[_gap_col]) < 0 else 0.0)),
                                        axis=1,
                                    )
                                _pf_analysis_df[_gap_pct_col] = _pf_analysis_df.apply(
                                    lambda _r: (float(_r[_gap_col]) / float(_r["Budget (€)"]) * 100.0) if abs(float(_r["Budget (€)"])) > 0.000001 else (100.0 if float(_r[_gap_col]) > 0 else (-100.0 if float(_r[_gap_col]) < 0 else 0.0)),
                                    axis=1,
                                )

                                def _pf_gap_status(_row):
                                    _gap = float(_row[_gap_col] or 0.0)
                                    _budget = float(_row["Budget (€)"] or 0.0)
                                    if abs(_budget) <= 0.000001:
                                        if _gap > 0.000001:
                                            return "Overspending"
                                        if _gap < -0.000001:
                                            return "Underspending"
                                        return "On track (+/-5%)"
                                    _gap_pct = _gap / _budget * 100.0
                                    if _gap_pct > 5.0:
                                        return "Overspending"
                                    if _gap_pct < -5.0:
                                        return "Underspending"
                                    return "On track (+/-5%)"

                                _pf_analysis_df["Status"] = _pf_analysis_df.apply(_pf_gap_status, axis=1)
                                _pf_metric_df["Status"] = _pf_metric_df.apply(_pf_gap_status, axis=1)
                                _pf_display_df["Status"] = _pf_display_df.apply(_pf_gap_status, axis=1)
                                _pf_budget_total_summary = float(pd.to_numeric(_pf_metric_df["Budget (€)"], errors="coerce").fillna(0.0).sum())
                                _pf_forecast_eac_total_summary = float(pd.to_numeric(_pf_metric_df["Forecast EAC (€)"], errors="coerce").fillna(0.0).sum())
                                _pf_gap_summary = _pf_forecast_eac_total_summary - _pf_budget_total_summary
                                _pf_gap_pct = (_pf_gap_summary / _pf_budget_total_summary * 100.0) if abs(_pf_budget_total_summary) > 0.000001 else 0.0
                                _positive_drivers = _pf_metric_df[_pf_metric_df[_gap_col] > 0].copy()
                                _negative_drivers = _pf_metric_df[_pf_metric_df[_gap_col] < 0].copy()
                                _positive_total = float(pd.to_numeric(_positive_drivers[_gap_col], errors="coerce").fillna(0.0).sum()) if not _positive_drivers.empty else 0.0
                                _negative_total = float(pd.to_numeric(_negative_drivers[_gap_col], errors="coerce").fillna(0.0).sum()) if not _negative_drivers.empty else 0.0
                                _negative_driver_abs_total = abs(_negative_total)

                                _pf_metric_df[_driver_contrib_col] = _pf_metric_df[_gap_col].apply(
                                    lambda _v: (float(_v) / _positive_total * 100.0) if float(_v) > 0 and abs(_positive_total) > 0.000001 else ((abs(float(_v)) / _negative_driver_abs_total * 100.0) if float(_v) < 0 and abs(_negative_driver_abs_total) > 0.000001 else 0.0)
                                )
                                _pf_display_df[_driver_contrib_col] = _pf_display_df[_gap_col].apply(
                                    lambda _v: (float(_v) / _positive_total * 100.0) if float(_v) > 0 and abs(_positive_total) > 0.000001 else ((abs(float(_v)) / _negative_driver_abs_total * 100.0) if float(_v) < 0 and abs(_negative_driver_abs_total) > 0.000001 else 0.0)
                                )

                                _status_counts = _pf_metric_df["Status"].value_counts()
                                _driver_count = max(len(_pf_metric_df), 1)
                                _overspend_share = float(_status_counts.get("Overspending", 0)) / _driver_count * 100.0
                                _underspend_share = float(_status_counts.get("Underspending", 0)) / _driver_count * 100.0
                                _on_track_share = float(_status_counts.get("On track (+/-5%)", 0)) / _driver_count * 100.0
                                _offset_ratio = (_negative_driver_abs_total / _positive_total * 100.0) if abs(_positive_total) > 0.000001 else 0.0

                                _kpi_cols = st.columns(5)
                                _kpi_cols[0].metric(f"{_summary_scope_label} Budget Total", _fmt_million_eur(_pf_budget_total_summary))
                                _kpi_cols[1].metric(f"{_summary_scope_label} Forecast EAC", _fmt_million_eur(_pf_forecast_eac_total_summary))
                                _kpi_cols[2].metric("Gap vs Budget", _fmt_million_eur(_pf_gap_summary), f"{_pf_gap_pct:+.1f}%", delta_color="inverse")
                                _kpi_cols[3].metric("Positive Drivers", _fmt_million_eur(_positive_total))
                                _kpi_cols[4].metric("Negative Drivers", _fmt_million_eur(_negative_total))

                                if _pf_gap_summary > 0:
                                    st.markdown(
                                        f"**Executive message:** {_summary_scope_label} Forecast EAC is {_fmt_million_eur(_pf_gap_summary)} above budget "
                                        f"({_pf_gap_pct:.1f}% over budget). Positive gap drivers total {_fmt_million_eur(_positive_total)}, "
                                        f"partly offset by {_fmt_million_eur(_negative_driver_abs_total)} of underspending drivers."
                                    )
                                else:
                                    st.markdown(
                                        f"**Executive message:** {_summary_scope_label} Forecast EAC is {_fmt_million_eur(abs(_pf_gap_summary))} below budget "
                                        f"({_pf_gap_pct:.1f}% versus budget). Negative gap drivers total {_fmt_million_eur(_negative_driver_abs_total)}, "
                                        f"offset against {_fmt_million_eur(_positive_total)} of local overspending drivers."
                                    )

                                st.divider()

                                _pf_prognosis_total_summary = float(pd.to_numeric(_pf_metric_df["Prognosis (YTD actuals) (€)"], errors="coerce").fillna(0.0).sum())
                                _pf_prognosis_gap_summary = _pf_prognosis_total_summary - _pf_budget_total_summary
                                _pf_prognosis_gap_pct = (_pf_prognosis_gap_summary / _pf_budget_total_summary * 100.0) if abs(_pf_budget_total_summary) > 0.000001 else 0.0
                                _prog_pos_drivers_exec = _pf_metric_df[_pf_metric_df[_prognosis_gap_col] > 0]
                                _prog_neg_drivers_exec = _pf_metric_df[_pf_metric_df[_prognosis_gap_col] < 0]
                                _prog_positive_total_exec = float(pd.to_numeric(_prog_pos_drivers_exec[_prognosis_gap_col], errors="coerce").fillna(0.0).sum()) if not _prog_pos_drivers_exec.empty else 0.0
                                _prog_negative_total_exec = float(pd.to_numeric(_prog_neg_drivers_exec[_prognosis_gap_col], errors="coerce").fillna(0.0).sum()) if not _prog_neg_drivers_exec.empty else 0.0
                                _prog_negative_abs_exec = abs(_prog_negative_total_exec)

                                _kpi_prog_cols = st.columns(5)
                                _kpi_prog_cols[0].metric(f"{_summary_scope_label} Budget Total", _fmt_million_eur(_pf_budget_total_summary))
                                _kpi_prog_cols[1].metric(f"{_summary_scope_label} Prognosis (YTD actuals)", _fmt_million_eur(_pf_prognosis_total_summary))
                                _kpi_prog_cols[2].metric("Gap vs Budget (Prognosis)", _fmt_million_eur(_pf_prognosis_gap_summary), f"{_pf_prognosis_gap_pct:+.1f}%", delta_color="inverse")
                                _kpi_prog_cols[3].metric("Positive Drivers", _fmt_million_eur(_prog_positive_total_exec))
                                _kpi_prog_cols[4].metric("Negative Drivers", _fmt_million_eur(_prog_negative_total_exec))

                                if _pf_prognosis_gap_summary > 0:
                                    st.markdown(
                                        f"**Executive message (Prognosis):** {_summary_scope_label} Prognosis (YTD actuals) is {_fmt_million_eur(_pf_prognosis_gap_summary)} above budget "
                                        f"({_pf_prognosis_gap_pct:.1f}% over budget). Positive gap drivers total {_fmt_million_eur(_prog_positive_total_exec)}, "
                                        f"partly offset by {_fmt_million_eur(_prog_negative_abs_exec)} of underspending drivers."
                                    )
                                else:
                                    st.markdown(
                                        f"**Executive message (Prognosis):** {_summary_scope_label} Prognosis (YTD actuals) is {_fmt_million_eur(abs(_pf_prognosis_gap_summary))} below budget "
                                        f"({_pf_prognosis_gap_pct:.1f}% versus budget). Negative gap drivers total {_fmt_million_eur(_prog_negative_abs_exec)}, "
                                        f"offset against {_fmt_million_eur(_prog_positive_total_exec)} of local overspending drivers."
                                    )

                                st.divider()

                                _pf_rmit_total_summary = float(pd.to_numeric(_pf_metric_df["Risk-mitigated Forecast EAC (€)"], errors="coerce").fillna(0.0).sum())
                                _pf_rmit_gap_summary = _pf_rmit_total_summary - _pf_budget_total_summary
                                _pf_rmit_gap_pct = (_pf_rmit_gap_summary / _pf_budget_total_summary * 100.0) if abs(_pf_budget_total_summary) > 0.000001 else 0.0
                                _rmit_pos_drivers_exec = _pf_metric_df[_pf_metric_df[_risk_mitigated_gap_col] > 0]
                                _rmit_neg_drivers_exec = _pf_metric_df[_pf_metric_df[_risk_mitigated_gap_col] < 0]
                                _rmit_positive_total_exec = float(pd.to_numeric(_rmit_pos_drivers_exec[_risk_mitigated_gap_col], errors="coerce").fillna(0.0).sum()) if not _rmit_pos_drivers_exec.empty else 0.0
                                _rmit_negative_total_exec = float(pd.to_numeric(_rmit_neg_drivers_exec[_risk_mitigated_gap_col], errors="coerce").fillna(0.0).sum()) if not _rmit_neg_drivers_exec.empty else 0.0
                                _rmit_negative_abs_exec = abs(_rmit_negative_total_exec)

                                _kpi_rmit_cols = st.columns(5)
                                _kpi_rmit_cols[0].metric(f"{_summary_scope_label} Budget Total", _fmt_million_eur(_pf_budget_total_summary))
                                _kpi_rmit_cols[1].metric(f"{_summary_scope_label} Risk-mitigated Forecast EAC", _fmt_million_eur(_pf_rmit_total_summary))
                                _kpi_rmit_cols[2].metric("Gap vs Budget (Risk-mitigated)", _fmt_million_eur(_pf_rmit_gap_summary), f"{_pf_rmit_gap_pct:+.1f}%", delta_color="inverse")
                                _kpi_rmit_cols[3].metric("Positive Drivers", _fmt_million_eur(_rmit_positive_total_exec))
                                _kpi_rmit_cols[4].metric("Negative Drivers", _fmt_million_eur(_rmit_negative_total_exec))

                                if _pf_rmit_gap_summary > 0:
                                    st.markdown(
                                        f"**Executive message (Risk-mitigated):** {_summary_scope_label} Risk-mitigated Forecast EAC is {_fmt_million_eur(_pf_rmit_gap_summary)} above budget "
                                        f"({_pf_rmit_gap_pct:.1f}% over budget). Positive gap drivers total {_fmt_million_eur(_rmit_positive_total_exec)}, "
                                        f"partly offset by {_fmt_million_eur(_rmit_negative_abs_exec)} of underspending drivers."
                                    )
                                else:
                                    st.markdown(
                                        f"**Executive message (Risk-mitigated):** {_summary_scope_label} Risk-mitigated Forecast EAC is {_fmt_million_eur(abs(_pf_rmit_gap_summary))} below budget "
                                        f"({_pf_rmit_gap_pct:.1f}% versus budget). Negative gap drivers total {_fmt_million_eur(_rmit_negative_abs_exec)}, "
                                        f"offset against {_fmt_million_eur(_rmit_positive_total_exec)} of local overspending drivers."
                                    )

                                with st.expander(
                                    f"Driver groups ({len(_pf_driver_group_rows)} group{'s' if len(_pf_driver_group_rows) != 1 else ''})",
                                    expanded=False,
                                ):
                                    st.caption(
                                        "Grouping is exclusive per driver key: Project MCR # + Driver + Resource group."
                                    )
                                    _group_cols = st.columns([1.1, 1.0])
                                    with _group_cols[0]:
                                        if _pf_driver_group_rows:
                                            _group_choice_ids = [0] + [int(_g.get("id") or 0) for _g in _pf_driver_group_rows]
                                            _group_choice_labels = {0: "(new group)"}
                                            for _g in _pf_driver_group_rows:
                                                _group_choice_labels[int(_g.get("id") or 0)] = f"{_g.get('group_name') or '(unnamed)'} ({int(_g.get('member_count') or 0)} drivers)"
                                            _selected_group_id = st.selectbox(
                                                "Existing groups",
                                                options=_group_choice_ids,
                                                format_func=lambda _gid: _group_choice_labels.get(int(_gid), str(_gid)),
                                                key=f"pf_driver_group_select_{_cmp_proj['id']}",
                                            )
                                        else:
                                            _selected_group_id = 0
                                            st.info("No driver groups yet. Create the first one below.")
                                    _selected_group_name = ""
                                    _selected_group_keys = []
                                    if _selected_group_id:
                                        _selected_group_name = _pf_driver_group_name_by_id.get(int(_selected_group_id), "")
                                        _selected_group_keys = list(_pf_driver_group_members_by_group_id.get(int(_selected_group_id), []))

                                    _grouped_keys_other_groups = {
                                        _pf_driver_key_from_row(_row)
                                        for _row in _pf_metric_df.to_dict("records")
                                        if int(_row.get("__group_id") or 0) and int(_row.get("__group_id") or 0) != int(_selected_group_id or 0)
                                    }
                                    _driver_key_options = []
                                    for _row in _pf_analysis_df.sort_values(_gap_col, ascending=False).to_dict("records"):
                                        _key = _pf_driver_key_from_row(_row)
                                        if _key in _grouped_keys_other_groups:
                                            continue
                                        _driver_key_options.append(_key)
                                    if _selected_group_id:
                                        for _key in _selected_group_keys:
                                            if _key not in _driver_key_options:
                                                _driver_key_options.append(_key)
                                    _driver_key_options = list(dict.fromkeys(_driver_key_options))

                                    with st.form(key=f"pf_driver_group_form_{_cmp_proj['id']}_{int(_selected_group_id or 0)}"):
                                        _group_name_value = st.text_input("Group name", value=_selected_group_name if _selected_group_id else "", placeholder="e.g. VCS Complete Picture")
                                        _selected_driver_keys = st.multiselect(
                                            "Add drivers to group",
                                            options=_driver_key_options,
                                            default=_selected_group_keys,
                                            format_func=_pf_driver_key_label,
                                        )
                                        _save_group = st.form_submit_button("Save grouping")
                                        if _save_group:
                                            if not str(_group_name_value or "").strip():
                                                st.error("Please enter a group name.")
                                            elif not _selected_driver_keys:
                                                st.error("Please select at least one driver.")
                                            else:
                                                try:
                                                    if int(_selected_group_id or 0) > 0:
                                                        db.update_driver_group(int(_selected_group_id), _cmp_proj["id"], _group_name_value, _selected_driver_keys)
                                                    else:
                                                        db.create_driver_group(_cmp_proj["id"], _group_name_value, _selected_driver_keys)
                                                    st.rerun()
                                                except ValueError as _exc:
                                                    st.error(str(_exc))
                                    if int(_selected_group_id or 0) > 0:
                                        _del_col1, _del_col2 = st.columns([1, 3])
                                        with _del_col1:
                                            if st.button("Delete", key=f"pf_driver_group_delete_{_cmp_proj['id']}_{_selected_group_id}"):
                                                db.delete_driver_group(int(_selected_group_id))
                                                st.rerun()
                                        with _del_col2:
                                            st.caption("Deleting keeps the drivers and returns them to the ungrouped list.")
                                    if _pf_driver_group_rows:
                                        st.dataframe(
                                            pd.DataFrame(
                                                [
                                                    {
                                                        "Group": _g.get("group_name"),
                                                        "Members": int(_g.get("member_count") or 0),
                                                        "Updated": _g.get("updated_at"),
                                                    }
                                                    for _g in _pf_driver_group_rows
                                                ]
                                            ),
                                            hide_index=True,
                                            use_container_width=True,
                                        )

                                st.caption(
                                    f"Driver health: {_overspend_share:.1f}% overspending, {_underspend_share:.1f}% underspending, "
                                    f"{_on_track_share:.1f}% on track within +/-5% of budget. Negative drivers offset {_offset_ratio:.1f}% of positive drivers."
                                )

                                _mcr_pareto = (
                                    _pf_analysis_df.groupby("Project MCR #", as_index=False)[["Budget (€)", "YTD Actual (€)", "Prognosis (YTD actuals) (€)", "Forecast EAC (€)", _gap_col]]
                                    .sum()
                                    .sort_values(_gap_col, ascending=False)
                                )
                                _mcr_pareto["Status"] = _mcr_pareto.apply(_pf_gap_status, axis=1)
                                _overspending_drivers = _pf_metric_df[_pf_metric_df["Status"] == "Overspending"].copy()
                                _underspending_drivers = _pf_metric_df[_pf_metric_df["Status"] == "Underspending"].copy()
                                _driver_pareto_over = _overspending_drivers.sort_values(_gap_col, ascending=False).head(5)
                                _driver_pareto_under = _underspending_drivers.assign(**{"Underspending (€)": _underspending_drivers[_gap_col].abs()}).sort_values("Underspending (€)", ascending=False).head(5)
                                _top5_over_total = float(pd.to_numeric(_driver_pareto_over[_gap_col], errors="coerce").fillna(0.0).sum()) if not _driver_pareto_over.empty else 0.0
                                _top5_under_total = float(pd.to_numeric(_driver_pareto_under[_gap_col], errors="coerce").fillna(0.0).abs().sum()) if not _driver_pareto_under.empty else 0.0
                                _top5_over_pct = (_top5_over_total / _positive_total * 100.0) if abs(_positive_total) > 0.000001 else 0.0
                                _top5_under_pct = (_top5_under_total / _negative_driver_abs_total * 100.0) if abs(_negative_driver_abs_total) > 0.000001 else 0.0

                                if _mcr_pareto.empty:
                                    st.info("No selected Project No. rows available.")
                                else:
                                    _fig_mcr = px.bar(
                                        _mcr_pareto.sort_values(_gap_col, ascending=False),
                                        x="Project MCR #",
                                        y=_gap_col,
                                        text=_gap_col,
                                        title=f"{_summary_scope_label} Gap by MCR (Forecast EAC vs Budget)",
                                        color="Status",
                                        color_discrete_map={"Overspending": "#D62728", "Underspending": "#2E8B57", "On track (+/-5%)": "#6C757D"},
                                    )
                                    _fig_mcr.update_traces(texttemplate="€ %{text:,.0f}", textposition="outside", cliponaxis=False)
                                    _fig_mcr.update_layout(height=340, yaxis_title="Gap (Forecast EAC vs Budget)", xaxis_title="MCR Project", legend_title_text="Budget status")
                                    st.plotly_chart(_fig_mcr, use_container_width=True)

                                _pa1, _pa2 = st.columns(2)
                                if _driver_pareto_over.empty:
                                    _pa1.info("No task/MCR driver is more than 5% above budget.")
                                else:
                                    _driver_pareto_over = _driver_pareto_over.copy()
                                    _driver_pareto_over["Driver Label"] = _driver_pareto_over.apply(lambda _r: f"{_r['Project MCR #']} | {_r['Driver']}", axis=1)
                                    _fig_driver = px.bar(
                                        _driver_pareto_over.sort_values(_gap_col, ascending=True),
                                        x=_gap_col,
                                        y="Driver Label",
                                        orientation="h",
                                        text=_gap_col,
                                        title=f"Top 5 Over Drivers ({_top5_over_pct:.1f}% of total over)",
                                        color_discrete_sequence=["#D62728"],
                                    )
                                    _fig_driver.update_traces(texttemplate="€ %{text:,.0f}", textposition="outside", cliponaxis=False)
                                    _fig_driver.update_layout(height=360, xaxis_title="Gap (Forecast EAC vs Budget)", yaxis_title="Driver")
                                    _pa1.plotly_chart(_fig_driver, use_container_width=True)

                                if _driver_pareto_under.empty:
                                    _pa2.info("No task/MCR driver is more than 5% below budget.")
                                else:
                                    _driver_pareto_under = _driver_pareto_under.copy()
                                    _driver_pareto_under["Driver Label"] = _driver_pareto_under.apply(lambda _r: f"{_r['Project MCR #']} | {_r['Driver']}", axis=1)
                                    _fig_driver_under = px.bar(
                                        _driver_pareto_under.sort_values("Underspending (€)", ascending=True),
                                        x="Underspending (€)",
                                        y="Driver Label",
                                        orientation="h",
                                        text="Underspending (€)",
                                        title=f"Top 5 Under Drivers ({_top5_under_pct:.1f}% of total under)",
                                        color_discrete_sequence=["#2E8B57"],
                                    )
                                    _fig_driver_under.update_traces(texttemplate="€ %{text:,.0f}", textposition="outside", cliponaxis=False)
                                    _fig_driver_under.update_layout(height=360, xaxis_title="Underspending (Budget - Forecast EAC)", yaxis_title="Driver")
                                    _pa2.plotly_chart(_fig_driver_under, use_container_width=True)

                                st.caption(
                                    f"Top 5 contribution: overspending {_top5_over_pct:.1f}% of total overspending; "
                                    f"underspending {_top5_under_pct:.1f}% of total underspending."
                                )

                                _show_mitigated_top5 = st.toggle(
                                    "Show mitigated scenario (Approved+Planned)",
                                    value=False,
                                    key=f"dash_top5_mitigated_toggle__{_cmp_proj['id']}__{_summary_scope_label}",
                                )
                                if _show_mitigated_top5:
                                    _mit_col = "Risk mitigation coverage approved+planned (€)"
                                    _top5_over_mitigated_df = _driver_pareto_over.copy()
                                    _top5_over_mitigated_df["Current Gap (€)"] = pd.to_numeric(_top5_over_mitigated_df[_gap_col], errors="coerce").fillna(0.0)
                                    _top5_over_mitigated_df["Mitigation Applied (€)"] = _top5_over_mitigated_df.apply(
                                        lambda _r: min(float(_r.get("Current Gap (€)", 0.0) or 0.0), max(float(_r.get(_mit_col, 0.0) or 0.0), 0.0)),
                                        axis=1,
                                    )
                                    _top5_over_mitigated_df["After Mitigation (€)"] = (_top5_over_mitigated_df["Current Gap (€)"] - _top5_over_mitigated_df["Mitigation Applied (€)"]).clip(lower=0.0)
                                    _top5_over_total_current = float(pd.to_numeric(_top5_over_mitigated_df["Current Gap (€)"], errors="coerce").fillna(0.0).sum()) if not _top5_over_mitigated_df.empty else 0.0
                                    _top5_over_total_mitigated = float(pd.to_numeric(_top5_over_mitigated_df["Mitigation Applied (€)"], errors="coerce").fillna(0.0).sum()) if not _top5_over_mitigated_df.empty else 0.0
                                    _top5_over_mitigation_pct = (_top5_over_total_mitigated / _top5_over_total_current * 100.0) if abs(_top5_over_total_current) > 0.000001 else 0.0

                                    st.metric("Top 5 Over coverage by mitigation", f"{_top5_over_mitigation_pct:.1f}%")

                                    if _top5_over_mitigated_df.empty:
                                        st.info("No overspending drivers available for mitigated scenario.")
                                    else:
                                        _top5_over_mitigated_df["Driver Label"] = _top5_over_mitigated_df.apply(lambda _r: f"{_r['Project MCR #']} | {_r['Driver']}", axis=1)
                                        _top5_over_dual = _top5_over_mitigated_df[["Driver Label", "Current Gap (€)", "After Mitigation (€)"]].copy()
                                        _top5_over_dual = _top5_over_dual.sort_values("Current Gap (€)", ascending=True)
                                        _top5_over_dual_long = _top5_over_dual.melt(
                                            id_vars=["Driver Label"],
                                            value_vars=["Current Gap (€)", "After Mitigation (€)"],
                                            var_name="Series",
                                            value_name="Amount (€)",
                                        )
                                        _fig_top5_mitigated = px.bar(
                                            _top5_over_dual_long,
                                            x="Amount (€)",
                                            y="Driver Label",
                                            color="Series",
                                            barmode="group",
                                            orientation="h",
                                            title="Top 5 Over Drivers - Current vs After Mitigation",
                                            color_discrete_map={"Current Gap (€)": "#D62728", "After Mitigation (€)": "#F39C12"},
                                        )
                                        _fig_top5_mitigated.update_traces(texttemplate="€ %{x:,.0f}", textposition="outside", cliponaxis=False)
                                        _fig_top5_mitigated.update_layout(height=380, xaxis_title="Gap (Forecast EAC vs Budget)", yaxis_title="Driver")
                                        st.plotly_chart(_fig_top5_mitigated, use_container_width=True)

                                st.markdown("**Top 5 drivers by Prognosis gap (YTD actuals vs Budget):**")
                                _prog_overspending_drivers = _pf_metric_df[_pf_metric_df[_prognosis_gap_col] > 0].copy()
                                _prog_underspending_drivers = _pf_metric_df[_pf_metric_df[_prognosis_gap_col] < 0].copy()
                                _prog_driver_pareto_over = _prog_overspending_drivers.sort_values(_prognosis_gap_col, ascending=False).head(5)
                                _prog_driver_pareto_under = _prog_underspending_drivers.assign(**{"Underspending (€)": _prog_underspending_drivers[_prognosis_gap_col].abs()}).sort_values("Underspending (€)", ascending=False).head(5)

                                _prog_positive_total = float(pd.to_numeric(_prog_overspending_drivers[_prognosis_gap_col], errors="coerce").fillna(0.0).sum()) if not _prog_overspending_drivers.empty else 0.0
                                _prog_negative_total_abs = float(pd.to_numeric(_prog_underspending_drivers[_prognosis_gap_col], errors="coerce").fillna(0.0).abs().sum()) if not _prog_underspending_drivers.empty else 0.0
                                _prog_top5_over_total = float(pd.to_numeric(_prog_driver_pareto_over[_prognosis_gap_col], errors="coerce").fillna(0.0).sum()) if not _prog_driver_pareto_over.empty else 0.0
                                _prog_top5_under_total = float(pd.to_numeric(_prog_driver_pareto_under[_prognosis_gap_col], errors="coerce").fillna(0.0).abs().sum()) if not _prog_driver_pareto_under.empty else 0.0
                                _prog_top5_over_pct = (_prog_top5_over_total / _prog_positive_total * 100.0) if abs(_prog_positive_total) > 0.000001 else 0.0
                                _prog_top5_under_pct = (_prog_top5_under_total / _prog_negative_total_abs * 100.0) if abs(_prog_negative_total_abs) > 0.000001 else 0.0

                                _pb1, _pb2 = st.columns(2)
                                if _prog_driver_pareto_over.empty:
                                    _pb1.info("No prognosis driver is above budget.")
                                else:
                                    _prog_driver_pareto_over = _prog_driver_pareto_over.copy()
                                    _prog_driver_pareto_over["Driver Label"] = _prog_driver_pareto_over.apply(lambda _r: f"{_r['Project MCR #']} | {_r['Driver']}", axis=1)
                                    _fig_prog_over = px.bar(
                                        _prog_driver_pareto_over.sort_values(_prognosis_gap_col, ascending=True),
                                        x=_prognosis_gap_col,
                                        y="Driver Label",
                                        orientation="h",
                                        text=_prognosis_gap_col,
                                        title=f"Top 5 Over Drivers - Prognosis ({_prog_top5_over_pct:.1f}% of total over)",
                                        color_discrete_sequence=["#D62728"],
                                    )
                                    _fig_prog_over.update_traces(texttemplate="€ %{text:,.0f}", textposition="outside", cliponaxis=False)
                                    _fig_prog_over.update_layout(height=360, xaxis_title="Gap (Prognosis vs Budget)", yaxis_title="Driver")
                                    _pb1.plotly_chart(_fig_prog_over, use_container_width=True)

                                if _prog_driver_pareto_under.empty:
                                    _pb2.info("No prognosis driver is below budget.")
                                else:
                                    _prog_driver_pareto_under = _prog_driver_pareto_under.copy()
                                    _prog_driver_pareto_under["Driver Label"] = _prog_driver_pareto_under.apply(lambda _r: f"{_r['Project MCR #']} | {_r['Driver']}", axis=1)
                                    _fig_prog_under = px.bar(
                                        _prog_driver_pareto_under.sort_values("Underspending (€)", ascending=True),
                                        x="Underspending (€)",
                                        y="Driver Label",
                                        orientation="h",
                                        text="Underspending (€)",
                                        title=f"Top 5 Under Drivers - Prognosis ({_prog_top5_under_pct:.1f}% of total under)",
                                        color_discrete_sequence=["#2E8B57"],
                                    )
                                    _fig_prog_under.update_traces(texttemplate="€ %{text:,.0f}", textposition="outside", cliponaxis=False)
                                    _fig_prog_under.update_layout(height=360, xaxis_title="Underspending (Budget - Prognosis)", yaxis_title="Driver")
                                    _pb2.plotly_chart(_fig_prog_under, use_container_width=True)

                                st.caption(
                                    f"Prognosis Top 5 contribution: overspending {_prog_top5_over_pct:.1f}% of total overspending; "
                                    f"underspending {_prog_top5_under_pct:.1f}% of total underspending."
                                )

                                st.markdown("**Top 5 drivers by Risk-mitigated Forecast EAC gap vs Budget:**")
                                _rmit_overspending_drivers = _pf_metric_df[_pf_metric_df[_risk_mitigated_gap_col] > 0].copy()
                                _rmit_underspending_drivers = _pf_metric_df[_pf_metric_df[_risk_mitigated_gap_col] < 0].copy()
                                _rmit_driver_pareto_over = _rmit_overspending_drivers.sort_values(_risk_mitigated_gap_col, ascending=False).head(5)
                                _rmit_driver_pareto_under = _rmit_underspending_drivers.assign(**{"Risk-mit. Underspending (€)": _rmit_underspending_drivers[_risk_mitigated_gap_col].abs()}).sort_values("Risk-mit. Underspending (€)", ascending=False).head(5)

                                _rmit_positive_total = float(pd.to_numeric(_rmit_overspending_drivers[_risk_mitigated_gap_col], errors="coerce").fillna(0.0).sum()) if not _rmit_overspending_drivers.empty else 0.0
                                _rmit_negative_total_abs = float(pd.to_numeric(_rmit_underspending_drivers[_risk_mitigated_gap_col], errors="coerce").fillna(0.0).abs().sum()) if not _rmit_underspending_drivers.empty else 0.0
                                _rmit_top5_over_total = float(pd.to_numeric(_rmit_driver_pareto_over[_risk_mitigated_gap_col], errors="coerce").fillna(0.0).sum()) if not _rmit_driver_pareto_over.empty else 0.0
                                _rmit_top5_under_total = float(pd.to_numeric(_rmit_driver_pareto_under[_risk_mitigated_gap_col], errors="coerce").fillna(0.0).abs().sum()) if not _rmit_driver_pareto_under.empty else 0.0
                                _rmit_top5_over_pct = (_rmit_top5_over_total / _rmit_positive_total * 100.0) if abs(_rmit_positive_total) > 0.000001 else 0.0
                                _rmit_top5_under_pct = (_rmit_top5_under_total / _rmit_negative_total_abs * 100.0) if abs(_rmit_negative_total_abs) > 0.000001 else 0.0

                                _pc1, _pc2 = st.columns(2)
                                if _rmit_driver_pareto_over.empty:
                                    _pc1.info("No risk-mitigated driver is above budget.")
                                else:
                                    _rmit_driver_pareto_over = _rmit_driver_pareto_over.copy()
                                    _rmit_driver_pareto_over["Driver Label"] = _rmit_driver_pareto_over.apply(lambda _r: f"{_r['Project MCR #']} | {_r['Driver']}", axis=1)
                                    _fig_rmit_over = px.bar(
                                        _rmit_driver_pareto_over.sort_values(_risk_mitigated_gap_col, ascending=True),
                                        x=_risk_mitigated_gap_col,
                                        y="Driver Label",
                                        orientation="h",
                                        text=_risk_mitigated_gap_col,
                                        title=f"Top 5 Over Drivers – Risk-mitigated ({_rmit_top5_over_pct:.1f}% of total over)",
                                        color_discrete_sequence=["#D62728"],
                                    )
                                    _fig_rmit_over.update_traces(texttemplate="€ %{text:,.0f}", textposition="outside", cliponaxis=False)
                                    _fig_rmit_over.update_layout(height=360, xaxis_title="Gap (Risk-mitigated Forecast EAC vs Budget)", yaxis_title="Driver")
                                    _pc1.plotly_chart(_fig_rmit_over, use_container_width=True)

                                if _rmit_driver_pareto_under.empty:
                                    _pc2.info("No risk-mitigated driver is below budget.")
                                else:
                                    _rmit_driver_pareto_under = _rmit_driver_pareto_under.copy()
                                    _rmit_driver_pareto_under["Driver Label"] = _rmit_driver_pareto_under.apply(lambda _r: f"{_r['Project MCR #']} | {_r['Driver']}", axis=1)
                                    _fig_rmit_under = px.bar(
                                        _rmit_driver_pareto_under.sort_values("Risk-mit. Underspending (€)", ascending=True),
                                        x="Risk-mit. Underspending (€)",
                                        y="Driver Label",
                                        orientation="h",
                                        text="Risk-mit. Underspending (€)",
                                        title=f"Top 5 Under Drivers – Risk-mitigated ({_rmit_top5_under_pct:.1f}% of total under)",
                                        color_discrete_sequence=["#2E8B57"],
                                    )
                                    _fig_rmit_under.update_traces(texttemplate="€ %{text:,.0f}", textposition="outside", cliponaxis=False)
                                    _fig_rmit_under.update_layout(height=360, xaxis_title="Underspending (Budget - Risk-mitigated Forecast EAC)", yaxis_title="Driver")
                                    _pc2.plotly_chart(_fig_rmit_under, use_container_width=True)

                                st.caption(
                                    f"Risk-mitigated Top 5 contribution: overspending {_rmit_top5_over_pct:.1f}% of total overspending; "
                                    f"underspending {_rmit_top5_under_pct:.1f}% of total underspending."
                                )

                                _main_driver_parts = []
                                if not _driver_pareto_over.empty:
                                    _over_items = []
                                    for _, _r in _driver_pareto_over.iterrows():
                                        _share = (float(_r[_gap_col]) / _positive_total * 100.0) if abs(_positive_total) > 0.000001 else 0.0
                                        _over_items.append(f"{_r['Project MCR #']} / {_r['Driver']} ({_fmt_million_eur(_r[_gap_col])}, {_share:.1f}%)")
                                    _main_driver_parts.append("Top overspending: " + "; ".join(_over_items))
                                if not _driver_pareto_under.empty:
                                    _under_items = []
                                    for _, _r in _driver_pareto_under.iterrows():
                                        _share = (abs(float(_r[_gap_col])) / _negative_driver_abs_total * 100.0) if abs(_negative_driver_abs_total) > 0.000001 else 0.0
                                        _under_items.append(f"{_r['Project MCR #']} / {_r['Driver']} ({_fmt_million_eur(abs(_r[_gap_col]))}, {_share:.1f}%)")
                                    _main_driver_parts.append("Top underspending: " + "; ".join(_under_items))
                                if _main_driver_parts:
                                    st.markdown(
                                        "**Main driver:** "
                                        + " ".join(_main_driver_parts)
                                        + f" Overall mix: {_overspend_share:.1f}% over, {_underspend_share:.1f}% under, {_on_track_share:.1f}% on track."
                                    )

                                _pf_table_cols = [
                                    "Project MCR #",
                                    "Driver",
                                    "Cost type",
                                    "Organization",
                                    "Resource group",
                                    "Row type",
                                    "Status",
                                    "Budget (€)",
                                    "YTD Actual (€)",
                                    "Prognosis (YTD actuals) (€)",
                                    _prognosis_gap_col,
                                    "Forecast EAC (€)",
                                    _gap_col,
                                    _gap_pct_col,
                                    _driver_contrib_col,
                                    "Risk mitigation coverage (€)",
                                    "Risk mitigation implementation status",
                                    "Risk-mitigated Forecast EAC (€)",
                                    _risk_mitigated_gap_col,
                                ]
                                _pf_table_df = _pf_display_df[_pf_table_cols].copy()
                                _table_status_values = []
                                for _status_text in _pf_metric_df.get("Risk mitigation implementation status", pd.Series(dtype=str)).fillna("").tolist():
                                    for _status_part in str(_status_text or "").split(","):
                                        _clean = str(_status_part or "").strip().lower()
                                        if _clean:
                                            _table_status_values.append(_clean)
                                _total_row = {
                                    "Project MCR #": "TOTAL",
                                    "Driver": "",
                                    "Cost type": "",
                                    "Organization": "",
                                    "Resource group": "",
                                    "Row type": "Summary",
                                    "Status": "TOTAL",
                                    "Budget (€)": _pf_budget_total_summary,
                                    "YTD Actual (€)": float(pd.to_numeric(_pf_metric_df["YTD Actual (€)"], errors="coerce").fillna(0.0).sum()),
                                    "Prognosis (YTD actuals) (€)": float(pd.to_numeric(_pf_metric_df["Prognosis (YTD actuals) (€)"], errors="coerce").fillna(0.0).sum()),
                                    _prognosis_gap_col: float(pd.to_numeric(_pf_metric_df[_prognosis_gap_col], errors="coerce").fillna(0.0).sum()),
                                    "Forecast EAC (€)": _pf_forecast_eac_total_summary,
                                    _gap_col: _pf_gap_summary,
                                    _gap_pct_col: _pf_gap_pct,
                                    _driver_contrib_col: None,
                                    "Risk mitigation coverage (€)": float(pd.to_numeric(_pf_metric_df["Risk mitigation coverage (€)"], errors="coerce").fillna(0.0).sum()),
                                    "Risk mitigation implementation status": _pf_format_mitigation_statuses(_table_status_values),
                                    "Risk-mitigated Forecast EAC (€)": _pf_forecast_eac_total_summary - float(pd.to_numeric(_pf_metric_df["Risk mitigation coverage (€)"], errors="coerce").fillna(0.0).sum()),
                                    _risk_mitigated_gap_col: (
                                        _pf_forecast_eac_total_summary
                                        - float(pd.to_numeric(_pf_metric_df["Risk mitigation coverage (€)"], errors="coerce").fillna(0.0).sum())
                                        - _pf_budget_total_summary
                                    ),
                                }
                                _pf_table_df = pd.concat([_pf_table_df, pd.DataFrame([_total_row])], ignore_index=True)

                                def _pf_status_style(_value):
                                    if _value == "Overspending":
                                        return "background-color: #FDE2E1; color: #9B1C1C; font-weight: 600"
                                    if _value == "Underspending":
                                        return "background-color: #DFF3E6; color: #17633A; font-weight: 600"
                                    if _value == "On track (+/-5%)":
                                        return "background-color: #EEF2F7; color: #3F4A56; font-weight: 600"
                                    if _value == "TOTAL":
                                        return "background-color: #E9ECEF; color: #111827; font-weight: 700"
                                    return ""

                                def _pf_gap_style(_value):
                                    try:
                                        _float_value = float(_value)
                                    except (TypeError, ValueError):
                                        return ""
                                    if _float_value > 0:
                                        return "color: #B00020; font-weight: 600"
                                    if _float_value < 0:
                                        return "color: #0B7A0B; font-weight: 600"
                                    return ""

                                def _pf_group_row_style(_row):
                                    if str(_row.get("Row type") or "").strip().lower() == "group":
                                        return ["background-color: #EAF3FF; font-weight: 700"] * len(_row)
                                    return [""] * len(_row)

                                _pf_styled_table = (
                                    _pf_table_df.style
                                    .format({
                                        "Budget (€)": "€ {:,.0f}",
                                        "YTD Actual (€)": "€ {:,.0f}",
                                        "Risk mitigation coverage (€)": "€ {:,.0f}",
                                        "Prognosis (YTD actuals) (€)": "€ {:,.0f}",
                                        _prognosis_gap_col: "€ {:,.0f}",
                                        "Forecast EAC (€)": "€ {:,.0f}",
                                        _gap_col: "€ {:,.0f}",
                                        _gap_pct_col: "{:+.1f}%",
                                        _driver_contrib_col: "{:.1f}%",
                                        "Risk-mitigated Forecast EAC (€)": "€ {:,.0f}",
                                        _risk_mitigated_gap_col: "€ {:,.0f}",
                                    }, na_rep="")
                                    .map(_pf_status_style, subset=["Status"])
                                    .map(_pf_gap_style, subset=[_gap_col, _prognosis_gap_col, _gap_pct_col, _risk_mitigated_gap_col])
                                    .apply(_pf_group_row_style, axis=1)
                                )

                                st.dataframe(
                                    _pf_styled_table,
                                    hide_index=True,
                                    use_container_width=True,
                                    column_config={
                                        "Budget (€)": st.column_config.NumberColumn(format="€ %,.0f"),
                                        "YTD Actual (€)": st.column_config.NumberColumn(format="€ %,.0f"),
                                        "Risk mitigation coverage (€)": st.column_config.NumberColumn(format="€ %,.0f"),
                                        "Prognosis (YTD actuals) (€)": st.column_config.NumberColumn(format="€ %,.0f"),
                                        _prognosis_gap_col: st.column_config.NumberColumn(format="€ %,.0f"),
                                        "Forecast EAC (€)": st.column_config.NumberColumn(format="€ %,.0f"),
                                        _gap_col: st.column_config.NumberColumn(format="€ %,.0f"),
                                        _gap_pct_col: st.column_config.NumberColumn(format="%.1f%%"),
                                        _driver_contrib_col: st.column_config.NumberColumn(format="%.1f%%"),
                                        "Risk-mitigated Forecast EAC (€)": st.column_config.NumberColumn(format="€ %,.0f"),
                                        _risk_mitigated_gap_col: st.column_config.NumberColumn(format="€ %,.0f"),
                                    },
                                )
                                _pf_export_buf = BytesIO()
                                with pd.ExcelWriter(_pf_export_buf, engine="openpyxl") as _pf_export_writer:
                                    _pf_scope_df = pd.DataFrame(
                                        [
                                            {"Field": "Global project", "Value": _cmp_proj_name},
                                            {"Field": "Project No. scope", "Value": _scope_mcr_text},
                                            {"Field": "Month range", "Value": f"{_cmp_months[0]} to {_cmp_months[-1]}"},
                                            {"Field": "Forecast EAC basis", "Value": "Completed-month actuals plus future plan/forecast overrides"},
                                            {"Field": "Residual Financial Risk", "Value": "Excluded"},
                                        ]
                                    )
                                    _pf_scope_df.to_excel(_pf_export_writer, index=False, sheet_name="Scope")
                                    _pf_kpi_df = pd.DataFrame(
                                        [
                                            {"Metric": f"{_summary_scope_label} Budget Total", "Value": _pf_budget_total_summary},
                                            {"Metric": f"{_summary_scope_label} Forecast EAC", "Value": _pf_forecast_eac_total_summary},
                                            {"Metric": "Gap vs Budget", "Value": _pf_gap_summary},
                                            {"Metric": "Gap vs Budget (%)", "Value": _pf_gap_pct},
                                            {"Metric": "Positive Drivers", "Value": _positive_total},
                                            {"Metric": "Negative Drivers", "Value": _negative_total},
                                            {"Metric": "Overspending drivers (%)", "Value": _overspend_share},
                                            {"Metric": "Underspending drivers (%)", "Value": _underspend_share},
                                            {"Metric": "On-track drivers (%)", "Value": _on_track_share},
                                        ]
                                    )
                                    _pf_kpi_df.to_excel(_pf_export_writer, index=False, sheet_name="Executive KPIs")
                                    _pf_export_detail_cols = [
                                        "Project MCR #",
                                        "Driver",
                                        "Cost type",
                                        "Organization",
                                        "Resource group",
                                        "Row type",
                                        "Status",
                                        "Budget (€)",
                                        "YTD Actual (€)",
                                        "Prognosis (YTD actuals) (€)",
                                        _prognosis_gap_col,
                                        "Forecast EAC (€)",
                                        _gap_col,
                                        _gap_pct_col,
                                        _driver_contrib_col,
                                        "Risk mitigation coverage (€)",
                                        "Risk mitigation implementation status",
                                        "Risk-mitigated Forecast EAC (€)",
                                        _risk_mitigated_gap_col,
                                    ]
                                    _pf_export_detail_df = _pf_table_df[_pf_export_detail_cols].copy()
                                    _pf_export_detail_df.to_excel(_pf_export_writer, index=False, sheet_name="Forecast EAC Gap Detail")
                                    _apply_excel_currency_format(_pf_export_writer.sheets["Scope"], _pf_scope_df)
                                    _pf_kpi_ws = _pf_export_writer.sheets["Executive KPIs"]
                                    _apply_excel_currency_format(_pf_kpi_ws, _pf_kpi_df, currency_columns=[])
                                    for _row_idx, _metric in enumerate(_pf_kpi_df["Metric"], start=2):
                                        _value_cell = _pf_kpi_ws.cell(row=_row_idx, column=2)
                                        if not isinstance(_value_cell.value, (int, float)) or isinstance(_value_cell.value, bool):
                                            continue
                                        if "%" in str(_metric):
                                            _value_cell.number_format = '0.0"%"'
                                        else:
                                            _value_cell.number_format = '€ #,##0.00'
                                    _apply_excel_currency_format(_pf_export_writer.sheets["Forecast EAC Gap Detail"], _pf_export_detail_df)
                                    _pf_detail_ws = _pf_export_writer.sheets["Forecast EAC Gap Detail"]
                                    _pf_detail_percent_cols = {_gap_pct_col, _driver_contrib_col}
                                    for _col_idx, _header in enumerate(_pf_export_detail_df.columns, start=1):
                                        if str(_header) not in _pf_detail_percent_cols:
                                            continue
                                        for _row_idx in range(2, len(_pf_export_detail_df) + 2):
                                            _cell = _pf_detail_ws.cell(row=_row_idx, column=_col_idx)
                                            if isinstance(_cell.value, (int, float)) and not isinstance(_cell.value, bool):
                                                _cell.number_format = '0.0"%"'

                                    from openpyxl.styles import PatternFill, Font, Alignment

                                    _header_fill = PatternFill("solid", fgColor="D6E4F0")
                                    _header_font = Font(bold=True, color="1F2D3D")
                                    _header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                                    _group_fill = PatternFill("solid", fgColor="EAF3FF")
                                    _total_fill = PatternFill("solid", fgColor="E9ECEF")
                                    _overspend_fill = PatternFill("solid", fgColor="FDE2E1")
                                    _underspend_fill = PatternFill("solid", fgColor="DFF3E6")
                                    _ontrack_fill = PatternFill("solid", fgColor="EEF2F7")
                                    _group_font = Font(bold=True)
                                    _total_font = Font(bold=True)
                                    _status_overspend_font = Font(color="9B1C1C", bold=True)
                                    _status_underspend_font = Font(color="17633A", bold=True)
                                    _status_ontrack_font = Font(color="3F4A56", bold=True)
                                    _gap_pos_font = Font(color="B00020", bold=True)
                                    _gap_neg_font = Font(color="0B7A0B", bold=True)

                                    _col_index = {str(_header): _idx for _idx, _header in enumerate(_pf_export_detail_df.columns, start=1)}
                                    _row_type_idx = _col_index.get("Row type")
                                    _status_idx = _col_index.get("Status")
                                    _mcr_idx = _col_index.get("Project MCR #")
                                    _gap_style_cols = [
                                        _col_index.get(_gap_col),
                                        _col_index.get(_prognosis_gap_col),
                                        _col_index.get(_gap_pct_col),
                                        _col_index.get(_risk_mitigated_gap_col),
                                    ]
                                    _gap_style_cols = [_idx for _idx in _gap_style_cols if _idx]

                                    for _col_idx in range(1, len(_pf_export_detail_df.columns) + 1):
                                        _header_cell = _pf_detail_ws.cell(row=1, column=_col_idx)
                                        _header_cell.fill = _header_fill
                                        _header_cell.font = _header_font
                                        _header_cell.alignment = _header_alignment

                                    for _row_idx in range(2, len(_pf_export_detail_df) + 2):
                                        _row_type_val = str(_pf_detail_ws.cell(row=_row_idx, column=_row_type_idx).value or "").strip() if _row_type_idx else ""
                                        _status_val = str(_pf_detail_ws.cell(row=_row_idx, column=_status_idx).value or "").strip() if _status_idx else ""
                                        _mcr_val = str(_pf_detail_ws.cell(row=_row_idx, column=_mcr_idx).value or "").strip() if _mcr_idx else ""

                                        if _row_type_val.lower() == "group":
                                            for _col_idx in range(1, len(_pf_export_detail_df.columns) + 1):
                                                _cell = _pf_detail_ws.cell(row=_row_idx, column=_col_idx)
                                                _cell.fill = _group_fill
                                                _cell.font = _group_font

                                        if _mcr_val.upper() == "TOTAL":
                                            for _col_idx in range(1, len(_pf_export_detail_df.columns) + 1):
                                                _cell = _pf_detail_ws.cell(row=_row_idx, column=_col_idx)
                                                _cell.fill = _total_fill
                                                _cell.font = _total_font

                                        if _status_idx:
                                            _status_cell = _pf_detail_ws.cell(row=_row_idx, column=_status_idx)
                                            if _status_val == "Overspending":
                                                _status_cell.fill = _overspend_fill
                                                _status_cell.font = _status_overspend_font
                                            elif _status_val == "Underspending":
                                                _status_cell.fill = _underspend_fill
                                                _status_cell.font = _status_underspend_font
                                            elif _status_val == "On track (+/-5%)":
                                                _status_cell.fill = _ontrack_fill
                                                _status_cell.font = _status_ontrack_font
                                            elif _status_val == "TOTAL":
                                                _status_cell.fill = _total_fill
                                                _status_cell.font = _total_font

                                        for _col_idx in _gap_style_cols:
                                            _gap_cell = _pf_detail_ws.cell(row=_row_idx, column=_col_idx)
                                            _val = _gap_cell.value
                                            if isinstance(_val, (int, float)) and not isinstance(_val, bool):
                                                if _val > 0:
                                                    _gap_cell.font = _gap_pos_font
                                                elif _val < 0:
                                                    _gap_cell.font = _gap_neg_font

                                    _pf_detail_ws.freeze_panes = "A2"
                                    _pf_detail_ws.auto_filter.ref = _pf_detail_ws.dimensions
                                    for _col in _pf_detail_ws.columns:
                                        _max_len = max(len(str(_cell.value or "")) for _cell in _col)
                                        _pf_detail_ws.column_dimensions[_col[0].column_letter].width = min(max(_max_len + 2, 12), 36)
                                    if _data_quality_notes:
                                        pd.DataFrame(_data_quality_notes).to_excel(_pf_export_writer, index=False, sheet_name="Data Quality Notes")
                                _pf_export_project_name = re.sub(r"[^A-Za-z0-9_-]+", "_", str(_cmp_proj_name or "project")).strip("_") or "project"
                                _pf_export_scope_name = "pf" if _summary_is_pf_scope else "selected_project_no"
                                st.download_button(
                                    "📥 Export in Excel",
                                    data=_pf_export_buf.getvalue(),
                                    file_name=f"{_pf_export_scope_name}_forecast_eac_gap_analysis_{_pf_export_project_name}.xlsx",
                                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                    key=f"dl_selected_scope_forecast_eac_gap_analysis_{_cmp_proj['id']}",
                                )
        st.markdown("---")
        with st.expander("🧮 1.5 Actuals by Project MCR (pivot-style)", expanded=False):
            st.caption(
                "Collapsed: one row per Project MCR with aggregated totals. "
                "Expanded: shows totals per Task Name under that Project MCR."
            )

            _pmap = {p["name"]: p for p in projects}
            if "_shared_project_name" not in st.session_state:
                st.session_state._shared_project_name = list(_pmap.keys())[0] if _pmap else None
            _proj_list = list(_pmap.keys())
            _proj_idx = _proj_list.index(st.session_state._shared_project_name) if st.session_state._shared_project_name in _proj_list else 0
            _new_sel = st.selectbox(
                "Project",
                _proj_list,
                index=_proj_idx,
                key="dash_mcr_project_sel",
            )
            if _new_sel != st.session_state._shared_project_name:
                st.session_state._shared_project_name = _new_sel
                st.rerun()
            _dash_proj_name = st.session_state._shared_project_name
            _dash_proj = _pmap[_dash_proj_name]

            _dash_tasks = db.get_plan_tasks(_dash_proj["id"])
            if not _dash_tasks:
                st.info("No budget plan tasks found for this project.")
            else:
                _dash_vmap = db.get_plan_values_for_project(_dash_proj["id"])
                _dash_tvmap = db.get_plan_text_values_for_project(_dash_proj["id"])
                _dash_cols = db.get_plan_columns(_dash_proj["id"])
                _dash_actuals = db.get_actuals(_dash_proj["id"])

                _mcr_group_col = _select_best_project_mcr_col(
                    _dash_cols,
                    _dash_tasks,
                    _dash_tvmap,
                    _dash_vmap,
                )

                _dash_col_keys = [c.get("col_key") for c in _dash_cols]
                _rg_type_col = next(
                    (
                        k for k in _dash_col_keys
                        if _norm_key_tokens(k) in {"sp rg type", "sp rg type t", "rg type"}
                        or "sp rg type" in _norm_key_tokens(k)
                    ),
                    None,
                )

                if not _mcr_group_col:
                    st.info("No Project MCR / Project No. column found for this project.")
                else:
                    try:
                        _ds = datetime.date.fromisoformat(_dash_proj.get("start_date") or "")
                        _de = datetime.date.fromisoformat(_dash_proj.get("end_date") or "")
                    except Exception:
                        _ds = datetime.date.today().replace(day=1)
                        _de = _ds.replace(year=_ds.year + 1)

                    _months = []
                    _cur = _ds.replace(day=1)
                    while _cur <= _de.replace(day=1):
                        _months.append(_cur.strftime("%Y-%m"))
                        if _cur.month == 12:
                            _cur = _cur.replace(year=_cur.year + 1, month=1)
                        else:
                            _cur = _cur.replace(month=_cur.month + 1)

                    def _canonical_mcr(_raw):
                        return _canonical_project_mcr(_raw)

                    _rows = []
                    for _t in _dash_tasks:
                        _tid = int(_t["id"])
                        _mcr_val = str(_dash_tvmap.get((_tid, _mcr_group_col), "") or "").strip()
                        if not _mcr_val:
                            _mcr_val = str(_dash_vmap.get((_tid, _mcr_group_col), "") or "").strip()
                        _mcr_val = _canonical_mcr(_mcr_val)
                        if not _mcr_val:
                            _mcr_val = "(blank)"

                        _rg_type_val = ""
                        if _rg_type_col:
                            _rg_type_val = str(_dash_tvmap.get((_tid, _rg_type_col), "") or "").strip()
                            if not _rg_type_val:
                                _rg_type_val = str(_dash_vmap.get((_tid, _rg_type_col), "") or "").strip()

                        _monthly_sum = sum(float(_dash_vmap.get((_tid, _m), 0.0) or 0.0) for _m in _months)
                        _rows.append(
                            {
                                "Project MCR #": _mcr_val,
                                "Task Name": str(_t.get("task_name") or ""),
                                "RG type": _rg_type_val,
                                "Resource group": str(_t.get("resource_group") or ""),
                                "Plan Total (€)": _monthly_sum,
                                "__task_id": _tid,
                            }
                        )

                    _src_df = pd.DataFrame(_rows)

                    _today = datetime.date.today()
                    _current_ym = _today.strftime("%Y-%m")
                    _month_index = {m: i for i, m in enumerate(_months)}

                    _task_mcr_lookup = {}
                    for _, _sr in _src_df.iterrows():
                        _tn = str(_sr.get("Task Name") or "").strip()
                        _mv = str(_sr.get("Project MCR #") or "").strip() or "(blank)"
                        if _tn and _tn not in _task_mcr_lookup:
                            _task_mcr_lookup[_tn] = _mv

                    _actual_ytd_by_key = {}
                    _actual_ytd_by_mcr = {}
                    for _a in _dash_actuals:
                        _dt = pd.to_datetime(_a.get("date"), errors="coerce")
                        if pd.isna(_dt):
                            continue
                        _amt = float(_a.get("amount", 0.0) or 0.0)
                        _task_name_key = str(_a.get("task_name") or "").strip() or "(unmapped task)"
                        _mcr_from_actual = _canonical_mcr(_a.get("project_no"))
                        _mcr_key = _mcr_from_actual or _task_mcr_lookup.get(_task_name_key, "(blank)")
                        _key = (_mcr_key, _task_name_key)

                        if _dt.date() <= _today and _dt.year == _today.year:
                            _actual_ytd_by_key[_key] = _actual_ytd_by_key.get(_key, 0.0) + _amt
                            _actual_ytd_by_mcr[_mcr_key] = _actual_ytd_by_mcr.get(_mcr_key, 0.0) + _amt

                    # Align 1.5 Forecast EAC with section 5.1
                    # (project-only EAC logic: actuals for completed months + plan/overrides for remaining months).
                    import db_task_mappings
                    import db_forecast_overrides

                    _task_mappings = db_task_mappings.get_all_task_mappings(_dash_proj["id"])
                    _task_mapping_exact = {
                        (m["actual_task_name"], m["actual_mcr"]): m["plan_task_name"]
                        for m in _task_mappings if m["actual_mcr"]
                    }
                    _task_mapping_catchall = {
                        m["actual_task_name"]: m["plan_task_name"]
                        for m in _task_mappings if not m["actual_mcr"]
                    }

                    _task_plan_by_mcr_task_rg = {}
                    _task_plan_by_task_rg = {}
                    for _, _sr in _src_df.iterrows():
                        _tn = str(_sr.get("Task Name") or "").strip()
                        _mcr_plan = str(_sr.get("Project MCR #") or "").strip() or "(blank)"
                        _rg_plan = str(_sr.get("Resource group") or "").strip()
                        if _tn:
                            _task_plan_by_mcr_task_rg.setdefault((_mcr_plan, _tn.lower(), _rg_plan.lower()), _tn)
                            _task_plan_by_task_rg.setdefault((_tn.lower(), _rg_plan.lower()), _tn)

                    _mcrs_without_task_match = {"BM-00110021_004", "BM-00110021_005"}
                    _monthly_by_key = {}
                    _monthly_by_mcr = {}
                    for _a in _dash_actuals:
                        _dt = pd.to_datetime(_a.get("date"), errors="coerce")
                        if pd.isna(_dt):
                            continue
                        _ym = _dt.strftime("%Y-%m")
                        if _ym not in _month_index or _ym >= _current_ym:
                            continue

                        _amt = float(_a.get("amount", 0.0) or 0.0)
                        _task_name_raw = str(_a.get("task_name") or "").strip()
                        _rg_raw = str(_a.get("resource_group") or "").strip()
                        _mcr_from_actual = _canonical_mcr(_a.get("project_no"))
                        _task_name_key = (
                            _task_mapping_exact.get((_task_name_raw, _mcr_from_actual))
                            or _task_plan_by_mcr_task_rg.get((_mcr_from_actual or "(blank)", _task_name_raw.lower(), _rg_raw.lower()))
                            or _task_mapping_catchall.get(_task_name_raw)
                            or _task_plan_by_task_rg.get((_task_name_raw.lower(), _rg_raw.lower()))
                            or _task_name_raw
                            or "(unmapped task)"
                        )
                        if not _mcr_from_actual:
                            _mcr_from_actual = "(blank)"

                        if _mcr_from_actual in _mcrs_without_task_match:
                            _monthly_by_mcr.setdefault(_mcr_from_actual, {}).setdefault(_ym, 0.0)
                            _monthly_by_mcr[_mcr_from_actual][_ym] = _monthly_by_mcr[_mcr_from_actual][_ym] + _amt
                        else:
                            _k = (_mcr_from_actual, _task_name_key)
                            _monthly_by_key.setdefault(_k, {})[_ym] = _monthly_by_key.get(_k, {}).get(_ym, 0.0) + _amt

                    _all_overrides = db_forecast_overrides.get_all_forecast_overrides(_dash_proj["id"])
                    _mcr_has_task0 = {
                        str(_mcr)
                        for _mcr, _grp in _src_df.groupby("Project MCR #")
                        if any(int(pd.to_numeric(_r.get("__task_id"), errors="coerce") or 0) == 0 for _, _r in _grp.iterrows())
                    }
                    _override_map = {}
                    for _ov in _all_overrides:
                        _ov_task_id_raw = _ov.get("task_id")
                        if _ov_task_id_raw is None:
                            _ov_task_id = -1
                        else:
                            _ov_task_id = int(_ov_task_id_raw)
                        # Backward compatibility: historical MCR-level rows may be persisted as 0.
                        if _ov_task_id == 0 and str(_ov.get("mcr") or "").strip() not in _mcr_has_task0:
                            _ov_task_id = -1
                        _ov_month = _ov.get("month_year")
                        if _ov_month and _ov_month < _current_ym:
                            continue
                        _override_map[(_ov["mcr"], _ov_task_id, _ov_month)] = float(_ov.get("override_amount", 0.0) or 0.0)

                    _estimated_total_by_key = {}
                    _estimated_total_by_mcr = {}
                    _mcr_universe = sorted(
                        set(_src_df["Project MCR #"].astype(str).unique().tolist())
                        | set(_actual_ytd_by_mcr.keys())
                        | set(_monthly_by_mcr.keys())
                        | {k[0] for k in _monthly_by_key.keys()}
                    )

                    for _mcr in _mcr_universe:
                        _mdf = _src_df[_src_df["Project MCR #"] == _mcr].copy()
                        _is_non_expandable = _mcr in _mcrs_without_task_match
                        _task_agg = _mdf.groupby("Task Name", dropna=False, as_index=False).agg({"__task_id": "first"}).sort_values("Task Name")

                        if not _is_non_expandable:
                            for _, _tr in _task_agg.iterrows():
                                _tn = str(_tr.get("Task Name") or "").strip()
                                _task_name_key = _tn or "(unmapped task)"
                                _tid = int(_tr.get("__task_id") or 0)
                                _task_total = 0.0
                                for _m in _months:
                                    if _m < _current_ym:
                                        _v = float(_monthly_by_key.get((_mcr, _task_name_key), {}).get(_m, 0.0) or 0.0)
                                    else:
                                        _base = float(_dash_vmap.get((_tid, _m), 0.0) or 0.0)
                                        _v = float(_override_map.get((_mcr, _tid, _m), _base) or 0.0)
                                    _task_total += _v
                                _estimated_total_by_key[(_mcr, _task_name_key)] = _task_total

                        _mcr_total = 0.0
                        for _m in _months:
                            if _m < _current_ym:
                                if _is_non_expandable:
                                    _m_total = float(_monthly_by_mcr.get(_mcr, {}).get(_m, 0.0) or 0.0)
                                else:
                                    _m_total = 0.0
                                    for _, _tr in _task_agg.iterrows():
                                        _tn = str(_tr.get("Task Name") or "").strip()
                                        _task_name_key = _tn or "(unmapped task)"
                                        _m_total += float(_monthly_by_key.get((_mcr, _task_name_key), {}).get(_m, 0.0) or 0.0)
                            else:
                                if (_mcr, -1, _m) in _override_map:
                                    _m_total = float(_override_map.get((_mcr, -1, _m), 0.0) or 0.0)
                                else:
                                    _m_total = 0.0
                                    for _, _sr in _mdf.iterrows():
                                        _tid = int(_sr.get("__task_id") or 0)
                                        _base_val = float(_dash_vmap.get((_tid, _m), 0.0) or 0.0)
                                        _m_total += float(_override_map.get((_mcr, _tid, _m), _base_val) or 0.0)
                            _mcr_total += _m_total
                        _estimated_total_by_mcr[_mcr] = _mcr_total

                    _mcr_values = sorted(
                        set(_src_df["Project MCR #"].astype(str).unique().tolist())
                        | set(_actual_ytd_by_mcr.keys())
                        | set(_estimated_total_by_mcr.keys())
                    )
                    _mcr_expanded_key = f"dash_mcr_group_expanded__{_dash_proj['id']}"
                    if _mcr_expanded_key not in st.session_state:
                        st.session_state[_mcr_expanded_key] = {}

                    _mcr_expandable = [m for m in _mcr_values if m not in _mcrs_without_task_match]
                    if _mcr_expandable:
                        _g1, _g2, _g3, _g4 = st.columns([3, 1, 1, 3])
                        _sel_mcr = _g1.selectbox("Project MCR # (expandable only)", _mcr_expandable, key=f"{_mcr_expanded_key}__pick")
                        if _g2.button("Toggle", key=f"{_mcr_expanded_key}__toggle"):
                            _emap = st.session_state[_mcr_expanded_key]
                            _emap[_sel_mcr] = not bool(_emap.get(_sel_mcr, False))
                            st.session_state[_mcr_expanded_key] = _emap
                            st.rerun()
                        if _g3.button("Expand All", key=f"{_mcr_expanded_key}__expand_all"):
                            st.session_state[_mcr_expanded_key] = {k: True for k in _mcr_expandable}
                            st.rerun()
                        if _g4.button("Collapse All", key=f"{_mcr_expanded_key}__collapse_all"):
                            st.session_state[_mcr_expanded_key] = {}
                            st.rerun()

                    if _mcrs_without_task_match:
                        st.info(
                            "📌 MCR-level aggregation only (no task toggle): "
                            + ", ".join(sorted(m for m in _mcr_values if m in _mcrs_without_task_match))
                        )

                    _out_rows = []
                    for _mcr in _mcr_values:
                        _is_non_expandable = _mcr in _mcrs_without_task_match
                        _mdf = _src_df[_src_df["Project MCR #"] == _mcr].copy()
                        _task_agg = _mdf.groupby("Task Name", dropna=False, as_index=False).agg({
                            "Plan Total (€)": "sum",
                            "RG type": lambda s: ", ".join(sorted({str(v).strip() for v in s if str(v).strip()})),
                            "Resource group": lambda s: ", ".join(sorted({str(v).strip() for v in s if str(v).strip()})),
                        }).sort_values("Task Name")

                        _task_rows = []
                        if not _is_non_expandable:
                            for _, _tr in _task_agg.iterrows():
                                _tn = str(_tr.get("Task Name") or "").strip()
                                _task_name_key = _tn or "(unmapped task)"
                                _key = (_mcr, _task_name_key)
                                _plan_total = float(_tr.get("Plan Total (€)") or 0.0)
                                _actuals_ytd = float(_actual_ytd_by_key.get(_key, 0.0) or 0.0)
                                _estimated_total = float(_estimated_total_by_key.get(_key, 0.0) or 0.0)
                                _variance = _estimated_total - _plan_total
                                _task_rows.append(
                                    {
                                        "Project MCR #": "",
                                        "Task Name": f"↳ {_tn}",
                                        "RG type": str(_tr.get("RG type") or ""),
                                        "Resource group": str(_tr.get("Resource group") or ""),
                                        "Plan Total (€)": _plan_total,
                                        "Actuals (€)": _actuals_ytd,
                                        "Forecast EAC (€)": _estimated_total,
                                        "Variance (€) (Planned vs. Forecast EAC)": _variance,
                                    }
                                )

                        _out_rows.append(
                            {
                                "Project MCR #": _mcr,
                                "Task Name": "",
                                "RG type": "",
                                "Resource group": "",
                                "Plan Total (€)": float(pd.to_numeric(_task_agg["Plan Total (€)"], errors="coerce").fillna(0.0).sum()),
                                "Actuals (€)": float(_actual_ytd_by_mcr.get(_mcr, 0.0) or 0.0),
                                "Forecast EAC (€)": float(_estimated_total_by_mcr.get(_mcr, 0.0) or 0.0),
                                "Variance (€) (Planned vs. Forecast EAC)": float(_estimated_total_by_mcr.get(_mcr, 0.0) or 0.0) - float(pd.to_numeric(_task_agg["Plan Total (€)"], errors="coerce").fillna(0.0).sum()),
                            }
                        )
                        if (not _is_non_expandable) and bool(st.session_state[_mcr_expanded_key].get(_mcr, False)):
                            _out_rows.extend(_task_rows)

                    _out_df = pd.DataFrame(_out_rows)[[
                        "Project MCR #",
                        "Task Name",
                        "RG type",
                        "Resource group",
                        "Plan Total (€)",
                        "Actuals (€)",
                        "Forecast EAC (€)",
                        "Variance (€) (Planned vs. Forecast EAC)",
                    ]]

                    _parent_rows = _out_df[_out_df["Project MCR #"].astype(str).str.strip() != ""].copy()
                    _total_row = {
                        "Project MCR #": "TOTAL",
                        "Task Name": "",
                        "RG type": "",
                        "Resource group": "",
                        "Plan Total (€)": float(pd.to_numeric(_parent_rows["Plan Total (€)"], errors="coerce").fillna(0.0).sum()),
                        "Actuals (€)": float(pd.to_numeric(_parent_rows["Actuals (€)"], errors="coerce").fillna(0.0).sum()),
                        "Forecast EAC (€)": float(pd.to_numeric(_parent_rows["Forecast EAC (€)"], errors="coerce").fillna(0.0).sum()),
                        "Variance (€) (Planned vs. Forecast EAC)": float(pd.to_numeric(_parent_rows["Variance (€) (Planned vs. Forecast EAC)"], errors="coerce").fillna(0.0).sum()),
                    }
                    _out_df = pd.concat([_out_df, pd.DataFrame([_total_row])], ignore_index=True)

                    def _variance_color(_v):
                        try:
                            _fv = float(_v)
                        except Exception:
                            return ""
                        if _fv > 0:
                            return "color: #b00020; font-weight: 600"  # overspend vs plan
                        if _fv < 0:
                            return "color: #0b7a0b; font-weight: 600"  # underspend vs plan
                        return ""

                    _currency_cols = [
                        "Plan Total (€)",
                        "Actuals (€)",
                        "Forecast EAC (€)",
                        "Variance (€) (Planned vs. Forecast EAC)",
                    ]
                    _styled_out_df = (
                        _out_df.style
                        .format({c: "€ {:,.0f}" for c in _currency_cols})
                        .map(_variance_color, subset=["Variance (€) (Planned vs. Forecast EAC)"])
                    )

                    st.dataframe(
                        _styled_out_df,
                        hide_index=True,
                        use_container_width=True,
                    )

        st.markdown("---")
        with st.expander("🔀 1.6 Cross-check Task Names", expanded=False):
            st.caption(
                "Verifies that task names used in Actuals (Labour + Other) match those defined in the Budget Plan. "
                "Rows show presence per unique task name across Actuals and Plan."
            )

            _xc_pmap = {p["name"]: p for p in projects}
            _xc_proj_name = st.selectbox(
                "Project",
                list(_xc_pmap.keys()),
                key="dash_xc_project_sel",
            )
            _xc_proj = _xc_pmap[_xc_proj_name]

            _xc_plan_tasks = db.get_plan_tasks(_xc_proj["id"])
            _xc_actuals = db.get_actuals(_xc_proj["id"])

            # Plan task names (non-blank)
            _xc_plan_task_set = {
                str(t.get("task_name") or "").strip()
                for t in _xc_plan_tasks
                if str(t.get("task_name") or "").strip()
            }

            # Actuals: collect (project_no, task_name) pairs
            _xc_act_rows = []
            for _a in _xc_actuals:
                _tn = str(_a.get("task_name") or "").strip() or "(Unmapped Task)"
                _pno_raw = str(_a.get("project_no") or "").strip()
                _m = re.search(r"([A-Za-z]{2,}-\d+_\d+)", _pno_raw)
                _pno_clean = _m.group(1) if _m else (_pno_raw or "(No Project No.)")
                _xc_act_rows.append({"Project No.": _pno_clean, "task": _tn})

            _xc_act_task_set = {r["task"] for r in _xc_act_rows}

            if not _xc_plan_task_set and not _xc_act_task_set:
                st.info("No plan tasks or actuals found for this project.")
            else:
                _xc_act_df = (
                    pd.DataFrame(_xc_act_rows).drop_duplicates().sort_values(["Project No.", "task"]).reset_index(drop=True)
                    if _xc_act_rows
                    else pd.DataFrame(columns=["Project No.", "task"])
                )

                _all_task_names = sorted(_xc_act_task_set | _xc_plan_task_set)

                _xc_table_rows = []
                for _tn in _all_task_names:
                    _in_act = _tn in _xc_act_task_set
                    _in_plan = _tn in _xc_plan_task_set
                    _pnos = sorted(
                        _xc_act_df.loc[_xc_act_df["task"] == _tn, "Project No."].astype(str).unique().tolist()
                    ) if _in_act else []
                    _xc_table_rows.append({
                        "Project No.": ", ".join(_pnos) if _pnos else "—",
                        "Task Name (Actuals)": _tn if _in_act else "",
                        "Task Name (Plan)": _tn if _in_plan else "",
                        "Match": "✅ Both" if (_in_act and _in_plan) else ("⚠️ Actuals only" if _in_act else "❌ Plan only"),
                    })

                _xc_out_df = pd.DataFrame(_xc_table_rows)

                _xc_f1, _xc_f2 = st.columns(2)
                _xc_all_pnos = sorted(_xc_out_df["Project No."].astype(str).unique().tolist())
                _xc_all_matches = ["✅ Both", "⚠️ Actuals only", "❌ Plan only"]
                _xc_sel_pnos = _xc_f1.multiselect(
                    "Filter by Project No.",
                    _xc_all_pnos,
                    default=_xc_all_pnos,
                    key="dash_xc_pno_filter",
                )
                _xc_sel_match = _xc_f2.multiselect(
                    "Filter by Match status",
                    _xc_all_matches,
                    default=_xc_all_matches,
                    key="dash_xc_match_filter",
                )
                _xc_view_df = _xc_out_df.copy()
                if _xc_sel_pnos:
                    _xc_view_df = _xc_view_df[_xc_view_df["Project No."].isin(_xc_sel_pnos)]
                if _xc_sel_match:
                    _xc_view_df = _xc_view_df[_xc_view_df["Match"].isin(_xc_sel_match)]

                _xc_m1, _xc_m2, _xc_m3, _xc_m4 = st.columns(4)
                _xc_m1.metric("Total tasks", len(_xc_view_df))
                _xc_m2.metric("✅ In both", (_xc_view_df["Match"] == "✅ Both").sum())
                _xc_m3.metric("⚠️ Actuals only", (_xc_view_df["Match"] == "⚠️ Actuals only").sum())
                _xc_m4.metric("❌ Plan only", (_xc_view_df["Match"] == "❌ Plan only").sum())

                def _xc_row_style(_row):
                    _match_val = _row.get("Match", "")
                    if _match_val == "⚠️ Actuals only":
                        return ["background-color: #fff3cd"] * len(_row)
                    if _match_val == "❌ Plan only":
                        return ["background-color: #f8d7da"] * len(_row)
                    return [""] * len(_row)

                _xc_styled = (
                    _xc_view_df.reset_index(drop=True)
                    .style
                    .apply(_xc_row_style, axis=1)
                )
                st.dataframe(
                    _xc_styled,
                    hide_index=True,
                    use_container_width=True,
                )

        st.markdown("---")
        with st.expander("⚠️ 1.7 Financial Risks Summary", expanded=False):
            _risk_summary_rows = []
            _risk_detail_rows = []
            _risk_pa_summary_rows = []
            _approved_mitigation_mcrs = [
                "BM-00110021_002",
                "BM-00110021_003",
                "BM-00110021_004",
                "BM-00110021_005",
                "BM-00112873_001",
            ]
            _covered_by_mcr = {_mcr: 0.0 for _mcr in _approved_mitigation_mcrs}
            _covered_by_other_mcr = {}
            for _p in projects:
                try:
                    _rs = datetime.date.fromisoformat(_p.get("start_date") or "")
                    _re = datetime.date.fromisoformat(_p.get("end_date") or "")
                except Exception:
                    _rs = datetime.date.today().replace(day=1)
                    _re = _rs

                _risk_months = []
                _r_cur = _rs.replace(day=1)
                while _r_cur <= _re.replace(day=1):
                    _risk_months.append(_r_cur.strftime("%Y-%m"))
                    if _r_cur.month == 12:
                        _r_cur = _r_cur.replace(year=_r_cur.year + 1, month=1)
                    else:
                        _r_cur = _r_cur.replace(month=_r_cur.month + 1)

                _rb = db.compute_project_financial_risk_monthly(_p["id"], _risk_months)
                _planned_approved_by_risk = {}
                for _risk_mapping in db.list_financial_risk_mappings(_p["id"]):
                    _mitigation_status = str(_risk_mapping.get("mitigation_status") or "planned").strip().lower() or "planned"
                    if _mitigation_status == "implemented":
                        _mitigation_status = "approved"
                    elif _mitigation_status == "included_in_plan":
                        _mitigation_status = "planned"
                    if _mitigation_status in {"approved", "planned"}:
                        _risk_id = int(_risk_mapping.get("risk_id") or 0)
                        _planned_approved_by_risk[_risk_id] = _planned_approved_by_risk.get(_risk_id, 0.0) + float(_risk_mapping.get("covered_amount") or 0.0)
                    if _mitigation_status != "approved":
                        continue
                    _mapped_mcr = _canonical_project_mcr(_risk_mapping.get("mapped_mcr")) or "(blank)"
                    _covered_amount = float(_risk_mapping.get("covered_amount") or 0.0)
                    if abs(_covered_amount) <= 0.000001:
                        continue
                    if _mapped_mcr in _covered_by_mcr:
                        _covered_by_mcr[_mapped_mcr] = _covered_by_mcr.get(_mapped_mcr, 0.0) + _covered_amount
                    else:
                        _covered_by_other_mcr[_mapped_mcr] = _covered_by_other_mcr.get(_mapped_mcr, 0.0) + _covered_amount
                _risk_rows = _rb.get("risk_rows", [])
                _risk_count = len(_risk_rows)
                _initial_total = float(sum(float(_r.get("total_initial_amount") or 0.0) for _r in _risk_rows))
                _remaining_total = float(sum(float(_r.get("remaining_amount") or 0.0) for _r in _risk_rows))
                _covered_total = float(max(0.0, _initial_total - _remaining_total))
                _planned_approved_total = 0.0
                _planned_approved_remaining_total = 0.0
                for _r in _risk_rows:
                    _r_id = int(_r.get("id") or 0)
                    _r_initial_total = float(_r.get("total_initial_amount") or 0.0)
                    _r_planned_approved = min(float(_planned_approved_by_risk.get(_r_id, 0.0) or 0.0), _r_initial_total)
                    _planned_approved_total += _r_planned_approved
                    _planned_approved_remaining_total += max(_r_initial_total - _r_planned_approved, 0.0)
                _coverage_pct = (_covered_total / _initial_total * 100.0) if _initial_total > 0 else 0.0
                _fully = sum(1 for _r in _risk_rows if str(_r.get("risk_status") or "") == "fully covered")
                _partial = sum(1 for _r in _risk_rows if str(_r.get("risk_status") or "") == "partially covered")
                _uncovered = sum(1 for _r in _risk_rows if str(_r.get("risk_status") or "") == "uncovered")

                for _r in _risk_rows:
                    _r_initial = float(_r.get("total_initial_amount") or 0.0)
                    _r_remaining = float(_r.get("remaining_amount") or 0.0)
                    _r_covered = float(max(0.0, _r_initial - _r_remaining))
                    _r_cov_pct = (_r_covered / _r_initial * 100.0) if _r_initial > 0 else 0.0
                    _risk_detail_rows.append(
                        {
                            "Project": _p.get("name") or "",
                            "Financial risk": str(_r.get("risk_name") or "").strip() or f"Risk #{int(_r.get('id') or 0)}",
                            "Total risk (€)": _r_initial,
                            "Covered risk (€)": _r_covered,
                            "Remaining risk (€)": _r_remaining,
                            "Coverage (%)": _r_cov_pct,
                        }
                    )

                _risk_summary_rows.append(
                    {
                        "Project": _p.get("name") or "",
                        "Risks": int(_risk_count),
                        "Fully covered": int(_fully),
                        "Partially covered": int(_partial),
                        "Uncovered": int(_uncovered),
                        "Total risk (€)": _initial_total,
                        "Covered risk (€)": _covered_total,
                        "Uncovered risk (€)": _remaining_total,
                        "Coverage (%)": _coverage_pct,
                    }
                )
                _risk_pa_summary_rows.append(
                    {
                        "Project": _p.get("name") or "",
                        "Initial risk (€)": _initial_total,
                        "Planned+Approved mitigation (€)": _planned_approved_total,
                        "Uncovered risk after planned+approved (€)": _planned_approved_remaining_total,
                    }
                )

            _risk_df = pd.DataFrame(_risk_summary_rows)
            _risk_pa_df = pd.DataFrame(_risk_pa_summary_rows)
            _risk_projects_with_data = int((_risk_df["Risks"] > 0).sum()) if not _risk_df.empty else 0
            _risk_total_count = int(_risk_df["Risks"].sum()) if not _risk_df.empty else 0
            _risk_total_initial = float(_risk_df["Total risk (€)"].sum()) if not _risk_df.empty else 0.0
            _risk_total_covered = float(_risk_df["Covered risk (€)"].sum()) if not _risk_df.empty else 0.0
            _risk_total_uncovered = float(_risk_df["Uncovered risk (€)"].sum()) if not _risk_df.empty else 0.0
            _risk_total_coverage_pct = (_risk_total_covered / _risk_total_initial * 100.0) if _risk_total_initial > 0 else 0.0
            _risk_total_pa_mitigation = float(_risk_pa_df["Planned+Approved mitigation (€)"].sum()) if not _risk_pa_df.empty else 0.0
            _risk_total_pa_uncovered = float(_risk_pa_df["Uncovered risk after planned+approved (€)"].sum()) if not _risk_pa_df.empty else 0.0

            def _risk_fmt_meur_pct(_amount, _pct, _signed=False):
                _prefix = "-" if _signed and float(_amount or 0.0) < 0 else ""
                return f"{_prefix}€ {abs(float(_amount or 0.0)) / 1_000_000:.2f}M ({float(_pct or 0.0):.1f}%)"

            _rk1, _rk2, _rk3, _rk4, _rk5 = st.columns(5)
            _rk1.metric("Projects with risks", _risk_projects_with_data)
            _rk2.metric("Total risks", _risk_total_count)
            _rk3.metric("Total risk amount", f"€ {_risk_total_initial:,.0f}")
            _rk4.metric("Covered risk amount", f"€ {_risk_total_covered:,.0f}")
            _rk5.metric("Uncovered risk amount", f"€ {_risk_total_uncovered:,.0f}")
            st.metric("Coverage ratio", f"{_risk_total_coverage_pct:.1f}%")

            if _risk_total_count == 0:
                st.info("No financial risks registered yet.")
            else:
                _wf_initial_m = _risk_total_initial / 1_000_000
                _wf_mitigation_m = _risk_total_pa_mitigation / 1_000_000
                _wf_uncovered_m = _risk_total_pa_uncovered / 1_000_000
                _wf_mitigation_pct = (_risk_total_pa_mitigation / _risk_total_initial * 100.0) if _risk_total_initial > 0 else 0.0
                _wf_uncovered_pct = (_risk_total_pa_uncovered / _risk_total_initial * 100.0) if _risk_total_initial > 0 else 0.0
                _wf_fig = go.Figure(
                    go.Waterfall(
                        name="Financial risk",
                        measure=["absolute", "relative", "total"],
                        x=["Initial risk", "Planned+Approved mitigation", "Residual risks"],
                        y=[_wf_initial_m, -_wf_mitigation_m, _wf_uncovered_m],
                        text=[
                            _risk_fmt_meur_pct(_risk_total_initial, 100.0),
                            _risk_fmt_meur_pct(-_risk_total_pa_mitigation, _wf_mitigation_pct, _signed=True),
                            _risk_fmt_meur_pct(_risk_total_pa_uncovered, _wf_uncovered_pct),
                        ],
                        textposition="outside",
                        textfont={"size": 12},
                        hovertemplate="%{x}<br>%{text}<extra></extra>",
                        connector={"line": {"color": "rgba(120,120,120,0.4)"}},
                        increasing={"marker": {"color": "#4C78A8"}},
                        decreasing={"marker": {"color": "#59A14F"}},
                        totals={"marker": {"color": "#EDC948"}},
                    )
                )
                _wf_fig.update_layout(
                    title="Financial Risk Exposure Overview",
                    showlegend=False,
                    height=320,
                    margin={"l": 20, "r": 20, "t": 55, "b": 20},
                    yaxis_title="Amount (M EUR)",
                )
                st.plotly_chart(_wf_fig, use_container_width=True)

                st.markdown("**Covered / mitigated amount by approved MCR Project:**")
                _covered_mcr_rows = [
                    {
                        "MCR Project": _mcr,
                        "Covered / mitigated amount": float(_covered_by_mcr.get(_mcr, 0.0) or 0.0),
                    }
                    for _mcr in _approved_mitigation_mcrs
                ]
                _covered_mcr_total = float(sum(_row["Covered / mitigated amount"] for _row in _covered_mcr_rows))
                _covered_mcr_rows.append(
                    {
                        "MCR Project": "TOTAL",
                        "Covered / mitigated amount": _covered_mcr_total,
                    }
                )
                st.dataframe(
                    pd.DataFrame(_covered_mcr_rows),
                    hide_index=True,
                    use_container_width=True,
                    column_config={
                        "Covered / mitigated amount": st.column_config.NumberColumn(format="€ %,.2f"),
                    },
                )
                if _covered_by_other_mcr:
                    _other_total = float(sum(_covered_by_other_mcr.values()))
                    st.caption(
                        "Coverage mappings outside the approved MCR set: "
                        + ", ".join(f"{_mcr}: € {_amount:,.0f}" for _mcr, _amount in sorted(_covered_by_other_mcr.items()))
                        + f". Total outside approved set: € {_other_total:,.0f}."
                    )

                _top_risk_df = pd.DataFrame(_risk_detail_rows)
                _top_risk_df = _top_risk_df[_top_risk_df["Remaining risk (€)"] > 0].copy()
                if not _top_risk_df.empty:
                    _top_risk_df["Risk"] = _top_risk_df.apply(
                        lambda _r: f"{_r['Financial risk']} ({_r['Project']})",
                        axis=1,
                    )
                    _top_risk_df = _top_risk_df.sort_values("Remaining risk (€)", ascending=False).head(10)
                    _top_bar = px.bar(
                        _top_risk_df,
                        x="Remaining risk (€)",
                        y="Risk",
                        orientation="h",
                        title="Top Remaining Financial Risks",
                        text="Remaining risk (€)",
                        color="Project",
                    )
                    _top_bar.update_traces(texttemplate="€ %{x:,.0f}", textposition="outside", cliponaxis=False)
                    _top_bar.update_layout(
                        yaxis={"categoryorder": "total ascending"},
                        height=420,
                        margin={"l": 20, "r": 20, "t": 55, "b": 20},
                    )
                    st.plotly_chart(_top_bar, use_container_width=True)

                _risk_total_row = {
                    "Project": "TOTAL",
                    "Risks": _risk_total_count,
                    "Fully covered": int(_risk_df["Fully covered"].sum()),
                    "Partially covered": int(_risk_df["Partially covered"].sum()),
                    "Uncovered": int(_risk_df["Uncovered"].sum()),
                    "Total risk (€)": _risk_total_initial,
                    "Covered risk (€)": _risk_total_covered,
                    "Uncovered risk (€)": _risk_total_uncovered,
                    "Coverage (%)": _risk_total_coverage_pct,
                }
                _risk_df_view = pd.concat([_risk_df, pd.DataFrame([_risk_total_row])], ignore_index=True)
                st.dataframe(
                    _risk_df_view,
                    hide_index=True,
                    use_container_width=True,
                    column_config={
                        "Total risk (€)": st.column_config.NumberColumn(format="€ %,.2f"),
                        "Covered risk (€)": st.column_config.NumberColumn(format="€ %,.2f"),
                        "Uncovered risk (€)": st.column_config.NumberColumn(format="€ %,.2f"),
                        "Coverage (%)": st.column_config.NumberColumn(format="%.1f%%"),
                    },
                )



        st.markdown("---")
        with st.expander("📌 1.8 Task Deviation Pareto (Top 10 Over/Under)", expanded=False):
            st.caption(
                "Deviation is calculated per task as Forecast EAC (same logic as section 5.1, excluding residual financial risk) minus Total Plan. "
                "Charts show top overspending and top underspending tasks with Project MCR and Resource Group context."
            )

            _pareto_pmap = {p["name"]: p for p in projects}
            _pareto_proj_name = st.selectbox(
                "Project",
                list(_pareto_pmap.keys()),
                key="dash_pareto_project_sel",
            )
            _pareto_proj = _pareto_pmap[_pareto_proj_name]

            _p_tasks = db.get_plan_tasks(_pareto_proj["id"])
            if not _p_tasks:
                st.info("No budget plan tasks found for this project.")
            else:
                _p_vmap = db.get_plan_values_for_project(_pareto_proj["id"])
                _p_tvmap = db.get_plan_text_values_for_project(_pareto_proj["id"])
                _p_cols = db.get_plan_columns(_pareto_proj["id"])
                _p_actuals = db.get_actuals(_pareto_proj["id"])

                _p_mcr_col = _select_best_project_mcr_col(_p_cols, _p_tasks, _p_tvmap, _p_vmap)
                if not _p_mcr_col:
                    st.info("No Project MCR / Project No. column found for this project.")
                else:
                    try:
                        _ps = datetime.date.fromisoformat(_pareto_proj.get("start_date") or "")
                        _pe = datetime.date.fromisoformat(_pareto_proj.get("end_date") or "")
                    except Exception:
                        _ps = datetime.date.today().replace(day=1)
                        _pe = _ps

                    _p_months = []
                    _p_cur = _ps.replace(day=1)
                    while _p_cur <= _pe.replace(day=1):
                        _p_months.append(_p_cur.strftime("%Y-%m"))
                        if _p_cur.month == 12:
                            _p_cur = _p_cur.replace(year=_p_cur.year + 1, month=1)
                        else:
                            _p_cur = _p_cur.replace(month=_p_cur.month + 1)

                    _p_current_ym = datetime.date.today().strftime("%Y-%m")
                    _p_month_index = {m: i for i, m in enumerate(_p_months)}

                    _p_rows = []
                    for _t in _p_tasks:
                        _tid = int(_t["id"])
                        _mcr_val = str(_p_tvmap.get((_tid, _p_mcr_col), "") or "").strip()
                        if not _mcr_val:
                            _mcr_val = str(_p_vmap.get((_tid, _p_mcr_col), "") or "").strip()
                        _mcr_val = _canonical_project_mcr(_mcr_val) or "(blank)"
                        _p_rows.append(
                            {
                                "Project MCR #": _mcr_val,
                                "Task Name": str(_t.get("task_name") or ""),
                                "Resource group": str(_t.get("resource_group") or ""),
                                "__task_id": _tid,
                            }
                        )
                    _p_src_df = pd.DataFrame(_p_rows)

                    _p_task_mcr_lookup = {}
                    for _, _sr in _p_src_df.iterrows():
                        _tn = str(_sr.get("Task Name") or "").strip()
                        _mv = str(_sr.get("Project MCR #") or "").strip() or "(blank)"
                        if _tn and _tn not in _p_task_mcr_lookup:
                            _p_task_mcr_lookup[_tn] = _mv

                    import db_task_mappings
                    import db_forecast_overrides

                    _p_task_mappings = db_task_mappings.get_all_task_mappings(_pareto_proj["id"])
                    _p_map_exact = {
                        (m["actual_task_name"], m["actual_mcr"]): m["plan_task_name"]
                        for m in _p_task_mappings if m["actual_mcr"]
                    }
                    _p_map_catch = {
                        m["actual_task_name"]: m["plan_task_name"]
                        for m in _p_task_mappings if not m["actual_mcr"]
                    }

                    _p_task_plan_by_mcr_task_rg = {}
                    _p_task_plan_by_task_rg = {}
                    for _, _sr in _p_src_df.iterrows():
                        _tn = str(_sr.get("Task Name") or "").strip()
                        _mcr_plan = str(_sr.get("Project MCR #") or "").strip() or "(blank)"
                        _rg_plan = str(_sr.get("Resource group") or "").strip()
                        if _tn:
                            _p_task_plan_by_mcr_task_rg.setdefault((_mcr_plan, _tn.lower(), _rg_plan.lower()), _tn)
                            _p_task_plan_by_task_rg.setdefault((_tn.lower(), _rg_plan.lower()), _tn)

                    _p_mcrs_without_task_match = {"BM-00110021_004", "BM-00110021_005"}
                    _p_monthly_by_key = {}
                    _p_monthly_by_mcr = {}
                    for _a in _p_actuals:
                        _dt = pd.to_datetime(_a.get("date"), errors="coerce")
                        if pd.isna(_dt):
                            continue
                        _ym = _dt.strftime("%Y-%m")
                        if _ym not in _p_month_index or _ym >= _p_current_ym:
                            continue

                        _amt = float(_a.get("amount", 0.0) or 0.0)
                        _task_raw = str(_a.get("task_name") or "").strip()
                        _rg_raw = str(_a.get("resource_group") or "").strip()
                        _mcr_actual = _canonical_project_mcr(_a.get("project_no"))
                        _task_key = (
                            _p_map_exact.get((_task_raw, _mcr_actual))
                            or _p_task_plan_by_mcr_task_rg.get(((_mcr_actual or "(blank)"), _task_raw.lower(), _rg_raw.lower()))
                            or _p_map_catch.get(_task_raw)
                            or _p_task_plan_by_task_rg.get((_task_raw.lower(), _rg_raw.lower()))
                            or _task_raw
                            or "(unmapped task)"
                        )
                        _mcr_actual = _mcr_actual or _p_task_mcr_lookup.get(_task_key, "(blank)") or "(blank)"

                        if _mcr_actual in _p_mcrs_without_task_match:
                            _p_monthly_by_mcr.setdefault(_mcr_actual, {}).setdefault(_ym, 0.0)
                            _p_monthly_by_mcr[_mcr_actual][_ym] = _p_monthly_by_mcr[_mcr_actual][_ym] + _amt
                        else:
                            _k = (_mcr_actual, _task_key)
                            _p_monthly_by_key.setdefault(_k, {})[_ym] = _p_monthly_by_key.get(_k, {}).get(_ym, 0.0) + _amt

                    _p_override_map = {}
                    for _ov in db_forecast_overrides.get_all_forecast_overrides(_pareto_proj["id"]):
                        _ov_tid = _ov.get("task_id")
                        _ov_tid = None if not _ov_tid else int(_ov_tid)
                        _p_override_map[(_ov["mcr"], _ov_tid, _ov["month_year"])] = float(_ov.get("override_amount", 0.0) or 0.0)

                    def _p_mcr_month_total(_mcr, _m, _mdf, _task_agg, _non_expandable):
                        if _m < _p_current_ym:
                            if _non_expandable:
                                return float(_p_monthly_by_mcr.get(_mcr, {}).get(_m, 0.0) or 0.0)
                            _sum_val = 0.0
                            for _, _tr in _task_agg.iterrows():
                                _tn = str(_tr.get("Task Name") or "").strip() or "(unmapped task)"
                                _sum_val += float(_p_monthly_by_key.get((_mcr, _tn), {}).get(_m, 0.0) or 0.0)
                            return _sum_val

                        if (_mcr, None, _m) in _p_override_map:
                            return float(_p_override_map.get((_mcr, None, _m), 0.0) or 0.0)

                        _sum_val = 0.0
                        for _, _sr in _mdf.iterrows():
                            _tid = int(_sr.get("__task_id") or 0)
                            _base = float(_p_vmap.get((_tid, _m), 0.0) or 0.0)
                            _sum_val += float(_p_override_map.get((_mcr, _tid, _m), _base) or 0.0)
                        return _sum_val

                    _task_rows = []
                    _p_mcr_universe = sorted(
                        set(_p_src_df["Project MCR #"].astype(str).unique().tolist())
                        | set(_p_monthly_by_mcr.keys())
                        | {k[0] for k in _p_monthly_by_key.keys()}
                    )

                    for _mcr in _p_mcr_universe:
                        _mdf = _p_src_df[_p_src_df["Project MCR #"] == _mcr].copy()
                        if _mdf.empty:
                            continue
                        _task_agg = _mdf.groupby("Task Name", dropna=False, as_index=False).agg(
                            {
                                "Resource group": lambda s: ", ".join(sorted({str(v).strip() for v in s if str(v).strip()})),
                                "__task_id": "first",
                            }
                        ).sort_values("Task Name")

                        _has_mcr_level_override = any(
                            (_mcr, None, _m) in _p_override_map for _m in _p_months if _m >= _p_current_ym
                        )
                        _aggregate_mode = (_mcr in _p_mcrs_without_task_match) or _has_mcr_level_override

                        if _aggregate_mode:
                            _mcr_eac = 0.0
                            for _m in _p_months:
                                _mcr_eac += _p_mcr_month_total(_mcr, _m, _mdf, _task_agg, _mcr in _p_mcrs_without_task_match)

                            _mcr_plan = 0.0
                            for _, _sr in _mdf.iterrows():
                                _tid = int(_sr.get("__task_id") or 0)
                                for _m in _p_months:
                                    _mcr_plan += float(_p_vmap.get((_tid, _m), 0.0) or 0.0)

                            _task_rows.append(
                                {
                                    "Task": "(MCR-level aggregate)",
                                    "Project MCR #": _mcr,
                                    "Resource group": "(multiple)",
                                    "Plan (€)": _mcr_plan,
                                    "EAC (€)": _mcr_eac,
                                    "Deviation (€)": _mcr_eac - _mcr_plan,
                                }
                            )
                        else:
                            for _, _tr in _task_agg.iterrows():
                                _tn = str(_tr.get("Task Name") or "").strip() or "(unmapped task)"
                                _tid = int(_tr.get("__task_id") or 0)
                                _rg = str(_tr.get("Resource group") or "").strip() or "(blank)"

                                _task_plan = 0.0
                                _task_eac = 0.0
                                for _m in _p_months:
                                    _base = float(_p_vmap.get((_tid, _m), 0.0) or 0.0)
                                    _task_plan += _base
                                    if _m < _p_current_ym:
                                        _task_eac += float(_p_monthly_by_key.get((_mcr, _tn), {}).get(_m, 0.0) or 0.0)
                                    else:
                                        _task_eac += float(_p_override_map.get((_mcr, _tid, _m), _base) or 0.0)

                                _task_rows.append(
                                    {
                                        "Task": _tn,
                                        "Project MCR #": _mcr,
                                        "Resource group": _rg,
                                        "Plan (€)": _task_plan,
                                        "EAC (€)": _task_eac,
                                        "Deviation (€)": _task_eac - _task_plan,
                                    }
                                )

                    _pareto_df = pd.DataFrame(_task_rows)
                    if _pareto_df.empty:
                        st.info("No task-level rows available for Pareto analysis.")
                    else:
                        _over_df = _pareto_df[_pareto_df["Deviation (€)"] > 0].copy().sort_values("Deviation (€)", ascending=False).head(10)
                        _under_df = _pareto_df[_pareto_df["Deviation (€)"] < 0].copy()
                        _under_df["Savings (€)"] = -_under_df["Deviation (€)"]
                        _under_df = _under_df.sort_values("Savings (€)", ascending=False).head(10)

                        def _build_pareto(_df_in, _value_col, _title, _bar_color):
                            if _df_in.empty:
                                return None
                            _d = _df_in.reset_index(drop=True).copy()
                            _d["Rank"] = _d.index + 1
                            _d["Task Label"] = _d.apply(lambda r: f"{int(r['Rank'])}. {str(r['Task'])}", axis=1)
                            _fig = go.Figure()
                            _fig.add_trace(
                                go.Bar(
                                    x=_d["Task Label"],
                                    y=_d[_value_col],
                                    name="Deviation",
                                    marker_color=_bar_color,
                                    customdata=_d[["Project MCR #", "Resource group", "Task"]],
                                    hovertemplate=(
                                        "Task: %{customdata[2]}<br>"
                                        "Project MCR #: %{customdata[0]}<br>"
                                        "Resource group: %{customdata[1]}<br>"
                                        f"{_value_col}: € %{{y:,.0f}}<extra></extra>"
                                    ),
                                ),
                            )
                            _fig.update_layout(
                                title=_title,
                                height=480,
                                xaxis={"tickangle": -30},
                                legend={"orientation": "h", "y": 1.08},
                            )
                            _fig.update_yaxes(title_text="Amount (€)")
                            return _fig

                        _fig_over = _build_pareto(
                            _over_df,
                            "Deviation (€)",
                            "Top 10 Overspending Tasks (EAC - Plan)",
                            "#D62728",
                        )
                        _c1, _c2 = st.columns(2)
                        if _fig_over is None:
                            _c1.info("No overspending tasks found.")
                        else:
                            _c1.plotly_chart(_fig_over, use_container_width=True)

                        _fig_under = _build_pareto(
                            _under_df,
                            "Savings (€)",
                            "Top 10 Underspending Tasks (Plan - EAC)",
                            "#2E8B57",
                        )
                        if _fig_under is None:
                            _c2.info("No underspending tasks found.")
                        else:
                            _c2.plotly_chart(_fig_under, use_container_width=True)

                        st.markdown("**Top 10 Overspending Tasks (with context):**")
                        if _over_df.empty:
                            st.info("No overspending tasks found.")
                        else:
                            st.dataframe(
                                _over_df[["Task", "Project MCR #", "Resource group", "Plan (€)", "EAC (€)", "Deviation (€)"]],
                                hide_index=True,
                                use_container_width=True,
                                column_config={
                                    "Plan (€)": st.column_config.NumberColumn(format="€ %,.0f"),
                                    "EAC (€)": st.column_config.NumberColumn(format="€ %,.0f"),
                                    "Deviation (€)": st.column_config.NumberColumn(format="€ %,.0f"),
                                },
                            )

                        st.markdown("**Top 10 Underspending Tasks (with context):**")
                        if _under_df.empty:
                            st.info("No underspending tasks found.")
                        else:
                            st.dataframe(
                                _under_df[["Task", "Project MCR #", "Resource group", "Plan (€)", "EAC (€)", "Deviation (€)", "Savings (€)"]],
                                hide_index=True,
                                use_container_width=True,
                                column_config={
                                    "Plan (€)": st.column_config.NumberColumn(format="€ %,.0f"),
                                    "EAC (€)": st.column_config.NumberColumn(format="€ %,.0f"),
                                    "Deviation (€)": st.column_config.NumberColumn(format="€ %,.0f"),
                                    "Savings (€)": st.column_config.NumberColumn(format="€ %,.0f"),
                                },
                            )

        st.markdown("---")
        with st.expander("🏢 1.9 Plan vs. Actuals (monthly) by Organization", expanded=False):
            st.caption(
                "Pivot-style monthly comparison of Plan vs Actual grouped by Organisation. "
                "Top level shows Organisation totals; expand to see Project MCR # and Task details."
            )

            _org_pmap = {p["name"]: p for p in projects}
            if "_shared_project_name" not in st.session_state:
                st.session_state._shared_project_name = list(_org_pmap.keys())[0] if _org_pmap else None
            _org_proj_list = list(_org_pmap.keys())
            _org_proj_idx = _org_proj_list.index(st.session_state._shared_project_name) if st.session_state._shared_project_name in _org_proj_list else 0
            _new_org_sel = st.selectbox(
                "Project",
                _org_proj_list,
                index=_org_proj_idx,
                key="dash_org_plan_actual_project_sel",
            )
            if _new_org_sel != st.session_state._shared_project_name:
                st.session_state._shared_project_name = _new_org_sel
                st.rerun()
            _org_proj_name = st.session_state._shared_project_name
            _org_proj = _org_pmap[_org_proj_name]

            _org_tasks = db.get_plan_tasks(_org_proj["id"])
            _org_actuals = db.get_actuals(_org_proj["id"])
            if not _org_tasks and not _org_actuals:
                st.info("No plan or actual data found for this project.")
            else:
                _org_vmap = db.get_plan_values_for_project(_org_proj["id"])
                _org_tvmap = db.get_plan_text_values_for_project(_org_proj["id"])
                _org_cols = db.get_plan_columns(_org_proj["id"])
                _org_mcr_col = _select_best_project_mcr_col(_org_cols, _org_tasks, _org_tvmap, _org_vmap)

                def _org_norm_token(_v):
                    return str(_v or "").strip().lower().replace("_", " ")

                _org_col_key = None
                for _cm in _org_cols:
                    _k_norm = _org_norm_token(_cm.get("col_key"))
                    _l_norm = _org_norm_token(_cm.get("col_label"))
                    if (
                        "organisation" in _k_norm
                        or "organization" in _k_norm
                        or "organisation" in _l_norm
                        or "organization" in _l_norm
                    ):
                        _org_col_key = _cm.get("col_key")
                        break

                try:
                    _org_s = datetime.date.fromisoformat(_org_proj.get("start_date") or "")
                    _org_e = datetime.date.fromisoformat(_org_proj.get("end_date") or "")
                except Exception:
                    _org_s = datetime.date.today().replace(day=1)
                    _org_e = _org_s

                _org_months = []
                _org_cur = _org_s.replace(day=1)
                while _org_cur <= _org_e.replace(day=1):
                    _org_months.append(_org_cur.strftime("%Y-%m"))
                    if _org_cur.month == 12:
                        _org_cur = _org_cur.replace(year=_org_cur.year + 1, month=1)
                    else:
                        _org_cur = _org_cur.replace(month=_org_cur.month + 1)

                _org_current_ym = datetime.date.today().strftime("%Y-%m")

                import db_task_mappings
                import db_forecast_overrides

                # Calculate financial risks for this project
                _org_financial_risk_bundle = db.compute_project_financial_risk_monthly(_org_proj["id"], _org_months)
                _org_financial_risk_by_month = _org_financial_risk_bundle.get("monthly_totals", {})

                _org_task_mappings = db_task_mappings.get_all_task_mappings(_org_proj["id"])
                _org_map_exact = {
                    (m["actual_task_name"], m["actual_mcr"]): m["plan_task_name"]
                    for m in _org_task_mappings if m["actual_mcr"]
                }
                _org_map_catch = {
                    m["actual_task_name"]: m["plan_task_name"]
                    for m in _org_task_mappings if not m["actual_mcr"]
                }
                _xc_org_name = "XC"
                _xc_mcr_set = {"BM-00110021_004", "BM-00110021_005"}

                _task_to_org = {}
                _task_to_org_rg = {}
                _plan_by_key_month = {}
                _xc_plan_by_month = {m: 0.0 for m in _org_months}
                _task_ids_by_key = {}
                _task_ids_by_mcr = {}
                _plan_task_case_map = {}
                for _t in _org_tasks:
                    _tid = int(_t.get("id") or 0)
                    _tname = str(_t.get("task_name") or "").strip()
                    if not _tname:
                        continue
                    _plan_task_case_map.setdefault(_tname.lower(), _tname)

                    _mcr = ""
                    if _org_mcr_col:
                        _mcr = str(_org_tvmap.get((_tid, _org_mcr_col), "") or "").strip()
                        if not _mcr:
                            _mcr = str(_org_vmap.get((_tid, _org_mcr_col), "") or "").strip()
                    _mcr = _canonical_project_mcr(_mcr) or "(blank)"

                    _org_name = ""
                    if _org_col_key:
                        _org_name = str(_org_tvmap.get((_tid, _org_col_key), "") or "").strip()
                        if not _org_name:
                            _org_name = str(_org_vmap.get((_tid, _org_col_key), "") or "").strip()
                    _org_name = _org_name or "Unknown Org"
                    _rg_plan = str(_t.get("resource_group") or "").strip()

                    _task_to_org.setdefault((_mcr, _tname), _org_name)
                    _task_to_org.setdefault((None, _tname), _org_name)
                    _task_to_org_rg.setdefault((_mcr, _tname, _rg_plan), _org_name)
                    _task_to_org_rg.setdefault((None, _tname, _rg_plan), _org_name)

                    _key = (_org_name, _mcr, _tname)
                    _plan_by_key_month.setdefault(_key, {})
                    _task_ids_by_key.setdefault(_key, set()).add(_tid)
                    _task_ids_by_mcr.setdefault(_mcr, set()).add(_tid)

                    for _m in _org_months:
                        _amt = float(_org_vmap.get((_tid, _m), 0.0) or 0.0)
                        if _mcr in _xc_mcr_set:
                            _xc_plan_by_month[_m] = float(_xc_plan_by_month.get(_m, 0.0) or 0.0) + _amt
                        _plan_by_key_month[_key][_m] = _plan_by_key_month[_key].get(_m, 0.0) + _amt

                _actual_by_key_month = {}
                _xc_actual_by_month = {m: 0.0 for m in _org_months}
                for _a in _org_actuals:
                    _dt = pd.to_datetime(_a.get("date"), errors="coerce")
                    if pd.isna(_dt):
                        continue
                    _ym = _dt.strftime("%Y-%m")
                    if _ym not in _org_months:
                        continue

                    _amt = float(_a.get("amount", 0.0) or 0.0)
                    _task_raw = str(_a.get("task_name") or "").strip()
                    _rg_raw = str(_a.get("resource_group") or "").strip()
                    _mcr_raw = _canonical_project_mcr(_a.get("project_no")) or "(blank)"

                    # XC special case: actuals are only meaningful at aggregated MCR level
                    # and should be shown at Organisation level only.
                    if _mcr_raw in _xc_mcr_set:
                        _xc_actual_by_month[_ym] = float(_xc_actual_by_month.get(_ym, 0.0) or 0.0) + _amt
                        continue

                    _mapped_task = (
                        _org_map_exact.get((_task_raw, _mcr_raw))
                        or _org_map_catch.get(_task_raw)
                        or _task_raw
                        or "(unmapped task)"
                    )
                    _mapped_task = _plan_task_case_map.get(str(_mapped_task).strip().lower(), _mapped_task)
                    _org_name = (
                        _task_to_org_rg.get((_mcr_raw, _mapped_task, _rg_raw))
                        or _task_to_org_rg.get((None, _mapped_task, _rg_raw))
                        or _task_to_org.get((_mcr_raw, _mapped_task))
                        or _task_to_org.get((None, _mapped_task))
                        or "Unknown Org"
                    )
                    _key = (_org_name, _mcr_raw, _mapped_task)

                    _actual_by_key_month.setdefault(_key, {})
                    _actual_by_key_month[_key][_ym] = _actual_by_key_month[_key].get(_ym, 0.0) + _amt

                _all_overrides = db_forecast_overrides.get_all_forecast_overrides(_org_proj["id"])
                _mcr_has_task0 = {
                    str(_mcr)
                    for _mcr, _ids in _task_ids_by_mcr.items()
                    if 0 in _ids
                }
                _mcr_level_override = {}
                _task_override = {}
                for _ov in _all_overrides:
                    _ov_month = str(_ov.get("month_year") or "")
                    if _ov_month not in _org_months or _ov_month < _org_current_ym:
                        continue
                    _ov_mcr = _canonical_project_mcr(_ov.get("mcr")) or "(blank)"
                    _ov_amount = float(_ov.get("override_amount", 0.0) or 0.0)
                    _ov_task_id_raw = _ov.get("task_id")
                    if _ov_task_id_raw is None:
                        _ov_task_id = -1
                    else:
                        _ov_task_id = int(_ov_task_id_raw)
                    # Backward compatibility: historical MCR-level rows may be persisted as 0.
                    if _ov_task_id == 0 and _ov_mcr not in _mcr_has_task0:
                        _ov_task_id = -1

                    if _ov_task_id == -1:
                        _mcr_level_override[(_ov_mcr, _ov_month)] = _ov_amount
                    else:
                        _task_override[(_ov_mcr, _ov_task_id, _ov_month)] = _ov_amount

                _all_keys = sorted(set(_plan_by_key_month.keys()) | set(_actual_by_key_month.keys()))
                if not _all_keys:
                    st.info("No grouped monthly rows found for Organization view.")
                else:
                    _base_rows = []
                    for _org_name, _mcr, _task_name in _all_keys:
                        # MCR 004/005 are represented only by the synthetic XC aggregate row.
                        if _mcr in _xc_mcr_set:
                            continue
                        _row = {
                            "Organisation": _org_name or "Unknown Org",
                            "Project MCR #": _mcr or "(blank)",
                            "Task Name": _task_name or "(unmapped task)",
                        }
                        _plan_total = 0.0
                        _plan_ytd = 0.0
                        _actual_total = 0.0
                        for _m in _org_months:
                            _plan_val = float(_plan_by_key_month.get((_org_name, _mcr, _task_name), {}).get(_m, 0.0) or 0.0)
                            _actual_val = float(_actual_by_key_month.get((_org_name, _mcr, _task_name), {}).get(_m, 0.0) or 0.0)
                            _row[f"{_m} Plan (€)"] = _plan_val
                            _row[f"{_m} Actual (€)"] = _actual_val
                            _plan_total += _plan_val
                            _actual_total += _actual_val
                            if _m < _org_current_ym:
                                _plan_ytd += _plan_val

                        _eac_total = 0.0
                        for _m in _org_months:
                            if _m < _org_current_ym:
                                _eac_m = float(_actual_by_key_month.get((_org_name, _mcr, _task_name), {}).get(_m, 0.0) or 0.0)
                            else:
                                _future_val = 0.0
                                for _tid in _task_ids_by_key.get((_org_name, _mcr, _task_name), set()):
                                    _base = float(_org_vmap.get((_tid, _m), 0.0) or 0.0)
                                    _future_val += float(_task_override.get((_mcr, _tid, _m), _base) or 0.0)
                                _eac_m = _future_val

                            _row[f"{_m} Forecast EAC (€)"] = _eac_m
                            _eac_total += _eac_m

                        _row["Plan Total (€)"] = _plan_total
                        _row["Plan YTD (€)"] = _plan_ytd
                        _row["Actual Total (€)"] = _actual_total
                        _row["Forecast EAC (€)"] = _eac_total
                        _row["Delta YTD (€)"] = _actual_total - _plan_ytd
                        _row["Delta (Forecast EAC vs. Plan)"] = _eac_total - _plan_total
                        _base_rows.append(_row)

                    _base_df = pd.DataFrame(_base_rows)
                    _org_values = sorted(_base_df["Organisation"].astype(str).unique().tolist())
                    if (any(abs(float(v or 0.0)) > 0.0 for v in _xc_actual_by_month.values()) or any(abs(float(v or 0.0)) > 0.0 for v in _xc_plan_by_month.values())) and _xc_org_name not in _org_values:
                        _org_values.append(_xc_org_name)
                        _org_values = sorted(_org_values)

                    _xc_eac_by_month = {m: 0.0 for m in _org_months}
                    for _m in _org_months:
                        if _m < _org_current_ym:
                            _xc_eac_by_month[_m] = float(_xc_actual_by_month.get(_m, 0.0) or 0.0)
                        else:
                            _mcr_month_sum = 0.0
                            for _xc_mcr in _xc_mcr_set:
                                if (_xc_mcr, _m) in _mcr_level_override:
                                    _mcr_month_sum += float(_mcr_level_override.get((_xc_mcr, _m), 0.0) or 0.0)
                                else:
                                    for _tid in _task_ids_by_mcr.get(_xc_mcr, set()):
                                        _base = float(_org_vmap.get((_tid, _m), 0.0) or 0.0)
                                        _mcr_month_sum += float(_task_override.get((_xc_mcr, _tid, _m), _base) or 0.0)
                            _xc_eac_by_month[_m] = _mcr_month_sum

                    _filter_orgs = _org_values
                    _sel_orgs = st.multiselect(
                        "Filter Organisation",
                        _filter_orgs,
                        default=_filter_orgs,
                        key=f"dash_org_plan_actual_filter__{_org_proj['id']}",
                    )
                    _show_monthly_cols = st.toggle(
                        "Show monthly comparison columns",
                        value=True,
                        key=f"dash_org_plan_actual_show_months__{_org_proj['id']}",
                    )
                    _delta_basis = st.radio(
                        "Delta basis",
                        ["Act vs. Plan", "EAC vs. Plan"],
                        horizontal=True,
                        key=f"dash_org_plan_actual_delta_basis__{_org_proj['id']}",
                    )
                    _view_mode = st.radio(
                        "View mode",
                        ["Table + Charts", "Table only", "Charts only"],
                        horizontal=True,
                        key=f"dash_org_plan_actual_view_mode__{_org_proj['id']}",
                    )

                    _pivot_expand_key = f"dash_org_group_expanded__{_org_proj['id']}"
                    if _pivot_expand_key not in st.session_state:
                        st.session_state[_pivot_expand_key] = {}

                    _visible_orgs = [o for o in _org_values if o in set(_sel_orgs)] if _sel_orgs else []
                    if not _visible_orgs:
                        st.info("No rows for selected Organisation filter.")
                    else:
                        _out_rows = []
                        _parent_visual_rows = []
                        _value_cols = []
                        if _show_monthly_cols:
                            for _m in _org_months:
                                _value_cols.extend([f"{_m} Plan (€)", f"{_m} Actual (€)"])
                        _value_cols.extend(["Plan Total (€)", "Plan YTD (€)", "Actual Total (€)", "Forecast EAC (€)", "Delta YTD (€)", "Delta (Forecast EAC vs. Plan)"])

                        for _org_name in _visible_orgs:
                            _odf = _base_df[_base_df["Organisation"].astype(str) == str(_org_name)].copy()
                            _parent = {
                                "Organisation": _org_name,
                                "Project MCR #": "",
                                "Task Name": "",
                            }

                            if str(_org_name).strip().upper() == _xc_org_name:
                                for _m in _org_months:
                                    _plan_col = f"{_m} Plan (€)"
                                    _actual_col = f"{_m} Actual (€)"
                                    _plan_val = float(_xc_plan_by_month.get(_m, 0.0) or 0.0)
                                    _actual_val = float(_xc_actual_by_month.get(_m, 0.0) or 0.0)
                                    if _show_monthly_cols:
                                        _parent[_plan_col] = _plan_val
                                        _parent[_actual_col] = _actual_val

                                _plan_total_xc = float(sum(float(v or 0.0) for v in _xc_plan_by_month.values()))
                                _plan_ytd_xc = float(sum(float(_xc_plan_by_month.get(_m, 0.0) or 0.0) for _m in _org_months if _m < _org_current_ym))
                                _actual_total_xc = float(sum(float(v or 0.0) for v in _xc_actual_by_month.values()))
                                _eac_total_xc = float(sum(float(v or 0.0) for v in _xc_eac_by_month.values()))
                                _parent["Plan Total (€)"] = _plan_total_xc
                                _parent["Plan YTD (€)"] = _plan_ytd_xc
                                _parent["Actual Total (€)"] = _actual_total_xc
                                _parent["Forecast EAC (€)"] = _eac_total_xc
                                _parent["Delta YTD (€)"] = _actual_total_xc - _plan_ytd_xc
                                _parent["Delta (Forecast EAC vs. Plan)"] = _eac_total_xc - _plan_total_xc
                            else:
                                for _c in _value_cols:
                                    _parent[_c] = float(pd.to_numeric(_odf[_c], errors="coerce").fillna(0.0).sum()) if _c in _odf.columns else 0.0
                            _parent_visual_rows.append(dict(_parent))
                            _out_rows.append(_parent)

                            # XC is organization-level only (no drill down).
                            if str(_org_name).strip().upper() == _xc_org_name:
                                continue

                            if bool(st.session_state[_pivot_expand_key].get(_org_name, False)):
                                _odf = _odf.sort_values(["Project MCR #", "Task Name"]).reset_index(drop=True)
                                for _, _dr in _odf.iterrows():
                                    _child = {
                                        "Organisation": "",
                                        "Project MCR #": str(_dr.get("Project MCR #") or ""),
                                        "Task Name": str(_dr.get("Task Name") or "").strip(),
                                    }
                                    for _c in _value_cols:
                                        _child[_c] = float(_dr.get(_c, 0.0) or 0.0)
                                    _out_rows.append(_child)

                    _parent_visual_df = pd.DataFrame(_parent_visual_rows)
                    _delta_col_active = "Delta YTD (€)" if _delta_basis == "Act vs. Plan" else "Delta (Forecast EAC vs. Plan)"

                    if _view_mode != "Table only" and not _parent_visual_df.empty:
                        _k1, _k2, _k3, _k4 = st.columns(4)
                        _k1.metric("Total Plan", f"€ {float(pd.to_numeric(_parent_visual_df['Plan Total (€)'], errors='coerce').fillna(0.0).sum()):,.0f}")
                        _k2.metric("Total Actual", f"€ {float(pd.to_numeric(_parent_visual_df['Actual Total (€)'], errors='coerce').fillna(0.0).sum()):,.0f}")
                        _total_eac = float(pd.to_numeric(_parent_visual_df['Forecast EAC (€)'], errors='coerce').fillna(0.0).sum())
                        _total_financial_risk = sum(float(v or 0.0) for v in _org_financial_risk_by_month.values())
                        _total_eac_with_risk = _total_eac + _total_financial_risk
                        _k3.metric("Total EAC", f"€ {_total_eac_with_risk:,.0f}")
                        _k4.metric("Net Delta", f"€ {float(pd.to_numeric(_parent_visual_df[_delta_col_active], errors='coerce').fillna(0.0).sum()):,.0f}")

                        _rank_df = _parent_visual_df[["Organisation", "Plan Total (€)", "Plan YTD (€)", "Actual Total (€)", "Forecast EAC (€)", "Delta YTD (€)", "Delta (Forecast EAC vs. Plan)"]].copy()
                        _rank_df["Sign"] = _rank_df[_delta_col_active].apply(lambda v: "Overspending" if float(v or 0.0) > 0 else ("Saving" if float(v or 0.0) < 0 else "Neutral"))
                        _rank_df = _rank_df.sort_values(_delta_col_active, ascending=False)

                        _vc1, _vc2 = st.columns(2)
                        _rank_fig = px.bar(
                            _rank_df,
                            x=_delta_col_active,
                            y="Organisation",
                            orientation="h",
                            color="Sign",
                            color_discrete_map={"Overspending": "#b00020", "Saving": "#0b7a0b", "Neutral": "#7f7f7f"},
                            title=f"Organisation Ranking by {_delta_col_active}",
                            height=420,
                        )
                        _rank_fig.update_layout(yaxis={"categoryorder": "total ascending"})
                        _vc1.plotly_chart(_rank_fig, use_container_width=True)

                        _quad_df = _rank_df.copy()
                        _quad_df["Bubble Size"] = pd.to_numeric(_quad_df["Forecast EAC (€)"], errors="coerce").fillna(0.0).abs()
                        _quad_fig = px.scatter(
                            _quad_df,
                            x="Delta YTD (€)",
                            y="Delta (Forecast EAC vs. Plan)",
                            size="Bubble Size",
                            color="Organisation",
                            text="Organisation",
                            title="Risk Quadrant: Delta YTD vs Delta (Forecast EAC vs. Plan)",
                            height=420,
                        )
                        _x_vals = pd.to_numeric(_quad_df["Delta YTD (€)"], errors="coerce").fillna(0.0)
                        _y_vals = pd.to_numeric(_quad_df["Delta (Forecast EAC vs. Plan)"], errors="coerce").fillna(0.0)
                        _x_abs_max = float(max(abs(_x_vals.min()), abs(_x_vals.max()), 1.0))
                        _y_abs_max = float(max(abs(_y_vals.min()), abs(_y_vals.max()), 1.0))
                        _x_pad = _x_abs_max * 0.1
                        _y_pad = _y_abs_max * 0.1
                        _quad_fig.update_xaxes(range=[-_x_abs_max - _x_pad, _x_abs_max + _x_pad], zeroline=True, zerolinecolor="#666")
                        _quad_fig.update_yaxes(range=[-_y_abs_max - _y_pad, _y_abs_max + _y_pad], zeroline=True, zerolinecolor="#666")
                        _quad_fig.add_vline(x=0, line_dash="dash", line_color="#666")
                        _quad_fig.add_hline(y=0, line_dash="dash", line_color="#666")
                        _qx = _x_abs_max * 0.6
                        _qy = _y_abs_max * 0.6
                        _quad_fig.add_annotation(x=_qx, y=_qy, text="Q1 (+YTD, +EAC)<br>highest risk", showarrow=False, font={"size": 11, "color": "#8b0000"})
                        _quad_fig.add_annotation(x=-_qx, y=_qy, text="Q2 (-YTD, +EAC)<br>emerging future risk", showarrow=False, font={"size": 11, "color": "#8b5a00"})
                        _quad_fig.add_annotation(x=-_qx, y=-_qy, text="Q3 (-YTD, -EAC)<br>savings/opportunity", showarrow=False, font={"size": 11, "color": "#0b7a0b"})
                        _quad_fig.add_annotation(x=_qx, y=-_qy, text="Q4 (+YTD, -EAC)<br>recovery trajectory", showarrow=False, font={"size": 11, "color": "#0b4f8a"})
                        _quad_fig.update_traces(textposition="top center")
                        _vc2.plotly_chart(_quad_fig, use_container_width=True)

                        _trend_org = st.selectbox(
                            "Trend Organisation",
                            _visible_orgs,
                            key=f"dash_org_plan_actual_trend_sel__{_org_proj['id']}",
                        )
                        _trend_rows = []
                        for _m in _org_months:
                            if str(_trend_org).strip().upper() == _xc_org_name:
                                _pval = float(_xc_plan_by_month.get(_m, 0.0) or 0.0)
                                _aval = float(_xc_actual_by_month.get(_m, 0.0) or 0.0)
                                _eval = float(_xc_eac_by_month.get(_m, 0.0) or 0.0)
                            else:
                                _org_slice = _base_df[_base_df["Organisation"].astype(str) == str(_trend_org)]
                                _pval = float(pd.to_numeric(_org_slice.get(f"{_m} Plan (€)", pd.Series(dtype=float)), errors="coerce").fillna(0.0).sum())
                                _aval = float(pd.to_numeric(_org_slice.get(f"{_m} Actual (€)", pd.Series(dtype=float)), errors="coerce").fillna(0.0).sum())
                                _eval = float(pd.to_numeric(_org_slice.get(f"{_m} EAC (€)", pd.Series(dtype=float)), errors="coerce").fillna(0.0).sum())
                            _trend_rows.append({"Month": _m, "Plan (€)": _pval, "Actual (€)": _aval, "EAC (€)": _eval})

                        _trend_df = pd.DataFrame(_trend_rows)
                        if not _trend_df.empty:
                            _trend_df["Plan Cum (€)"] = pd.to_numeric(_trend_df["Plan (€)"], errors="coerce").fillna(0.0).cumsum()
                            _trend_df["Actual Cum (€)"] = pd.to_numeric(_trend_df["Actual (€)"], errors="coerce").fillna(0.0).cumsum()
                            _trend_df["EAC Cum (€)"] = pd.to_numeric(_trend_df["EAC (€)"], errors="coerce").fillna(0.0).cumsum()
                            
                            # Build trend chart with Actual Cum stopping at last actual month
                            _actual_vals = pd.to_numeric(_trend_df["Actual (€)"], errors="coerce").fillna(0.0)
                            _has_actual_mask = _actual_vals != 0
                            
                            # Find last month with actual data
                            _last_actual_idx = -1
                            if _has_actual_mask.any():
                                _last_actual_idx = len(_trend_df) - 1 - _has_actual_mask[::-1].argmax()
                            
                            # Build long format with filtering applied
                            _trend_long_rows = []
                            for _i, _row in _trend_df.iterrows():
                                _trend_long_rows.append({"Month": _row["Month"], "Series": "Plan Cum (€)", "Amount": _row["Plan Cum (€)"]})
                                _trend_long_rows.append({"Month": _row["Month"], "Series": "EAC Cum (€)", "Amount": _row["EAC Cum (€)"]})
                                # Only include Actual Cum up to last actual month
                                if _i <= _last_actual_idx:
                                    _trend_long_rows.append({"Month": _row["Month"], "Series": "Actual Cum (€)", "Amount": _row["Actual Cum (€)"]})
                            
                            _trend_long = pd.DataFrame(_trend_long_rows)
                            _trend_fig = px.line(
                                _trend_long,
                                x="Month",
                                y="Amount",
                                color="Series",
                                markers=True,
                                title=f"Cumulative Plan vs Actual vs EAC - {_trend_org}",
                                height=420,
                            )
                            st.plotly_chart(_trend_fig, use_container_width=True)

                    if _view_mode != "Charts only":
                        _g1, _g2, _g3, _g4 = st.columns([3, 1, 1, 3])
                        _pick_org = _g1.selectbox("Organisation", _visible_orgs, key=f"{_pivot_expand_key}__pick")
                        if _g2.button("Toggle", key=f"{_pivot_expand_key}__toggle"):
                            _emap = st.session_state[_pivot_expand_key]
                            _emap[_pick_org] = not bool(_emap.get(_pick_org, False))
                            st.session_state[_pivot_expand_key] = _emap
                            st.rerun()
                        if _g3.button("Expand All", key=f"{_pivot_expand_key}__expand_all"):
                            st.session_state[_pivot_expand_key] = {k: True for k in _visible_orgs}
                            st.rerun()
                        if _g4.button("Collapse All", key=f"{_pivot_expand_key}__collapse_all"):
                            st.session_state[_pivot_expand_key] = {}
                            st.rerun()

                    _out_df = pd.DataFrame(_out_rows)

                    _parent_rows = _out_df[_out_df["Organisation"].astype(str).str.strip() != ""].copy()
                    _total_row = {
                        "Organisation": "TOTAL",
                        "Project MCR #": "",
                        "Task Name": "",
                    }
                    for _c in _value_cols:
                        _total_row[_c] = float(pd.to_numeric(_parent_rows[_c], errors="coerce").fillna(0.0).sum()) if _c in _parent_rows.columns else 0.0
                    _out_df = pd.concat([_out_df, pd.DataFrame([_total_row])], ignore_index=True)

                    def _delta_color_ytd(_v):
                        try:
                            _fv = float(_v)
                        except Exception:
                            return ""
                        if _fv > 0:
                            return "color: #b00020; font-weight: 600"
                        if _fv < 0:
                            return "color: #0b7a0b; font-weight: 600"
                        return ""

                    def _delta_color_eac(_v):
                        try:
                            _fv = float(_v)
                        except Exception:
                            return ""
                        if _fv > 0:
                            return "color: #b00020; font-weight: 600"
                        if _fv < 0:
                            return "color: #0b7a0b; font-weight: 600"
                        return ""

                    _styled_out_df = (
                        _out_df.style
                        .format({c: "€ {:,.0f}" for c in _value_cols})
                        .map(_delta_color_ytd, subset=["Delta YTD (€)"])
                        .map(_delta_color_eac, subset=["Delta (Forecast EAC vs. Plan)"])
                    )

                    if _view_mode != "Charts only":
                        st.dataframe(
                            _styled_out_df,
                            hide_index=True,
                            use_container_width=True,
                        )

        st.markdown("---")
        with st.expander("🧩 1.10 Plan vs. Actuals (monthly) by Task", expanded=False):
            st.caption(
                "Pivot-style monthly comparison of Plan vs Actual grouped by Task (Task + Project MCR #). "
                "Top level shows Task totals for each MCR; expand to see Organisation details."
            )

            _task_pmap = {p["name"]: p for p in projects}
            if "_shared_project_name" not in st.session_state:
                st.session_state._shared_project_name = list(_task_pmap.keys())[0] if _task_pmap else None
            _task_proj_list = list(_task_pmap.keys())
            _task_proj_idx = _task_proj_list.index(st.session_state._shared_project_name) if st.session_state._shared_project_name in _task_proj_list else 0
            _new_task_sel = st.selectbox(
                "Project",
                _task_proj_list,
                index=_task_proj_idx,
                key="dash_task_plan_actual_project_sel",
            )
            if _new_task_sel != st.session_state._shared_project_name:
                st.session_state._shared_project_name = _new_task_sel
                st.rerun()
            _task_proj_name = st.session_state._shared_project_name
            _task_proj = _task_pmap[_task_proj_name]

            _task_tasks = db.get_plan_tasks(_task_proj["id"])
            _task_actuals = db.get_actuals(_task_proj["id"])
            if not _task_tasks and not _task_actuals:
                st.info("No plan or actual data found for this project.")
            else:
                _task_vmap = db.get_plan_values_for_project(_task_proj["id"])
                _task_tvmap = db.get_plan_text_values_for_project(_task_proj["id"])
                _task_cols = db.get_plan_columns(_task_proj["id"])
                _task_mcr_col = _select_best_project_mcr_col(_task_cols, _task_tasks, _task_tvmap, _task_vmap)

                def _task_norm_token(_v):
                    return str(_v or "").strip().lower().replace("_", " ")

                _task_org_col_key = None
                for _cm in _task_cols:
                    _k_norm = _task_norm_token(_cm.get("col_key"))
                    _l_norm = _task_norm_token(_cm.get("col_label"))
                    if (
                        "organisation" in _k_norm
                        or "organization" in _k_norm
                        or "organisation" in _l_norm
                        or "organization" in _l_norm
                    ):
                        _task_org_col_key = _cm.get("col_key")
                        break

                try:
                    _task_s = datetime.date.fromisoformat(_task_proj.get("start_date") or "")
                    _task_e = datetime.date.fromisoformat(_task_proj.get("end_date") or "")
                except Exception:
                    _task_s = datetime.date.today().replace(day=1)
                    _task_e = _task_s

                _task_months = []
                _task_cur = _task_s.replace(day=1)
                while _task_cur <= _task_e.replace(day=1):
                    _task_months.append(_task_cur.strftime("%Y-%m"))
                    if _task_cur.month == 12:
                        _task_cur = _task_cur.replace(year=_task_cur.year + 1, month=1)
                    else:
                        _task_cur = _task_cur.replace(month=_task_cur.month + 1)

                _task_current_ym = datetime.date.today().strftime("%Y-%m")

                import db_task_mappings
                import db_forecast_overrides

                # Calculate financial risks for this project
                _task_financial_risk_bundle = db.compute_project_financial_risk_monthly(_task_proj["id"], _task_months)
                _task_financial_risk_by_month = _task_financial_risk_bundle.get("monthly_totals", {})

                _task_task_mappings = db_task_mappings.get_all_task_mappings(_task_proj["id"])
                _task_map_exact = {
                    (m["actual_task_name"], m["actual_mcr"]): m["plan_task_name"]
                    for m in _task_task_mappings if m["actual_mcr"]
                }
                _task_map_catch = {
                    m["actual_task_name"]: m["plan_task_name"]
                    for m in _task_task_mappings if not m["actual_mcr"]
                }
                _task_xc_name = "XC - aggregation BM-00110021_004 & _005"
                _task_xc_mcr_set = {"BM-00110021_004", "BM-00110021_005"}

                _task_to_org = {}
                _task_to_org_rg = {}
                _task_rg_by_key = {}
                _task_plan_by_key_month = {}
                _task_xc_plan_by_month = {m: 0.0 for m in _task_months}
                _task_ids_by_key = {}
                _task_ids_by_mcr = {}
                _task_plan_case_map = {}
                for _t in _task_tasks:
                    _tid = int(_t.get("id") or 0)
                    _tname = str(_t.get("task_name") or "").strip()
                    if not _tname:
                        continue
                    _task_plan_case_map.setdefault(_tname.lower(), _tname)

                    _mcr = ""
                    if _task_mcr_col:
                        _mcr = str(_task_tvmap.get((_tid, _task_mcr_col), "") or "").strip()
                        if not _mcr:
                            _mcr = str(_task_vmap.get((_tid, _task_mcr_col), "") or "").strip()
                    _mcr = _canonical_project_mcr(_mcr) or "(blank)"

                    _org_name = ""
                    if _task_org_col_key:
                        _org_name = str(_task_tvmap.get((_tid, _task_org_col_key), "") or "").strip()
                        if not _org_name:
                            _org_name = str(_task_vmap.get((_tid, _task_org_col_key), "") or "").strip()
                    _org_name = _org_name or "Unknown Org"
                    _rg_plan = str(_t.get("resource_group") or "").strip()

                    _task_to_org.setdefault((_mcr, _tname), _org_name)
                    _task_to_org.setdefault((None, _tname), _org_name)
                    _task_to_org_rg.setdefault((_mcr, _tname, _rg_plan), _org_name)
                    _task_to_org_rg.setdefault((None, _tname, _rg_plan), _org_name)
                    _task_rg_by_key.setdefault((_tname, _mcr, _org_name), set()).add(_rg_plan)

                    _k = (_tname, _mcr, _org_name)
                    _task_plan_by_key_month.setdefault(_k, {})
                    _task_ids_by_key.setdefault(_k, set()).add(_tid)
                    _task_ids_by_mcr.setdefault(_mcr, set()).add(_tid)

                    for _m in _task_months:
                        _amt = float(_task_vmap.get((_tid, _m), 0.0) or 0.0)
                        if _mcr in _task_xc_mcr_set:
                            _task_xc_plan_by_month[_m] = float(_task_xc_plan_by_month.get(_m, 0.0) or 0.0) + _amt
                        _task_plan_by_key_month[_k][_m] = _task_plan_by_key_month[_k].get(_m, 0.0) + _amt

                _task_actual_by_key_month = {}
                _task_xc_actual_by_month = {m: 0.0 for m in _task_months}
                for _a in _task_actuals:
                    _dt = pd.to_datetime(_a.get("date"), errors="coerce")
                    if pd.isna(_dt):
                        continue
                    _ym = _dt.strftime("%Y-%m")
                    if _ym not in _task_months:
                        continue

                    _amt = float(_a.get("amount", 0.0) or 0.0)
                    _task_raw = str(_a.get("task_name") or "").strip()
                    _rg_raw = str(_a.get("resource_group") or "").strip()
                    _mcr_raw = _canonical_project_mcr(_a.get("project_no")) or "(blank)"

                    if _mcr_raw in _task_xc_mcr_set:
                        _task_xc_actual_by_month[_ym] = float(_task_xc_actual_by_month.get(_ym, 0.0) or 0.0) + _amt
                        continue

                    _mapped_task = (
                        _task_map_exact.get((_task_raw, _mcr_raw))
                        or _task_map_catch.get(_task_raw)
                        or _task_raw
                        or "(unmapped task)"
                    )
                    _mapped_task = _task_plan_case_map.get(str(_mapped_task).strip().lower(), _mapped_task)
                    _org_name = (
                        _task_to_org_rg.get((_mcr_raw, _mapped_task, _rg_raw))
                        or _task_to_org_rg.get((None, _mapped_task, _rg_raw))
                        or _task_to_org.get((_mcr_raw, _mapped_task))
                        or _task_to_org.get((None, _mapped_task))
                        or "Unknown Org"
                    )
                    _k = (_mapped_task, _mcr_raw, _org_name)
                    _task_actual_by_key_month.setdefault(_k, {})
                    _task_actual_by_key_month[_k][_ym] = _task_actual_by_key_month[_k].get(_ym, 0.0) + _amt

                _task_all_overrides = db_forecast_overrides.get_all_forecast_overrides(_task_proj["id"])
                _task_mcr_has_task0 = {
                    str(_mcr)
                    for _mcr, _ids in _task_ids_by_mcr.items()
                    if 0 in _ids
                }
                _task_mcr_level_override = {}
                _task_override = {}
                for _ov in _task_all_overrides:
                    _ov_month = str(_ov.get("month_year") or "")
                    if _ov_month not in _task_months or _ov_month < _task_current_ym:
                        continue
                    _ov_mcr = _canonical_project_mcr(_ov.get("mcr")) or "(blank)"
                    _ov_amount = float(_ov.get("override_amount", 0.0) or 0.0)
                    _ov_task_id_raw = _ov.get("task_id")
                    if _ov_task_id_raw is None:
                        _ov_task_id = -1
                    else:
                        _ov_task_id = int(_ov_task_id_raw)
                    if _ov_task_id == 0 and _ov_mcr not in _task_mcr_has_task0:
                        _ov_task_id = -1

                    if _ov_task_id == -1:
                        _task_mcr_level_override[(_ov_mcr, _ov_month)] = _ov_amount
                    else:
                        _task_override[(_ov_mcr, _ov_task_id, _ov_month)] = _ov_amount

                _task_all_keys = sorted(set(_task_plan_by_key_month.keys()) | set(_task_actual_by_key_month.keys()))
                if not _task_all_keys:
                    st.info("No grouped monthly rows found for Task view.")
                else:
                    _task_base_rows = []
                    for _tname, _mcr, _org_name in _task_all_keys:
                        # MCR 004/005 are represented only by the synthetic XC aggregate row.
                        if _mcr in _task_xc_mcr_set:
                            continue
                        _row = {
                            "Task": _tname or "(unmapped task)",
                            "Project MCR #": _mcr or "(blank)",
                            "Resource Group": ", ".join(sorted(_task_rg_by_key.get((_tname, _mcr, _org_name), {""}) - {""})) or "",
                            "Organisation": _org_name or "Unknown Org",
                        }
                        _plan_total = 0.0
                        _plan_ytd = 0.0
                        _actual_total = 0.0
                        for _m in _task_months:
                            _plan_val = float(_task_plan_by_key_month.get((_tname, _mcr, _org_name), {}).get(_m, 0.0) or 0.0)
                            _actual_val = float(_task_actual_by_key_month.get((_tname, _mcr, _org_name), {}).get(_m, 0.0) or 0.0)
                            _row[f"{_m} Plan (€)"] = _plan_val
                            _row[f"{_m} Actual (€)"] = _actual_val
                            _plan_total += _plan_val
                            _actual_total += _actual_val
                            if _m < _task_current_ym:
                                _plan_ytd += _plan_val

                        _eac_total = 0.0
                        for _m in _task_months:
                            if _m < _task_current_ym:
                                _eac_m = float(_task_actual_by_key_month.get((_tname, _mcr, _org_name), {}).get(_m, 0.0) or 0.0)
                            else:
                                _future_val = 0.0
                                for _tid in _task_ids_by_key.get((_tname, _mcr, _org_name), set()):
                                    _base = float(_task_vmap.get((_tid, _m), 0.0) or 0.0)
                                    _future_val += float(_task_override.get((_mcr, _tid, _m), _base) or 0.0)
                                _eac_m = _future_val
                            _row[f"{_m} Forecast EAC (€)"] = _eac_m
                            _eac_total += _eac_m

                        _row["Plan Total (€)"] = _plan_total
                        _row["Plan YTD (€)"] = _plan_ytd
                        _row["Actual Total (€)"] = _actual_total
                        _row["Forecast EAC (€)"] = _eac_total
                        _row["Delta YTD (€)"] = _actual_total - _plan_ytd
                        _row["Delta (Forecast EAC vs. Plan)"] = _eac_total - _plan_total
                        _task_base_rows.append(_row)

                    _task_base_df = pd.DataFrame(_task_base_rows)
                    _task_values = sorted(_task_base_df["Task"].astype(str).unique().tolist())
                    if (any(abs(float(v or 0.0)) > 0.0 for v in _task_xc_actual_by_month.values()) or any(abs(float(v or 0.0)) > 0.0 for v in _task_xc_plan_by_month.values())) and _task_xc_name not in _task_values:
                        _task_values.append(_task_xc_name)
                        _task_values = sorted(_task_values)

                    _task_xc_eac_by_month = {m: 0.0 for m in _task_months}
                    for _m in _task_months:
                        if _m < _task_current_ym:
                            _task_xc_eac_by_month[_m] = float(_task_xc_actual_by_month.get(_m, 0.0) or 0.0)
                        else:
                            _mcr_month_sum = 0.0
                            for _xc_mcr in _task_xc_mcr_set:
                                if (_xc_mcr, _m) in _task_mcr_level_override:
                                    _mcr_month_sum += float(_task_mcr_level_override.get((_xc_mcr, _m), 0.0) or 0.0)
                                else:
                                    for _tid in _task_ids_by_mcr.get(_xc_mcr, set()):
                                        _base = float(_task_vmap.get((_tid, _m), 0.0) or 0.0)
                                        _mcr_month_sum += float(_task_override.get((_xc_mcr, _tid, _m), _base) or 0.0)
                            _task_xc_eac_by_month[_m] = _mcr_month_sum

                    _task_parent_keys = sorted({(str(r["Task"]), str(r["Project MCR #"])) for _, r in _task_base_df.iterrows()})
                    _task_mcr_values = sorted({m for _, m in _task_parent_keys if m})
                    _task_xc_filter_token = "XC (BM-00110021_004/_005)"
                    _task_mcr_filter_options = list(_task_mcr_values)
                    if _task_xc_name in _task_values:
                        _task_mcr_filter_options.append(_task_xc_filter_token)

                    _sel_mcrs = st.multiselect(
                        "Filter MCR Project No.",
                        _task_mcr_filter_options,
                        default=_task_mcr_filter_options,
                        key=f"dash_task_plan_actual_mcr_filter__{_task_proj['id']}",
                    )

                    _task_keys_after_mcr = [k for k in _task_parent_keys if k[1] in set(_sel_mcrs)] if _sel_mcrs else []
                    if _task_xc_filter_token in set(_sel_mcrs):
                        _task_keys_after_mcr.append((_task_xc_name, ""))

                    _task_values_after_mcr = sorted({k[0] for k in _task_keys_after_mcr})
                    _sel_tasks = st.multiselect(
                        "Filter Task name",
                        _task_values_after_mcr,
                        default=_task_values_after_mcr,
                        key=f"dash_task_plan_actual_filter__{_task_proj['id']}",
                    )
                    _task_keys_after_task = [k for k in _task_keys_after_mcr if k[0] in set(_sel_tasks)] if _sel_tasks else []
                    _task_org_filter_token = "MCR-level aggregate"
                    _task_org_filter_options = set()
                    for _task_name_filter, _task_mcr_filter in _task_keys_after_task:
                        if str(_task_name_filter).strip() == _task_xc_name:
                            _task_org_filter_options.add(_task_org_filter_token)
                            continue
                        _org_slice = _task_base_df[
                            (_task_base_df["Task"].astype(str) == str(_task_name_filter))
                            & (_task_base_df["Project MCR #"].astype(str) == str(_task_mcr_filter))
                        ]
                        _task_org_filter_options.update({str(v).strip() for v in _org_slice["Organisation"].dropna().astype(str) if str(v).strip()})
                    _task_org_filter_options = sorted(_task_org_filter_options)
                    _sel_task_orgs = st.multiselect(
                        "Filter Organisation",
                        _task_org_filter_options,
                        default=_task_org_filter_options,
                        key=f"dash_task_plan_actual_org_filter__{_task_proj['id']}",
                    )
                    _show_monthly_cols = st.toggle(
                        "Show monthly comparison columns",
                        value=True,
                        key=f"dash_task_plan_actual_show_months__{_task_proj['id']}",
                    )
                    _delta_basis = st.radio(
                        "Delta basis",
                        ["Act vs. Plan", "EAC vs. Plan"],
                        horizontal=True,
                        key=f"dash_task_plan_actual_delta_basis__{_task_proj['id']}",
                    )
                    _view_mode = st.radio(
                        "View mode",
                        ["Table + Charts", "Table only", "Charts only"],
                        horizontal=True,
                        key=f"dash_task_plan_actual_view_mode__{_task_proj['id']}",
                    )

                    _task_expand_key = f"dash_task_group_expanded__{_task_proj['id']}"
                    if _task_expand_key not in st.session_state:
                        st.session_state[_task_expand_key] = {}

                    _sel_task_org_set = set(_sel_task_orgs)
                    _task_parent_keys_visible = []
                    for _task_name_filter, _task_mcr_filter in _task_keys_after_task:
                        if str(_task_name_filter).strip() == _task_xc_name:
                            if _task_org_filter_token in _sel_task_org_set:
                                _task_parent_keys_visible.append((_task_name_filter, _task_mcr_filter))
                            continue
                        _org_slice = _task_base_df[
                            (_task_base_df["Task"].astype(str) == str(_task_name_filter))
                            & (_task_base_df["Project MCR #"].astype(str) == str(_task_mcr_filter))
                        ]
                        _org_values_for_key = {str(v).strip() for v in _org_slice["Organisation"].dropna().astype(str) if str(v).strip()}
                        if _org_values_for_key & _sel_task_org_set:
                            _task_parent_keys_visible.append((_task_name_filter, _task_mcr_filter))

                    if not _task_parent_keys_visible:
                        st.info("No rows for selected Task / Organisation filters.")
                    else:
                        _out_rows = []
                        _parent_visual_rows = []
                        _value_cols = []
                        if _show_monthly_cols:
                            for _m in _task_months:
                                _value_cols.extend([f"{_m} Plan (€)", f"{_m} Actual (€)"])
                        _value_cols.extend(["Plan Total (€)", "Plan YTD (€)", "Actual Total (€)", "Forecast EAC (€)", "Delta YTD (€)", "Delta (Forecast EAC vs. Plan)"])

                        for _task_name, _task_mcr in _task_parent_keys_visible:
                            _odf = _task_base_df[
                                (_task_base_df["Task"].astype(str) == str(_task_name))
                                & (_task_base_df["Project MCR #"].astype(str) == str(_task_mcr))
                            ].copy()
                            if str(_task_name).strip() != _task_xc_name:
                                _odf = _odf[_odf["Organisation"].astype(str).isin(_sel_task_org_set)].copy()
                            _parent = {
                                "Task": _task_name,
                                "Project MCR #": _task_mcr,
                                "Resource Group": ", ".join(sorted({str(_dr2.get("Resource Group") or "").strip() for _, _dr2 in _odf.iterrows() if str(_dr2.get("Resource Group") or "").strip()})),
                                "Organisation": "",
                            }

                            if str(_task_name).strip() == _task_xc_name:
                                for _m in _task_months:
                                    _plan_col = f"{_m} Plan (€)"
                                    _actual_col = f"{_m} Actual (€)"
                                    _plan_val = float(_task_xc_plan_by_month.get(_m, 0.0) or 0.0)
                                    _actual_val = float(_task_xc_actual_by_month.get(_m, 0.0) or 0.0)
                                    if _show_monthly_cols:
                                        _parent[_plan_col] = _plan_val
                                        _parent[_actual_col] = _actual_val

                                _plan_total_xc = float(sum(float(v or 0.0) for v in _task_xc_plan_by_month.values()))
                                _plan_ytd_xc = float(sum(float(_task_xc_plan_by_month.get(_m, 0.0) or 0.0) for _m in _task_months if _m < _task_current_ym))
                                _actual_total_xc = float(sum(float(v or 0.0) for v in _task_xc_actual_by_month.values()))
                                _eac_total_xc = float(sum(float(v or 0.0) for v in _task_xc_eac_by_month.values()))
                                _parent["Plan Total (€)"] = _plan_total_xc
                                _parent["Plan YTD (€)"] = _plan_ytd_xc
                                _parent["Actual Total (€)"] = _actual_total_xc
                                _parent["Forecast EAC (€)"] = _eac_total_xc
                                _parent["Delta YTD (€)"] = _actual_total_xc - _plan_ytd_xc
                                _parent["Delta (Forecast EAC vs. Plan)"] = _eac_total_xc - _plan_total_xc
                            else:
                                for _c in _value_cols:
                                    _parent[_c] = float(pd.to_numeric(_odf[_c], errors="coerce").fillna(0.0).sum()) if _c in _odf.columns else 0.0

                            _parent_visual_rows.append(dict(_parent))
                            _out_rows.append(_parent)

                            if str(_task_name).strip() == _task_xc_name:
                                continue

                            _expand_id = f"{_task_name} || {_task_mcr}" if str(_task_mcr).strip() else str(_task_name)
                            if bool(st.session_state[_task_expand_key].get(_expand_id, False)):
                                _odf = _odf.sort_values(["Organisation"]).reset_index(drop=True)
                                for _, _dr in _odf.iterrows():
                                    _child = {
                                        "Task": "",
                                        "Project MCR #": str(_dr.get("Project MCR #") or ""),
                                        "Resource Group": str(_dr.get("Resource Group") or "").strip(),
                                        "Organisation": str(_dr.get("Organisation") or "").strip(),
                                    }
                                    for _c in _value_cols:
                                        _child[_c] = float(_dr.get(_c, 0.0) or 0.0)
                                    _out_rows.append(_child)

                        _parent_visual_df = pd.DataFrame(_parent_visual_rows)
                        _delta_col_active = "Delta YTD (€)" if _delta_basis == "Act vs. Plan" else "Delta (Forecast EAC vs. Plan)"

                        if _view_mode != "Table only" and not _parent_visual_df.empty:
                            _k1, _k2, _k3, _k4 = st.columns(4)
                            _k1.metric("Total Plan", f"€ {float(pd.to_numeric(_parent_visual_df['Plan Total (€)'], errors='coerce').fillna(0.0).sum()):,.0f}")
                            _k2.metric("Total Actual", f"€ {float(pd.to_numeric(_parent_visual_df['Actual Total (€)'], errors='coerce').fillna(0.0).sum()):,.0f}")
                            _total_eac_task = float(pd.to_numeric(_parent_visual_df['Forecast EAC (€)'], errors='coerce').fillna(0.0).sum())
                            _total_financial_risk_task = sum(float(v or 0.0) for v in _task_financial_risk_by_month.values())
                            _total_eac_with_risk_task = _total_eac_task + _total_financial_risk_task
                            _k3.metric("Total EAC", f"€ {_total_eac_with_risk_task:,.0f}")
                            _k4.metric("Net Delta", f"€ {float(pd.to_numeric(_parent_visual_df[_delta_col_active], errors='coerce').fillna(0.0).sum()):,.0f}")

                            _rank_df = _parent_visual_df[["Task", "Project MCR #", "Plan Total (€)", "Plan YTD (€)", "Actual Total (€)", "Forecast EAC (€)", "Delta YTD (€)", "Delta (Forecast EAC vs. Plan)"]].copy()
                            _rank_df["Task Key"] = _rank_df.apply(lambda r: f"{r['Task']} | {r['Project MCR #']}" if str(r.get("Project MCR #") or "").strip() else str(r.get("Task") or ""), axis=1)
                            _rank_df["Sign"] = _rank_df[_delta_col_active].apply(lambda v: "Overspending" if float(v or 0.0) > 0 else ("Saving" if float(v or 0.0) < 0 else "Neutral"))
                            _rank_df = _rank_df.sort_values(_delta_col_active, ascending=False)

                            _vc1, _vc2 = st.columns(2)
                            _rank_fig = px.bar(
                                _rank_df,
                                x=_delta_col_active,
                                y="Task Key",
                                orientation="h",
                                color="Sign",
                                color_discrete_map={"Overspending": "#b00020", "Saving": "#0b7a0b", "Neutral": "#7f7f7f"},
                                title=f"Task Ranking by {_delta_col_active}",
                                height=420,
                            )
                            _rank_fig.update_layout(yaxis={"categoryorder": "total ascending"})
                            _vc1.plotly_chart(_rank_fig, use_container_width=True)

                            _quad_df = _rank_df.copy()
                            _quad_df["Bubble Size"] = pd.to_numeric(_quad_df["Forecast EAC (€)"], errors="coerce").fillna(0.0).abs()
                            _quad_fig = px.scatter(
                                _quad_df,
                                x="Delta YTD (€)",
                                y="Delta (Forecast EAC vs. Plan)",
                                size="Bubble Size",
                                color="Task Key",
                                text="Task Key",
                                title="Risk Quadrant: Delta YTD vs Delta (Forecast EAC vs. Plan)",
                                height=420,
                            )
                            _x_vals = pd.to_numeric(_quad_df["Delta YTD (€)"], errors="coerce").fillna(0.0)
                            _y_vals = pd.to_numeric(_quad_df["Delta (Forecast EAC vs. Plan)"] , errors="coerce").fillna(0.0)
                            _x_abs_max = float(max(abs(_x_vals.min()), abs(_x_vals.max()), 1.0))
                            _y_abs_max = float(max(abs(_y_vals.min()), abs(_y_vals.max()), 1.0))
                            _x_pad = _x_abs_max * 0.1
                            _y_pad = _y_abs_max * 0.1
                            _quad_fig.update_xaxes(range=[-_x_abs_max - _x_pad, _x_abs_max + _x_pad], zeroline=True, zerolinecolor="#666")
                            _quad_fig.update_yaxes(range=[-_y_abs_max - _y_pad, _y_abs_max + _y_pad], zeroline=True, zerolinecolor="#666")
                            _quad_fig.add_vline(x=0, line_dash="dash", line_color="#666")
                            _quad_fig.add_hline(y=0, line_dash="dash", line_color="#666")
                            _qx = _x_abs_max * 0.6
                            _qy = _y_abs_max * 0.6
                            _quad_fig.add_annotation(x=_qx, y=_qy, text="Q1 (+YTD, +EAC)<br>highest risk", showarrow=False, font={"size": 11, "color": "#8b0000"})
                            _quad_fig.add_annotation(x=-_qx, y=_qy, text="Q2 (-YTD, +EAC)<br>emerging future risk", showarrow=False, font={"size": 11, "color": "#8b5a00"})
                            _quad_fig.add_annotation(x=-_qx, y=-_qy, text="Q3 (-YTD, -EAC)<br>savings/opportunity", showarrow=False, font={"size": 11, "color": "#0b7a0b"})
                            _quad_fig.add_annotation(x=_qx, y=-_qy, text="Q4 (+YTD, -EAC)<br>recovery trajectory", showarrow=False, font={"size": 11, "color": "#0b4f8a"})
                            _quad_fig.update_traces(textposition="top center")
                            _vc2.plotly_chart(_quad_fig, use_container_width=True)

                            _trend_task_key_options = _rank_df["Task Key"].dropna().astype(str).tolist()
                            _trend_task_key = st.selectbox(
                                "Trend Task",
                                _trend_task_key_options,
                                key=f"dash_task_plan_actual_trend_sel__{_task_proj['id']}",
                            )
                            _trend_match = _rank_df[_rank_df["Task Key"].astype(str) == str(_trend_task_key)]
                            _trend_task_name = str(_trend_match.iloc[0]["Task"]) if not _trend_match.empty else ""
                            _trend_task_mcr = str(_trend_match.iloc[0]["Project MCR #"]) if not _trend_match.empty else ""

                            _trend_rows = []
                            for _m in _task_months:
                                if str(_trend_task_name).strip() == _task_xc_name:
                                    _pval = float(_task_xc_plan_by_month.get(_m, 0.0) or 0.0)
                                    _aval = float(_task_xc_actual_by_month.get(_m, 0.0) or 0.0)
                                    _eval = float(_task_xc_eac_by_month.get(_m, 0.0) or 0.0)
                                else:
                                    _slice = _task_base_df[
                                        (_task_base_df["Task"].astype(str) == str(_trend_task_name))
                                        & (_task_base_df["Project MCR #"].astype(str) == str(_trend_task_mcr))
                                    ]
                                    _pval = float(pd.to_numeric(_slice.get(f"{_m} Plan (€)", pd.Series(dtype=float)), errors="coerce").fillna(0.0).sum())
                                    _aval = float(pd.to_numeric(_slice.get(f"{_m} Actual (€)", pd.Series(dtype=float)), errors="coerce").fillna(0.0).sum())
                                    _eval = float(pd.to_numeric(_slice.get(f"{_m} EAC (€)", pd.Series(dtype=float)), errors="coerce").fillna(0.0).sum())
                                _trend_rows.append({"Month": _m, "Plan (€)": _pval, "Actual (€)": _aval, "EAC (€)": _eval})

                            _trend_df = pd.DataFrame(_trend_rows)
                            if not _trend_df.empty:
                                _trend_df["Plan Cum (€)"] = pd.to_numeric(_trend_df["Plan (€)"], errors="coerce").fillna(0.0).cumsum()
                                _trend_df["Actual Cum (€)"] = pd.to_numeric(_trend_df["Actual (€)"], errors="coerce").fillna(0.0).cumsum()
                                _trend_df["EAC Cum (€)"] = pd.to_numeric(_trend_df["EAC (€)"], errors="coerce").fillna(0.0).cumsum()
                                _actual_vals = pd.to_numeric(_trend_df["Actual (€)"], errors="coerce").fillna(0.0)
                                _has_actual_mask = _actual_vals != 0
                                _last_actual_idx = -1
                                if _has_actual_mask.any():
                                    _last_actual_idx = len(_trend_df) - 1 - _has_actual_mask[::-1].argmax()

                                _trend_long_rows = []
                                for _i, _row in _trend_df.iterrows():
                                    _trend_long_rows.append({"Month": _row["Month"], "Series": "Plan Cum (€)", "Amount": _row["Plan Cum (€)"]})
                                    _trend_long_rows.append({"Month": _row["Month"], "Series": "EAC Cum (€)", "Amount": _row["EAC Cum (€)"]})
                                    if _i <= _last_actual_idx:
                                        _trend_long_rows.append({"Month": _row["Month"], "Series": "Actual Cum (€)", "Amount": _row["Actual Cum (€)"]})

                                _trend_long = pd.DataFrame(_trend_long_rows)
                                _trend_fig = px.line(
                                    _trend_long,
                                    x="Month",
                                    y="Amount",
                                    color="Series",
                                    markers=True,
                                    title=f"Cumulative Plan vs Actual vs EAC - {_trend_task_key}",
                                    height=420,
                                )
                                st.plotly_chart(_trend_fig, use_container_width=True)

                        if _view_mode != "Charts only":
                            _g1, _g2, _g3, _g4 = st.columns([3, 1, 1, 3])
                            _pick_task = _g1.selectbox(
                                "Task",
                                [f"{t} || {m}" if str(m).strip() else str(t) for t, m in _task_parent_keys_visible],
                                key=f"{_task_expand_key}__pick",
                            )
                            if _g2.button("Toggle", key=f"{_task_expand_key}__toggle"):
                                _emap = st.session_state[_task_expand_key]
                                _emap[_pick_task] = not bool(_emap.get(_pick_task, False))
                                st.session_state[_task_expand_key] = _emap
                                st.rerun()
                            if _g3.button("Expand All", key=f"{_task_expand_key}__expand_all"):
                                st.session_state[_task_expand_key] = {
                                    (f"{t} || {m}" if str(m).strip() else str(t)): True for t, m in _task_parent_keys_visible
                                }
                                st.rerun()
                            if _g4.button("Collapse All", key=f"{_task_expand_key}__collapse_all"):
                                st.session_state[_task_expand_key] = {}
                                st.rerun()

                        _out_df = pd.DataFrame(_out_rows)
                        _parent_rows = _out_df[_out_df["Task"].astype(str).str.strip() != ""].copy()
                        _total_row = {
                            "Task": "TOTAL",
                            "Project MCR #": "",
                            "Resource Group": "",
                            "Organisation": "",
                        }
                        for _c in _value_cols:
                            _total_row[_c] = float(pd.to_numeric(_parent_rows[_c], errors="coerce").fillna(0.0).sum()) if _c in _parent_rows.columns else 0.0
                        _out_df = pd.concat([_out_df, pd.DataFrame([_total_row])], ignore_index=True)

                        def _delta_color_ytd(_v):
                            try:
                                _fv = float(_v)
                            except Exception:
                                return ""
                            if _fv > 0:
                                return "color: #b00020; font-weight: 600"
                            if _fv < 0:
                                return "color: #0b7a0b; font-weight: 600"
                            return ""

                        def _delta_color_eac(_v):
                            try:
                                _fv = float(_v)
                            except Exception:
                                return ""
                            if _fv > 0:
                                return "color: #b00020; font-weight: 600"
                            if _fv < 0:
                                return "color: #0b7a0b; font-weight: 600"
                            return ""

                        _styled_out_df = (
                            _out_df.style
                            .format({c: "€ {:,.0f}" for c in _value_cols})
                            .map(_delta_color_ytd, subset=["Delta YTD (€)"])
                            .map(_delta_color_eac, subset=["Delta (Forecast EAC vs. Plan)"])
                        )

                        if _view_mode != "Charts only":
                            st.dataframe(
                                _styled_out_df,
                                hide_index=True,
                                use_container_width=True,
                            )

        st.markdown("---")
        with st.expander("📈 1.11 Projection (based on YTD Actuals)", expanded=False):
            st.caption(
                "Projection uses completed-month actuals only. The current month is ignored, zero-actual months are included, "
                "and flags are raised when projected completion differs from total plan by at least +/-10%."
            )

            if len(projects) != 1:
                st.info("Section 1.11 uses the global Dashboard project filter. Select exactly one project in the Dashboard filter to view task-level projections.")
                st.stop()
            _proj_projection = projects[0]

            _ctl1, _ctl2, _ctl3 = st.columns([2, 2, 1])
            _projection_method = _ctl1.radio(
                "Projection calculation method",
                ["Recommended hybrid", "Rolling average", "Linear trend"],
                horizontal=True,
                key=f"dash_projection_method__{_proj_projection['id']}",
            )
            _projection_view = _ctl2.radio(
                "View",
                ["All rows", "Flagged only"],
                horizontal=True,
                key=f"dash_projection_flag_view__{_proj_projection['id']}",
            )
            _projection_threshold_pct = float(_ctl3.number_input(
                "Flag threshold (%)",
                min_value=0.0,
                max_value=100.0,
                value=10.0,
                step=1.0,
                key=f"dash_projection_threshold__{_proj_projection['id']}",
            ))

            st.info(PROJECTION_LOGIC.get(_projection_method, PROJECTION_LOGIC["Recommended hybrid"]))

            _proj_tasks = db.get_plan_tasks(_proj_projection["id"])
            _proj_actuals = db.get_actuals(_proj_projection["id"])
            if not _proj_tasks and not _proj_actuals:
                st.info("No plan or actual data found for this project.")
            else:
                _proj_months = _project_month_sequence(_proj_projection)
                _proj_current_ym = datetime.date.today().strftime("%Y-%m")
                _proj_completed_months = [m for m in _proj_months if m < _proj_current_ym]
                _proj_future_months = [m for m in _proj_months if m >= _proj_current_ym]

                if not _proj_completed_months:
                    st.info("Projection needs at least one completed project month before the current month.")
                else:
                    import db_task_mappings

                    _proj_vmap = db.get_plan_values_for_project(_proj_projection["id"])
                    _proj_tvmap = db.get_plan_text_values_for_project(_proj_projection["id"])
                    _proj_cols = db.get_plan_columns(_proj_projection["id"])
                    _proj_mcr_col = _select_best_project_mcr_col(_proj_cols, _proj_tasks, _proj_tvmap, _proj_vmap)
                    _proj_org_col_key = None
                    for _cm in _proj_cols:
                        _k_norm = _norm_key_tokens(_cm.get("col_key"))
                        _l_norm = _norm_key_tokens(_cm.get("col_label"))
                        if (
                            "organisation" in _k_norm
                            or "organization" in _k_norm
                            or "organisation" in _l_norm
                            or "organization" in _l_norm
                        ):
                            _proj_org_col_key = _cm.get("col_key")
                            break
                    _proj_mcr_aggregate_set = {"BM-00110021_004", "BM-00110021_005"}

                    _proj_task_mappings = db_task_mappings.get_all_task_mappings(_proj_projection["id"])
                    _proj_map_exact = {
                        (m["actual_task_name"], m["actual_mcr"]): m["plan_task_name"]
                        for m in _proj_task_mappings if m["actual_mcr"]
                    }
                    _proj_map_catch = {
                        m["actual_task_name"]: m["plan_task_name"]
                        for m in _proj_task_mappings if not m["actual_mcr"]
                    }

                    _proj_plan_by_key_month = {}
                    _proj_plan_by_mcr_month = {}
                    _proj_rg_by_key = {}
                    _proj_org_by_key = {}
                    _proj_org_by_mcr = {}
                    _proj_task_mcr_lookup = {}
                    _proj_task_case_map = {}
                    _proj_task_by_mcr_task_rg = {}
                    _proj_task_by_task_rg = {}

                    for _t in _proj_tasks:
                        _tid = int(_t.get("id") or 0)
                        _tname = str(_t.get("task_name") or "").strip()
                        if not _tname:
                            continue
                        _rg = str(_t.get("resource_group") or "").strip() or "(blank)"
                        _org = ""
                        if _proj_org_col_key:
                            _org = str(_proj_tvmap.get((_tid, _proj_org_col_key), "") or "").strip()
                            if not _org:
                                _org = str(_proj_vmap.get((_tid, _proj_org_col_key), "") or "").strip()
                        _org = _org or "Unknown Org"
                        _mcr = ""
                        if _proj_mcr_col:
                            _mcr = str(_proj_tvmap.get((_tid, _proj_mcr_col), "") or "").strip()
                            if not _mcr:
                                _mcr = str(_proj_vmap.get((_tid, _proj_mcr_col), "") or "").strip()
                        _mcr = _canonical_project_mcr(_mcr) or "(blank)"
                        _key = (_mcr, _tname)
                        _proj_task_case_map.setdefault(_tname.lower(), _tname)
                        _proj_task_mcr_lookup.setdefault(_tname, _mcr)
                        _proj_task_by_mcr_task_rg.setdefault((_mcr, _tname.lower(), _rg.lower()), _tname)
                        _proj_task_by_task_rg.setdefault((_tname.lower(), _rg.lower()), _tname)
                        _proj_rg_by_key.setdefault(_key, set()).add(_rg)
                        _proj_org_by_key.setdefault(_key, set()).add(_org)
                        _proj_org_by_mcr.setdefault(_mcr, set()).add(_org)
                        _proj_plan_by_key_month.setdefault(_key, {m: 0.0 for m in _proj_months})
                        _proj_plan_by_mcr_month.setdefault(_mcr, {m: 0.0 for m in _proj_months})
                        for _m in _proj_months:
                            _plan_amt = float(_proj_vmap.get((_tid, _m), 0.0) or 0.0)
                            _proj_plan_by_key_month[_key][_m] = _proj_plan_by_key_month[_key].get(_m, 0.0) + _plan_amt
                            _proj_plan_by_mcr_month[_mcr][_m] = _proj_plan_by_mcr_month[_mcr].get(_m, 0.0) + _plan_amt

                    _proj_actual_by_key_month = {}
                    _proj_actual_by_mcr_month = {}
                    for _a in _proj_actuals:
                        _dt = pd.to_datetime(_a.get("date"), errors="coerce")
                        if pd.isna(_dt):
                            continue
                        _ym = _dt.strftime("%Y-%m")
                        if _ym not in _proj_completed_months:
                            continue

                        _amt = float(_a.get("amount", 0.0) or 0.0)
                        _raw_task = str(_a.get("task_name") or "").strip()
                        _raw_rg = str(_a.get("resource_group") or "").strip() or "(blank)"
                        _actual_mcr = _canonical_project_mcr(_a.get("project_no"))
                        _mapped_task = (
                            _proj_map_exact.get((_raw_task, _actual_mcr))
                            or _proj_task_by_mcr_task_rg.get((_actual_mcr or "(blank)", _raw_task.lower(), _raw_rg.lower()))
                            or _proj_map_catch.get(_raw_task)
                            or _proj_task_by_task_rg.get((_raw_task.lower(), _raw_rg.lower()))
                            or _raw_task
                            or "(unmapped task)"
                        )
                        _mapped_task = _proj_task_case_map.get(str(_mapped_task).strip().lower(), _mapped_task)
                        _actual_mcr = _actual_mcr or _proj_task_mcr_lookup.get(_mapped_task, "(blank)") or "(blank)"

                        if _actual_mcr in _proj_mcr_aggregate_set:
                            _proj_actual_by_mcr_month.setdefault(_actual_mcr, {m: 0.0 for m in _proj_completed_months})
                            _proj_actual_by_mcr_month[_actual_mcr][_ym] = _proj_actual_by_mcr_month[_actual_mcr].get(_ym, 0.0) + _amt
                        else:
                            _key = (_actual_mcr, _mapped_task)
                            _proj_actual_by_key_month.setdefault(_key, {m: 0.0 for m in _proj_completed_months})
                            _proj_actual_by_key_month[_key][_ym] = _proj_actual_by_key_month[_key].get(_ym, 0.0) + _amt
                            _proj_rg_by_key.setdefault(_key, set()).add(_raw_rg)

                    def _projection_row(_task_name, _mcr, _granularity, _resource_group, _organisation, _org_filter_values, _plan_by_month, _actual_by_month):
                        _history = [float(_actual_by_month.get(m, 0.0) or 0.0) for m in _proj_completed_months]
                        _plan_total = sum(float(_plan_by_month.get(m, 0.0) or 0.0) for m in _proj_months)
                        _plan_ytd = sum(float(_plan_by_month.get(m, 0.0) or 0.0) for m in _proj_completed_months)
                        _future_plan = sum(float(_plan_by_month.get(m, 0.0) or 0.0) for m in _proj_future_months)
                        _actual_ytd = sum(_history)

                        _rolling_total = _actual_ytd + sum(_projection_future_values(_history, len(_proj_future_months), "Rolling average"))
                        _linear_total = _actual_ytd + sum(_projection_future_values(_history, len(_proj_future_months), "Linear trend"))
                        _recommended_total = _actual_ytd + sum(_projection_future_values(_history, len(_proj_future_months), "Recommended hybrid"))
                        _selected_total = {
                            "Rolling average": _rolling_total,
                            "Linear trend": _linear_total,
                            "Recommended hybrid": _recommended_total,
                        }.get(_projection_method, _recommended_total)
                        _deviation = _selected_total - _plan_total
                        _deviation_pct = (_deviation / _plan_total * 100.0) if abs(_plan_total) > 0.000001 else None
                        _is_flagged = bool(_deviation_pct is not None and abs(_deviation_pct) >= _projection_threshold_pct)
                        _flag_reason = "Projected over plan" if _deviation > 0 and _is_flagged else ("Projected under plan" if _deviation < 0 and _is_flagged else "")

                        return {
                            "Flag": "YES" if _is_flagged else "",
                            "Flag reason": _flag_reason,
                            "Granularity": _granularity,
                            "Project MCR #": _mcr,
                            "Task": _task_name,
                            "Organisation": _organisation,
                            "Resource group": _resource_group,
                            "Plan Total (€)": _plan_total,
                            "Plan YTD (€)": _plan_ytd,
                            "Future Plan (€)": _future_plan,
                            "Actuals YTD (€)": _actual_ytd,
                            "Selected Projection (€)": _selected_total,
                            "Projected Remaining (€)": max(0.0, _selected_total - _actual_ytd),
                            "Projected Deviation (€)": _deviation,
                            "Projected Deviation (%)": _deviation_pct,
                            "Recommended Projection (€)": _recommended_total,
                            "Rolling Projection (€)": _rolling_total,
                            "Linear Projection (€)": _linear_total,
                            "Method used": _projection_method,
                            "Trend signal": _projection_trend_signal(_history),
                            "Confidence": _projection_confidence(_history),
                            "Calculation logic": PROJECTION_LOGIC.get(_projection_method, ""),
                            "__org_filter_values": set(_org_filter_values or []),
                            "__key": f"{_granularity}||{_mcr}||{_task_name}",
                        }

                    _proj_rows = []
                    _special_mcrs = sorted(
                        set(_proj_mcr_aggregate_set)
                        & (set(_proj_plan_by_mcr_month.keys()) | set(_proj_actual_by_mcr_month.keys()))
                    )
                    for _mcr in _special_mcrs:
                        _mcr_org_values = sorted({str(v).strip() for v in _proj_org_by_mcr.get(_mcr, set()) if str(v).strip()})
                        _proj_rows.append(_projection_row(
                            "(MCR-level aggregate)",
                            _mcr,
                            "MCR",
                            "(multiple)",
                            ", ".join(_mcr_org_values) if _mcr_org_values else "Unknown Org",
                            _mcr_org_values or ["Unknown Org"],
                            _proj_plan_by_mcr_month.get(_mcr, {m: 0.0 for m in _proj_months}),
                            _proj_actual_by_mcr_month.get(_mcr, {m: 0.0 for m in _proj_completed_months}),
                        ))

                    _all_task_keys = sorted(set(_proj_plan_by_key_month.keys()) | set(_proj_actual_by_key_month.keys()))
                    for _key in _all_task_keys:
                        _mcr, _task_name = _key
                        if _mcr in _proj_mcr_aggregate_set:
                            continue
                        _resource_groups = sorted({str(v).strip() for v in _proj_rg_by_key.get(_key, set()) if str(v).strip()})
                        _organisations = sorted({str(v).strip() for v in _proj_org_by_key.get(_key, set()) if str(v).strip()})
                        _proj_rows.append(_projection_row(
                            _task_name or "(unmapped task)",
                            _mcr or "(blank)",
                            "Task",
                            ", ".join(_resource_groups) if _resource_groups else "(blank)",
                            ", ".join(_organisations) if _organisations else "Unknown Org",
                            _organisations or ["Unknown Org"],
                            _proj_plan_by_key_month.get(_key, {m: 0.0 for m in _proj_months}),
                            _proj_actual_by_key_month.get(_key, {m: 0.0 for m in _proj_completed_months}),
                        ))

                    _proj_df = pd.DataFrame(_proj_rows)
                    if _proj_df.empty:
                        st.info("No projection rows could be built from the available plan and actuals data.")
                    else:
                        _proj_df = _proj_df.sort_values("Projected Deviation (€)", ascending=False).reset_index(drop=True)
                        _projection_mcr_options = sorted(_proj_df["Project MCR #"].dropna().astype(str).unique().tolist())
                        _selected_projection_mcrs = st.multiselect(
                            "Filter MCR Project No.",
                            _projection_mcr_options,
                            default=_projection_mcr_options,
                            key=f"dash_projection_mcr_filter__{_proj_projection['id']}",
                        )

                        _filtered_proj_df = _proj_df[_proj_df["Project MCR #"].astype(str).isin(set(_selected_projection_mcrs))].copy() if _selected_projection_mcrs else _proj_df.iloc[0:0].copy()

                        _projection_org_options = sorted({
                            str(_org).strip()
                            for _org_values in _filtered_proj_df.get("__org_filter_values", pd.Series(dtype=object))
                            for _org in (_org_values if isinstance(_org_values, (set, list, tuple)) else {str(_org_values or "Unknown Org")})
                            if str(_org).strip()
                        })
                        _selected_projection_orgs = st.multiselect(
                            "Filter Organisation",
                            _projection_org_options,
                            default=_projection_org_options,
                            key=f"dash_projection_org_filter__{_proj_projection['id']}",
                        )
                        if _selected_projection_orgs:
                            _selected_projection_org_set = set(_selected_projection_orgs)
                            _filtered_proj_df = _filtered_proj_df[
                                _filtered_proj_df["__org_filter_values"].apply(lambda vals: bool(set(vals or []) & _selected_projection_org_set))
                            ].copy()
                        else:
                            _filtered_proj_df = _filtered_proj_df.iloc[0:0].copy()

                        _visible_proj_df = _filtered_proj_df.copy()
                        if _projection_view == "Flagged only":
                            _visible_proj_df = _visible_proj_df[_visible_proj_df["Flag"].astype(str) == "YES"].copy()

                        _k1, _k2, _k3, _k4, _k5 = st.columns(5)
                        _k1.metric("Total Plan", f"€ {float(pd.to_numeric(_filtered_proj_df['Plan Total (€)'], errors='coerce').fillna(0.0).sum()):,.0f}")
                        _k2.metric("Actuals YTD", f"€ {float(pd.to_numeric(_filtered_proj_df['Actuals YTD (€)'], errors='coerce').fillna(0.0).sum()):,.0f}")
                        _k3.metric("Projection", f"€ {float(pd.to_numeric(_filtered_proj_df['Selected Projection (€)'], errors='coerce').fillna(0.0).sum()):,.0f}")
                        _k4.metric("Projected deviation", f"€ {float(pd.to_numeric(_filtered_proj_df['Projected Deviation (€)'], errors='coerce').fillna(0.0).sum()):,.0f}")
                        _k5.metric("Flagged rows", f"{int((_filtered_proj_df['Flag'].astype(str) == 'YES').sum())}")

                        if _visible_proj_df.empty:
                            st.info("No rows match the current Projection filters.")
                        else:
                            _chart_df = _visible_proj_df.copy()
                            _chart_df["Row label"] = _chart_df.apply(
                                lambda r: f"{r['Project MCR #']} | {r['Task']}" if str(r.get("Project MCR #") or "").strip() else str(r.get("Task") or ""),
                                axis=1,
                            )
                            _chart_df["Direction"] = _chart_df["Projected Deviation (€)"].apply(
                                lambda v: "Over plan" if float(v or 0.0) > 0 else ("Under plan" if float(v or 0.0) < 0 else "On plan")
                            )
                            _rank_df = _chart_df.reindex(_chart_df["Projected Deviation (€)"].abs().sort_values(ascending=False).index).head(15)
                            if not _rank_df.empty:
                                _projection_fig = px.bar(
                                    _rank_df.sort_values("Projected Deviation (€)"),
                                    x="Projected Deviation (€)",
                                    y="Row label",
                                    orientation="h",
                                    color="Direction",
                                    color_discrete_map={"Over plan": "#b00020", "Under plan": "#0b7a0b", "On plan": "#7f7f7f"},
                                    title="Largest projected deviations vs plan",
                                    height=480,
                                )
                                _projection_fig.add_vline(x=0, line_dash="dash", line_color="#666")
                                st.plotly_chart(_projection_fig, use_container_width=True)

                            _trend_options = _chart_df["Row label"].astype(str).tolist()
                            _trend_label = st.selectbox(
                                "Trend row",
                                _trend_options,
                                key=f"dash_projection_trend_row__{_proj_projection['id']}",
                            )
                            _trend_match = _chart_df[_chart_df["Row label"].astype(str) == str(_trend_label)]
                            if not _trend_match.empty:
                                _trend_row = _trend_match.iloc[0]
                                _trend_mcr = str(_trend_row.get("Project MCR #") or "")
                                _trend_task = str(_trend_row.get("Task") or "")
                                _trend_granularity = str(_trend_row.get("Granularity") or "")
                                if _trend_granularity == "MCR":
                                    _trend_plan_by_month = _proj_plan_by_mcr_month.get(_trend_mcr, {})
                                    _trend_actual_by_month = _proj_actual_by_mcr_month.get(_trend_mcr, {})
                                else:
                                    _trend_key = (_trend_mcr, _trend_task)
                                    _trend_plan_by_month = _proj_plan_by_key_month.get(_trend_key, {})
                                    _trend_actual_by_month = _proj_actual_by_key_month.get(_trend_key, {})

                                _trend_history = [float(_trend_actual_by_month.get(m, 0.0) or 0.0) for m in _proj_completed_months]
                                _trend_future = _projection_future_values(_trend_history, len(_proj_future_months), _projection_method)
                                _trend_future_by_month = dict(zip(_proj_future_months, _trend_future))
                                _trend_long_rows = []
                                for _m in _proj_months:
                                    _trend_long_rows.append({
                                        "Month": _m,
                                        "Series": "Plan (€)",
                                        "Amount": float(_trend_plan_by_month.get(_m, 0.0) or 0.0),
                                    })
                                    if _m in _proj_completed_months:
                                        _trend_long_rows.append({
                                            "Month": _m,
                                            "Series": "Actuals YTD (€)",
                                            "Amount": float(_trend_actual_by_month.get(_m, 0.0) or 0.0),
                                        })
                                    else:
                                        _trend_long_rows.append({
                                            "Month": _m,
                                            "Series": "Projected (€)",
                                            "Amount": float(_trend_future_by_month.get(_m, 0.0) or 0.0),
                                        })
                                _trend_long = pd.DataFrame(_trend_long_rows)
                                _trend_fig = px.line(
                                    _trend_long,
                                    x="Month",
                                    y="Amount",
                                    color="Series",
                                    markers=True,
                                    title=f"Monthly plan vs actual/projection - {_trend_label}",
                                    height=420,
                                )
                                _trend_fig.update_traces(connectgaps=False)
                                _trend_fig.update_xaxes(
                                    type="category",
                                    categoryorder="array",
                                    categoryarray=_proj_months,
                                    tickmode="array",
                                    tickvals=_proj_months,
                                    tickangle=-45,
                                )
                                st.plotly_chart(_trend_fig, use_container_width=True)

                            _display_cols = [
                                "Flag", "Flag reason", "Granularity", "Project MCR #", "Task", "Organisation", "Resource group",
                                "Plan Total (€)", "Plan YTD (€)", "Future Plan (€)", "Actuals YTD (€)",
                                "Selected Projection (€)", "Projected Remaining (€)", "Projected Deviation (€)", "Projected Deviation (%)",
                                "Recommended Projection (€)", "Rolling Projection (€)", "Linear Projection (€)",
                                "Method used", "Trend signal", "Confidence", "Calculation logic",
                            ]
                            _table_df = _visible_proj_df[[c for c in _display_cols if c in _visible_proj_df.columns]].copy()

                            def _projection_flag_style(_v):
                                return "background-color: #fde2e2; color: #8b0000; font-weight: 700" if str(_v).strip() == "YES" else ""

                            def _projection_delta_style(_v):
                                try:
                                    _fv = float(_v)
                                except Exception:
                                    return ""
                                if _fv > 0:
                                    return "color: #b00020; font-weight: 600"
                                if _fv < 0:
                                    return "color: #0b7a0b; font-weight: 600"
                                return ""

                            _money_cols = [c for c in _table_df.columns if c.endswith("(€)")]
                            _projection_format = {c: "€ {:,.0f}" for c in _money_cols}
                            _projection_format["Projected Deviation (%)"] = "{:.1f}%"
                            _styled_projection_df = (
                                _table_df.style
                                .format(_projection_format, na_rep="")
                                .map(_projection_flag_style, subset=["Flag"])
                                .map(_projection_delta_style, subset=["Projected Deviation (€)", "Projected Deviation (%)"])
                            )
                            st.dataframe(
                                _styled_projection_df,
                                hide_index=True,
                                use_container_width=True,
                            )

        st.markdown("---")
        with st.expander("🧾 1.12 MCR Task Management Summary", expanded=False):
            st.caption(
                "Task-level management view combining task attributes, budget plan, YTD rolling prognosis, section 5.1 Forecast EAC, "
                "risk-origin links, mitigation mappings, and one risk-adjusted management view."
            )
            st.info("Tasks can play two separate roles here: they can be the origin of a linked risk, or they can carry mitigation mapped from a risk. Forecast EAC follows section 5.1 logic without residual financial risk. Risk-adjusted view = Forecast EAC - approved mitigation amount for risk-origin tasks. Mitigation-mapping tasks contribute 0 unless mitigation status is approved. For standalone risks, see 'Mitigation coverage' for mapped tasks, statuses, and remaining exposure.")

            _mgmt_pmap = {p["name"]: p for p in projects}
            _mgmt_project_name = st.selectbox(
                "Project",
                list(_mgmt_pmap.keys()),
                key="dash_mgmt_summary_project_sel",
            )
            _mgmt_project = _mgmt_pmap[_mgmt_project_name]
            _mgmt_tasks = db.get_plan_tasks(_mgmt_project["id"])
            if not _mgmt_tasks:
                st.info("No budget plan tasks found for this project.")
            else:
                import db_task_mappings
                import db_forecast_overrides

                _mgmt_months = _project_month_sequence(_mgmt_project)
                _mgmt_current_ym = datetime.date.today().strftime("%Y-%m")
                _mgmt_completed_months = [m for m in _mgmt_months if m < _mgmt_current_ym]
                _mgmt_future_months = [m for m in _mgmt_months if m >= _mgmt_current_ym]
                _mgmt_vmap = db.get_plan_values_for_project(_mgmt_project["id"])
                _mgmt_tvmap = db.get_plan_text_values_for_project(_mgmt_project["id"])
                _mgmt_cols = db.get_plan_columns(_mgmt_project["id"])
                _mgmt_actuals = db.get_actuals(_mgmt_project["id"])
                _mgmt_mcr_col = _select_best_project_mcr_col(_mgmt_cols, _mgmt_tasks, _mgmt_tvmap, _mgmt_vmap)

                if not _mgmt_mcr_col:
                    st.info("No Project MCR / Project No. column found for this project.")
                else:
                    def _mgmt_find_col(*_tokens):
                        for _cm in _mgmt_cols:
                            _key_norm = _norm_key_tokens(_cm.get("col_key"))
                            _label_norm = _norm_key_tokens(_cm.get("col_label"))
                            if any(_tok in _key_norm or _tok in _label_norm for _tok in _tokens):
                                return _cm.get("col_key")
                        return None

                    _mgmt_org_col = _mgmt_find_col("organisation", "organization")
                    _mgmt_team_col = "team_bucket" if any(c.get("col_key") == "team_bucket" for c in _mgmt_cols) else _mgmt_find_col("team bucket")

                    def _mgmt_text_value(_task_id, _col_key):
                        if not _col_key:
                            return ""
                        _val = str(_mgmt_tvmap.get((_task_id, _col_key), "") or "").strip()
                        if not _val:
                            _val = str(_mgmt_vmap.get((_task_id, _col_key), "") or "").strip()
                        return _val

                    _mgmt_task_mappings = db_task_mappings.get_all_task_mappings(_mgmt_project["id"])
                    _mgmt_map_exact = {
                        (m["actual_task_name"], m["actual_mcr"]): m["plan_task_name"]
                        for m in _mgmt_task_mappings if m["actual_mcr"]
                    }
                    _mgmt_map_catch = {
                        m["actual_task_name"]: m["plan_task_name"]
                        for m in _mgmt_task_mappings if not m["actual_mcr"]
                    }

                    _mgmt_task_meta = {}
                    _mgmt_task_case_map = {}
                    _mgmt_task_mcr_lookup = {}
                    _mgmt_task_by_mcr_task_rg = {}
                    _mgmt_task_by_task_rg = {}
                    _mgmt_plan_by_key_month = {}
                    _mgmt_task_ids_by_key = {}
                    _mgmt_task_keys_by_name_lc = {}

                    for _t in _mgmt_tasks:
                        _tid = int(_t.get("id") or 0)
                        _task_name = str(_t.get("task_name") or "").strip()
                        if not _task_name:
                            continue
                        _resource_group = str(_t.get("resource_group") or "").strip() or "(blank)"
                        _mcr = _canonical_project_mcr(_mgmt_text_value(_tid, _mgmt_mcr_col)) or "(blank)"
                        _org = _mgmt_text_value(_tid, _mgmt_org_col) or "Unknown Org"
                        _team_bucket = _mgmt_text_value(_tid, _mgmt_team_col) or "(blank)"
                        _key = (_mcr, _task_name)
                        _mgmt_task_case_map.setdefault(_task_name.lower(), _task_name)
                        _mgmt_task_mcr_lookup.setdefault(_task_name, _mcr)
                        _mgmt_task_by_mcr_task_rg.setdefault((_mcr, _task_name.lower(), _resource_group.lower()), _task_name)
                        _mgmt_task_by_task_rg.setdefault((_task_name.lower(), _resource_group.lower()), _task_name)
                        _mgmt_task_ids_by_key.setdefault(_key, []).append(_tid)
                        _mgmt_task_keys_by_name_lc.setdefault(_task_name.lower(), []).append(_key)
                        _mgmt_task_meta.setdefault(
                            _key,
                            {
                                "Project MCR #": _mcr,
                                "Task name": _task_name,
                                "Resource group": set(),
                                "Organisation": set(),
                                "Team bucket": set(),
                            },
                        )
                        _mgmt_task_meta[_key]["Resource group"].add(_resource_group)
                        _mgmt_task_meta[_key]["Organisation"].add(_org)
                        _mgmt_task_meta[_key]["Team bucket"].add(_team_bucket)
                        _mgmt_plan_by_key_month.setdefault(_key, {m: 0.0 for m in _mgmt_months})
                        for _m in _mgmt_months:
                            _mgmt_plan_by_key_month[_key][_m] = _mgmt_plan_by_key_month[_key].get(_m, 0.0) + float(_mgmt_vmap.get((_tid, _m), 0.0) or 0.0)

                    _mgmt_actual_by_key_month = {}
                    for _a in _mgmt_actuals:
                        _dt = pd.to_datetime(_a.get("date"), errors="coerce")
                        if pd.isna(_dt):
                            continue
                        _ym = _dt.strftime("%Y-%m")
                        if _ym not in _mgmt_completed_months:
                            continue
                        _amount = float(_a.get("amount", 0.0) or 0.0)
                        _raw_task = str(_a.get("task_name") or "").strip()
                        _raw_rg = str(_a.get("resource_group") or "").strip() or "(blank)"
                        _actual_mcr = _canonical_project_mcr(_a.get("project_no"))
                        _mapped_task = (
                            _mgmt_map_exact.get((_raw_task, _actual_mcr))
                            or _mgmt_task_by_mcr_task_rg.get((_actual_mcr or "(blank)", _raw_task.lower(), _raw_rg.lower()))
                            or _mgmt_map_catch.get(_raw_task)
                            or _mgmt_task_by_task_rg.get((_raw_task.lower(), _raw_rg.lower()))
                            or _raw_task
                            or "(unmapped task)"
                        )
                        _mapped_task = _mgmt_task_case_map.get(str(_mapped_task).strip().lower(), _mapped_task)
                        _actual_mcr = _actual_mcr or _mgmt_task_mcr_lookup.get(_mapped_task, "(blank)") or "(blank)"
                        _key = (_actual_mcr, _mapped_task)
                        _mgmt_actual_by_key_month.setdefault(_key, {m: 0.0 for m in _mgmt_completed_months})
                        _mgmt_actual_by_key_month[_key][_ym] = _mgmt_actual_by_key_month[_key].get(_ym, 0.0) + _amount
                        _mgmt_task_meta.setdefault(
                            _key,
                            {
                                "Project MCR #": _actual_mcr,
                                "Task name": _mapped_task,
                                "Resource group": set(),
                                "Organisation": set(),
                                "Team bucket": set(),
                            },
                        )
                        _mgmt_task_meta[_key]["Resource group"].add(_raw_rg)

                    _mgmt_override_map = {}
                    for _ov in db_forecast_overrides.get_all_forecast_overrides(_mgmt_project["id"]):
                        _ov_mcr = _canonical_project_mcr(_ov.get("mcr")) or "(blank)"
                        _ov_tid_raw = _ov.get("task_id")
                        _ov_tid = int(_ov_tid_raw) if _ov_tid_raw is not None else -1
                        if _ov_tid == 0:
                            _ov_tid = -1
                        _mgmt_override_map[(_ov_mcr, _ov_tid, str(_ov.get("month_year") or ""))] = float(_ov.get("override_amount", 0.0) or 0.0)

                    _mgmt_status_labels = {
                        "identified": "Identified",
                        "planned": "Planned",
                        "approved": "Approved",
                        "cancelled": "Cancelled",
                    }
                    _mgmt_eac_reducing_statuses = {"approved"}

                    def _resolve_mitigation_key(_mapped_mcr, _mapped_task_name):
                        _task_name = str(_mapped_task_name or "").strip()
                        if not _task_name:
                            return ("(blank)", "")
                        _mcr = _canonical_project_mcr(_mapped_mcr) or "(blank)"
                        _exact_key = (_mcr, _task_name)
                        if _exact_key in _mgmt_task_ids_by_key:
                            return _exact_key

                        _candidates = _mgmt_task_keys_by_name_lc.get(_task_name.lower(), [])
                        if not _candidates:
                            return _exact_key
                        if len(_candidates) == 1:
                            return _candidates[0]

                        _same_mcr = [k for k in _candidates if k[0] == _mcr]
                        if len(_same_mcr) == 1:
                            return _same_mcr[0]
                        if _same_mcr:
                            return sorted(_same_mcr)[0]
                        return sorted(_candidates)[0]

                    def _mgmt_norm_status(_status_raw):
                        _status = str(_status_raw or "planned").strip().lower() or "planned"
                        if _status == "implemented":
                            return "approved"
                        if _status == "included_in_plan":
                            return "planned"
                        if _status in {"identified", "planned", "approved", "cancelled"}:
                            return _status
                        return "planned"

                    _mgmt_mitigation_by_key = {}
                    _mgmt_linked_risk_by_key = {}
                    _mgmt_standalone_by_risk = {}
                    _risk_by_id = {int(r.get("id") or 0): r for r in db.list_financial_risks(_mgmt_project["id"])}

                    for _risk in _risk_by_id.values():
                        _risk_name = str(_risk.get("risk_name") or "").strip()
                        _risk_initial = float(_risk.get("total_initial_amount") or 0.0)
                        if str(_risk.get("link_type") or "standalone").strip() != "existing_task":
                            _rid = int(_risk.get("id") or 0)
                            _mgmt_standalone_by_risk[_rid] = {
                                "risk_name": _risk_name,
                                "initial": _risk_initial,
                                "approved": 0.0,
                                "non_approved": 0.0,
                                "statuses": set(),
                                "coverage_items": [],
                            }
                            continue
                        _risk_key = (
                            _canonical_project_mcr(_risk.get("linked_mcr")) or "(blank)",
                            str(_risk.get("linked_task_name") or "").strip(),
                        )
                        if not _risk_key[1]:
                            continue
                        _mgmt_linked_risk_by_key.setdefault(
                            _risk_key,
                            {"initial": 0.0, "approved": 0.0, "non_approved": 0.0, "risk_names": set(), "statuses": set()},
                        )
                        _mgmt_linked_risk_by_key[_risk_key]["initial"] += _risk_initial
                        if _risk_name:
                            _mgmt_linked_risk_by_key[_risk_key]["risk_names"].add(_risk_name)

                    for _mit in db.list_financial_risk_mappings(_mgmt_project["id"]):
                        _status = _mgmt_norm_status(_mit.get("mitigation_status"))
                        _status_label = _mgmt_status_labels.get(_status, _status)
                        _amount = float(_mit.get("covered_amount") or 0.0)
                        _risk_id = int(_mit.get("risk_id") or 0)
                        _risk_row = _risk_by_id.get(_risk_id) or {}
                        _risk_name = str(_risk_row.get("risk_name") or "").strip()

                        if _risk_id in _mgmt_standalone_by_risk:
                            if _status in _mgmt_eac_reducing_statuses:
                                _mgmt_standalone_by_risk[_risk_id]["approved"] += _amount
                            elif _status != "cancelled":
                                _mgmt_standalone_by_risk[_risk_id]["non_approved"] += _amount
                            _mgmt_standalone_by_risk[_risk_id]["statuses"].add(_status_label)
                            _mgmt_standalone_by_risk[_risk_id]["coverage_items"].append(
                                {
                                    "mapped_mcr": _canonical_project_mcr(_mit.get("mapped_mcr")) or "(blank)",
                                    "mapped_task": str(_mit.get("mapped_task_name") or "").strip() or "(blank task)",
                                    "status": _status_label,
                                    "amount": _amount,
                                }
                            )
                        elif str(_risk_row.get("link_type") or "standalone").strip() == "existing_task":
                            _origin_key = (
                                _canonical_project_mcr(_risk_row.get("linked_mcr")) or "(blank)",
                                str(_risk_row.get("linked_task_name") or "").strip(),
                            )
                            if _origin_key[1]:
                                _mgmt_linked_risk_by_key.setdefault(
                                    _origin_key,
                                    {"initial": 0.0, "approved": 0.0, "non_approved": 0.0, "risk_names": set(), "statuses": set()},
                                )
                                if _status in _mgmt_eac_reducing_statuses:
                                    _mgmt_linked_risk_by_key[_origin_key]["approved"] += _amount
                                elif _status != "cancelled":
                                    _mgmt_linked_risk_by_key[_origin_key]["non_approved"] += _amount
                                _mgmt_linked_risk_by_key[_origin_key]["statuses"].add(_status_label)

                        _mit_key = _resolve_mitigation_key(_mit.get("mapped_mcr"), _mit.get("mapped_task_name"))
                        if not _mit_key[1]:
                            continue
                        _mgmt_mitigation_by_key.setdefault(
                            _mit_key,
                            {"approved": 0.0, "non_approved": 0.0, "statuses": set(), "risk_names": set(), "risk_ids": set(), "initial_linked_risk": 0.0},
                        )
                        if _status in _mgmt_eac_reducing_statuses:
                            _mgmt_mitigation_by_key[_mit_key]["approved"] += _amount
                        elif _status != "cancelled":
                            _mgmt_mitigation_by_key[_mit_key]["non_approved"] += _amount
                        _mgmt_mitigation_by_key[_mit_key]["statuses"].add(_status_label)
                        if _risk_name:
                            _mgmt_mitigation_by_key[_mit_key]["risk_names"].add(_risk_name)
                        if _risk_id > 0 and _risk_id not in _mgmt_mitigation_by_key[_mit_key]["risk_ids"]:
                            _mgmt_mitigation_by_key[_mit_key]["risk_ids"].add(_risk_id)
                            _mgmt_mitigation_by_key[_mit_key]["initial_linked_risk"] += float(_risk_row.get("total_initial_amount") or 0.0)

                    _mgmt_rows = []
                    _all_mgmt_keys = sorted(set(_mgmt_task_meta.keys()) | set(_mgmt_actual_by_key_month.keys()) | set(_mgmt_mitigation_by_key.keys()) | set(_mgmt_linked_risk_by_key.keys()))
                    for _key in _all_mgmt_keys:
                        _mcr, _task_name = _key
                        _meta = _mgmt_task_meta.get(_key, {})
                        _plan_by_month = _mgmt_plan_by_key_month.get(_key, {m: 0.0 for m in _mgmt_months})
                        _actual_by_month = _mgmt_actual_by_key_month.get(_key, {m: 0.0 for m in _mgmt_completed_months})
                        _task_ids = _mgmt_task_ids_by_key.get(_key, [])
                        _primary_task_id = int(_task_ids[0]) if _task_ids else -1

                        _budget_plan = sum(float(_plan_by_month.get(m, 0.0) or 0.0) for m in _mgmt_months)
                        _actuals_to_date = sum(float(_actual_by_month.get(m, 0.0) or 0.0) for m in _mgmt_completed_months)
                        _actual_history = [float(_actual_by_month.get(m, 0.0) or 0.0) for m in _mgmt_completed_months]
                        _actual_month_values = [v for v in _actual_history if abs(v) > 0.000001]
                        _avg_actual = (sum(_actual_month_values) / len(_actual_month_values)) if _actual_month_values else 0.0
                        _rolling_prognosis = _actuals_to_date + (_avg_actual * len(_mgmt_future_months))

                        _manual_eac = _actuals_to_date
                        for _m in _mgmt_future_months:
                            _base = sum(float(_mgmt_vmap.get((_tid, _m), 0.0) or 0.0) for _tid in _task_ids) if _task_ids else float(_plan_by_month.get(_m, 0.0) or 0.0)
                            _override_val = _mgmt_override_map.get((_mcr, _primary_task_id, _m), _base)
                            _manual_eac += float(_override_val or 0.0)

                        _mit = _mgmt_mitigation_by_key.get(_key, {"approved": 0.0, "non_approved": 0.0, "statuses": set(), "risk_names": set(), "risk_ids": set(), "initial_linked_risk": 0.0})
                        _linked_risk = _mgmt_linked_risk_by_key.get(_key, {"initial": 0.0, "approved": 0.0, "non_approved": 0.0, "risk_names": set(), "statuses": set()})
                        _has_origin_risk = bool(_linked_risk.get("risk_names"))
                        _has_mitigation_role = bool(_mit.get("risk_names")) and not _has_origin_risk
                        _row_type = "Task with origin risk" if _has_origin_risk else ("Task with mitigation mapping" if _has_mitigation_role else "Task")
                        _active_statuses = _linked_risk.get("statuses", set()) if _has_origin_risk else _mit.get("statuses", set())
                        _statuses = sorted(_active_statuses)
                        if not _statuses:
                            _mit_status = "None"
                        elif len(_statuses) == 1:
                            _mit_status = _statuses[0]
                        else:
                            _mit_status = "Mixed: " + ", ".join(_statuses)

                        _approved_mitigation = float(_mit.get("approved", 0.0) or 0.0) if _has_mitigation_role else float(_linked_risk.get("approved", 0.0) or 0.0)
                        _non_approved_mitigation = float(_mit.get("non_approved", 0.0) or 0.0) if _has_mitigation_role else float(_linked_risk.get("non_approved", 0.0) or 0.0)
                        _adjusted_mitigation_eac = _manual_eac if (_has_mitigation_role and _approved_mitigation > 0.000001) else (0.0 if _has_mitigation_role else None)
                        if _has_origin_risk:
                            _management_eac = _manual_eac - _approved_mitigation
                        elif _has_mitigation_role:
                            _management_eac = float(_adjusted_mitigation_eac or 0.0)
                        else:
                            _management_eac = _manual_eac
                        _remaining_risk = max(float(_linked_risk.get("initial", 0.0) or 0.0) - float(_linked_risk.get("approved", 0.0) or 0.0), 0.0) if _has_origin_risk else 0.0
                        _origin_financial_risk_display = ", ".join(sorted(_linked_risk.get("risk_names", set()))) if _has_origin_risk else ""
                        _origin_risk_amount_display = float(_linked_risk.get("initial", 0.0) or 0.0) if _has_origin_risk else None
                        _mitigated_financial_risk_display = ", ".join(sorted(_mit.get("risk_names", set()))) if _has_mitigation_role else ""
                        _mitigated_risk_amount_display = float(_mit.get("initial_linked_risk", 0.0) or 0.0) if _has_mitigation_role else None

                        _mgmt_rows.append(
                            {
                                "Row type": _row_type,
                                "MCR Project #": _mcr,
                                "Task name": _task_name,
                                "Resource group": ", ".join(sorted(_meta.get("Resource group", set()))) or "(blank)",
                                "Organisation": ", ".join(sorted(_meta.get("Organisation", set()))) or "Unknown Org",
                                "Team bucket": ", ".join(sorted(_meta.get("Team bucket", set()))) or "(blank)",
                                "Budget Plan": _budget_plan,
                                "Actuals to date": _actuals_to_date,
                                "YTD rolling prognosis": _rolling_prognosis,
                                "Forecast EAC": _manual_eac,
                                "Mitigation task contribution": _adjusted_mitigation_eac,
                                "Forecast EAC vs Budget": _manual_eac - _budget_plan,
                                "Origin financial risk": _origin_financial_risk_display,
                                "Origin risk amount": _origin_risk_amount_display,
                                "Mitigated financial risk": _mitigated_financial_risk_display,
                                "Mitigated risk amount": _mitigated_risk_amount_display,
                                "Approved mitigation amount": _approved_mitigation,
                                "Planned/identified mitigation": _non_approved_mitigation,
                                "Risk mitigation status": _mit_status,
                                "Mitigation coverage": "",
                                "Remaining risk exposure": _remaining_risk,
                                "Risk-adjusted view": _management_eac,
                            }
                        )

                    for _rid, _sr in _mgmt_standalone_by_risk.items():
                        _standalone_statuses = sorted(_sr.get("statuses", set()))
                        if not _standalone_statuses:
                            _standalone_mit_status = "None"
                        elif len(_standalone_statuses) == 1:
                            _standalone_mit_status = _standalone_statuses[0]
                        else:
                            _standalone_mit_status = "Mixed: " + ", ".join(_standalone_statuses)

                        _initial = float(_sr.get("initial", 0.0) or 0.0)
                        _approved = float(_sr.get("approved", 0.0) or 0.0)
                        _non_approved = float(_sr.get("non_approved", 0.0) or 0.0)
                        _remaining = max(_initial - _approved, 0.0)
                        _coverage_items = list(_sr.get("coverage_items") or [])
                        _coverage_parts = []
                        for _ci in _coverage_items:
                            _ci_mcr = str(_ci.get("mapped_mcr") or "(blank)")
                            _ci_task = str(_ci.get("mapped_task") or "(blank task)")
                            _ci_status = str(_ci.get("status") or "Unknown")
                            _ci_amount = float(_ci.get("amount") or 0.0)
                            _coverage_parts.append(f"{_ci_mcr} / {_ci_task}: {_ci_status} (€ {_ci_amount:,.0f})")
                        _coverage_max_items = 2
                        if _coverage_parts:
                            _coverage_shown = _coverage_parts[:_coverage_max_items]
                            _coverage_more = max(len(_coverage_parts) - _coverage_max_items, 0)
                            _coverage_detail = "; ".join(_coverage_shown)
                            if _coverage_more > 0:
                                _coverage_detail += f"; +{_coverage_more} more"
                        else:
                            _coverage_detail = "No mapped mitigation actions"
                        _mitigation_coverage = f"€ {_approved:,.0f} approved + € {_non_approved:,.0f} planned/identified; {_coverage_detail} -> € {_remaining:,.0f} remaining"
                        _mgmt_rows.append(
                            {
                                "Row type": "Standalone risk",
                                "MCR Project #": "(standalone risk)",
                                "Task name": str(_sr.get("risk_name") or "") or "(unnamed risk)",
                                "Resource group": "",
                                "Organisation": "",
                                "Team bucket": "",
                                "Budget Plan": None,
                                "Actuals to date": None,
                                "YTD rolling prognosis": None,
                                "Forecast EAC": None,
                                "Mitigation task contribution": None,
                                "Forecast EAC vs Budget": None,
                                "Origin financial risk": str(_sr.get("risk_name") or "") or "",
                                "Origin risk amount": _initial,
                                "Mitigated financial risk": "",
                                "Mitigated risk amount": None,
                                "Approved mitigation amount": None,
                                "Planned/identified mitigation": None,
                                "Risk mitigation status": _standalone_mit_status,
                                "Mitigation coverage": _mitigation_coverage,
                                "Remaining risk exposure": _remaining,
                                "Risk-adjusted view": _remaining,
                            }
                        )

                    _mgmt_df = pd.DataFrame(_mgmt_rows)
                    if _mgmt_df.empty:
                        st.info("No task management summary rows could be built.")
                    else:
                        _rollup_targets = {"BM-00110021_004", "BM-00110021_005"}
                        _mgmt_df["_mcr_norm"] = _mgmt_df["MCR Project #"].apply(lambda _v: _canonical_project_mcr(_v) or str(_v or ""))
                        _rollup_mask = _mgmt_df["_mcr_norm"].isin(_rollup_targets) & (_mgmt_df["Row type"].astype(str) != "Standalone risk")

                        if bool(_rollup_mask.any()):
                            _numeric_rollup_cols = [
                                "Budget Plan",
                                "Actuals to date",
                                "YTD rolling prognosis",
                                "Forecast EAC",
                                "Mitigation task contribution",
                                "Origin risk amount",
                                "Mitigated risk amount",
                                "Approved mitigation amount",
                                "Planned/identified mitigation",
                                "Remaining risk exposure",
                                "Risk-adjusted view",
                            ]

                            def _merge_csv_values(_series):
                                _vals = set()
                                for _txt in _series.dropna().astype(str):
                                    for _part in [p.strip() for p in _txt.split(",")]:
                                        if _part:
                                            _vals.add(_part)
                                return ", ".join(sorted(_vals))

                            def _merge_status_values(_series):
                                _vals = set()
                                for _txt in _series.dropna().astype(str):
                                    _clean = _txt.strip()
                                    if not _clean or _clean.lower() == "none":
                                        continue
                                    if _clean.startswith("Mixed:"):
                                        _clean = _clean.split(":", 1)[1]
                                    for _part in [p.strip() for p in _clean.split(",")]:
                                        if _part:
                                            _vals.add(_part)
                                if not _vals:
                                    return "None"
                                if len(_vals) == 1:
                                    return list(_vals)[0]
                                return "Mixed: " + ", ".join(sorted(_vals))

                            _rollup_rows = []
                            for _mcr in sorted(set(_mgmt_df.loc[_rollup_mask, "_mcr_norm"].tolist())):
                                _slice = _mgmt_df[_rollup_mask & (_mgmt_df["_mcr_norm"] == _mcr)].copy()
                                _mcr_task_ids = sorted(
                                    {
                                        int(_tid)
                                        for (_kmcr, _ktask), _ids in _mgmt_task_ids_by_key.items()
                                        if (_canonical_project_mcr(_kmcr) or str(_kmcr or "")) == _mcr
                                        for _tid in (_ids or [])
                                    }
                                )

                                _mcr_actuals_to_date = float(pd.to_numeric(_slice.get("Actuals to date"), errors="coerce").fillna(0.0).sum())
                                _mcr_future_forecast = 0.0
                                for _m in _mgmt_future_months:
                                    if (_mcr, -1, _m) in _mgmt_override_map:
                                        _mcr_future_forecast += float(_mgmt_override_map.get((_mcr, -1, _m), 0.0) or 0.0)
                                    else:
                                        _month_total = 0.0
                                        for _tid in _mcr_task_ids:
                                            _base = float(_mgmt_vmap.get((_tid, _m), 0.0) or 0.0)
                                            _month_total += float(_mgmt_override_map.get((_mcr, _tid, _m), _base) or 0.0)
                                        _mcr_future_forecast += _month_total
                                _mcr_forecast_eac = _mcr_actuals_to_date + _mcr_future_forecast

                                _row = {
                                    "Row type": "MCR aggregate",
                                    "MCR Project #": _mcr,
                                    "Task name": "All tasks (MCR aggregate)",
                                    "Resource group": _merge_csv_values(_slice["Resource group"]),
                                    "Organisation": _merge_csv_values(_slice["Organisation"]),
                                    "Team bucket": _merge_csv_values(_slice["Team bucket"]),
                                    "Origin financial risk": _merge_csv_values(_slice["Origin financial risk"]),
                                    "Mitigated financial risk": _merge_csv_values(_slice["Mitigated financial risk"]),
                                    "Risk mitigation status": _merge_status_values(_slice["Risk mitigation status"]),
                                    "Mitigation coverage": _merge_csv_values(_slice["Mitigation coverage"]) if "Mitigation coverage" in _slice.columns else "",
                                }
                                for _col in _numeric_rollup_cols:
                                    _row[_col] = float(pd.to_numeric(_slice.get(_col), errors="coerce").fillna(0.0).sum())
                                _row["YTD rolling prognosis"] = _mcr_forecast_eac
                                _row["Forecast EAC"] = _mcr_forecast_eac
                                _row["Risk-adjusted view"] = float(_mcr_forecast_eac - float(_row.get("Approved mitigation amount", 0.0) or 0.0))
                                _row["Forecast EAC vs Budget"] = float(_row["Forecast EAC"] - _row["Budget Plan"])
                                _rollup_rows.append(_row)

                            _mgmt_df = pd.concat([_mgmt_df.loc[~_rollup_mask].drop(columns=["_mcr_norm"]), pd.DataFrame(_rollup_rows)], ignore_index=True)
                        else:
                            _mgmt_df = _mgmt_df.drop(columns=["_mcr_norm"])

                        _mgmt_mcr_options = sorted(_mgmt_df["MCR Project #"].dropna().astype(str).unique().tolist())
                        _mgmt_org_options = sorted(_mgmt_df["Organisation"].dropna().astype(str).unique().tolist())
                        _mgmt_team_options = sorted(_mgmt_df["Team bucket"].dropna().astype(str).unique().tolist())
                        _mgmt_status_options = sorted(_mgmt_df["Risk mitigation status"].dropna().astype(str).unique().tolist())

                        _mgmt_mcr_key = f"mgmt_summary_mcr_{_mgmt_project['id']}"
                        _mgmt_status_key = f"mgmt_summary_status_{_mgmt_project['id']}"
                        _mgmt_org_key = f"mgmt_summary_org_{_mgmt_project['id']}"
                        _mgmt_team_key = f"mgmt_summary_team_{_mgmt_project['id']}"

                        _rf_c1, _rf_c2 = st.columns([4, 1])
                        if _rf_c2.button("Reset 1.12 filters", key=f"mgmt_summary_reset_{_mgmt_project['id']}"):
                            st.session_state[_mgmt_mcr_key] = list(_mgmt_mcr_options)
                            st.session_state[_mgmt_status_key] = list(_mgmt_status_options)
                            st.session_state[_mgmt_org_key] = list(_mgmt_org_options)
                            st.session_state[_mgmt_team_key] = list(_mgmt_team_options)
                            st.rerun()

                        _f1, _f2 = st.columns(2)
                        _sel_mgmt_mcrs = _f1.multiselect("Filter MCR Project #", _mgmt_mcr_options, default=_mgmt_mcr_options, key=_mgmt_mcr_key)
                        _sel_mgmt_statuses = _f2.multiselect("Filter mitigation status", _mgmt_status_options, default=_mgmt_status_options, key=_mgmt_status_key)
                        _f3, _f4 = st.columns(2)
                        _sel_mgmt_orgs = _f3.multiselect("Filter Organisation", _mgmt_org_options, default=_mgmt_org_options, key=_mgmt_org_key)
                        _sel_mgmt_teams = _f4.multiselect("Filter Team bucket", _mgmt_team_options, default=_mgmt_team_options, key=_mgmt_team_key)

                        _is_filtered = (
                            len(_sel_mgmt_mcrs) < len(_mgmt_mcr_options)
                            or len(_sel_mgmt_statuses) < len(_mgmt_status_options)
                            or len(_sel_mgmt_orgs) < len(_mgmt_org_options)
                            or len(_sel_mgmt_teams) < len(_mgmt_team_options)
                        )
                        if _is_filtered:
                            _rf_c1.info("1.12 is currently filtered. Use 'Reset 1.12 filters' to show all rows.")

                        _mgmt_view = _mgmt_df[
                            _mgmt_df["MCR Project #"].astype(str).isin(set(_sel_mgmt_mcrs))
                            & _mgmt_df["Risk mitigation status"].astype(str).isin(set(_sel_mgmt_statuses))
                            & _mgmt_df["Organisation"].astype(str).isin(set(_sel_mgmt_orgs))
                            & _mgmt_df["Team bucket"].astype(str).isin(set(_sel_mgmt_teams))
                        ].copy()

                        _mk1, _mk2, _mk3, _mk4, _mk5 = st.columns(5)
                        _mk1.metric("Budget plan", f"€ {float(pd.to_numeric(_mgmt_view['Budget Plan'], errors='coerce').fillna(0.0).sum()):,.0f}")
                        _mk2.metric("Forecast EAC", f"€ {float(pd.to_numeric(_mgmt_view['Forecast EAC'], errors='coerce').fillna(0.0).sum()):,.0f}")
                        _mk3.metric("Risk-adjusted view", f"€ {float(pd.to_numeric(_mgmt_view['Risk-adjusted view'], errors='coerce').fillna(0.0).sum()):,.0f}")
                        _mk4.metric("Approved mitigation", f"€ {float(pd.to_numeric(_mgmt_view['Approved mitigation amount'], errors='coerce').fillna(0.0).sum()):,.0f}")
                        _mk5.metric("Rows", f"{len(_mgmt_view):,}")

                        if _mgmt_view.empty:
                            st.info("No rows match the current management-summary filters.")
                        else:
                            _mgmt_money_cols = [
                                "Budget Plan",
                                "Actuals to date",
                                "YTD rolling prognosis",
                                "Forecast EAC",
                                "Mitigation task contribution",
                                "Forecast EAC vs Budget",
                                "Origin risk amount",
                                "Mitigated risk amount",
                                "Approved mitigation amount",
                                "Planned/identified mitigation",
                                "Remaining risk exposure",
                                "Risk-adjusted view",
                            ]

                            _mgmt_total_source = _mgmt_view

                            _mgmt_total_row = {c: "" for c in _mgmt_view.columns}
                            if "Row type" in _mgmt_total_row:
                                _mgmt_total_row["Row type"] = "TOTAL"
                            if "Task name" in _mgmt_total_row:
                                _mgmt_total_row["Task name"] = "TOTAL"
                            if "Risk mitigation status" in _mgmt_total_row:
                                _mgmt_total_row["Risk mitigation status"] = ""
                            for _c in _mgmt_money_cols:
                                if _c in _mgmt_view.columns:
                                    _mgmt_total_row[_c] = float(pd.to_numeric(_mgmt_total_source[_c], errors="coerce").fillna(0.0).sum())
                            _mgmt_view_with_total = pd.concat([_mgmt_view, pd.DataFrame([_mgmt_total_row])], ignore_index=True)
                            _mgmt_view_display = _mgmt_view_with_total

                            _mgmt_export = BytesIO()
                            with pd.ExcelWriter(_mgmt_export, engine="openpyxl") as _writer:
                                _mgmt_view_display.to_excel(_writer, index=False, sheet_name="MCR Task Summary")
                                _ws = _writer.sheets["MCR Task Summary"]
                                _apply_excel_currency_format(_ws, _mgmt_view_display)
                                for _col in _ws.columns:
                                    _max_len = max(len(str(_cell.value or "")) for _cell in _col)
                                    _ws.column_dimensions[_col[0].column_letter].width = min(max(_max_len + 2, 12), 50)
                            _safe_project_name = re.sub(r"[^A-Za-z0-9_-]+", "_", str(_mgmt_project.get("name") or "project")).strip("_") or "project"
                            st.download_button(
                                "Download management summary as XLSX",
                                data=_mgmt_export.getvalue(),
                                file_name=f"mcr_task_management_summary_{_safe_project_name}.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                key=f"mgmt_summary_xlsx_{_mgmt_project['id']}",
                            )

                            st.dataframe(
                                _mgmt_view_display,
                                hide_index=True,
                                use_container_width=True,
                                column_config={
                                    _c: st.column_config.NumberColumn(format="€ %,.0f")
                                    for _c in [
                                        "Budget Plan",
                                        "Actuals to date",
                                        "YTD rolling prognosis",
                                        "Forecast EAC",
                                        "Mitigation task contribution",
                                        "Forecast EAC vs Budget",
                                        "Origin risk amount",
                                        "Mitigated risk amount",
                                        "Approved mitigation amount",
                                        "Planned/identified mitigation",
                                        "Remaining risk exposure",
                                        "Risk-adjusted view",
                                    ]
                                    if _c in _mgmt_view_display.columns
                                },
                            )

# ════════════════════════════════════════════════════════════════════════════
# 2. PROJECTS
# ════════════════════════════════════════════════════════════════════════════
elif page == "📁 2. Projects":
    st.title("📁 2. Projects")
    st.caption("Reference: 2.1 Add New Project | 2.2 Edit Existing Projects")

    # ── Add new project ──
    with st.expander("➕ 2.1 Add New Project", expanded=False):
        with st.form("add_project_form"):
            c1, c2 = st.columns(2)
            name = c1.text_input("Project Name *")
            status = c2.selectbox("Status", ["Active", "On Hold", "Completed", "Cancelled"])
            description = st.text_area("Description")
            c3, c4 = st.columns(2)
            start_date = c3.date_input("Start Date", value=datetime.date.today())
            end_date = c4.date_input("End Date", value=datetime.date.today() + datetime.timedelta(days=365))
            submitted = st.form_submit_button("Save Project")
            if submitted:
                if not name.strip():
                    st.error("Project name is required.")
                else:
                    try:
                        db.add_project(name.strip(), description, str(start_date), str(end_date), status)
                        st.success(f"Project '{name}' created!")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Error: {e}")

    # ── List & edit existing projects ──
    projects = db.get_projects()
    if not projects:
        st.info("No projects yet.")
    else:
        for p in projects:
            with st.expander(f"2.2 {p['name']}  |  {p['status']}  |  {p['start_date']} → {p['end_date']}"):
                with st.form(f"edit_proj_{p['id']}"):
                    c1, c2 = st.columns(2)
                    new_name = c1.text_input("Name", value=p["name"])
                    new_status = c2.selectbox("Status", ["Active", "On Hold", "Completed", "Cancelled"],
                                              index=["Active", "On Hold", "Completed", "Cancelled"].index(p["status"]))
                    new_desc = st.text_area("Description", value=p["description"] or "")
                    c3, c4 = st.columns(2)
                    new_start = c3.date_input("Start Date",
                                              value=datetime.date.fromisoformat(p["start_date"]) if p["start_date"] else datetime.date.today())
                    new_end = c4.date_input("End Date",
                                            value=datetime.date.fromisoformat(p["end_date"]) if p["end_date"] else datetime.date.today())
                    col_save, col_del = st.columns([3, 1])
                    save = col_save.form_submit_button("💾 Save Changes")
                    delete = col_del.form_submit_button("🗑️ Delete Project", type="secondary")

                    if save:
                        db.update_project(p["id"], new_name, new_desc, str(new_start), str(new_end), new_status)
                        st.success("Saved!")
                        st.rerun()
                    if delete:
                        db.delete_project(p["id"])
                        st.warning("Project deleted.")
                        st.rerun()

# ════════════════════════════════════════════════════════════════════════════
# 3. BUDGET PLANNING
# ════════════════════════════════════════════════════════════════════════════
elif page == "📋 3. Budget Planning":
    st.title("📋 3. Budget Planning")
    st.caption("Reference: 3.1 Plan | 3.2 Import from Excel | 3.3 Baselines | 3.4 Columns | 3.5 Audit Log")
    project_id, project = select_project()
    if not project_id:
        st.stop()

    # ── Month helpers ────────────────────────────────────────────────────────
    def _bp_project_months(start, end):
        months = []
        cur = start.replace(day=1)
        while cur <= end.replace(day=1):
            months.append(cur.strftime("%Y-%m"))
            if cur.month == 12:
                cur = cur.replace(year=cur.year + 1, month=1)
            else:
                cur = cur.replace(month=cur.month + 1)
        return months

    def _month_label(ym):
        try:
            return datetime.date.fromisoformat(ym + "-01").strftime("%b %y")
        except Exception:
            return ym

    try:
        p_start = datetime.date.fromisoformat(project["start_date"])
        p_end   = datetime.date.fromisoformat(project["end_date"])
    except Exception:
        p_start = datetime.date.today().replace(day=1)
        p_end   = p_start.replace(year=p_start.year + 1)

    all_months = _bp_project_months(p_start, p_end)

    # ── User identification (for audit trail) ────────────────────────────────
    _plan_last_user_pref_key = "plan_last_user"
    if "plan_user" not in st.session_state:
        _saved_plan_user = db.get_plan_user_preference(
            project_id,
            "__default__",
            _plan_last_user_pref_key,
            default="",
        )
        st.session_state["plan_user"] = str(_saved_plan_user or "").strip()
    _pu_col, _ = st.columns([2, 5])
    _plan_user_input = _pu_col.text_input(
        "👤 Your name (for audit trail)",
        value=st.session_state["plan_user"],
        key="plan_user_field",
        placeholder="Enter your name...",
    )
    if _plan_user_input.strip() != st.session_state["plan_user"]:
        st.session_state["plan_user"] = _plan_user_input.strip()
        db.set_plan_user_preference(
            project_id,
            "__default__",
            _plan_last_user_pref_key,
            st.session_state["plan_user"],
        )
    current_user = st.session_state["plan_user"]
    _view_pref_user = "__default__"
    if not current_user:
        st.warning("⚠️ Enter your name above — required for save and audit trail.")

    # ── Load custom columns ──────────────────────────────────────────────────
    _custom_cols_meta = db.get_plan_columns(project_id)
    _custom_col_keys  = [c["col_key"] for c in _custom_cols_meta]
    _custom_col_labels = {c["col_key"]: c["col_label"] for c in _custom_cols_meta}
    _custom_col_data_types = {c["col_key"]: (c.get("data_type") or "decimal") for c in _custom_cols_meta}
    _text_custom_col_keys = [k for k in _custom_col_keys if (_custom_col_data_types.get(k) or "").lower() == "text"]
    _text_custom_col_keys_set = set(_text_custom_col_keys)

    def _norm_label(text):
        s = str(text or "").strip().lower()
        for ch in ["/", "-", "_", "(", ")", ".", ","]:
            s = s.replace(ch, " ")
        return " ".join(s.split())

    _norm_label_to_key = {
        _norm_label(c["col_label"]): c["col_key"]
        for c in _custom_cols_meta
    }

    def _find_col_key(candidates):
        for cand in candidates:
            k = _norm_label_to_key.get(_norm_label(cand))
            if k:
                return k
        return None

    _rate_col_key = _find_col_key([
        "rate / hour", "rate per hour", "hourly rate", "rate hour", "rate"
    ])
    _hours_col_key = _find_col_key([
        "hours (annually)", "hours annually", "annual hours", "hours annual", "hours year", "yearly hours"
    ])
    _total_col_key = _find_col_key([
        "total", "total annual", "annual total", "total annual cost", "annual cost"
    ])
    _auto_rate_hours_total = bool(_rate_col_key and _hours_col_key)
    _calc_mode_store_key = "__calc_mode_labor"
    _all_value_keys = all_months + _custom_col_keys

    # ── Helper: load plan DataFrame from DB ──────────────────────────────────
    def _load_plan_df():
        tasks = db.get_plan_tasks(project_id)
        vmap  = db.get_plan_values_for_project(project_id)
        tvmap = db.get_plan_text_values_for_project(project_id)
        base_cols = ["_task_id", "Task Name", "Cost Type", "_calc_mode", "Resource Group", "Employees"]
        if not tasks:
            return pd.DataFrame(columns=base_cols + _all_value_keys + ["Total (€)"])
        records = []
        for t in tasks:
            _stored_mode = vmap.get((t["id"], _calc_mode_store_key), None)
            _default_mode = "Calculated" if (_stored_mode is not None and float(_stored_mode or 0) > 0.5) else "Direct"
            row = {
                "_task_id": int(t["id"]),
                "Task Name": t["task_name"] or "",
                "Cost Type": t["cost_type"] or "Direct cost",
                "_calc_mode": _default_mode,
                "Resource Group": t["resource_group"] or "",
                "Employees": t["employees"] or "",
            }
            for ck in _all_value_keys:
                if ck in _text_custom_col_keys:
                    row[ck] = str(tvmap.get((t["id"], ck), "") or "")
                else:
                    _val = vmap.get((t["id"], ck), 0.0)
                    row[ck] = float(_val if _val is not None else 0.0)
            # Total (€) reflects annual budget as the sum of monthly allocations only.
            row["Total (€)"] = sum(row[ck] for ck in all_months)
            records.append(row)
        return pd.DataFrame(records)

    plan_df = _load_plan_df()
    _persisted_by_tid = {}
    if not plan_df.empty and "_task_id" in plan_df.columns:
        for _, _pr in plan_df.iterrows():
            try:
                _pid = int(float(_pr.get("_task_id") or 0))
            except Exception:
                _pid = 0
            if _pid > 0:
                _persisted_by_tid[_pid] = _pr

    # ── Tabs ─────────────────────────────────────────────────────────────────
    tab_plan, tab_import, tab_baselines, tab_columns, tab_audit = st.tabs([
        "📋 3.1 Plan", "📥 3.2 Import from Excel", "🧊 3.3 Baselines", "⚙️ 3.4 Columns", "📜 3.5 Audit Log"
    ])

    # ════════════════════════════════════════════════════════════════════════
    # TAB: Budget Plan
    # ════════════════════════════════════════════════════════════════════════
    with tab_plan:
        _plan_table_slot = st.container()
        # Summary + export
        if not plan_df.empty:
            _total_plan = plan_df["Total (€)"].sum()
            _h1, _h2 = st.columns([3, 1])
            _h1.metric("Total Plan", f"€ {_total_plan:,.0f}")
            _exp_df = plan_df.drop(columns=["_task_id"]).copy()
            _exp_buf = BytesIO()
            with pd.ExcelWriter(_exp_buf, engine="openpyxl") as _ew:
                _exp_export_df = _exp_df.rename(columns={ck: _month_label(ck) for ck in all_months})
                _exp_export_df.to_excel(_ew, index=False, sheet_name="Budget Plan")
                _apply_excel_currency_format(_ew.sheets["Budget Plan"], _exp_export_df)
            _h2.download_button(
                "📥 Export to Excel",
                data=_exp_buf.getvalue(),
                file_name=f"budget_plan_{project['name'].replace(' ', '_')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="dl_plan_excel",
            )

            # Keep the main planning table directly below the Total Plan summary.

        # Column config
        _col_conf = {
            "_task_id": st.column_config.NumberColumn("ID", disabled=True, width="small"),
            "Task Name": st.column_config.TextColumn("Task Name", width="large"),
            "Cost Type": st.column_config.SelectboxColumn(
                "Cost Type", options=["Labor cost", "Direct cost"], width="medium"
            ),
            "Resource Group": st.column_config.TextColumn("Resource Group", width="medium"),
            "Employees": st.column_config.TextColumn(
                "Employees", width="large", help="Comma-separated employee names for Labor cost tasks"
            ),
            "Total (€)": st.column_config.NumberColumn("Total (€)", format="€ %,.0f", min_value=0.0, step=100.0, width="medium"),
        }
        for _ck in all_months:
            _col_conf[_ck] = st.column_config.NumberColumn(
                _month_label(_ck), format="€ %,.0f", min_value=0.0, step=100.0
            )
        for _ck in _custom_col_keys:
            _label = _custom_col_labels.get(_ck, _ck)
            if _ck == _rate_col_key:
                _col_conf[_ck] = st.column_config.NumberColumn(
                    _label, format="€ %,.0f", min_value=0.0, step=1.0
                )
            elif _ck == _hours_col_key:
                _col_conf[_ck] = st.column_config.NumberColumn(
                    _label, format="%.2f", min_value=0.0, step=1.0
                )
            else:
                _dt = (_custom_col_data_types.get(_ck) or "decimal").lower()
                if _dt == "text":
                    _col_conf[_ck] = st.column_config.TextColumn(_label)
                elif _dt == "integer":
                    _col_conf[_ck] = st.column_config.NumberColumn(
                        _label, format="%.0f", min_value=0.0, step=1.0
                    )
                elif _dt == "currency_eur":
                    _col_conf[_ck] = st.column_config.NumberColumn(
                        _label, format="€ %,.2f", min_value=0.0, step=100.0
                    )
                else:
                    _col_conf[_ck] = st.column_config.NumberColumn(
                        _label, format="%.2f", min_value=0.0, step=1.0
                    )
        
        if _rate_col_key and _hours_col_key:
            _col_conf["_calc_mode"] = st.column_config.SelectboxColumn(
                "Auto-Calc Mode (Labor)",
                options=["Direct", "Calculated"],
                width="medium",
                help="Direct (default): keep month-driven values. Calculated: apply Rate×Hours and distribute across months."
            )

        _rate_candidates_set  = {"rate / hour", "rate per hour", "hourly rate", "rate hour", "rate"}
        _hours_candidates_set = {"hours (annually)", "hours annually", "annual hours", "hours annual", "hours year", "yearly hours"}
        _preferred_helpers = [k for k in [_rate_col_key, _hours_col_key] if k]
        # Exclude: already in preferred_helpers, any other rate/hours alias (dedup),
        # or custom Total col (we show the computed Total (€) instead).
        def _is_rate_or_hours_col(col_key):
            lbl = _norm_label(_custom_col_labels.get(col_key, col_key))
            return lbl in {_norm_label(c) for c in _rate_candidates_set | _hours_candidates_set}
        _other_custom_cols = [
            k for k in _custom_col_keys
            if k not in _preferred_helpers
            and k != _total_col_key
            and not _is_rate_or_hours_col(k)
        ]
        if "custom_project_mcr" in _other_custom_cols and "prj_mcr_number" in _other_custom_cols:
            _other_custom_cols = [k for k in _other_custom_cols if k != "prj_mcr_number"]
        _team_bucket_col_key = "team_bucket" if "team_bucket" in _custom_col_keys else None
        if _team_bucket_col_key in _other_custom_cols:
            _other_custom_cols = [k for k in _other_custom_cols if k != _team_bucket_col_key]
        _editor_col_order = [
            "_task_id",
            "Task Name",
            "Cost Type",
            "_calc_mode",
            "Resource Group",
            *([_team_bucket_col_key] if _team_bucket_col_key else []),
            *_preferred_helpers,
            "Employees",
            *all_months,
            *_other_custom_cols,
            "Total (€)",
        ]

        _show_months_key = f"plan_show_month_cols__{project_id}"
        _plan_show_months_pref_key = "plan_editor_show_month_columns"
        _plan_visible_cols_pref_key = "plan_editor_visible_columns"
        if _show_months_key not in st.session_state:
            _saved_show_months = (
                db.get_plan_user_preference(project_id, _view_pref_user, _plan_show_months_pref_key, default=False)
            )
            st.session_state[_show_months_key] = bool(_saved_show_months)

        _plan_col_pref_key = "plan_editor_column_order"

        def _normalize_editor_col_order(order_values):
            if not isinstance(order_values, list):
                order_values = []
            _seen = set()
            _normalized = []
            for _c in order_values:
                if _c in _editor_col_order and _c not in _seen:
                    _normalized.append(_c)
                    _seen.add(_c)
            for _c in _editor_col_order:
                if _c not in _seen:
                    _normalized.append(_c)
            return _normalized

        _saved_editor_col_order = (
            db.get_plan_user_preference(project_id, _view_pref_user, _plan_col_pref_key, default=[])
        )
        _col_order_state_key = f"plan_editor_col_order__{project_id}"
        if _col_order_state_key not in st.session_state:
            st.session_state[_col_order_state_key] = _normalize_editor_col_order(_saved_editor_col_order)
        else:
            st.session_state[_col_order_state_key] = _normalize_editor_col_order(
                st.session_state[_col_order_state_key]
            )

        _active_editor_col_order = st.session_state[_col_order_state_key]
        _visible_cols_state_key = f"plan_editor_visible_cols__{project_id}"
        if _visible_cols_state_key not in st.session_state:
            _saved_visible_cols = db.get_plan_user_preference(
                project_id,
                _view_pref_user,
                _plan_visible_cols_pref_key,
                default=[],
            )
            if isinstance(_saved_visible_cols, list) and _saved_visible_cols:
                _saved_set = set(_saved_visible_cols)
                st.session_state[_visible_cols_state_key] = [
                    _c for _c in _active_editor_col_order if _c in _saved_set
                ]
            else:
                st.session_state[_visible_cols_state_key] = list(_active_editor_col_order)

        # Keep visible-columns state aligned with any new/removed columns.
        _visible_set = set(st.session_state.get(_visible_cols_state_key, []))
        st.session_state[_visible_cols_state_key] = [
            _c for _c in _active_editor_col_order if _c in _visible_set
        ]
        _team_bucket_seed_key = f"plan_team_bucket_visibility_seeded__{project_id}"
        if _team_bucket_col_key and not st.session_state.get(_team_bucket_seed_key):
            if _team_bucket_col_key not in st.session_state[_visible_cols_state_key]:
                _tb_insert_at = len(st.session_state[_visible_cols_state_key])
                if "Resource Group" in st.session_state[_visible_cols_state_key]:
                    _tb_insert_at = st.session_state[_visible_cols_state_key].index("Resource Group") + 1
                st.session_state[_visible_cols_state_key].insert(_tb_insert_at, _team_bucket_col_key)
            st.session_state[_team_bucket_seed_key] = True

        def _persist_view_state(_order_vals=None):
            _order_payload = _normalize_editor_col_order(_order_vals or st.session_state.get(_col_order_state_key, _active_editor_col_order))
            db.set_plan_user_preference(
                project_id,
                _view_pref_user,
                _plan_col_pref_key,
                _order_payload,
            )
            db.set_plan_user_preference(
                project_id,
                _view_pref_user,
                _plan_show_months_pref_key,
                bool(st.session_state.get(_show_months_key, False)),
            )
            db.set_plan_user_preference(
                project_id,
                _view_pref_user,
                _plan_visible_cols_pref_key,
                st.session_state.get(_visible_cols_state_key, _order_payload),
            )

        def _render_table_layout_expander():
            with st.expander("🧭 3.1.1 Table Layout", expanded=False):
                st.caption("Use this as the canonical place to configure table layout (visibility, month columns, and order).")
                _v1, _v2 = st.columns([2, 6])
                _v1.toggle("Show month columns", key=_show_months_key)
                _v2.caption("Turn off for compact view; turn on to edit monthly allocations.")

                def _visible_col_label(_col_key):
                    if _col_key == "_task_id":
                        return "ID"
                    if _col_key == "Total (€)":
                        return "Total"
                    if _col_key in _custom_col_labels:
                        return _custom_col_labels.get(_col_key, _col_key)
                    return _col_key

                _visible_label_to_key = {
                    _visible_col_label(_c): _c for _c in _active_editor_col_order
                }
                _visible_options = list(_visible_label_to_key.keys())
                _visible_default = [
                    _visible_col_label(_c)
                    for _c in st.session_state.get(_visible_cols_state_key, _active_editor_col_order)
                    if _c in _active_editor_col_order
                ]
                _vc_sel = st.multiselect(
                    "Visible columns",
                    options=_visible_options,
                    default=_visible_default,
                    key=f"{_visible_cols_state_key}__widget",
                    help="Persisted layout control. Use this for stable show/hide behavior across section switches.",
                )
                _selected_key_set = {_visible_label_to_key[_lbl] for _lbl in _vc_sel if _lbl in _visible_label_to_key}
                _vc_ordered = [
                    _c for _c in _active_editor_col_order
                    if _c in _selected_key_set
                ]
                st.session_state[_visible_cols_state_key] = _vc_ordered

                st.markdown("**Column order**")
                _picked_col = st.selectbox(
                    "Column to move",
                    _active_editor_col_order,
                    key=f"{_col_order_state_key}__pick",
                )
                _co1, _co2, _co3, _co4 = st.columns(4)
                if _co1.button("⬅️ Move Left", key=f"{_col_order_state_key}__left"):
                    _idx = _active_editor_col_order.index(_picked_col)
                    if _idx > 0:
                        _active_editor_col_order[_idx - 1], _active_editor_col_order[_idx] = (
                            _active_editor_col_order[_idx],
                            _active_editor_col_order[_idx - 1],
                        )
                        st.session_state[_col_order_state_key] = _active_editor_col_order
                        _persist_view_state(_active_editor_col_order)
                        st.session_state.pop("plan_data_editor", None)
                        st.rerun()
                if _co2.button("➡️ Move Right", key=f"{_col_order_state_key}__right"):
                    _idx = _active_editor_col_order.index(_picked_col)
                    if _idx < len(_active_editor_col_order) - 1:
                        _active_editor_col_order[_idx + 1], _active_editor_col_order[_idx] = (
                            _active_editor_col_order[_idx],
                            _active_editor_col_order[_idx + 1],
                        )
                        st.session_state[_col_order_state_key] = _active_editor_col_order
                        _persist_view_state(_active_editor_col_order)
                        st.session_state.pop("plan_data_editor", None)
                        st.rerun()
                if _co3.button("💾 Save Layout", key=f"{_col_order_state_key}__save"):
                    _persist_view_state(_active_editor_col_order)
                    st.success("Table layout saved.")
                if _co4.button("↩️ Reset Layout", key=f"{_col_order_state_key}__reset"):
                    st.session_state[_col_order_state_key] = _normalize_editor_col_order([])
                    st.session_state[_visible_cols_state_key] = list(st.session_state[_col_order_state_key])
                    _persist_view_state(st.session_state[_col_order_state_key])
                    st.session_state.pop("plan_data_editor", None)
                    st.rerun()

                _persist_view_state()

        _metadata_view_key = f"plan_task_metadata_view__{project_id}"
        st.toggle(
            "Task metadata view",
            key=_metadata_view_key,
            help="Focus the plan table on task descriptors and grouping fields such as Project MCR, Resource Group, Team bucket, and Total.",
        )

        def _is_metadata_focus_col(_col_key):
            if _col_key in {"_task_id", "Task Name", "Cost Type", "_calc_mode", "Resource Group", "Employees", "Total (€)"}:
                return True
            if _col_key == _team_bucket_col_key:
                return True
            _label_norm = _norm_label(_custom_col_labels.get(_col_key, _col_key))
            return any(
                _token in _label_norm
                for _token in [
                    "project mcr",
                    "prj mcr",
                    "mcr number",
                    "wbs",
                    "rg type",
                    "organisation",
                    "organization",
                    "team bucket",
                ]
            )

        if st.session_state.get(_metadata_view_key):
            _visible_editor_col_order = [
                _c for _c in _active_editor_col_order
                if _is_metadata_focus_col(_c)
            ]
        else:
            _visible_editor_col_order = [
                _c for _c in st.session_state[_visible_cols_state_key]
                if st.session_state[_show_months_key] or _c not in all_months
            ]

        st.caption(
            "✏️ Edit task metadata and monthly values directly in the table. "
            "Add rows at the bottom (**+**). Delete rows with the row-delete icon (✕ on hover). "
            "Click **💾 Save Changes** to persist."
        )

        if _auto_rate_hours_total:
            _has_labor = not plan_df.empty and any(str(ct).strip().lower() == "labor cost" for ct in plan_df.get("Cost Type", []))
            if _has_labor:
                st.info(
                    "💡 **Auto-Calc Modes**:\n"
                    "- **Calculated (toggle ON)**: Rate/Hour × Hours(Annual) → Total (auto-distributed to months)\n"
                    "- **Direct (toggle OFF, default)**: keep month-driven values and derive Total from month sum\n"
                    "Select mode in the '_Auto-Calc Mode (Labor)' column."
                )

        def _apply_live_calc_preview(_df_in, _last_edit_hint=None):
            _df_out = _df_in.copy()
            def _num_or_zero_local(v):
                try:
                    if pd.isna(v):
                        return 0.0
                    return float(v)
                except Exception:
                    return 0.0

            _can_write_total_col = (
                bool(_total_col_key)
                and _total_col_key in _df_out.columns
                and not pd.api.types.is_string_dtype(_df_out[_total_col_key].dtype)
            )

            if _auto_rate_hours_total and all_months:
                for _idx, _r in _df_out.iterrows():
                    if str(_r.get("Task Name") or "").strip().upper().startswith("TOTAL"):
                        continue
                    _calc_mode = "Calculated" if str(_r.get("_calc_mode", "Direct")).strip().lower() in ("calculate", "calculated", "true", "1", "yes", "on") else "Direct"
                    _hint_col = (_last_edit_hint or {}).get(_idx, "")
                    _prev_row = None
                    if _work_df_key in st.session_state:
                        _prev_df = st.session_state[_work_df_key]
                        if isinstance(_prev_df, pd.DataFrame) and _idx < len(_prev_df):
                            _prev_row = _prev_df.iloc[_idx]
                    if _calc_mode == "Calculated":
                        _rate_val = _num_or_zero_local(_r.get(_rate_col_key, 0.0))
                        _hours_val = _num_or_zero_local(_r.get(_hours_col_key, 0.0))
                        if _rate_val > 0 and _hours_val > 0:
                            _annual_total = _rate_val * _hours_val
                            if _can_write_total_col:
                                _df_out.at[_idx, _total_col_key] = _annual_total
                            _per_month = _annual_total / len(all_months)
                            for _m in all_months:
                                _df_out.at[_idx, _m] = _per_month
                        else:
                            # Lock month/total cells in Calculated mode even when helpers are empty.
                            # Revert to previous row values if available; otherwise keep them at zero.
                            if _prev_row is not None:
                                if _can_write_total_col:
                                    _df_out.at[_idx, _total_col_key] = _num_or_zero_local(_prev_row.get(_total_col_key, 0.0))
                                for _m in all_months:
                                    _df_out.at[_idx, _m] = _num_or_zero_local(_prev_row.get(_m, 0.0))
                            else:
                                if _can_write_total_col:
                                    _df_out.at[_idx, _total_col_key] = 0.0
                                for _m in all_months:
                                    _df_out.at[_idx, _m] = 0.0
                    elif _calc_mode == "Direct":
                        _month_sum = sum(_num_or_zero_local(_r.get(_m, 0.0)) for _m in all_months)
                        _table_total_val = _num_or_zero_local(_r.get("Total (€)", _month_sum))
                        _total_val = _table_total_val
                        if _can_write_total_col and _hint_col != "Total (€)":
                            _total_val = _num_or_zero_local(_r.get(_total_col_key, _month_sum))
                        _prev_month_sum = _month_sum
                        _prev_total_val = _total_val
                        if _prev_row is not None:
                            _prev_month_sum = sum(_num_or_zero_local(_prev_row.get(_m, 0.0)) for _m in all_months)
                            _prev_table_total_val = _num_or_zero_local(_prev_row.get("Total (€)", _prev_month_sum))
                            _prev_total_val = _prev_table_total_val
                            if _can_write_total_col and _hint_col != "Total (€)":
                                _prev_total_val = _num_or_zero_local(_prev_row.get(_total_col_key, _prev_month_sum))

                        _month_changed = abs(_month_sum - _prev_month_sum) > 0.001
                        _total_changed = abs(_total_val - _prev_total_val) > 0.001

                        _total_wins = (_hint_col == "Total (€)")
                        _months_win = (_hint_col in all_months)

                        if _total_wins or (_total_changed and not _month_changed and not _months_win):
                            _per_month = (_total_val / len(all_months)) if all_months else 0.0
                            for _m in all_months:
                                _df_out.at[_idx, _m] = _per_month
                            if _can_write_total_col:
                                _df_out.at[_idx, _total_col_key] = _total_val
                        else:
                            if _can_write_total_col:
                                _df_out.at[_idx, _total_col_key] = _month_sum
                    if _calc_mode == "Calculated":
                        # Hard lock in-editor for month/total cells: always restore from formula or persisted values.
                        _rate_val = _num_or_zero_local(_r.get(_rate_col_key, 0.0))
                        _hours_val = _num_or_zero_local(_r.get(_hours_col_key, 0.0))
                        if not (_rate_val > 0 and _hours_val > 0):
                            _tid_val = 0
                            try:
                                _tid_val = int(float(_r.get("_task_id") or 0))
                            except Exception:
                                _tid_val = 0
                            _p_row = _persisted_by_tid.get(_tid_val)
                            if _p_row is not None:
                                if _can_write_total_col:
                                    _df_out.at[_idx, _total_col_key] = _num_or_zero_local(_p_row.get(_total_col_key, 0.0))
                                for _m in all_months:
                                    _df_out.at[_idx, _m] = _num_or_zero_local(_p_row.get(_m, 0.0))
            if "Total (€)" in _df_out.columns:
                for _idx, _r in _df_out.iterrows():
                    if str(_r.get("Task Name") or "").strip().upper().startswith("TOTAL"):
                        continue
                    _df_out.at[_idx, "Total (€)"] = sum(_num_or_zero_local(_r.get(_m, 0.0)) for _m in all_months)
            return _df_out

        _work_df_key = f"plan_editor_work_df__{project_id}__{current_user or 'anon'}"
        _work_sig_key = f"{_work_df_key}__sig"
        _plan_sig = (
            tuple(plan_df.get("_task_id", pd.Series(dtype=float)).fillna(0).astype(int).tolist()) if not plan_df.empty else tuple(),
            tuple(plan_df.columns.tolist()),
            int(len(plan_df)),
        )
        if _work_df_key not in st.session_state or st.session_state.get(_work_sig_key) != _plan_sig:
            st.session_state[_work_df_key] = _apply_live_calc_preview(plan_df)
            st.session_state[_work_sig_key] = _plan_sig

        _disabled_cols = ["_task_id"]
        
        with _plan_table_slot:
            # ── Filter controls for Plan table ──────────────────────────────────────────────
            _work_df_for_filter = st.session_state[_work_df_key].copy() if _work_df_key in st.session_state else plan_df.copy()
            
            # Extract unique values for filtering
            _all_mcr_values = []
            _all_task_names = []
            _all_resource_groups = []
            _all_organisations = []
            _organisation_col = None
            _organisation_available = False
            
            if not _work_df_for_filter.empty:
                def _norm_org_token(v):
                    return str(v or "").strip().lower().replace("_", " ")

                for _c in _work_df_for_filter.columns:
                    _c_norm = _norm_org_token(_c)
                    _label_norm = _norm_org_token(_custom_col_labels.get(_c, _c))
                    if (
                        "organisation" in _c_norm
                        or "organization" in _c_norm
                        or "organisation" in _label_norm
                        or "organization" in _label_norm
                    ):
                        _organisation_col = _c
                        break

                # Check if prj_mcr_name exists as a custom column in the dataframe
                if "prj_mcr_name" in _work_df_for_filter.columns:
                    _all_mcr_values = sorted(set(
                        str(v).strip() for v in _work_df_for_filter["prj_mcr_name"].fillna("").unique()
                        if str(v).strip()
                    ))
                
                _all_task_names = sorted(set(
                    str(v).strip() for v in _work_df_for_filter["Task Name"].fillna("").unique()
                    if str(v).strip()
                ))
                
                _all_resource_groups = sorted(set(
                    str(v).strip() for v in _work_df_for_filter["Resource Group"].fillna("").unique()
                    if str(v).strip()
                ))

                if _organisation_col:
                    _organisation_available = True
                    _all_organisations = sorted(set(
                        str(v).strip() for v in _work_df_for_filter[_organisation_col].fillna("").unique()
                        if str(v).strip()
                    ))
            
            # Render filter controls right above the table
            st.markdown("**Filters:**")
            _filter_cols = st.columns([1, 1, 1, 1]) if _all_mcr_values else st.columns([1, 1, 1])
            
            _selected_mcrs = None
            if _all_mcr_values:
                with _filter_cols[0]:
                    _selected_mcrs = st.multiselect(
                        "Project MCR",
                        _all_mcr_values,
                        key=f"plan_filter_mcr_{project_id}",
                        help="Leave blank to show all"
                    )
                _task_col_idx = 1
            else:
                _task_col_idx = 0
            
            with _filter_cols[_task_col_idx]:
                _selected_tasks = st.multiselect(
                    "Task Name",
                    _all_task_names,
                    key=f"plan_filter_task_{project_id}",
                    help="Leave blank to show all"
                )
            
            with _filter_cols[_task_col_idx + 1]:
                _selected_resources = st.multiselect(
                    "Resource Group",
                    _all_resource_groups,
                    key=f"plan_filter_resource_{project_id}",
                    help="Leave blank to show all"
                )

            _selected_orgs = []
            with _filter_cols[_task_col_idx + 2]:
                _selected_orgs = st.multiselect(
                    "Organisation",
                    _all_organisations,
                    key=f"plan_filter_org_{project_id}",
                    help=("Leave blank to show all" if _organisation_available else "No Organisation column found in this table")
                )
            
            # Apply filters to the work dataframe
            _filtered_df = _work_df_for_filter.copy()
            
            if _selected_mcrs and "prj_mcr_name" in _filtered_df.columns:
                _filtered_df = _filtered_df[_filtered_df["prj_mcr_name"].fillna("").astype(str).str.strip().isin(_selected_mcrs)]
            
            if _selected_tasks:
                _filtered_df = _filtered_df[_filtered_df["Task Name"].fillna("").astype(str).str.strip().isin(_selected_tasks)]
            
            if _selected_resources:
                _filtered_df = _filtered_df[_filtered_df["Resource Group"].fillna("").astype(str).str.strip().isin(_selected_resources)]

            if _selected_orgs and _organisation_available and _organisation_col in _filtered_df.columns:
                _filtered_df = _filtered_df[_filtered_df[_organisation_col].fillna("").astype(str).str.strip().isin(_selected_orgs)]
            
            # Show filter status
            if _selected_mcrs or _selected_tasks or _selected_resources or _selected_orgs:
                _filtered_count = len(_filtered_df)
                _total_count = len(_work_df_for_filter)
                st.info(f"📊 Showing {_filtered_count} of {_total_count} tasks ({100*_filtered_count/_total_count:.0f}%)")

            _display_df = _filtered_df.copy()
            if not _display_df.empty:
                _total_row = {c: "" for c in _display_df.columns}
                _total_row["_task_id"] = -1
                _total_row["Task Name"] = "TOTAL - SUMMARY"
                _total_row["Cost Type"] = ""
                _total_row["_calc_mode"] = ""
                _total_row["Resource Group"] = ""
                _total_row["Employees"] = ""

                for _m in all_months:
                    if _m in _display_df.columns:
                        _total_row[_m] = float(pd.to_numeric(_display_df[_m], errors="coerce").fillna(0.0).sum())

                if "Total (€)" in _display_df.columns:
                    _total_row["Total (€)"] = float(pd.to_numeric(_display_df["Total (€)"], errors="coerce").fillna(0.0).sum())

                _display_df = pd.concat([_display_df, pd.DataFrame([_total_row])], ignore_index=True)

            st.caption("-------------------- SUMMARY ROW --------------------  TOTAL - SUMMARY (display only)")
            
            edited_plan = st.data_editor(
                _display_df,
                use_container_width=True,
                hide_index=True,
                num_rows="dynamic",
                column_order=_visible_editor_col_order,
                disabled=_disabled_cols,
                column_config=_col_conf,
                key="plan_data_editor",
            )

            _edited_plan_no_total = edited_plan[
                ~edited_plan["Task Name"].fillna("").astype(str).str.strip().str.upper().str.startswith("TOTAL")
            ].copy()

            _save_table_col, _ = st.columns([1, 5])
            _save_clicked = _save_table_col.button(
                "💾 Save Input Table Changes",
                type="primary",
                key="save_plan_btn_table",
            )
            st.caption("Edits are only persisted after clicking Save Input Table Changes.")

        _editor_state = st.session_state.get("plan_data_editor", {})
        _last_edit_hint = {}
        _locked_edit_reverted = False
        if isinstance(_editor_state, dict):
            _state_col_order = _editor_state.get("column_order")
            if isinstance(_state_col_order, list) and _state_col_order:
                _normalized_from_editor = _normalize_editor_col_order(_state_col_order)
                if _normalized_from_editor != st.session_state.get(_col_order_state_key, []):
                    st.session_state[_col_order_state_key] = _normalized_from_editor
                    _active_editor_col_order = _normalized_from_editor
                    _persist_view_state(_normalized_from_editor)
            _edited_rows = _editor_state.get("edited_rows", {})
            if isinstance(_edited_rows, dict):
                for _rk, _changes in _edited_rows.items():
                    try:
                        _ri = int(_rk)
                    except Exception:
                        continue
                    if not (isinstance(_changes, dict) and _changes):
                        continue
                    if _ri < 0 or _ri >= len(edited_plan):
                        continue

                    _row_mode = "Calculated" if str(edited_plan.iloc[_ri].get("_calc_mode", "Direct")).strip().lower() in ("calculate", "calculated", "true", "1", "yes", "on") else "Direct"
                    _allowed_keys = list(_changes.keys())

                    if _row_mode == "Calculated":
                        _locked_cols = [k for k in _changes.keys() if k == "Total (€)" or k in all_months]
                        if _locked_cols:
                            _prev_df = st.session_state.get(_work_df_key)
                            if isinstance(_prev_df, pd.DataFrame) and not _prev_df.empty:
                                # Use _task_id to map rows instead of row index (handles filtering correctly)
                                _task_id_val = None
                                try:
                                    _task_id_val = int(float(edited_plan.iloc[_ri].get("_task_id") or 0))
                                except (ValueError, TypeError):
                                    pass
                                
                                if _task_id_val and _task_id_val > 0:
                                    _prev_rows = _prev_df[_prev_df["_task_id"] == _task_id_val]
                                    if not _prev_rows.empty:
                                        for _lk in _locked_cols:
                                            if _lk in edited_plan.columns and _lk in _prev_df.columns:
                                                edited_plan.at[_ri, _lk] = _prev_rows.iloc[0].get(_lk)
                            _allowed_keys = [k for k in _allowed_keys if k not in _locked_cols]
                            _locked_edit_reverted = True

                    if _allowed_keys:
                        _last_edit_hint[_ri] = _allowed_keys[-1]

            if _locked_edit_reverted:
                st.info("In Calculated mode, month and Total cells are locked. Edit Rate/Hours or switch to Direct mode.")

            pass

        # Reconcile filtered dataframe changes back to the full work dataframe
        # When filters are active, edited_plan contains only filtered rows
        # We need to merge changes back into the full _work_df_key
        _full_work_df = st.session_state.get(_work_df_key, plan_df.copy())
        
        if not (_filtered_df.equals(_full_work_df)):
            # Filtering was applied - reconcile changes from edited_plan back to full dataframe
            if not _edited_plan_no_total.empty and not _full_work_df.empty:
                for _, _edited_row in _edited_plan_no_total.iterrows():
                    try:
                        _task_id_val = int(float(_edited_row.get("_task_id") or 0))
                        if _task_id_val > 0:
                            _full_rows = _full_work_df[_full_work_df["_task_id"] == _task_id_val]
                            if not _full_rows.empty:
                                _full_idx = _full_rows.index[0]
                                for _col in _edited_row.index:
                                    _full_work_df.at[_full_idx, _col] = _edited_row[_col]
                    except (ValueError, TypeError, KeyError):
                        pass
            _live_editor_df = _apply_live_calc_preview(_full_work_df, _last_edit_hint=_last_edit_hint)
        else:
            # No filtering - use edited_plan directly
            _live_editor_df = _apply_live_calc_preview(_edited_plan_no_total, _last_edit_hint=_last_edit_hint)
        
        if not _live_editor_df.equals(st.session_state[_work_df_key]):
            st.session_state[_work_df_key] = _live_editor_df
            if not _save_clicked:
                st.rerun()

        if _save_clicked:
            if not current_user:
                st.error("⚠️ Please enter your name (for audit trail) before saving.")
            else:
                _added = _deleted = _meta_upd = _val_upd = 0

                _save_df = st.session_state[_work_df_key].copy()

                def _num_or_zero(v):
                    try:
                        if pd.isna(v):
                            return 0.0
                        return float(v)
                    except Exception:
                        return 0.0

                _orig_df = plan_df
                _orig_ids = (
                    set(int(v) for v in _orig_df["_task_id"].dropna().tolist())
                    if not _orig_df.empty else set()
                )

                # Collect existing IDs still present in edited result
                _edit_ids = set()
                for _v in _save_df["_task_id"].dropna():
                    try:
                        _iv = int(float(_v))
                        if _iv > 0:
                            _edit_ids.add(_iv)
                    except (ValueError, TypeError):
                        pass

                # Deleted tasks
                for _tid in _orig_ids - _edit_ids:
                    _trow = _orig_df[_orig_df["_task_id"] == _tid].iloc[0]
                    db.delete_plan_task(_tid)
                    db.add_plan_audit(
                        project_id, _tid, _trow["Task Name"], "", "", "", "delete_task", current_user
                    )
                    _deleted += 1

                _orig_by_id = _orig_df.set_index("_task_id") if not _orig_df.empty else None

                def _locked_calc_values(_row_s, _old_row_s=None):
                    _vals = {}
                    _mode_row = "Calculated" if str(_row_s.get("_calc_mode", "Direct")).strip().lower() in ("calculate", "calculated", "true", "1", "yes", "on") else "Direct"
                    if _mode_row != "Calculated":
                        return _vals
                    _r_val = _num_or_zero(_row_s.get(_rate_col_key, 0.0))
                    _h_val = _num_or_zero(_row_s.get(_hours_col_key, 0.0))
                    if _r_val > 0 and _h_val > 0 and all_months:
                        _annual = _r_val * _h_val
                        if _total_col_key:
                            _vals[_total_col_key] = _annual
                        _per = _annual / len(all_months)
                        for _m in all_months:
                            _vals[_m] = _per
                        return _vals
                    # If helpers are empty in Calculated mode, keep persisted values (ignore user edits).
                    if _old_row_s is not None:
                        if _total_col_key:
                            _vals[_total_col_key] = _num_or_zero(_old_row_s.get(_total_col_key, 0.0))
                        for _m in all_months:
                            _vals[_m] = _num_or_zero(_old_row_s.get(_m, 0.0))
                    else:
                        if _total_col_key:
                            _vals[_total_col_key] = 0.0
                        for _m in all_months:
                            _vals[_m] = 0.0
                    return _vals

                for _, _row in _save_df.iterrows():
                    _raw_id = _row.get("_task_id")
                    try:
                        _tid = int(float(_raw_id)) if (_raw_id is not None and not pd.isna(_raw_id)) else 0
                    except (ValueError, TypeError):
                        _tid = 0

                    _tname = str(_row.get("Task Name") or "").strip()
                    _ctype = str(_row.get("Cost Type") or "Direct cost").strip() or "Direct cost"
                    _calc_mo = "Calculated" if str(_row.get("_calc_mode", "Direct")).strip().lower() in ("calculate", "calculated", "true", "1", "yes", "on") else "Direct"
                    _rg    = str(_row.get("Resource Group") or "").strip()
                    _emps  = str(_row.get("Employees") or "").strip()

                    if not _tname:
                        continue  # skip blank rows

                    if _tid == 0 or _tid not in _orig_ids:
                        # New task
                        _new_tid = db.add_plan_task(project_id, _tname, _ctype, _rg, _emps)
                        db.add_plan_audit(project_id, _new_tid, _tname, "", "", "", "add_task", current_user)
                        db.upsert_plan_value(
                            _new_tid,
                            _calc_mode_store_key,
                            1.0 if _calc_mo == "Calculated" else 0.0,
                            current_user,
                        )
                        _added += 1
                        _calc_locked = _locked_calc_values(_row, None)
                        for _ck in _all_value_keys:
                            if _ck in _text_custom_col_keys_set:
                                _tv = str(_row.get(_ck) or "").strip()
                                if _tv:
                                    db.upsert_plan_text_value(_new_tid, _ck, _tv, current_user)
                                    _val_upd += 1
                            else:
                                _val = float(_calc_locked.get(_ck, _row.get(_ck, 0)) or 0)
                                if _val != 0:
                                    db.upsert_plan_value(_new_tid, _ck, _val, current_user)
                                    _val_upd += 1
                    else:
                        # Existing task
                        if _orig_by_id is not None and _tid in _orig_ids:
                            _orow = _orig_by_id.loc[_tid]
                            _fmap = {
                                "Task Name": _tname,
                                "Cost Type": _ctype,
                                "Resource Group": _rg,
                                "Employees": _emps,
                            }
                            _old_mo = "Calculated" if str(_orow.get("_calc_mode", "Direct")).strip().lower() in ("calculate", "calculated", "true", "1", "yes", "on") else "Direct"
                            _meta_changed = False
                            for _field, _nv in _fmap.items():
                                _ov = str(_orow.get(_field) or "").strip()
                                if _ov != _nv:
                                    db.add_plan_audit(
                                        project_id, _tid, _tname, _field, _ov, _nv, "update_meta", current_user
                                    )
                                    _meta_changed = True
                            if _calc_mo != _old_mo:
                                db.add_plan_audit(
                                    project_id, _tid, _tname, "_calc_mode", _old_mo, _calc_mo, "update_meta", current_user
                                )
                                db.upsert_plan_value(
                                    _tid,
                                    _calc_mode_store_key,
                                    1.0 if _calc_mo == "Calculated" else 0.0,
                                    current_user,
                                )
                                _meta_changed = True
                            if _meta_changed:
                                db.update_plan_task(_tid, _tname, _ctype, _rg, _emps)
                                _meta_upd += 1

                            _calc_locked = _locked_calc_values(_row, _orow)
                            for _ck in _all_value_keys:
                                if _ck in _text_custom_col_keys_set:
                                    _nv = str(_row.get(_ck) or "").strip()
                                    _ov = str(_orow.get(_ck) or "").strip()
                                    if _nv != _ov:
                                        db.upsert_plan_text_value(_tid, _ck, _nv, current_user)
                                        db.add_plan_audit(
                                            project_id, _tid, _tname, _ck, _ov, _nv, "update", current_user
                                        )
                                        _val_upd += 1
                                else:
                                    _nv = float(_calc_locked.get(_ck, _row.get(_ck, 0)) or 0)
                                    _ov = float(_orow.get(_ck) or 0)
                                    if abs(_nv - _ov) > 0.001:
                                        db.upsert_plan_value(_tid, _ck, _nv, current_user)
                                        db.add_plan_audit(
                                            project_id, _tid, _tname, _ck, _ov, _nv, "update", current_user
                                        )
                                        _val_upd += 1

                _parts = []
                if _added:    _parts.append(f"{_added} task(s) added")
                if _deleted:  _parts.append(f"{_deleted} task(s) deleted")
                if _meta_upd: _parts.append(f"{_meta_upd} task(s) metadata updated")
                if _val_upd:  _parts.append(f"{_val_upd} value(s) changed")
                if _parts:
                    st.success("✅ " + " | ".join(_parts))
                else:
                    st.info("No changes detected.")
                _order_to_persist = st.session_state.get(_col_order_state_key, _active_editor_col_order)
                _editor_state_after_save = st.session_state.get("plan_data_editor", {})
                if isinstance(_editor_state_after_save, dict):
                    _state_col_order = _editor_state_after_save.get("column_order")
                    if isinstance(_state_col_order, list) and _state_col_order:
                        _order_to_persist = _normalize_editor_col_order(_state_col_order)
                        st.session_state[_col_order_state_key] = _order_to_persist
                db.set_plan_user_preference(
                    project_id,
                    _view_pref_user,
                    _plan_col_pref_key,
                    _order_to_persist,
                )
                db.set_plan_user_preference(
                    project_id,
                    _view_pref_user,
                    _plan_show_months_pref_key,
                    bool(st.session_state.get(_show_months_key, False)),
                )
                st.session_state.pop(_work_df_key, None)
                st.session_state.pop(_work_sig_key, None)
                st.rerun()

        # ── Add Task form ────────────────────────────────────────────────────
        with st.expander("➕ 3.1.2 Add New Task", expanded=plan_df.empty):
            with st.form("add_task_form"):
                _at1, _at2 = st.columns(2)
                _new_tname = _at1.text_input("Task Name *")
                _new_ctype = _at2.selectbox("Cost Type *", ["Labor cost", "Direct cost"])
                _at3, _at4 = st.columns(2)
                _new_rg    = _at3.text_input("Resource Group")
                _new_emps  = _at4.text_input(
                    "Employees (comma-separated)",
                    help="Required for Labor cost tasks — names of employees who will book time",
                )

                st.caption("Optional: pre-fill plan values for this new task.")

                _new_custom_num_values = {}
                _new_custom_text_values = {}
                if _custom_col_keys:
                    st.markdown("**Custom columns**")
                    _custom_cols_grid = st.columns(3)
                    for _idx, _ck in enumerate(_custom_col_keys):
                        _col = _custom_cols_grid[_idx % 3]
                        _label = _custom_col_labels.get(_ck, _ck)
                        _dt = (_custom_col_data_types.get(_ck) or "decimal").lower()
                        if _dt == "text":
                            _new_custom_text_values[_ck] = _col.text_input(
                                _label,
                                key=f"add_task_custom_txt__{project_id}__{_ck}",
                            )
                        elif _dt == "integer":
                            _new_custom_num_values[_ck] = float(_col.number_input(
                                _label,
                                min_value=0,
                                step=1,
                                format="%d",
                                key=f"add_task_custom_int__{project_id}__{_ck}",
                            ))
                        elif _dt == "currency_eur":
                            _new_custom_num_values[_ck] = _col.number_input(
                                _label,
                                min_value=0.0,
                                step=100.0,
                                format="%.2f",
                                key=f"add_task_custom_cur__{project_id}__{_ck}",
                            )
                        else:
                            _new_custom_num_values[_ck] = _col.number_input(
                                _label,
                                min_value=0.0,
                                step=1.0,
                                format="%.2f",
                                key=f"add_task_custom_dec__{project_id}__{_ck}",
                            )

                _new_month_values = {}
                with st.expander("Monthly Plan Values", expanded=False):
                    _month_cols = st.columns(4)
                    for _idx, _m in enumerate(all_months):
                        _col = _month_cols[_idx % 4]
                        _new_month_values[_m] = _col.number_input(
                            _month_label(_m),
                            min_value=0.0,
                            step=100.0,
                            format="%.2f",
                            key=f"add_task_month__{project_id}__{_m}",
                        )

                if st.form_submit_button("Add Task"):
                    if not _new_tname.strip():
                        st.error("Task Name is required.")
                    elif _new_ctype == "Labor cost" and not _new_emps.strip():
                        st.error("Employee name(s) are required for Labor cost tasks.")
                    else:
                        _ntid = db.add_plan_task(
                            project_id, _new_tname.strip(), _new_ctype,
                            _new_rg.strip(), _new_emps.strip()
                        )

                        # Persist month values and custom columns entered in the form.
                        for _m, _v in _new_month_values.items():
                            if float(_v or 0.0) != 0.0:
                                db.upsert_plan_value(_ntid, _m, float(_v or 0.0), updated_by=current_user or "unknown")
                        for _ck, _v in _new_custom_num_values.items():
                            if float(_v or 0.0) != 0.0:
                                db.upsert_plan_value(_ntid, _ck, float(_v or 0.0), updated_by=current_user or "unknown")
                        for _ck, _v in _new_custom_text_values.items():
                            if str(_v or "").strip():
                                db.upsert_plan_text_value(_ntid, _ck, str(_v or "").strip(), updated_by=current_user or "unknown")

                        db.add_plan_audit(
                            project_id, _ntid, _new_tname.strip(), "", "", "",
                            "add_task", current_user or "unknown"
                        )
                        st.success(f"Task added: **{_new_tname.strip()}**")
                        st.rerun()

        # ── Annual distribution ──────────────────────────────────────────────
        if not plan_df.empty:
            with st.expander("📅 3.1.3 Enter Annual Total (distribute equally across months)"):
                st.caption(
                    "Select a task and year, enter the total annual budget. "
                    "The amount will be split equally across all plan months within that year."
                )
                # Derive unique years from project months
                _plan_years = sorted(set(ym[:4] for ym in all_months))

                with st.form("annual_dist_form"):
                    _ad1, _ad2, _ad3 = st.columns(3)
                    _ad_task = _ad1.selectbox(
                        "Task *",
                        plan_df["Task Name"].tolist(),
                        key="ad_task_sel",
                    )
                    _ad_year = _ad2.selectbox("Year *", _plan_years, key="ad_year_sel")
                    _ad_amount = _ad3.number_input(
                        "Annual Total (€) *", min_value=0.0, step=500.0, key="ad_amount"
                    )

                    # Preview: months in selected year that exist in the plan
                    _yr_months = [ym for ym in all_months if ym.startswith(_ad_year if _ad_year else "")]
                    if _yr_months:
                        _per_m = (_ad_amount / len(_yr_months)) if _ad_amount > 0 else 0
                        st.info(
                            f"**{len(_yr_months)} months** in {_ad_year} "
                            f"({_yr_months[0]} → {_yr_months[-1]}) → "
                            f"**€ {_per_m:,.2f} / month**"
                        )

                    if st.form_submit_button("📅 Distribute Annual Amount"):
                        if not current_user:
                            st.error("⚠️ Please enter your name (for audit trail) before saving.")
                        elif _ad_amount <= 0:
                            st.error("Please enter an amount greater than zero.")
                        elif not _yr_months:
                            st.error(f"No plan months found for year {_ad_year}.")
                        else:
                            # Look up the task ID
                            _match = plan_df[plan_df["Task Name"] == _ad_task]
                            if _match.empty:
                                st.error("Task not found.")
                            else:
                                _ad_tid = int(_match.iloc[0]["_task_id"])
                                _per_month_val = _ad_amount / len(_yr_months)
                                _dist_count = 0
                                for _ym in _yr_months:
                                    _old_v = float(_match.iloc[0].get(_ym, 0) or 0)
                                    db.upsert_plan_value(_ad_tid, _ym, _per_month_val, current_user)
                                    db.add_plan_audit(
                                        project_id, _ad_tid, _ad_task, _ym,
                                        _old_v, _per_month_val, "annual_distribute", current_user
                                    )
                                    _dist_count += 1
                                st.success(
                                    f"✅ Distributed € {_ad_amount:,.2f} across {_dist_count} months "
                                    f"(€ {_per_month_val:,.2f} each) for **{_ad_task}** in {_ad_year}."
                                )
                                st.rerun()

        # Keep Table Layout as the last subsection in 3.1.
        _render_table_layout_expander()

    # ════════════════════════════════════════════════════════════════════════
    # TAB: Import from Excel
    # ════════════════════════════════════════════════════════════════════════
    with tab_import:
        st.markdown(
            "Upload your existing Excel or CSV budget plan to import tasks and monthly values. "
            "Map columns to the correct fields below."
        )
        uploaded_plan = st.file_uploader(
            "Upload Budget Plan file", type=["xlsx", "xls", "csv"], key="plan_import_upload"
        )
        if uploaded_plan:
            try:
                if uploaded_plan.name.lower().endswith(".csv"):
                    df_imp = pd.read_csv(uploaded_plan)
                else:
                    _xls = pd.ExcelFile(uploaded_plan)
                    _imp_sheet = st.selectbox("Sheet", _xls.sheet_names, key="plan_imp_sheet")
                    df_imp = pd.read_excel(uploaded_plan, sheet_name=_imp_sheet)

                st.write(f"Preview ({len(df_imp)} rows):", df_imp.head(8))

                _imp_cols = ["(none)"] + list(df_imp.columns)
                _d_year = guess_column(df_imp.columns, ["year (yyyy)", "year", "yyyy"])
                _d_month = guess_column(df_imp.columns, ["month (mm)", "month", "mm"])
                _d_task = guess_column(df_imp.columns, ["task id t", "task id", "task", "task name"])
                _d_rg_type = guess_column(df_imp.columns, ["sp rg type t", "rg type", "resource group type"])
                _d_rg = guess_column(df_imp.columns, ["sp rg res group t", "resource group", "res group", "rg"])
                _d_wbs = guess_column(df_imp.columns, ["wbs element k", "wbs element", "wbs"])
                _d_mcr_no = guess_column(df_imp.columns, ["prj mcr number", "mcr number", "project mcr"])
                _d_mcr_name = guess_column(df_imp.columns, ["prj mcr - name", "prj mcr name", "mcr name"])
                _d_amount = guess_column(df_imp.columns, ["amount", "total", "value"])
                _d_hours = guess_column(df_imp.columns, ["hours", "hour"])
                _d_rate = guess_column(df_imp.columns, ["rate", "rate / hour", "rate per hour"])

                st.markdown("**3.2.1 Map row-based import columns:**")
                _r1, _r2, _r3, _r4 = st.columns(4)
                _imp_year_col = _r1.selectbox("Year (YYYY) *", _imp_cols, index=_imp_cols.index(_d_year) if _d_year in _imp_cols else 0, key="imp_row_year_col")
                _imp_month_col = _r2.selectbox("Month (MM) *", _imp_cols, index=_imp_cols.index(_d_month) if _d_month in _imp_cols else 0, key="imp_row_month_col")
                _imp_task_col = _r3.selectbox("Task ID T *", _imp_cols, index=_imp_cols.index(_d_task) if _d_task in _imp_cols else 0, key="imp_row_task_col")
                _imp_amount_col = _r4.selectbox("Amount *", _imp_cols, index=_imp_cols.index(_d_amount) if _d_amount in _imp_cols else 0, key="imp_row_amount_col")

                _r5, _r6, _r7, _r8 = st.columns(4)
                _imp_rg_type_col = _r5.selectbox("SP RG Type T", _imp_cols, index=_imp_cols.index(_d_rg_type) if _d_rg_type in _imp_cols else 0, key="imp_row_rg_type_col")
                _imp_rg_col = _r6.selectbox("SP RG Res Group T", _imp_cols, index=_imp_cols.index(_d_rg) if _d_rg in _imp_cols else 0, key="imp_row_rg_col")
                _imp_wbs_col = _r7.selectbox("WBS Element K", _imp_cols, index=_imp_cols.index(_d_wbs) if _d_wbs in _imp_cols else 0, key="imp_row_wbs_col")
                _imp_hours_col = _r8.selectbox("Hours", _imp_cols, index=_imp_cols.index(_d_hours) if _d_hours in _imp_cols else 0, key="imp_row_hours_col")

                _r9, _r10, _r11 = st.columns(3)
                _imp_rate_col = _r9.selectbox("Rate", _imp_cols, index=_imp_cols.index(_d_rate) if _d_rate in _imp_cols else 0, key="imp_row_rate_col")
                _imp_mcr_no_col = _r10.selectbox("PRJ MCR number", _imp_cols, index=_imp_cols.index(_d_mcr_no) if _d_mcr_no in _imp_cols else 0, key="imp_row_mcr_no_col")
                _imp_mcr_name_col = _r11.selectbox("PRJ MCR - Name", _imp_cols, index=_imp_cols.index(_d_mcr_name) if _d_mcr_name in _imp_cols else 0, key="imp_row_mcr_name_col")

                _def_ctype = st.selectbox(
                    "Default Cost Type",
                    ["Direct cost", "Labor cost"],
                    key="imp_row_default_ct",
                )

                if st.button("⬇️ Import row-based plan", key="do_plan_row_import"):
                    if not current_user:
                        st.error("Please set your name for the audit trail.")
                    elif _imp_year_col == "(none)" or _imp_month_col == "(none)" or _imp_task_col == "(none)" or _imp_amount_col == "(none)":
                        st.error("Year, Month, Task ID T, and Amount mappings are required.")
                    else:
                        # Ensure helper and metadata custom columns exist.
                        _hours_key = "hours_annually"
                        _rate_key = "rate_per_hour"
                        _total_key = "total"
                        _mcr_no_key = "custom_project_mcr"
                        _mcr_name_key = "prj_mcr_name"
                        _wbs_key = "wbs_element_k"
                        _rg_type_key = "sp_rg_type_t"

                        if _imp_hours_col != "(none)":
                            db.add_plan_column(project_id, _hours_key, "Hours (annually)", col_type="custom", data_type="decimal", sort_order=60)
                        if _imp_rate_col != "(none)":
                            db.add_plan_column(project_id, _rate_key, "Rate / hour", col_type="custom", data_type="currency_eur", sort_order=59)
                        db.add_plan_column(project_id, _total_key, "Total", col_type="custom", data_type="currency_eur", sort_order=61)
                        if _imp_mcr_no_col != "(none)":
                            db.add_plan_column(project_id, _mcr_no_key, "Project MCR #", col_type="custom", data_type="text", sort_order=70)
                        if _imp_mcr_name_col != "(none)":
                            db.add_plan_column(project_id, _mcr_name_key, "PRJ MCR - Name", col_type="custom", data_type="text", sort_order=71)
                        if _imp_wbs_col != "(none)":
                            db.add_plan_column(project_id, _wbs_key, "WBS Element K", col_type="custom", data_type="text", sort_order=72)
                        if _imp_rg_type_col != "(none)":
                            db.add_plan_column(project_id, _rg_type_key, "SP RG Type T", col_type="custom", data_type="text", sort_order=73)

                        def _clean_text(_v):
                            if pd.isna(_v):
                                return ""
                            _s = str(_v).strip()
                            return "" if _s.lower() in ("nan", "none") else _s

                        def _parse_year_month(_y_raw, _m_raw):
                            _y = pd.to_numeric(pd.Series([_y_raw]), errors="coerce").iloc[0]
                            _m = pd.to_numeric(pd.Series([_m_raw]), errors="coerce").iloc[0]
                            if pd.isna(_y) or pd.isna(_m):
                                try:
                                    _dt = pd.to_datetime(f"{str(_y_raw).strip()}-{str(_m_raw).strip()}-01", errors="coerce")
                                    if pd.isna(_dt):
                                        return None
                                    return _dt.strftime("%Y-%m")
                                except Exception:
                                    return None
                            _yy = int(float(_y))
                            _mm = int(float(_m))
                            if _yy < 100:
                                _yy += 2000
                            if _mm < 1 or _mm > 12:
                                return None
                            return f"{_yy:04d}-{_mm:02d}"

                        _agg = {}
                        _skipped_empty = 0
                        _skipped_month = 0
                        for _, _ir in df_imp.iterrows():
                            _task_name = _clean_text(_ir[_imp_task_col])
                            if not _task_name:
                                _skipped_empty += 1
                                continue

                            _ym = _parse_year_month(_ir[_imp_year_col], _ir[_imp_month_col])
                            if not _ym or _ym not in all_months:
                                _skipped_month += 1
                                continue

                            _amt = parse_amount(_ir[_imp_amount_col])
                            if _amt is None:
                                _amt = 0.0

                            _rg_type = _clean_text(_ir[_imp_rg_type_col]) if _imp_rg_type_col != "(none)" else ""
                            _rg = _clean_text(_ir[_imp_rg_col]) if _imp_rg_col != "(none)" else ""
                            _wbs = _clean_text(_ir[_imp_wbs_col]) if _imp_wbs_col != "(none)" else ""
                            _mcr_no = _clean_text(_ir[_imp_mcr_no_col]) if _imp_mcr_no_col != "(none)" else ""
                            _mcr_name = _clean_text(_ir[_imp_mcr_name_col]) if _imp_mcr_name_col != "(none)" else ""
                            _hours = parse_amount(_ir[_imp_hours_col]) if _imp_hours_col != "(none)" else None
                            _rate = parse_amount(_ir[_imp_rate_col]) if _imp_rate_col != "(none)" else None

                            _rt = _rg_type.lower()
                            _ctype = "Labor cost" if _rt == "human" else "Direct cost"

                            _k = (_task_name, _ctype, _rg)
                            if _k not in _agg:
                                _agg[_k] = {
                                    "task_name": _task_name,
                                    "cost_type": _ctype,
                                    "resource_group": _rg,
                                    "months": {},
                                    "hours_sum": 0.0,
                                    "rate_weighted": 0.0,
                                    "rate_hours": 0.0,
                                    "rate_samples": [],
                                    "amount_total": 0.0,
                                    "mcr_no": _mcr_no,
                                    "mcr_name": _mcr_name,
                                    "wbs": _wbs,
                                    "rg_type": _rg_type,
                                }
                            _e = _agg[_k]
                            _e["months"][_ym] = float(_e["months"].get(_ym, 0.0) or 0.0) + float(_amt)
                            _e["amount_total"] += float(_amt)
                            if _hours is not None:
                                _e["hours_sum"] += float(_hours)
                            if _rate is not None:
                                if _hours is not None and float(_hours) != 0:
                                    _e["rate_weighted"] += float(_rate) * float(_hours)
                                    _e["rate_hours"] += float(_hours)
                                else:
                                    _e["rate_samples"].append(float(_rate))
                            if not _e["mcr_no"] and _mcr_no:
                                _e["mcr_no"] = _mcr_no
                            if not _e["mcr_name"] and _mcr_name:
                                _e["mcr_name"] = _mcr_name
                            if not _e["wbs"] and _wbs:
                                _e["wbs"] = _wbs
                            if not _e["rg_type"] and _rg_type:
                                _e["rg_type"] = _rg_type

                        _imp_tasks = 0
                        _imp_vals = 0
                        for _e in _agg.values():
                            _new_tid = db.add_plan_task(
                                project_id,
                                _e["task_name"],
                                _e["cost_type"],
                                _e["resource_group"],
                                "",
                            )
                            db.add_plan_audit(project_id, _new_tid, _e["task_name"], "", "", "", "import", current_user)
                            _imp_tasks += 1

                            _is_human = str(_e.get("rg_type", "") or "").strip().lower() == "human"
                            _calc_mode_import = "Calculated" if _is_human else "Direct"
                            db.upsert_plan_value(
                                _new_tid,
                                _calc_mode_store_key,
                                1.0 if _calc_mode_import == "Calculated" else 0.0,
                                current_user,
                            )
                            db.add_plan_audit(
                                project_id,
                                _new_tid,
                                _e["task_name"],
                                "_calc_mode",
                                "",
                                _calc_mode_import,
                                "import",
                                current_user,
                            )
                            _imp_vals += 1

                            _rate_final = None
                            if _imp_rate_col != "(none)":
                                if _e["rate_hours"] > 0:
                                    _rate_final = _e["rate_weighted"] / _e["rate_hours"]
                                elif _e["rate_samples"]:
                                    _rate_final = sum(_e["rate_samples"]) / len(_e["rate_samples"])

                            if _calc_mode_import == "Calculated":
                                _months_for_dist = sorted(_e["months"].keys()) if _e["months"] else list(all_months)
                                _calc_total = float(_e["amount_total"])
                                if _rate_final is not None and float(_e["hours_sum"]) != 0:
                                    _calc_total = float(_rate_final) * float(_e["hours_sum"])
                                _per_month = (_calc_total / len(_months_for_dist)) if _months_for_dist else 0.0
                                for _ym in _months_for_dist:
                                    db.upsert_plan_value(_new_tid, _ym, float(_per_month), current_user)
                                    db.add_plan_audit(project_id, _new_tid, _e["task_name"], _ym, 0, float(_per_month), "import", current_user)
                                    _imp_vals += 1
                                db.upsert_plan_value(_new_tid, _total_key, float(_calc_total), current_user)
                                db.add_plan_audit(project_id, _new_tid, _e["task_name"], _total_key, 0, float(_calc_total), "import", current_user)
                                _imp_vals += 1
                            else:
                                for _ym, _v in _e["months"].items():
                                    if _v != 0:
                                        db.upsert_plan_value(_new_tid, _ym, float(_v), current_user)
                                        db.add_plan_audit(project_id, _new_tid, _e["task_name"], _ym, 0, float(_v), "import", current_user)
                                        _imp_vals += 1

                                _direct_total = float(sum(float(_v or 0.0) for _v in _e["months"].values()))
                                db.upsert_plan_value(_new_tid, _total_key, _direct_total, current_user)
                                db.add_plan_audit(project_id, _new_tid, _e["task_name"], _total_key, 0, _direct_total, "import", current_user)
                                _imp_vals += 1

                            if _imp_hours_col != "(none)" and _e["hours_sum"] != 0:
                                db.upsert_plan_value(_new_tid, _hours_key, float(_e["hours_sum"]), current_user)
                                db.add_plan_audit(project_id, _new_tid, _e["task_name"], _hours_key, 0, float(_e["hours_sum"]), "import", current_user)
                                _imp_vals += 1

                            if _imp_rate_col != "(none)":
                                if _rate_final is not None:
                                    db.upsert_plan_value(_new_tid, _rate_key, float(_rate_final), current_user)
                                    db.add_plan_audit(project_id, _new_tid, _e["task_name"], _rate_key, 0, float(_rate_final), "import", current_user)
                                    _imp_vals += 1

                            if _imp_mcr_no_col != "(none)" and _e["mcr_no"]:
                                db.upsert_plan_text_value(_new_tid, _mcr_no_key, _e["mcr_no"], current_user)
                                db.add_plan_audit(project_id, _new_tid, _e["task_name"], _mcr_no_key, "", _e["mcr_no"], "import", current_user)
                                _imp_vals += 1
                            if _imp_mcr_name_col != "(none)" and _e["mcr_name"]:
                                db.upsert_plan_text_value(_new_tid, _mcr_name_key, _e["mcr_name"], current_user)
                                db.add_plan_audit(project_id, _new_tid, _e["task_name"], _mcr_name_key, "", _e["mcr_name"], "import", current_user)
                                _imp_vals += 1
                            if _imp_wbs_col != "(none)" and _e["wbs"]:
                                db.upsert_plan_text_value(_new_tid, _wbs_key, _e["wbs"], current_user)
                                db.add_plan_audit(project_id, _new_tid, _e["task_name"], _wbs_key, "", _e["wbs"], "import", current_user)
                                _imp_vals += 1
                            if _imp_rg_type_col != "(none)" and _e["rg_type"]:
                                db.upsert_plan_text_value(_new_tid, _rg_type_key, _e["rg_type"], current_user)
                                db.add_plan_audit(project_id, _new_tid, _e["task_name"], _rg_type_key, "", _e["rg_type"], "import", current_user)
                                _imp_vals += 1

                        st.success(f"Imported {_imp_tasks} tasks with {_imp_vals} values from row-based file.")
                        if _skipped_empty:
                            st.warning(f"Skipped {_skipped_empty} rows with empty task.")
                        if _skipped_month:
                            st.warning(f"Skipped {_skipped_month} rows with invalid/out-of-range Year-Month.")
                        st.session_state.pop("plan_data_editor", None)
                        st.rerun()

            except Exception as _imp_ex:
                st.error(f"Import error: {_imp_ex}")

    # ════════════════════════════════════════════════════════════════════════
    # TAB: Baselines
    # ════════════════════════════════════════════════════════════════════════
    with tab_baselines:
        st.markdown(
            "Freeze the current budget plan as a named baseline. "
            "Baselines are read-only snapshots that can be downloaded for MCR or archival."
        )
        with st.expander("🧊 3.3.1 Create / Update Baseline", expanded=True):
            _common_bl = ["BP26", "CF01", "CF02", "CF03", "CF04", "CF05",
                          "CF06", "CF07", "CF08", "CF09", "CF10", "CF11", "CF12", "Custom..."]
            with st.form("create_baseline_form"):
                _bl1, _bl2 = st.columns(2)
                _bl_sel    = _bl1.selectbox("Baseline name", _common_bl, key="bl_name_select")
                _bl_custom = _bl2.text_input("Custom name (if 'Custom...' selected)", key="bl_name_custom")
                if st.form_submit_button("🧊 Freeze Current Plan as Baseline"):
                    if not current_user:
                        st.error("Please set your name for the audit trail.")
                    else:
                        _bl_name = _bl_custom.strip() if _bl_sel == "Custom..." else _bl_sel
                        if not _bl_name:
                            st.error("Baseline name required.")
                        else:
                            _snap = {
                                "created_by": current_user,
                                "project_name": project["name"],
                                "tasks": plan_df.to_dict(orient="records"),
                            }
                            _bl_result = db.create_plan_baseline(
                                project_id, _bl_name, json.dumps(_snap), current_user
                            )
                            db.add_plan_audit(
                                project_id, None, "", "", "", _bl_name, "baseline", current_user
                            )
                            _verb = "Created" if _bl_result == "created" else "Updated"
                            st.success(f"✅ {_verb} baseline: **{_bl_name}**")
                            st.rerun()

        _baselines = db.get_plan_baselines(project_id)
        if _baselines:
            st.markdown(f"**3.3.2 Existing baselines ({len(_baselines)}):**")
            for _bl in _baselines:
                with st.expander(
                    f"🧊 {_bl['baseline_name']} — {_bl['created_at'][:10]} by {_bl['created_by'] or '(unknown)'}"
                ):
                    _full_bl = db.get_plan_baseline(project_id, _bl["baseline_name"])
                    if _full_bl:
                        try:
                            _snap_data = json.loads(_full_bl["snapshot_json"])
                            _snap_tasks = _snap_data.get("tasks", [])
                            _snap_df = (
                                pd.DataFrame(_snap_tasks).drop(columns=["_task_id"], errors="ignore")
                                if _snap_tasks else pd.DataFrame()
                            )
                            if not _snap_df.empty:
                                st.dataframe(_snap_df, hide_index=True, use_container_width=True)
                                _bl_buf = BytesIO()
                                with pd.ExcelWriter(_bl_buf, engine="openpyxl") as _bl_ew:
                                    _snap_df.to_excel(_bl_ew, index=False, sheet_name=_bl["baseline_name"][:31])
                                    _apply_excel_currency_format(_bl_ew.sheets[_bl["baseline_name"][:31]], _snap_df)
                                st.download_button(
                                    f"📥 Download {_bl['baseline_name']} as Excel",
                                    data=_bl_buf.getvalue(),
                                    file_name=f"baseline_{_bl['baseline_name']}_{project['name'].replace(' ', '_')}.xlsx",
                                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                    key=f"dl_baseline_{_bl['id']}",
                                )
                            else:
                                st.info("Empty snapshot.")
                        except Exception as _bl_ex:
                            st.error(f"Error loading baseline: {_bl_ex}")
                    if st.button(
                        f"🗑️ Delete baseline '{_bl['baseline_name']}'", key=f"del_bl_{_bl['id']}"
                    ):
                        db.delete_plan_baseline(_bl["id"])
                        st.success("Baseline deleted.")
                        st.rerun()
        else:
            st.info("No baselines yet. Use the form above to freeze the current plan.")

    # ════════════════════════════════════════════════════════════════════════
    # TAB: Columns
    # ════════════════════════════════════════════════════════════════════════
    with tab_columns:
        st.markdown(
            "Month columns are derived automatically from the project start/end dates. "
            "Add custom columns below (e.g. headcount, contingency %, notes)."
        )
        st.markdown(f"**3.4.1 Month columns:** {', '.join(f'`{_month_label(m)}`' for m in all_months)}")
        st.markdown("---")
        st.markdown("**3.4.2 Custom columns:**")
        _dtype_options = ["decimal", "integer", "currency_eur", "text"]
        _dtype_labels = {
            "decimal": "decimal",
            "integer": "integer",
            "currency_eur": "currency (EUR)",
            "text": "text",
        }

        def _format_dtype(_dtype_key):
            return _dtype_labels.get(_dtype_key, _dtype_key)

        with st.form("add_col_form"):
            _cc1, _cc2, _cc3 = st.columns(3)
            _new_cl = _cc1.text_input("Column Label *", placeholder="e.g. Headcount FTE")
            _new_ck = _cc2.text_input("Column key (auto if blank)", placeholder="e.g. headcount_fte")
            _new_dt = _cc3.selectbox(
                "Data Type",
                _dtype_options,
                key="new_col_data_type",
                format_func=_format_dtype,
            )
            if st.form_submit_button("➕ Add Column"):
                if not _new_cl.strip():
                    st.error("Column label is required.")
                else:
                    _ck_auto = default_plan_column_key(_new_cl.strip(), _new_ck.strip())
                    db.add_plan_column(project_id, _ck_auto, _new_cl.strip(), data_type=_new_dt)
                    st.success(f"Added column: **{_new_cl.strip()}**")
                    st.rerun()

        if _custom_cols_meta:
            for _cc in _custom_cols_meta:
                _cca, _ccb, _ccc, _ccd = st.columns([4, 2, 1, 1])
                _is_standard_col = str(_cc.get("col_type") or "").lower() == "standard"
                _std_note = " · standard" if _is_standard_col else ""
                _cca.write(f"**{_cc['col_label']}** (key: `{_cc['col_key']}`){_std_note}")
                _dtype_val = (_cc.get("data_type") or "decimal").lower()
                _dtype_idx = _dtype_options.index(_dtype_val) if _dtype_val in _dtype_options else 0
                _new_dtype_val = _ccb.selectbox(
                    "Data Type",
                    _dtype_options,
                    index=_dtype_idx,
                    key=f"col_dtype_{_cc['id']}",
                    label_visibility="collapsed",
                    format_func=_format_dtype,
                    disabled=_is_standard_col,
                )
                if _ccc.button("💾 Type", key=f"save_col_dtype_{_cc['id']}", disabled=_is_standard_col):
                    db.update_plan_column_data_type(_cc["id"], _new_dtype_val)
                    st.success(f"Updated data type: {_cc['col_label']} -> {_new_dtype_val}")
                    st.rerun()
                if _ccd.button("🗑️ Delete", key=f"del_col_{_cc['id']}", disabled=_is_standard_col):
                    db.delete_plan_column(_cc["id"])
                    st.success(f"Deleted column: {_cc['col_label']}")
                    st.rerun()
        else:
            st.info("No custom columns added yet.")

    # ════════════════════════════════════════════════════════════════════════
    # TAB: Audit Log
    # ════════════════════════════════════════════════════════════════════════
    with tab_audit:
        st.markdown("3.5.1 Full history of all plan changes — who changed what and when.")
        _audit_rows = db.get_plan_audit_log(project_id, limit=500)
        if _audit_rows:
            _df_audit = pd.DataFrame(_audit_rows)[
                ["changed_at", "changed_by", "action", "task_name", "col_key", "old_value", "new_value"]
            ].rename(columns={
                "changed_at": "When",
                "changed_by": "Who",
                "action": "Action",
                "task_name": "Task",
                "col_key": "Field / Column",
                "old_value": "Old Value",
                "new_value": "New Value",
            })
            _al_f1, _al_f2 = st.columns(2)
            _al_users   = sorted(_df_audit["Who"].dropna().unique().tolist())
            _al_actions = sorted(_df_audit["Action"].dropna().unique().tolist())
            _sel_users   = _al_f1.multiselect("Filter by Who", _al_users, default=_al_users, key="audit_who")
            _sel_actions = _al_f2.multiselect("Filter by Action", _al_actions, default=_al_actions, key="audit_action")
            _df_audit_f = _df_audit[
                _df_audit["Who"].isin(_sel_users) & _df_audit["Action"].isin(_sel_actions)
            ]
            st.dataframe(_df_audit_f, hide_index=True, use_container_width=True)
        else:
            st.info("No audit log entries yet for this project.")
# ════════════════════════════════════════════════════════════════════════════
# 4. ACTUALS
# ════════════════════════════════════════════════════════════════════════════
elif page == "📥 4. Actuals":
    st.title("📥 4. Actuals Entry")
    st.caption("Reference: 4.1 Manual Entry | 4.2 Import | 4.3 Mapping | 4.4 View Actuals")
    project_id, project = select_project()
    if not project_id:
        st.stop()

    tab1, tab2, tab3, tab4 = st.tabs([
        "✏️ 4.1 Manual Entry",
        "📂 4.2 Import from CSV/Excel (MCR)",
        "🗺️ 4.3 Mapping",
        "👀 4.4 View Actuals",
    ])

    with tab1:
        with st.form("add_actual_form"):
            c1, c2, c3 = st.columns(3)
            category = c1.selectbox("Category", CATEGORIES)
            amount = c2.number_input("Amount (€)", min_value=0.0, step=10.0)
            date = c3.date_input("Date", value=datetime.date.today())
            description = st.text_input("Description")
            if st.form_submit_button("Add Actual"):
                db.add_actual(project_id, category, description, amount, str(date), "Manual")
                st.success("Actual entry added!")
                st.rerun()

    with tab2:
        import_cost_tab, import_labour_tab = st.tabs([
            "💳 4.2.1 Other Cost Actuals Import",
            "👷 4.2.2 Employee (Labour) Actuals Import",
        ])

        with import_cost_tab:
            st.markdown("Upload non-labour cost actuals file (materials, travel, services, software, etc.).")
            last_cost_import = db.get_last_import_run(project_id, "cost_actuals")
            if last_cost_import:
                st.info(
                    f"Last cost file import: {last_cost_import.get('file_name') or '-'} | "
                    f"Rows: {last_cost_import.get('row_count', 0)} | "
                    f"Imported at: {last_cost_import.get('imported_at')}"
                )
            uploaded_cost = st.file_uploader("Upload cost actuals file", type=["csv", "xlsx", "xls"], key="cost_actuals_upload")
            if uploaded_cost:
                try:
                    df_up = pd.read_csv(uploaded_cost) if uploaded_cost.name.lower().endswith(".csv") else pd.read_excel(uploaded_cost)
                    st.write("Preview (first 5 rows):", df_up.head())

                    cols = ["(none)"] + list(df_up.columns)
                    default_amount = guess_column(df_up.columns, ["amount", "cost", "value", "actuals", "actual amount", "booked amount"])
                    default_task_name = guess_column(df_up.columns, ["task", "task name", "work package", "activity"])
                    default_booking_year = guess_column(df_up.columns, ["booking year", "year", "fiscal year"])
                    default_booking_month = guess_column(df_up.columns, ["booking month", "month", "fiscal month", "period month"])
                    default_fin_document = guess_column(df_up.columns, ["financial document", "document", "document number", "invoice", "invoice number"])
                    default_fin_posting_date = guess_column(df_up.columns, ["financial document posting date", "posting date", "document date", "invoice date", "issue date"])
                    default_project_no = guess_column(df_up.columns, ["project no", "project_no", "project", "project number"])
                    default_category = guess_column(df_up.columns, ["category", "cost category", "cost type", "type"])
                    default_wbs_number = guess_column(df_up.columns, ["wbs", "wbs number", "wbs element", "wbs no"])
                    default_rg = guess_column(df_up.columns, ["resource group", "resource_group", "rg", "team", "cost center"])

                    profiles = db.get_import_profiles("actuals_cost")
                    profile_names = [p["profile_name"] for p in profiles]
                    selected_profile = st.selectbox("Cost import profile", ["(none)"] + profile_names, key="cost_profile_select")
                    selected_settings = next((p["settings"] for p in profiles if p["profile_name"] == selected_profile), {}) if selected_profile != "(none)" else {}

                    mc1, mc2, mc3, mc4, mc5 = st.columns(5)
                    col_map = {}
                    pref_amount = selected_settings.get("col_map", {}).get("amount", default_amount)
                    pref_task_name = selected_settings.get("col_map", {}).get("task_name", default_task_name)
                    pref_booking_year = selected_settings.get("col_map", {}).get("booking_year", default_booking_year)
                    pref_booking_month = selected_settings.get("col_map", {}).get("booking_month", default_booking_month)
                    pref_fin_document = selected_settings.get("col_map", {}).get("financial_document", default_fin_document)
                    pref_fin_posting_date = selected_settings.get("col_map", {}).get("financial_document_posting_date", default_fin_posting_date)
                    pref_project_no = selected_settings.get("col_map", {}).get("project_no", default_project_no)
                    pref_category = selected_settings.get("col_map", {}).get("category", default_category)
                    pref_wbs_number = selected_settings.get("col_map", {}).get("wbs_number", default_wbs_number)
                    pref_rg = selected_settings.get("col_map", {}).get("resource_group", default_rg)

                    col_map["resource_group"] = mc1.selectbox("Resource group", cols, index=cols.index(pref_rg) if pref_rg in cols else 0, key="cost_map_rg")
                    col_map["project_no"] = mc2.selectbox("Project no.", cols, index=cols.index(pref_project_no) if pref_project_no in cols else 0, key="cost_map_project")
                    col_map["wbs_number"] = mc3.selectbox("WBS Number", cols, index=cols.index(pref_wbs_number) if pref_wbs_number in cols else 0, key="cost_map_wbs")
                    col_map["task_name"] = mc4.selectbox("Task name", cols, index=cols.index(pref_task_name) if pref_task_name in cols else 0, key="cost_map_task")
                    col_map["amount"] = mc5.selectbox("Cost (EUR)", cols, index=cols.index(pref_amount) if pref_amount in cols else 0, key="cost_map_amt")

                    oc1, oc2, oc3, oc4, oc5 = st.columns(5)
                    col_map["booking_year"] = oc1.selectbox("Booking year", cols, index=cols.index(pref_booking_year) if pref_booking_year in cols else 0, key="cost_map_book_year")
                    col_map["booking_month"] = oc2.selectbox("Booking month", cols, index=cols.index(pref_booking_month) if pref_booking_month in cols else 0, key="cost_map_book_month")
                    col_map["financial_document"] = oc3.selectbox("Financial document", cols, index=cols.index(pref_fin_document) if pref_fin_document in cols else 0, key="cost_map_fin_doc")
                    col_map["financial_document_posting_date"] = oc4.selectbox("Financial document posting date", cols, index=cols.index(pref_fin_posting_date) if pref_fin_posting_date in cols else 0, key="cost_map_fin_posting_date")
                    col_map["category"] = oc5.selectbox("Category", cols, index=cols.index(pref_category) if pref_category in cols else 0, key="cost_map_category")

                    cc1, cc2 = st.columns(2)
                    default_category_if_missing = cc1.selectbox("Default category if missing", CATEGORIES, index=CATEGORIES.index(selected_settings.get("default_category_if_missing", "Other")) if selected_settings.get("default_category_if_missing", "Other") in CATEGORIES else CATEGORIES.index("Other"), key="cost_default_cat")
                    amount_mode = cc2.selectbox("Amount sign handling", ["Keep as in file", "Convert to positive (absolute)", "Invert sign"], index=["Keep as in file", "Convert to positive (absolute)", "Invert sign"].index(selected_settings.get("amount_mode", "Keep as in file")) if selected_settings.get("amount_mode", "Keep as in file") in ["Keep as in file", "Convert to positive (absolute)", "Invert sign"] else 0, key="cost_amt_mode")

                    pc1, pc2, pc3 = st.columns([2, 1, 1])
                    profile_name_input = pc1.text_input("Cost profile name", value=selected_profile if selected_profile != "(none)" else "", key="cost_profile_name")
                    if pc2.button("💾 Save Cost Profile", key="save_cost_profile"):
                        if profile_name_input.strip():
                            db.save_import_profile(profile_name_input.strip(), {"col_map": col_map, "default_category_if_missing": default_category_if_missing, "amount_mode": amount_mode}, "actuals_cost")
                            st.success("Cost profile saved.")
                            st.rerun()
                    if pc3.button("🗑️ Delete Cost Profile", key="del_cost_profile") and selected_profile != "(none)":
                        db.delete_import_profile(selected_profile, "actuals_cost")
                        st.success("Cost profile deleted.")
                        st.rerun()

                    preview_rows = []
                    for _, row in df_up.iterrows():
                        rg_val = str(row[col_map["resource_group"]]).strip() if col_map["resource_group"] != "(none)" else ""
                        project_no_val = str(row[col_map["project_no"]]).strip() if col_map["project_no"] != "(none)" else ""
                        wbs_number_val = str(row[col_map["wbs_number"]]).strip() if col_map["wbs_number"] != "(none)" else ""
                        task_name_val = str(row[col_map["task_name"]]).strip() if col_map["task_name"] != "(none)" else ""
                        booking_year_val = str(row[col_map["booking_year"]]).strip() if col_map["booking_year"] != "(none)" else ""
                        booking_month_val = str(row[col_map["booking_month"]]).strip() if col_map["booking_month"] != "(none)" else ""
                        financial_document_val = str(row[col_map["financial_document"]]).strip() if col_map["financial_document"] != "(none)" else ""
                        financial_document_posting_date_val = str(row[col_map["financial_document_posting_date"]]).strip() if col_map["financial_document_posting_date"] != "(none)" else ""
                        category_val = str(row[col_map["category"]]).strip() if col_map["category"] != "(none)" else ""
                        rg_val = "" if rg_val.lower() == "nan" else rg_val
                        project_no_val = "" if project_no_val.lower() == "nan" else project_no_val
                        wbs_number_val = "" if wbs_number_val.lower() == "nan" else wbs_number_val
                        task_name_val = "" if task_name_val.lower() == "nan" else task_name_val
                        booking_year_val = "" if booking_year_val.lower() == "nan" else booking_year_val
                        booking_month_val = "" if booking_month_val.lower() == "nan" else booking_month_val
                        financial_document_val = "" if financial_document_val.lower() == "nan" else financial_document_val
                        financial_document_posting_date_val = "" if financial_document_posting_date_val.lower() == "nan" else financial_document_posting_date_val
                        category_val = "" if category_val.lower() == "nan" else category_val
                        category_val = category_val or default_category_if_missing

                        amt = parse_amount(row[col_map["amount"]]) if col_map["amount"] != "(none)" else None
                        if amt is not None:
                            if amount_mode == "Convert to positive (absolute)":
                                amt = abs(amt)
                            elif amount_mode == "Invert sign":
                                amt = -amt

                        dt = str(datetime.date.today())
                        try:
                            by = int(float(booking_year_val)) if booking_year_val else None
                            bm = int(float(booking_month_val)) if booking_month_val else None
                            if by and bm and 1 <= bm <= 12:
                                dt = f"{by:04d}-{bm:02d}-01"
                        except Exception:
                            dt = str(datetime.date.today())

                        desc_parts = []
                        if task_name_val:
                            desc_parts.append(task_name_val)
                        if financial_document_val:
                            desc_parts.append(f"FinDoc: {financial_document_val}")
                        if financial_document_posting_date_val:
                            desc_parts.append(f"PostingDate: {financial_document_posting_date_val}")
                        desc = " | ".join(desc_parts)

                        preview_rows.append({
                            "Date": dt,
                            "Task name": task_name_val,
                            "Resource group": rg_val,
                            "Project no.": project_no_val,
                            "WBS Number": wbs_number_val,
                            "Cost (EUR)": amt,
                            "Booking year": booking_year_val,
                            "Booking month": booking_month_val,
                            "Financial document": financial_document_val,
                            "Financial document posting date": financial_document_posting_date_val,
                            "Category": category_val,
                            "Description": desc,
                        })

                    edited_preview = st.data_editor(
                        pd.DataFrame(preview_rows),
                        use_container_width=True,
                        hide_index=True,
                        num_rows="dynamic",
                        key="cost_import_preview",
                        column_config={
                            "Date": st.column_config.TextColumn("Date (YYYY-MM-DD)"),
                            "Task name": st.column_config.TextColumn("Task name"),
                            "Resource group": st.column_config.TextColumn("Resource group"),
                            "Project no.": st.column_config.TextColumn("Project no."),
                            "WBS Number": st.column_config.TextColumn("WBS Number"),
                            "Cost (EUR)": st.column_config.NumberColumn("Cost (EUR)", step=1.0),
                            "Booking year": st.column_config.TextColumn("Booking year"),
                            "Booking month": st.column_config.TextColumn("Booking month"),
                            "Financial document": st.column_config.TextColumn("Financial document"),
                            "Financial document posting date": st.column_config.TextColumn("Financial document posting date"),
                            "Category": st.column_config.TextColumn("Category"),
                            "Description": st.column_config.TextColumn("Description"),
                        },
                    )
                    import_only_positive = st.checkbox("Import only positive amounts", value=True, key="cost_positive_only")

                    if st.button("Import Cost Preview Rows", key="import_cost_preview"):
                        imported, skipped = 0, 0
                        db.delete_actuals_by_source(project_id, "MCR Import (Cost)")
                        edited_preview["Cost (EUR)"] = pd.to_numeric(edited_preview["Cost (EUR)"], errors="coerce")
                        for _, prow in edited_preview.iterrows():
                            amt = prow["Cost (EUR)"]
                            if pd.isna(amt) or (import_only_positive and float(amt) <= 0):
                                skipped += 1
                                continue
                            cat = str(prow.get("Category", "") or "").strip()
                            if not cat or cat.lower() == "nan":
                                cat = default_category_if_missing
                            dt = parse_date(prow["Date"])
                            task_name_val = "" if pd.isna(prow.get("Task name", "")) else str(prow.get("Task name", "")).strip()
                            rg_val = "" if pd.isna(prow.get("Resource group", "")) else str(prow.get("Resource group", "")).strip()
                            project_no_val = "" if pd.isna(prow.get("Project no.", "")) else str(prow.get("Project no.", "")).strip()
                            wbs_number_val = "" if pd.isna(prow.get("WBS Number", "")) else str(prow.get("WBS Number", "")).strip()
                            financial_document_val = "" if pd.isna(prow.get("Financial document", "")) else str(prow.get("Financial document", "")).strip()
                            financial_document_posting_date_val = "" if pd.isna(prow.get("Financial document posting date", "")) else str(prow.get("Financial document posting date", "")).strip()
                            desc = "" if pd.isna(prow.get("Description", "")) else str(prow.get("Description", "")).strip()
                            if not desc:
                                desc_parts = []
                                if task_name_val:
                                    desc_parts.append(task_name_val)
                                if financial_document_val:
                                    desc_parts.append(f"FinDoc: {financial_document_val}")
                                if financial_document_posting_date_val:
                                    desc_parts.append(f"PostingDate: {financial_document_posting_date_val}")
                                desc = " | ".join(desc_parts)
                            db.add_actual(
                                project_id,
                                cat,
                                desc,
                                float(amt),
                                dt,
                                "MCR Import (Cost)",
                                task_name=task_name_val or None,
                                resource_group=rg_val or None,
                                project_no=project_no_val or None,
                                import_file=uploaded_cost.name if uploaded_cost else None,
                                wbs_number=wbs_number_val or None,
                                financial_document=financial_document_val or None,
                                financial_document_posting_date=financial_document_posting_date_val or None,
                            )
                            imported += 1
                        db.log_import_run(project_id, "cost_actuals", uploaded_cost.name if uploaded_cost else "", imported)
                        st.success(f"Imported {imported} cost rows.")
                        if skipped:
                            st.warning(f"Skipped {skipped} rows.")
                        st.rerun()
                except Exception as e:
                    st.error(f"Cost import error: {e}")

            st.markdown("---")
            with st.expander("4.2.1.1 Raw other cost actual entries"):
                _cost_actuals = db.get_actuals(project_id)
                _cost_actuals = [
                    r for r in _cost_actuals
                    if str(r.get("source") or "") == "MCR Import (Cost)"
                ]
                if not _cost_actuals:
                    st.info("No imported other cost actual entries yet.")
                else:
                    _cost_raw_df = pd.DataFrame(_cost_actuals)
                    _cost_raw_cols = [
                        c for c in [
                            "date",
                            "category",
                            "task_name",
                            "resource_group",
                            "project_no",
                            "wbs_number",
                            "financial_document",
                            "financial_document_posting_date",
                            "description",
                            "amount",
                            "source",
                            "import_file",
                        ]
                        if c in _cost_raw_df.columns
                    ]
                    _cost_display = _cost_raw_df[_cost_raw_cols].rename(columns={
                        "date": "Date",
                        "category": "Category",
                        "task_name": "Task Name",
                        "resource_group": "Resource Group",
                        "project_no": "Project no.",
                        "wbs_number": "WBS Number",
                        "financial_document": "Financial document",
                        "financial_document_posting_date": "Financial document posting date",
                        "description": "Description",
                        "amount": "Amount (€)",
                        "source": "Source",
                        "import_file": "Import File",
                    })
                    _cost_filter_cols = [
                        c for c in ["Category", "Task Name", "Resource Group", "Project no.", "Source", "Import File"]
                        if c in _cost_display.columns
                    ]
                    _cost_total_cols = [c for c in ["Amount (€)"] if c in _cost_display.columns]
                    render_table_view(
                        _cost_display,
                        key_prefix="actuals_cost_raw_entries",
                        filter_columns=_cost_filter_cols,
                        total_columns=_cost_total_cols,
                        show_totals=True,
                        hide_index=True,
                        currency_columns=_cost_total_cols,
                    )

        with import_labour_tab:
            st.markdown("Upload labour actuals file. This flow uses employee/resource-group/project mapping to derive task/description.")
            last_labour_import = db.get_last_import_run(project_id, "labour_actuals")
            if last_labour_import:
                st.info(
                    f"Last labour file import: {last_labour_import.get('file_name') or '-'} | "
                    f"Rows: {last_labour_import.get('row_count', 0)} | "
                    f"Imported at: {last_labour_import.get('imported_at')}"
                )
            else:
                st.caption("No labour file imported yet for this project.")
            uploaded = st.file_uploader("Upload labour actuals file", type=["csv", "xlsx", "xls"], key="labour_actuals_upload")
            if uploaded:
                try:
                    df_up = pd.read_csv(uploaded) if uploaded.name.lower().endswith(".csv") else pd.read_excel(uploaded)
                    st.write("Preview (first 5 rows):", df_up.head())

                    col_map = {}
                    st.markdown("**4.2.2.1 Map your labour file columns to app input fields:**")
                    cols = ["(none)"] + list(df_up.columns)
                    default_amount = guess_column(df_up.columns, ["cost (eur)", "cost", "amount", "value", "actual amount", "booked amount"])
                    default_booking_year = guess_column(df_up.columns, ["booking year", "year", "fiscal year"])
                    default_booking_month = guess_column(df_up.columns, ["booking month", "month", "fiscal month", "period month"])
                    default_general_comment = guess_column(df_up.columns, ["general comment", "comment", "note", "text"])
                    default_reason_corr = guess_column(df_up.columns, ["reason for correction", "correction reason", "reason"])
                    default_project_no = guess_column(df_up.columns, ["project no", "project_no", "project", "project number", "wbs", "wbs element"])
                    default_employee = guess_column(df_up.columns, ["employee", "employee name", "name", "resource", "person"])
                    default_rg = guess_column(df_up.columns, ["resource group", "resource_group", "rg", "team", "cost center"])

                    profiles = db.get_import_profiles("actuals_labour")
                    profile_names = [p["profile_name"] for p in profiles]
                    selected_profile = st.selectbox("Labour import profile", ["(none)"] + profile_names, index=0, key="labour_profile_select")
                    selected_settings = next((p["settings"] for p in profiles if p["profile_name"] == selected_profile), {}) if selected_profile != "(none)" else {}

                    mc1, mc2, mc3, mc4 = st.columns(4)
                    pref_amount = selected_settings.get("col_map", {}).get("amount", default_amount)
                    pref_booking_year = selected_settings.get("col_map", {}).get("booking_year", default_booking_year)
                    pref_booking_month = selected_settings.get("col_map", {}).get("booking_month", default_booking_month)
                    pref_general_comment = selected_settings.get("col_map", {}).get("general_comment", default_general_comment)
                    pref_reason_corr = selected_settings.get("col_map", {}).get("reason_for_correction", default_reason_corr)
                    pref_project_no = selected_settings.get("col_map", {}).get("project_no", default_project_no)
                    pref_employee = selected_settings.get("col_map", {}).get("employee", default_employee)
                    pref_rg = selected_settings.get("col_map", {}).get("resource_group", default_rg)

                    col_map["employee"] = mc1.selectbox("Employee", cols, index=cols.index(pref_employee) if pref_employee in cols else 0, key="lab_map_employee")
                    col_map["resource_group"] = mc2.selectbox("Resource group", cols, index=cols.index(pref_rg) if pref_rg in cols else 0, key="lab_map_rg")
                    col_map["project_no"] = mc3.selectbox("Project no.", cols, index=cols.index(pref_project_no) if pref_project_no in cols else 0, key="lab_map_project")
                    col_map["amount"] = mc4.selectbox("Cost (EUR)", cols, index=cols.index(pref_amount) if pref_amount in cols else 0, key="lab_map_amt")

                    ec1, ec2, ec3 = st.columns(3)
                    col_map["booking_year"] = ec1.selectbox("Booking year", cols, index=cols.index(pref_booking_year) if pref_booking_year in cols else 0, key="lab_map_book_year")
                    col_map["booking_month"] = ec2.selectbox("Booking month", cols, index=cols.index(pref_booking_month) if pref_booking_month in cols else 0, key="lab_map_book_month")
                    col_map["general_comment"] = ec3.selectbox("General comment", cols, index=cols.index(pref_general_comment) if pref_general_comment in cols else 0, key="lab_map_gen_comment")

                    col_map["reason_for_correction"] = st.selectbox(
                        "Reason for correction",
                        cols,
                        index=cols.index(pref_reason_corr) if pref_reason_corr in cols else 0,
                        key="lab_map_reason_corr",
                    )

                    oc1 = st.columns(1)[0]
                    pref_amount_mode = selected_settings.get("amount_mode", "Keep as in file")
                    amount_mode = oc1.selectbox("Amount sign handling", ["Keep as in file", "Convert to positive (absolute)", "Invert sign"], index=["Keep as in file", "Convert to positive (absolute)", "Invert sign"].index(pref_amount_mode) if pref_amount_mode in ["Keep as in file", "Convert to positive (absolute)", "Invert sign"] else 0, key="lab_amt_mode")

                    pc1, pc2, pc3 = st.columns([2, 1, 1])
                    profile_name_input = pc1.text_input("Labour profile name", value=selected_profile if selected_profile != "(none)" else "", key="lab_profile_name")
                    save_profile_clicked = pc2.button("💾 Save Labour Profile", key="save_lab_profile")
                    delete_profile_clicked = pc3.button("🗑️ Delete Labour Profile", key="del_lab_profile")

                    current_profile_settings = {
                        "col_map": {
                            "employee": col_map["employee"],
                            "resource_group": col_map["resource_group"],
                            "project_no": col_map["project_no"],
                            "amount": col_map["amount"],
                            "booking_year": col_map["booking_year"],
                            "booking_month": col_map["booking_month"],
                            "general_comment": col_map["general_comment"],
                            "reason_for_correction": col_map["reason_for_correction"],
                        },
                        "amount_mode": amount_mode,
                    }

                    if save_profile_clicked:
                        if profile_name_input.strip():
                            db.save_import_profile(profile_name_input.strip(), current_profile_settings, "actuals_labour")
                            st.success(f"Profile '{profile_name_input.strip()}' saved.")
                            st.rerun()
                        else:
                            st.error("Enter a profile name before saving.")
                    if delete_profile_clicked and selected_profile != "(none)":
                        db.delete_import_profile(selected_profile, "actuals_labour")
                        st.success(f"Profile '{selected_profile}' deleted.")
                        st.rerun()

                    st.info("🗺️ Employee-to-task mapping has moved to the **Mapping** tab.")

                    preview_rows = []
                    for _, row in df_up.iterrows():
                        employee_val = str(row[col_map["employee"]]).strip() if col_map["employee"] != "(none)" else ""
                        project_no_val = str(row[col_map["project_no"]]).strip() if col_map["project_no"] != "(none)" else ""
                        rg_val = str(row[col_map["resource_group"]]).strip() if col_map["resource_group"] != "(none)" else ""
                        booking_year_val = str(row[col_map["booking_year"]]).strip() if col_map["booking_year"] != "(none)" else ""
                        booking_month_val = str(row[col_map["booking_month"]]).strip() if col_map["booking_month"] != "(none)" else ""
                        general_comment_val = str(row[col_map["general_comment"]]).strip() if col_map["general_comment"] != "(none)" else ""
                        reason_corr_val = str(row[col_map["reason_for_correction"]]).strip() if col_map["reason_for_correction"] != "(none)" else ""
                        employee_val = "" if employee_val.lower() == "nan" else employee_val
                        project_no_val = "" if project_no_val.lower() == "nan" else project_no_val
                        rg_val = "" if rg_val.lower() == "nan" else rg_val
                        booking_year_val = "" if booking_year_val.lower() == "nan" else booking_year_val
                        booking_month_val = "" if booking_month_val.lower() == "nan" else booking_month_val
                        general_comment_val = "" if general_comment_val.lower() == "nan" else general_comment_val
                        reason_corr_val = "" if reason_corr_val.lower() == "nan" else reason_corr_val
                        amt = parse_amount(row[col_map["amount"]]) if col_map["amount"] != "(none)" else None
                        if amt is not None:
                            if amount_mode == "Convert to positive (absolute)":
                                amt = abs(amt)
                            elif amount_mode == "Invert sign":
                                amt = -amt

                        # Date is derived from booking year/month where possible.
                        dt = str(datetime.date.today())
                        try:
                            by = int(float(booking_year_val)) if booking_year_val else None
                            bm = int(float(booking_month_val)) if booking_month_val else None
                            if by and bm and 1 <= bm <= 12:
                                dt = f"{by:04d}-{bm:02d}-01"
                        except Exception:
                            dt = str(datetime.date.today())

                        desc = ""
                        mapped_task_name, mapped_task_desc, mapping_status = "", "", "Not mapped"
                        if employee_val:
                            mapping_row = db.resolve_labour_task_mapping(project_no_val, employee_val, rg_val)
                            if mapping_row:
                                mapped_task_name = mapping_row.get("task_name", "") or ""
                                mapped_task_desc = mapping_row.get("task_description", "") or ""
                                mapping_status = "Mapped"

                        desc_parts = []
                        if mapped_task_name and mapped_task_desc:
                            desc_parts.append(f"{mapped_task_name} - {mapped_task_desc}")
                        elif mapped_task_name or mapped_task_desc:
                            desc_parts.append(mapped_task_name or mapped_task_desc)
                        if general_comment_val:
                            desc_parts.append(f"Comment: {general_comment_val}")
                        if reason_corr_val:
                            desc_parts.append(f"Correction: {reason_corr_val}")
                        desc = " | ".join(desc_parts)

                        preview_rows.append({
                            "Date": dt,
                            "Employee": employee_val,
                            "Resource group": rg_val,
                            "Project no.": project_no_val,
                            "Cost (EUR)": amt,
                            "Booking year": booking_year_val,
                            "Booking month": booking_month_val,
                            "General comment": general_comment_val,
                            "Reason for correction": reason_corr_val,
                            "Task Name": mapped_task_name,
                            "Task Description": mapped_task_desc,
                            "Description": desc,
                            "Mapping Status": mapping_status,
                        })

                    preview_df = pd.DataFrame(preview_rows)
                    st.markdown("**4.2.2.2 Import Preview (editable before save):**")
                    edited_preview = st.data_editor(
                        preview_df,
                        use_container_width=True,
                        hide_index=True,
                        num_rows="dynamic",
                        column_config={
                            "Date": st.column_config.TextColumn("Date (YYYY-MM-DD)"),
                            "Employee": st.column_config.TextColumn("Employee"),
                            "Resource group": st.column_config.TextColumn("Resource group"),
                            "Project no.": st.column_config.TextColumn("Project no."),
                            "Cost (EUR)": st.column_config.NumberColumn("Cost (EUR)", step=1.0),
                            "Booking year": st.column_config.TextColumn("Booking year"),
                            "Booking month": st.column_config.TextColumn("Booking month"),
                            "General comment": st.column_config.TextColumn("General comment"),
                            "Reason for correction": st.column_config.TextColumn("Reason for correction"),
                            "Task Name": st.column_config.TextColumn("Task Name"),
                            "Task Description": st.column_config.TextColumn("Task Description"),
                            "Description": st.column_config.TextColumn("Description"),
                            "Mapping Status": st.column_config.TextColumn("Mapping Status"),
                        },
                        key="actuals_import_preview",
                    )

                    c_imp1, c_imp2 = st.columns(2)
                    import_only_positive = c_imp1.checkbox("Import only positive amounts", value=True, key="lab_positive_only")
                    skip_blank_desc = c_imp2.checkbox("Allow blank descriptions", value=True, key="lab_allow_blank_desc")

                    if st.button("Import Labour Preview Rows", key="import_lab_preview"):
                        imported, skipped = 0, 0
                        edited_preview["Cost (EUR)"] = pd.to_numeric(edited_preview["Cost (EUR)"], errors="coerce")

                        # Overwrite behaviour: each new labour file replaces previous labour imports.
                        db.delete_actuals_by_source(project_id, "MCR Import (Labour)")

                        for _, prow in edited_preview.iterrows():
                            amt = prow["Cost (EUR)"]
                            if pd.isna(amt) or (import_only_positive and float(amt) <= 0):
                                skipped += 1
                                continue
                            task_name = "" if pd.isna(prow.get("Task Name", "")) else str(prow.get("Task Name", "")).strip()
                            task_desc = "" if pd.isna(prow.get("Task Description", "")) else str(prow.get("Task Description", "")).strip()
                            base_desc = "" if pd.isna(prow.get("Description", "")) else str(prow.get("Description", "")).strip()
                            final_desc = f"{task_name} - {task_desc}" if task_name and task_desc else (task_name or task_desc or base_desc)
                            if not skip_blank_desc and not final_desc:
                                skipped += 1
                                continue
                            cat = "Labour"
                            dt = parse_date(prow["Date"])
                            employee_name = "" if pd.isna(prow.get("Employee", "")) else str(prow.get("Employee", "")).strip()
                            resource_group = "" if pd.isna(prow.get("Resource group", "")) else str(prow.get("Resource group", "")).strip()
                            project_no = "" if pd.isna(prow.get("Project no.", "")) else str(prow.get("Project no.", "")).strip()
                            db.add_actual(
                                project_id,
                                cat,
                                final_desc,
                                float(amt),
                                dt,
                                "MCR Import (Labour)",
                                task_name=task_name or None,
                                employee_name=employee_name or None,
                                resource_group=resource_group or None,
                                project_no=project_no or None,
                                import_file=uploaded.name if uploaded else None,
                            )
                            imported += 1
                        db.log_import_run(project_id, "labour_actuals", uploaded.name if uploaded else "", imported)
                        st.success(f"Imported {imported} labour rows.")
                        if skipped:
                            st.warning(f"Skipped {skipped} rows due to validation rules.")
                        st.rerun()
                except Exception as e:
                    st.error(f"Labour import error: {e}")

            st.markdown("---")
            with st.expander("4.2.3 Raw actual entries"):
                raw_actuals = db.get_actuals(project_id)
                if not raw_actuals:
                    st.info("No actual entries yet.")
                else:
                    df_raw = pd.DataFrame(raw_actuals)
                    raw_cols = [c for c in ["date", "category", "task_name", "employee_name", "resource_group", "project_no", "wbs_number", "financial_document", "financial_document_posting_date", "description", "amount", "source", "import_file"] if c in df_raw.columns]
                    df_display = df_raw[raw_cols].rename(columns={
                        "date": "Date",
                        "category": "Category",
                        "task_name": "Task Name",
                        "employee_name": "Employee",
                        "resource_group": "Resource Group",
                        "project_no": "Project no.",
                        "wbs_number": "WBS Number",
                        "financial_document": "Financial document",
                        "financial_document_posting_date": "Financial document posting date",
                        "description": "Description",
                        "amount": "Amount (€)",
                        "source": "Source",
                        "import_file": "Import File",
                    })
                    raw_filter_cols = [c for c in ["Category", "Task Name", "Employee", "Resource Group", "Source", "Import File"] if c in df_display.columns]
                    raw_total_cols = [c for c in ["Amount (€)"] if c in df_display.columns]
                    render_table_view(
                        df_display,
                        key_prefix="actuals_raw_entries",
                        filter_columns=raw_filter_cols,
                        total_columns=raw_total_cols,
                        show_totals=True,
                        hide_index=True,
                        currency_columns=raw_total_cols,
                    )

    # ── Show actuals table ──
    actuals = db.get_actuals(project_id)
    if actuals:
        st.markdown("---")
    with tab3:
        st.subheader("🗺️ 4.3.1 Employee to Task Mapping")
        st.caption("Map employees (and optionally project no. / resource group) to task names. Applied automatically during labour import.")
        if st.session_state.get("labour_mapping_save_msg"):
            st.success(st.session_state.pop("labour_mapping_save_msg"))
        st.caption("Use this when labour exports do not include direct task/description. Mapping is applied during import preview.")
        mappings = db.get_labour_task_mappings(active_only=False)
        if mappings:
            map_df = pd.DataFrame(mappings)[["id", "project_no", "employee_name", "resource_group", "task_name", "task_description", "is_active", "updated_at"]].rename(columns={"id": "ID", "project_no": "Project no.", "employee_name": "Employee Name", "resource_group": "Resource Group", "task_name": "Task Name", "task_description": "Task Description", "is_active": "Active", "updated_at": "Updated"})

            _map_filter_df = map_df.copy()
            _map_filter_df["Resource Group"] = _map_filter_df["Resource Group"].fillna("").astype(str).str.strip()
            _map_filter_df["Task Name"] = _map_filter_df["Task Name"].fillna("").astype(str).str.strip()
            _map_filter_df["Resource Group (filter)"] = _map_filter_df["Resource Group"].replace("", "(blank)")
            _map_filter_df["Task Name (filter)"] = _map_filter_df["Task Name"].replace("", "(blank)")

            _all_rg = sorted(_map_filter_df["Resource Group (filter)"].unique().tolist())
            _all_task_names = sorted(_map_filter_df["Task Name (filter)"].unique().tolist())
            _f1, _f2 = st.columns(2)
            _sel_rg = _f1.multiselect(
                "Filter by Resource group",
                _all_rg,
                default=_all_rg,
                key="labour_mapping_filter_resource_group",
            )
            _sel_task_names = _f2.multiselect(
                "Filter by Task name",
                _all_task_names,
                default=_all_task_names,
                key="labour_mapping_filter_task_name",
            )

            if _sel_rg:
                _map_filter_df = _map_filter_df[_map_filter_df["Resource Group (filter)"].isin(_sel_rg)].copy()
            else:
                _map_filter_df = _map_filter_df.iloc[0:0].copy()

            if _sel_task_names:
                _map_filter_df = _map_filter_df[_map_filter_df["Task Name (filter)"].isin(_sel_task_names)].copy()
            else:
                _map_filter_df = _map_filter_df.iloc[0:0].copy()

            map_editor_df = _map_filter_df[["ID", "Project no.", "Employee Name", "Resource Group", "Task Name", "Task Description", "Active", "Updated"]].copy()
            map_editor_df["Delete"] = False
            st.caption("Edit cells directly. Tick Delete for rows to remove, then click Apply Table Changes.")
            edited_map_df = st.data_editor(
                map_editor_df,
                use_container_width=True,
                hide_index=True,
                num_rows="fixed",
                disabled=["ID", "Updated"],
                column_config={
                    "ID": st.column_config.NumberColumn("ID"),
                    "Project no.": st.column_config.TextColumn("Project no."),
                    "Employee Name": st.column_config.TextColumn("Employee Name"),
                    "Resource Group": st.column_config.TextColumn("Resource Group"),
                    "Task Name": st.column_config.TextColumn("Task Name"),
                    "Task Description": st.column_config.TextColumn("Task Description"),
                    "Active": st.column_config.CheckboxColumn("Active"),
                    "Updated": st.column_config.TextColumn("Updated"),
                    "Delete": st.column_config.CheckboxColumn("Delete"),
                },
                key="labour_mapping_editor",
            )

            if st.button("💾 Apply Table Changes", key="apply_mapping_table_changes"):
                try:
                    original_by_id = {int(r["ID"]): r for _, r in map_df.iterrows()}
                    updated_count, deleted_count, backfilled_count, skipped_count = 0, 0, 0, 0

                    for _, row in edited_map_df.iterrows():
                        mapping_id = int(row["ID"])
                        if bool(row.get("Delete", False)):
                            db.delete_labour_task_mapping(mapping_id)
                            deleted_count += 1
                            continue

                        employee_name = "" if pd.isna(row.get("Employee Name", "")) else str(row.get("Employee Name", "")).strip()
                        task_name = "" if pd.isna(row.get("Task Name", "")) else str(row.get("Task Name", "")).strip()
                        if not employee_name or not task_name:
                            skipped_count += 1
                            continue

                        project_no = "" if pd.isna(row.get("Project no.", "")) else str(row.get("Project no.", "")).strip()
                        resource_group = "" if pd.isna(row.get("Resource Group", "")) else str(row.get("Resource Group", "")).strip()
                        task_desc = "" if pd.isna(row.get("Task Description", "")) else str(row.get("Task Description", "")).strip()
                        is_active = bool(row.get("Active", False))

                        orig = original_by_id.get(mapping_id)
                        changed = (
                            str(orig.get("Project no.", "") or "").strip() != project_no
                            or str(orig.get("Employee Name", "") or "").strip() != employee_name
                            or str(orig.get("Resource Group", "") or "").strip() != resource_group
                            or str(orig.get("Task Name", "") or "").strip() != task_name
                            or str(orig.get("Task Description", "") or "").strip() != task_desc
                            or bool(orig.get("Active", False)) != is_active
                        )
                        if not changed:
                            continue

                        old_project_no = str(orig.get("Project no.", "") or "").strip()
                        old_employee_name = str(orig.get("Employee Name", "") or "").strip()
                        old_resource_group = str(orig.get("Resource Group", "") or "").strip()
                        old_task_name = str(orig.get("Task Name", "") or "").strip()

                        db.update_labour_task_mapping(mapping_id, project_no, employee_name, resource_group, task_name, task_desc, is_active=is_active)
                        # 1) Remap rows that used the old mapping task (task rename/edit case).
                        backfilled_count += db.apply_labour_mapping_to_actuals(
                            old_project_no,
                            old_employee_name,
                            old_resource_group,
                            task_name,
                            previous_task_name=old_task_name,
                        )
                        # 2) Also apply to currently unmapped rows on the new key.
                        backfilled_count += db.apply_labour_mapping_to_actuals(
                            project_no,
                            employee_name,
                            resource_group,
                            task_name,
                        )
                        updated_count += 1

                    if updated_count or deleted_count:
                        st.success(f"Applied changes. Updated: {updated_count}, Deleted: {deleted_count}")
                    else:
                        st.info("No table changes detected.")
                    if backfilled_count:
                        st.info(f"Applied mappings to {backfilled_count} existing labour actual row(s).")
                    if skipped_count:
                        st.warning(f"Skipped {skipped_count} row(s) with missing Employee Name or Task Name.")
                    st.rerun()
                except Exception as e:
                    st.error(f"Failed to apply table changes: {e}")
        else:
            st.info("No labour mappings yet.")
        if st.session_state.get("labour_mapping_save_msg"):
            st.success(st.session_state.pop("labour_mapping_save_msg"))

        st.markdown("**4.3.2 Import mapping table (first pass):**")
        mapping_upload = st.file_uploader("Upload labour mapping file", type=["xlsx", "xls", "csv"], key="labour_mapping_upload", help="Expected fields: Project no., Employee, Resource group, Task name.")
        if mapping_upload:
            try:
                map_src_df = pd.read_csv(mapping_upload) if mapping_upload.name.lower().endswith(".csv") else pd.read_excel(mapping_upload)
                st.write("Mapping file preview:", map_src_df.head())
                map_cols = ["(none)"] + list(map_src_df.columns)
                d_project = guess_column(map_src_df.columns, ["project no", "project_no", "project", "project number", "wbs"])
                d_emp = guess_column(map_src_df.columns, ["employee", "employee name", "name", "resource"])
                d_rg = guess_column(map_src_df.columns, ["resource group", "resource_group", "rg", "team"])
                d_task = guess_column(map_src_df.columns, ["task name", "task", "work package"])
                d_desc = guess_column(map_src_df.columns, ["task description", "description", "comment", "note"])
                im1, im2, im3, im4, im5 = st.columns(5)
                map_project_col = im1.selectbox("Project no. column", map_cols, index=map_cols.index(d_project) if d_project in map_cols else 0, key="map_project_col")
                map_emp_col = im2.selectbox("Employee Name column", map_cols, index=map_cols.index(d_emp) if d_emp in map_cols else 0, key="map_emp_col")
                map_rg_col = im3.selectbox("Resource Group column", map_cols, index=map_cols.index(d_rg) if d_rg in map_cols else 0, key="map_rg_col")
                map_task_col = im4.selectbox("Task Name column", map_cols, index=map_cols.index(d_task) if d_task in map_cols else 0, key="map_task_col")
                map_desc_col = im5.selectbox("Task Description column", map_cols, index=map_cols.index(d_desc) if d_desc in map_cols else 0, key="map_desc_col")
                import_active = st.checkbox("Imported mappings are active", value=True, key="map_import_active")
                if st.button("⬇️ Import Mapping Table", key="import_mapping_btn"):
                    imported_map, skipped_map, backfilled_total = 0, 0, 0
                    for _, mr in map_src_df.iterrows():
                        project_no = "" if map_project_col == "(none)" else str(mr[map_project_col]).strip()
                        employee_name = "" if map_emp_col == "(none)" else str(mr[map_emp_col]).strip()
                        resource_group = "" if map_rg_col == "(none)" else str(mr[map_rg_col]).strip()
                        task_name = "" if map_task_col == "(none)" else str(mr[map_task_col]).strip()
                        task_desc = "" if map_desc_col == "(none)" else str(mr[map_desc_col]).strip()
                        project_no = "" if project_no.lower() == "nan" else project_no
                        employee_name = "" if employee_name.lower() == "nan" else employee_name
                        resource_group = "" if resource_group.lower() == "nan" else resource_group
                        task_name = "" if task_name.lower() == "nan" else task_name
                        task_desc = "" if task_desc.lower() == "nan" else task_desc
                        if not employee_name or not task_name:
                            skipped_map += 1
                            continue
                        db.upsert_labour_task_mapping(project_no, employee_name, resource_group, task_name, task_desc, 0, 0, 0, import_active)
                        backfilled_total += db.apply_labour_mapping_to_actuals(project_no, employee_name, resource_group, task_name)
                        imported_map += 1
                    st.success(f"Imported/updated {imported_map} mapping rows.")
                    if backfilled_total:
                        st.info(f"Applied mappings to {backfilled_total} existing unmapped labour actual row(s).")
                    if skipped_map:
                        st.warning(f"Skipped {skipped_map} rows (missing Employee Name or Task Name).")
                    st.rerun()
            except Exception as map_ex:
                st.error(f"Error reading mapping file: {map_ex}")

        st.markdown("**4.3.3 Manual labour mapping**")
        with st.form("labour_mapping_form"):
            lm1, lm2, lm3 = st.columns(3)
            map_project_no = lm1.text_input("Project no. (optional)")
            map_employee = lm2.text_input("Employee Name *")
            map_rg = lm3.text_input("Resource Group (optional)")
            lm4, lm5 = st.columns(2)
            map_task = lm4.text_input("Task Name *")
            map_task_desc = lm5.text_input("Task Description")
            map_active = st.checkbox("Active", value=True)
            if st.form_submit_button("💾 Save Labour Mapping"):
                if not map_employee.strip() or not map_task.strip():
                    st.error("Employee Name and Task Name are required.")
                else:
                    try:
                        _result = db.upsert_labour_task_mapping(
                            map_project_no.strip(),
                            map_employee.strip(),
                            map_rg.strip(),
                            map_task.strip(),
                            map_task_desc.strip(),
                            is_active=map_active,
                        )
                        _backfilled = db.apply_labour_mapping_to_actuals(map_project_no.strip(), map_employee.strip(), map_rg.strip(), map_task.strip())
                        _verb = "Added" if _result == "inserted" else "Updated"
                        st.session_state["labour_mapping_save_msg"] = f"✅ {_verb}: {map_employee.strip()} → {map_task.strip()} | Updated {_backfilled} existing actual row(s)"
                        st.session_state["labour_mapping_expander_open"] = True
                        st.rerun()
                    except Exception as _e:
                        st.error(f"Failed to save mapping: {_e}")

        st.markdown("---")
        st.subheader("⚠️ 4.3.4 Unmapped Labour Actuals")
        st.caption("These labour actual entries are missing a task assignment. Use mapping above to assign them to tasks.")
        
        # Get all labour actuals and filter for unmapped ones
        all_actuals = db.get_actuals(project_id)
        if all_actuals:
            df_all = pd.DataFrame(all_actuals)
            df_labour = df_all[df_all["category"].fillna("").str.lower() == "labour"].copy()
            
            # Filter for unmapped: task_name is null, empty, or contains default text
            if not df_labour.empty:
                df_unmapped = df_labour[
                    (df_labour["task_name"].isna()) | 
                    (df_labour["task_name"].astype(str).str.strip() == "") |
                    (df_labour["task_name"].astype(str).str.strip() == "[Unmapped Task]")
                ].copy()
                
                if not df_unmapped.empty:
                    df_unmapped["date"] = pd.to_datetime(df_unmapped["date"], errors="coerce").dt.strftime("%Y-%m-%d").fillna("")
                    unmapped_cols = [c for c in ["date", "employee_name", "resource_group", "project_no", "description", "amount", "source"] if c in df_unmapped.columns]
                    df_display_unmapped = df_unmapped[unmapped_cols].rename(columns={
                        "date": "Date",
                        "employee_name": "Employee",
                        "resource_group": "Resource Group",
                        "project_no": "Project no.",
                        "description": "Description",
                        "amount": "Amount (€)",
                        "source": "Source",
                    })
                    
                    # Display with summary
                    unmapped_count = len(df_unmapped)
                    unmapped_total = df_unmapped["amount"].astype(float).sum()
                    st.metric(f"Unmapped Labour Actuals", f"{unmapped_count} entries | € {unmapped_total:,.2f}")
                    st.dataframe(
                        df_display_unmapped.sort_values("Date", ascending=False),
                        hide_index=True,
                        use_container_width=True,
                        column_config={
                            "Date": st.column_config.TextColumn("Date"),
                            "Employee": st.column_config.TextColumn("Employee"),
                            "Resource Group": st.column_config.TextColumn("Resource Group"),
                            "Project no.": st.column_config.TextColumn("Project no."),
                            "Description": st.column_config.TextColumn("Description"),
                            "Amount (€)": st.column_config.NumberColumn("Amount (€)", format="€ %,.2f"),
                            "Source": st.column_config.TextColumn("Source"),
                        }
                    )

                    st.markdown("**4.3.4.1 Create mapping rule from unmapped actual**")
                    _df_unmapped_sel = df_unmapped.copy()
                    for _c in ["employee_name", "resource_group", "project_no", "description"]:
                        if _c in _df_unmapped_sel.columns:
                            _df_unmapped_sel[_c] = _df_unmapped_sel[_c].fillna("").astype(str)
                            _df_unmapped_sel.loc[_df_unmapped_sel[_c].str.lower() == "nan", _c] = ""
                    _df_unmapped_sel["amount"] = pd.to_numeric(_df_unmapped_sel.get("amount", 0), errors="coerce").fillna(0.0)
                    _df_unmapped_sel = _df_unmapped_sel.sort_values("date", ascending=False).reset_index(drop=True)

                    _row_options = []
                    for _idx, _r in _df_unmapped_sel.iterrows():
                        _row_options.append(
                            (
                                f"[{_idx+1}] {_r.get('date','')} | {_r.get('employee_name','(no employee)')} | "
                                f"{_r.get('project_no','-')} | {_r.get('resource_group','-')} | € {float(_r.get('amount', 0.0)):,.2f}",
                                _idx,
                            )
                        )

                    _sel_lbl = st.selectbox(
                        "Select unmapped actual row",
                        [x[0] for x in _row_options],
                        key="unmapped_map_row_select",
                    )
                    _sel_idx = next((x[1] for x in _row_options if x[0] == _sel_lbl), 0)
                    _sel_row = _df_unmapped_sel.iloc[_sel_idx]

                    _src_employee = str(_sel_row.get("employee_name", "") or "").strip()
                    _src_rg = str(_sel_row.get("resource_group", "") or "").strip()
                    _src_project_no = str(_sel_row.get("project_no", "") or "").strip()
                    _src_desc = str(_sel_row.get("description", "") or "").strip()

                    st.caption("Selected row preview (auto-updated):")
                    _mf1, _mf2, _mf3 = st.columns(3)
                    _mf1.markdown(f"**Employee:** {_src_employee or '-'}")
                    _mf2.markdown(f"**Project no.:** {_src_project_no or '-'}")
                    _mf3.markdown(f"**Resource group:** {_src_rg or '-'}")
                    if _src_desc:
                        st.caption(f"Source description: {_src_desc}")

                    _task1, _task2, _task3 = st.columns([2, 2, 1])
                    _new_task_name = _task1.text_input("Task Name *", key="unmapped_new_task_name")
                    _new_task_desc = _task2.text_input("Task Description", key="unmapped_new_task_desc")
                    _new_task_active = _task3.checkbox("Active", value=True, key="unmapped_new_task_active")

                    if st.button("➕ Create Mapping Rule", key="create_unmapped_mapping_btn"):
                        if not _src_employee:
                            st.error("Selected row has no Employee. Cannot create mapping rule.")
                        elif not _new_task_name.strip():
                            st.error("Task Name is required to create the mapping rule.")
                        else:
                            try:
                                _res = db.upsert_labour_task_mapping(
                                    _src_project_no,
                                    _src_employee,
                                    _src_rg,
                                    _new_task_name.strip(),
                                    _new_task_desc.strip(),
                                    is_active=_new_task_active,
                                )
                                _bf = db.apply_labour_mapping_to_actuals(
                                    _src_project_no,
                                    _src_employee,
                                    _src_rg,
                                    _new_task_name.strip(),
                                )
                                _verb = "Created" if _res == "inserted" else "Updated"
                                st.success(f"✅ {_verb} mapping rule and updated {_bf} existing labour actual row(s).")
                                st.rerun()
                            except Exception as _map_ex:
                                st.error(f"Failed to create mapping rule: {_map_ex}")
                else:
                    st.success("✓ All labour actuals are mapped to tasks!")
            else:
                st.info("No labour actuals in this project.")
        else:
            st.info("No actuals in this project.")

    with tab4:
        st.subheader("4.4.1 Actuals summary")
        df_a = pd.DataFrame(actuals)
        if df_a.empty:
            st.info("No actuals in this project.")
        else:
            df_a["amount"] = pd.to_numeric(df_a["amount"], errors="coerce").fillna(0.0)
            st.markdown(f"**Total Actuals: € {df_a['amount'].sum():,.2f}**")

            _df_summary = df_a.copy()
            _df_summary["Cost Type"] = _df_summary["category"].fillna("").astype(str).str.strip().str.lower().apply(
                lambda x: "Labor actuals" if x == "labour" else "Other actuals"
            )

            _sum_by_type = _df_summary.groupby("Cost Type", as_index=False)["amount"].sum().rename(columns={"amount": "Amount (€)"})
            _pie = px.pie(
                _sum_by_type,
                names="Cost Type",
                values="Amount (€)",
                title="Total Actuals Split",
                color="Cost Type",
                color_discrete_map={"Labor actuals": "#4C78A8", "Other actuals": "#F58518"},
            )
            _pie.update_traces(textposition="inside", texttemplate="%{label}<br>€ %{value:,.0f} (%{percent})")
            _pie.update_layout(height=300, margin=dict(l=10, r=10, t=45, b=10), legend_title_text="")

            _df_summary["Month"] = pd.to_datetime(_df_summary.get("date"), errors="coerce").dt.strftime("%Y-%m")
            _df_summary = _df_summary[_df_summary["Month"].notna()].copy()
            _month_stack = pd.DataFrame()
            _scol1, _scol2 = st.columns(2)
            with _scol1:
                st.plotly_chart(_pie, use_container_width=True)
            with _scol2:
                if _df_summary.empty:
                    st.info("No dated actuals available for monthly chart.")
                else:
                    _df_summary["MonthDate"] = pd.to_datetime(_df_summary["Month"] + "-01", errors="coerce")
                    _month_stack = (
                        _df_summary.groupby(["MonthDate", "Cost Type"], as_index=False)["amount"]
                        .sum()
                        .rename(columns={"amount": "Amount (€)"})
                    )
                    _month_stack = _month_stack[_month_stack["MonthDate"].notna()].copy()
                    _month_stack = _month_stack.sort_values("MonthDate")
                    _month_stack["Month"] = _month_stack["MonthDate"].dt.strftime("%b-%y")
                    _stack = px.bar(
                        _month_stack,
                        x="Month",
                        y="Amount (€)",
                        color="Cost Type",
                        barmode="stack",
                        title="Actuals by Month (Labor vs Other)",
                        color_discrete_map={"Labor actuals": "#4C78A8", "Other actuals": "#F58518"},
                    )
                    _stack.update_layout(
                        xaxis_title="Month",
                        yaxis_title="Amount (€)",
                        height=300,
                        margin=dict(l=10, r=10, t=45, b=10),
                        legend_title_text="",
                        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1.0),
                    )
                    st.plotly_chart(_stack, use_container_width=True)

            if not _month_stack.empty:
                _cum = _month_stack.pivot_table(
                    index="MonthDate",
                    columns="Cost Type",
                    values="Amount (€)",
                    aggfunc="sum",
                    fill_value=0.0,
                ).sort_index()
                for _ct in ["Labor actuals", "Other actuals"]:
                    if _ct not in _cum.columns:
                        _cum[_ct] = 0.0
                _cum = _cum[["Labor actuals", "Other actuals"]].cumsum().reset_index()
                _cum["Month"] = _cum["MonthDate"].dt.strftime("%b-%y")
                _cum_long = _cum.melt(
                    id_vars=["MonthDate", "Month"],
                    value_vars=["Labor actuals", "Other actuals"],
                    var_name="Cost Type",
                    value_name="Cumulative (€)",
                )
                _cum_chart = px.bar(
                    _cum_long,
                    x="Month",
                    y="Cumulative (€)",
                    color="Cost Type",
                    title="Cumulative Actuals by Month (Labor vs Other)",
                    color_discrete_map={"Labor actuals": "#4C78A8", "Other actuals": "#F58518"},
                )
                _cum_chart.update_layout(
                    xaxis_title="Month",
                    yaxis_title="Cumulative Amount (€)",
                    barmode="stack",
                    height=280,
                    margin=dict(l=10, r=10, t=45, b=10),
                    legend_title_text="",
                    legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1.0),
                )
                st.plotly_chart(_cum_chart, use_container_width=True)

            st.markdown("---")

            st.markdown("**4.4.2 Other Actuals by Task and Month (€):**")
            _df_other = df_a[df_a["category"].fillna("").str.lower() != "labour"].copy()
            if _df_other.empty:
                st.info("No non-labour actuals available.")
            elif "task_name" not in _df_other.columns:
                st.info("Task metadata is not available for Other actuals.")
            else:
                _df_other["Category"] = _df_other.get("category", "").fillna("").astype(str).str.strip()
                _df_other.loc[_df_other["Category"].eq(""), "Category"] = "(blank)"
                _all_categories = sorted(_df_other["Category"].astype(str).unique().tolist())
                _sel_categories = st.multiselect(
                    "Filter Other Category",
                    _all_categories,
                    default=_all_categories,
                    key="actuals_other_task_category_filter",
                )
                if _sel_categories:
                    _df_other = _df_other[_df_other["Category"].astype(str).isin(_sel_categories)].copy()
                else:
                    _df_other = _df_other.iloc[0:0].copy()

                if not _df_other.empty:
                    _df_other["Task"] = _df_other["task_name"].fillna("").replace("", "[Unmapped Task]")
                    _df_other["Month"] = pd.to_datetime(_df_other["date"], errors="coerce").dt.strftime("%Y-%m")
                    _df_other["Month"] = _df_other["Month"].fillna("Unknown")

                    _other_task_month = (
                        _df_other.groupby(["Task", "Month"], as_index=False)["amount"]
                        .sum()
                        .rename(columns={"amount": "Amount (€)"})
                    )
                    _other_task_pivot = _other_task_month.pivot_table(
                        index="Task",
                        columns="Month",
                        values="Amount (€)",
                        aggfunc="sum",
                        fill_value=0,
                    )
                    if not _other_task_pivot.empty:
                        _other_sorted_cols = sorted(_other_task_pivot.columns)
                        _other_task_pivot = _other_task_pivot[_other_sorted_cols]
                        _other_task_pivot["Total (€)"] = _other_task_pivot.sum(axis=1)
                        _other_task_table = _other_task_pivot.reset_index().rename(columns={"Task": "Task"})
                        if "actuals_other_task_drill_open" not in st.session_state:
                            st.session_state["actuals_other_task_drill_open"] = {}
                        _other_open_state = st.session_state["actuals_other_task_drill_open"]

                        _other_task_table = _other_task_table.sort_values("Total (€)", ascending=False).reset_index(drop=True)

                        _other_proj_col = "project_no" if "project_no" in _df_other.columns else None
                        _other_rg_col = "resource_group" if "resource_group" in _df_other.columns else None

                        _other_task_project_map = {}
                        _other_task_rg_map = {}
                        for _t, _grp in _df_other.groupby("Task"):
                            if _other_proj_col:
                                _other_task_project_map[_t] = set(_grp[_other_proj_col].dropna().astype(str).unique())
                            if _other_rg_col:
                                _other_task_rg_map[_t] = set(_grp[_other_rg_col].dropna().astype(str).unique())

                        _other_filter_tasks = sorted(_other_task_table["Task"].astype(str).unique().tolist())
                        _other_selected_tasks = st.multiselect(
                            "Filter Other Task",
                            _other_filter_tasks,
                            default=_other_filter_tasks,
                            key="actuals_other_task_month_filter_table",
                        )

                        _other_all_projects = sorted({p for ps in _other_task_project_map.values() for p in ps}) if _other_task_project_map else []
                        _other_fcols = st.columns(2)
                        if _other_all_projects:
                            _other_sel_projects = _other_fcols[0].multiselect(
                                "Filter Other Project no.",
                                _other_all_projects,
                                default=_other_all_projects,
                                key="actuals_other_task_proj_filter",
                            )
                        else:
                            _other_sel_projects = []

                        _other_all_rgs = sorted({r for rs in _other_task_rg_map.values() for r in rs}) if _other_task_rg_map else []
                        if _other_all_rgs:
                            _other_sel_rgs = _other_fcols[1].multiselect(
                                "Filter Other Resource group",
                                _other_all_rgs,
                                default=_other_all_rgs,
                                key="actuals_other_task_rg_filter",
                            )
                        else:
                            _other_sel_rgs = []

                        def _other_task_matches(t):
                            if t not in _other_selected_tasks:
                                return False
                            if _other_sel_projects and not _other_task_project_map.get(t, set()).intersection(_other_sel_projects):
                                return False
                            if _other_sel_rgs and not _other_task_rg_map.get(t, set()).intersection(_other_sel_rgs):
                                return False
                            return True

                        _other_filtered_tasks = _other_task_table[_other_task_table["Task"].map(_other_task_matches)].copy()
                        _other_all_month_cols = [c for c in _other_task_table.columns if c not in ["Task", "Total (€)"]]
                        _other_ym_cols = [c for c in _other_all_month_cols if re.match(r"^\d{4}-\d{2}$", str(c))]
                        _other_other_time_cols = [c for c in _other_all_month_cols if c not in _other_ym_cols]
                        _other_years = sorted({str(c)[:4] for c in _other_ym_cols})

                        _other_tf1, _other_tf2 = st.columns(2)
                        _other_sel_years = _other_tf1.multiselect(
                            "Filter Other Year",
                            _other_years,
                            default=_other_years,
                            key="actuals_other_task_year_filter",
                        )
                        _other_month_options = [m for m in _other_ym_cols if str(m)[:4] in _other_sel_years] + _other_other_time_cols
                        _other_sel_months = _other_tf2.multiselect(
                            "Filter Other Month",
                            _other_month_options,
                            default=_other_month_options,
                            key="actuals_other_task_month_column_filter",
                        )
                        _other_month_cols = _other_sel_months.copy()

                        _other_combined_rows = []
                        for _, _trow in _other_filtered_tasks.iterrows():
                            _task_name = _trow["Task"]
                            _task_open = bool(_other_open_state.get(_task_name, False))
                            _arrow = "\u25bc " if _task_open else "\u25ba "
                            _task_projs = _other_task_project_map.get(_task_name, set())
                            _task_rgs = _other_task_rg_map.get(_task_name, set())
                            _task_row = {
                                "Task": f"{_arrow}{_task_name}",
                                "Project no.": ", ".join(sorted(_task_projs)) if _task_projs else "",
                                "Resource group": "Various" if len(_task_rgs) > 1 else (next(iter(_task_rgs)) if _task_rgs else ""),
                                "Toggle": _task_open,
                                "_row_type": "task",
                                "_task": _task_name,
                            }
                            for _c in _other_month_cols:
                                _task_row[_c] = float(_trow[_c])
                            _task_row["Total (€)"] = sum(float(_trow[_c]) for _c in _other_month_cols) if _other_month_cols else 0.0
                            _other_combined_rows.append(_task_row)

                            if _task_open:
                                _df_task = _df_other[_df_other["Task"] == _task_name].copy()
                                _df_task["Month"] = pd.to_datetime(_df_task["date"], errors="coerce").dt.strftime("%Y-%m").fillna("Unknown")
                                _cat_month = (
                                    _df_task.groupby(["Category", "Month"], as_index=False)["amount"]
                                    .sum()
                                    .rename(columns={"amount": "Amount (€)"})
                                )
                                _cat_pivot = _cat_month.pivot_table(
                                    index="Category",
                                    columns="Month",
                                    values="Amount (€)",
                                    aggfunc="sum",
                                    fill_value=0,
                                )
                                if not _cat_pivot.empty:
                                    for _mc in _other_month_cols:
                                        if _mc not in _cat_pivot.columns:
                                            _cat_pivot[_mc] = 0.0
                                    _cat_pivot = _cat_pivot[_other_month_cols]
                                    _cat_pivot["Total (€)"] = _cat_pivot.sum(axis=1)
                                    for _cat_name, _crow in _cat_pivot.iterrows():
                                        _cat_rows = _df_task[_df_task["Category"] == _cat_name]
                                        _cat_proj = ", ".join(sorted(_cat_rows[_other_proj_col].dropna().astype(str).unique())) if _other_proj_col else ""
                                        _cat_rg = ", ".join(sorted(_cat_rows[_other_rg_col].dropna().astype(str).unique())) if _other_rg_col else ""
                                        _child_row = {
                                            "Task": f"\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u21b3 {_cat_name}",
                                            "Project no.": _cat_proj,
                                            "Resource group": _cat_rg,
                                            "Toggle": False,
                                            "_row_type": "category",
                                            "_task": _task_name,
                                        }
                                        for _c in _other_month_cols:
                                            _child_row[_c] = float(_crow[_c])
                                        _child_row["Total (€)"] = sum(float(_crow[_c]) for _c in _other_month_cols) if _other_month_cols else 0.0
                                        _other_combined_rows.append(_child_row)

                        _other_combined_df = pd.DataFrame(_other_combined_rows) if _other_combined_rows else pd.DataFrame(columns=["Task", "Project no.", "Resource group", "Toggle"] + _other_month_cols + ["Total (€)", "_row_type", "_task"])

                        _other_total_row = {"Task": "TOTAL", "Project no.": "", "Resource group": "", "Toggle": False, "_row_type": "total", "_task": ""}
                        for _c in _other_month_cols:
                            _other_total_row[_c] = pd.to_numeric(_other_filtered_tasks[_c], errors="coerce").fillna(0).sum() if _c in _other_filtered_tasks.columns else 0.0
                        _other_total_row["Total (€)"] = sum(float(_other_total_row[_c]) for _c in _other_month_cols) if _other_month_cols else 0.0
                        _other_combined_df = pd.concat([_other_combined_df, pd.DataFrame([_other_total_row])], ignore_index=True)

                        _other_display_df = _other_combined_df[["Task", "Project no.", "Resource group"] + _other_month_cols + ["Total (€)"]].copy()
                        import hashlib as _hl
                        _other_open_sig = "_".join(f"{k}={v}" for k, v in sorted(_other_open_state.items()))
                        _other_table_key = "aotm_" + _hl.md5(_other_open_sig.encode()).hexdigest()[:8]

                        st.caption("Click a task row to expand / collapse its category breakdown.")
                        _other_sel_result = st.dataframe(
                            _other_display_df,
                            hide_index=True,
                            use_container_width=True,
                            on_select="rerun",
                            selection_mode="single-row",
                            column_config={
                                "Task": st.column_config.TextColumn("Task"),
                                "Project no.": st.column_config.TextColumn("Project no."),
                                "Resource group": st.column_config.TextColumn("Resource group"),
                                **{c: st.column_config.NumberColumn(c, format="€ %,.2f") for c in _other_month_cols + ["Total (€)"]},
                            },
                            key=_other_table_key,
                        )
                        _other_sel_rows = _other_sel_result.selection.get("rows", []) if _other_sel_result and hasattr(_other_sel_result, "selection") else []
                        if _other_sel_rows:
                            _other_clicked_idx = _other_sel_rows[0]
                            if _other_clicked_idx < len(_other_combined_df):
                                _other_clicked_type = _other_combined_df.iloc[_other_clicked_idx]["_row_type"]
                                _other_clicked_task = _other_combined_df.iloc[_other_clicked_idx]["_task"]
                                if _other_clicked_type == "task" and _other_clicked_task:
                                    _other_open_state[_other_clicked_task] = not _other_open_state.get(_other_clicked_task, False)
                                    st.rerun()
                    else:
                        st.info("No Other task rows available after filters.")
                else:
                    st.info("No non-labour actuals in this project.")

            st.markdown("---")

            if "task_name" in df_a.columns:
                df_lab = df_a[df_a["category"].fillna("").str.lower() == "labour"].copy()
                if not df_lab.empty:
                    df_lab["Employee"] = df_lab.get("employee_name", "").fillna("").replace("", "(unknown employee)")
                    _all_employees = sorted(df_lab["Employee"].astype(str).unique().tolist())
                    _sel_employees = st.multiselect(
                        "Filter Employee",
                        _all_employees,
                        default=_all_employees,
                        key="actuals_task_employee_filter",
                    )
                    if _sel_employees:
                        df_lab = df_lab[df_lab["Employee"].astype(str).isin(_sel_employees)].copy()
                    else:
                        df_lab = df_lab.iloc[0:0].copy()

                if not df_lab.empty:
                    df_lab["Task"] = df_lab["task_name"].fillna("").replace("", "[Unmapped Task]")
                    df_lab["Month"] = pd.to_datetime(df_lab["date"], errors="coerce").dt.strftime("%Y-%m")
                    df_lab["Month"] = df_lab["Month"].fillna("Unknown")

                    task_month = (
                        df_lab.groupby(["Task", "Month"], as_index=False)["amount"]
                        .sum()
                        .rename(columns={"amount": "Amount (€)"})
                    )
                    task_pivot = task_month.pivot_table(
                        index="Task",
                        columns="Month",
                        values="Amount (€)",
                        aggfunc="sum",
                        fill_value=0,
                    )
                    if not task_pivot.empty:
                        sorted_cols = sorted(task_pivot.columns)
                        task_pivot = task_pivot[sorted_cols]
                        task_pivot["Total (€)"] = task_pivot.sum(axis=1)
                        st.markdown("**4.4.3 Labour Actuals by Task and Month (€):**")
                        task_table = task_pivot.reset_index().rename(columns={"Task": "Task"})
                        if "actuals_task_drill_open" not in st.session_state:
                            st.session_state["actuals_task_drill_open"] = {}
                        open_state = st.session_state["actuals_task_drill_open"]

                        task_table = task_table.sort_values("Total (€)", ascending=False).reset_index(drop=True)

                        _proj_col = "project_no" if "project_no" in df_lab.columns else None
                        _rg_col = "resource_group" if "resource_group" in df_lab.columns else None

                        task_project_map = {}
                        task_rg_map = {}
                        for _t, _grp in df_lab.groupby("Task"):
                            if _proj_col:
                                task_project_map[_t] = set(_grp[_proj_col].dropna().astype(str).unique())
                            if _rg_col:
                                task_rg_map[_t] = set(_grp[_rg_col].dropna().astype(str).unique())

                        filter_tasks = sorted(task_table["Task"].astype(str).unique().tolist())
                        selected_tasks = st.multiselect(
                            "Filter Task",
                            filter_tasks,
                            default=filter_tasks,
                            key="actuals_task_month_filter_table",
                        )

                        all_projects = sorted({p for ps in task_project_map.values() for p in ps}) if task_project_map else []
                        _fcols = st.columns(2)
                        if all_projects:
                            sel_projects = _fcols[0].multiselect(
                                "Filter Project no.",
                                all_projects,
                                default=all_projects,
                                key="actuals_task_proj_filter",
                            )
                        else:
                            sel_projects = []

                        all_rgs = sorted({r for rs in task_rg_map.values() for r in rs}) if task_rg_map else []
                        if all_rgs:
                            sel_rgs = _fcols[1].multiselect(
                                "Filter Resource group",
                                all_rgs,
                                default=all_rgs,
                                key="actuals_task_rg_filter",
                            )
                        else:
                            sel_rgs = []

                        def _task_matches(t):
                            if t not in selected_tasks:
                                return False
                            if sel_projects and not task_project_map.get(t, set()).intersection(sel_projects):
                                return False
                            if sel_rgs and not task_rg_map.get(t, set()).intersection(sel_rgs):
                                return False
                            return True

                        filtered_tasks = task_table[task_table["Task"].map(_task_matches)].copy()
                        _all_month_cols = [c for c in task_table.columns if c not in ["Task", "Total (€)"]]
                        _ym_cols = [c for c in _all_month_cols if re.match(r"^\d{4}-\d{2}$", str(c))]
                        _other_time_cols = [c for c in _all_month_cols if c not in _ym_cols]
                        _years = sorted({str(c)[:4] for c in _ym_cols})

                        _tf1, _tf2 = st.columns(2)
                        sel_years = _tf1.multiselect(
                            "Filter Year",
                            _years,
                            default=_years,
                            key="actuals_task_year_filter",
                        )
                        _month_options = [m for m in _ym_cols if str(m)[:4] in sel_years] + _other_time_cols
                        sel_months = _tf2.multiselect(
                            "Filter Month",
                            _month_options,
                            default=_month_options,
                            key="actuals_task_month_column_filter",
                        )
                        month_cols = sel_months.copy()

                        combined_rows = []
                        for _, trow in filtered_tasks.iterrows():
                            task_name = trow["Task"]
                            task_open = bool(open_state.get(task_name, False))
                            arrow = "\u25bc " if task_open else "\u25ba "
                            _task_projs = task_project_map.get(task_name, set())
                            _task_rgs = task_rg_map.get(task_name, set())
                            task_row = {
                                "Task": f"{arrow}{task_name}",
                                "Project no.": ", ".join(sorted(_task_projs)) if _task_projs else "",
                                "Resource group": "Various" if len(_task_rgs) > 1 else (next(iter(_task_rgs)) if _task_rgs else ""),
                                "Toggle": task_open,
                                "_row_type": "task",
                                "_task": task_name,
                            }
                            for c in month_cols:
                                task_row[c] = float(trow[c])
                            task_row["Total (€)"] = sum(float(trow[c]) for c in month_cols) if month_cols else 0.0
                            combined_rows.append(task_row)

                            if task_open:
                                df_task = df_lab[df_lab["Task"] == task_name].copy()
                                df_task["Month"] = pd.to_datetime(df_task["date"], errors="coerce").dt.strftime("%Y-%m").fillna("Unknown")
                                _emp_rg_col = "resource_group" if "resource_group" in df_task.columns else None
                                _emp_proj_col = "project_no" if "project_no" in df_task.columns else None
                                emp_month = (
                                    df_task.groupby(["Employee", "Month"], as_index=False)["amount"]
                                    .sum()
                                    .rename(columns={"amount": "Amount (€)"})
                                )
                                emp_pivot = emp_month.pivot_table(
                                    index="Employee",
                                    columns="Month",
                                    values="Amount (€)",
                                    aggfunc="sum",
                                    fill_value=0,
                                )
                                if not emp_pivot.empty:
                                    for mc in month_cols:
                                        if mc not in emp_pivot.columns:
                                            emp_pivot[mc] = 0.0
                                    emp_pivot = emp_pivot[month_cols]
                                    emp_pivot["Total (€)"] = emp_pivot.sum(axis=1)
                                    for emp_name, erow in emp_pivot.iterrows():
                                        _emp_rows = df_task[df_task["Employee"] == emp_name]
                                        _emp_proj = ", ".join(sorted(_emp_rows[_emp_proj_col].dropna().astype(str).unique())) if _emp_proj_col else ""
                                        _emp_rg = ", ".join(sorted(_emp_rows[_emp_rg_col].dropna().astype(str).unique())) if _emp_rg_col else ""
                                        child_row = {
                                            "Task": f"\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u21b3 {emp_name}",
                                            "Project no.": _emp_proj,
                                            "Resource group": _emp_rg,
                                            "Toggle": False,
                                            "_row_type": "employee",
                                            "_task": task_name,
                                        }
                                        for c in month_cols:
                                            child_row[c] = float(erow[c])
                                        child_row["Total (€)"] = sum(float(erow[c]) for c in month_cols) if month_cols else 0.0
                                        combined_rows.append(child_row)

                        combined_df = pd.DataFrame(combined_rows) if combined_rows else pd.DataFrame(columns=["Task", "Project no.", "Resource group", "Toggle"] + month_cols + ["Total (€)", "_row_type", "_task"])

                        total_row = {"Task": "TOTAL", "Project no.": "", "Resource group": "", "Toggle": False, "_row_type": "total", "_task": ""}
                        for c in month_cols:
                            total_row[c] = pd.to_numeric(filtered_tasks[c], errors="coerce").fillna(0).sum() if c in filtered_tasks.columns else 0.0
                        total_row["Total (€)"] = sum(float(total_row[c]) for c in month_cols) if month_cols else 0.0
                        combined_df = pd.concat([combined_df, pd.DataFrame([total_row])], ignore_index=True)

                        display_df = combined_df[["Task", "Project no.", "Resource group"] + month_cols + ["Total (€)"]].copy()
                        import hashlib as _hl
                        _open_sig = "_".join(f"{k}={v}" for k, v in sorted(open_state.items()))
                        _table_key = "atme_" + _hl.md5(_open_sig.encode()).hexdigest()[:8]

                        # Add expand/collapse all buttons
                        _btn_col1, _btn_col2, _btn_col3 = st.columns([1, 1, 2])
                        if _btn_col1.button("▼ Expand All", key="expand_all_tasks_443", use_container_width=True):
                            for task in filtered_tasks["Task"].unique():
                                open_state[str(task)] = True
                            st.rerun()
                        if _btn_col2.button("▶ Collapse All", key="collapse_all_tasks_443", use_container_width=True):
                            for task in filtered_tasks["Task"].unique():
                                open_state[str(task)] = False
                            st.rerun()

                        st.caption("Click a task row to expand / collapse its employee breakdown.")
                        sel_result = st.dataframe(
                            display_df,
                            hide_index=True,
                            use_container_width=True,
                            on_select="rerun",
                            selection_mode="single-row",
                            column_config={
                                "Task": st.column_config.TextColumn("Task"),
                                "Project no.": st.column_config.TextColumn("Project no."),
                                "Resource group": st.column_config.TextColumn("Resource group"),
                                **{c: st.column_config.NumberColumn(c, format="€ %,.2f") for c in month_cols + ["Total (€)"]},
                            },
                            key=_table_key,
                        )
                        _sel_rows = sel_result.selection.get("rows", []) if sel_result and hasattr(sel_result, "selection") else []
                        if _sel_rows:
                            _clicked_idx = _sel_rows[0]
                            if _clicked_idx < len(combined_df):
                                _clicked_type = combined_df.iloc[_clicked_idx]["_row_type"]
                                _clicked_task = combined_df.iloc[_clicked_idx]["_task"]
                                if _clicked_type == "task" and _clicked_task:
                                    open_state[_clicked_task] = not open_state.get(_clicked_task, False)
                                    st.rerun()

            st.markdown("---")
            with st.expander("📊 4.4.5 Labour Actuals by Project No and Month (€)"):
                _df_lab_pno = df_a[df_a["category"].fillna("").str.lower() == "labour"].copy()
                if _df_lab_pno.empty:
                    st.info("No labour actuals available.")
                else:
                    _df_lab_pno["Project no."] = _df_lab_pno.get("project_no", "").fillna("").astype(str).str.strip()
                    _df_lab_pno.loc[_df_lab_pno["Project no."].eq(""), "Project no."] = "(blank)"
                    _df_lab_pno["Month"] = pd.to_datetime(_df_lab_pno.get("date"), errors="coerce").dt.strftime("%Y-%m")
                    _df_lab_pno = _df_lab_pno[_df_lab_pno["Month"].notna()].copy()

                    if _df_lab_pno.empty:
                        st.info("No dated labour actuals available for monthly grouping.")
                    else:
                        _all_proj_no = sorted(_df_lab_pno["Project no."].astype(str).unique().tolist())
                        _sel_proj_no = st.multiselect(
                            "Filter Project no.",
                            _all_proj_no,
                            default=_all_proj_no,
                            key="actuals_projno_filter_445",
                        )
                        if _sel_proj_no:
                            _df_lab_pno = _df_lab_pno[_df_lab_pno["Project no."].isin(_sel_proj_no)].copy()
                        else:
                            _df_lab_pno = _df_lab_pno.iloc[0:0].copy()

                        _all_months = sorted(_df_lab_pno["Month"].astype(str).unique().tolist()) if not _df_lab_pno.empty else []
                        _years = sorted({m[:4] for m in _all_months}) if _all_months else []
                        _y1, _y2 = st.columns(2)
                        _sel_years = _y1.multiselect(
                            "Filter Year",
                            _years,
                            default=_years,
                            key="actuals_projno_year_filter_445",
                        )
                        _month_opts = [m for m in _all_months if (not _sel_years or m[:4] in _sel_years)]
                        _sel_months = _y2.multiselect(
                            "Filter Month",
                            _month_opts,
                            default=_month_opts,
                            key="actuals_projno_month_filter_445",
                        )
                        if _sel_months:
                            _df_lab_pno = _df_lab_pno[_df_lab_pno["Month"].isin(_sel_months)].copy()
                        else:
                            _df_lab_pno = _df_lab_pno.iloc[0:0].copy()

                        if _df_lab_pno.empty:
                            st.info("No rows after filters.")
                        else:
                            _grp = (
                                _df_lab_pno.groupby(["Project no.", "Month"], as_index=False)["amount"]
                                .sum()
                                .rename(columns={"amount": "Amount (€)"})
                            )
                            _pivot = _grp.pivot_table(
                                index="Project no.",
                                columns="Month",
                                values="Amount (€)",
                                aggfunc="sum",
                                fill_value=0.0,
                            )
                            _month_cols = sorted(_pivot.columns.tolist()) if len(_pivot.columns) else []
                            if _month_cols:
                                _pivot = _pivot[_month_cols]
                            _pivot["Total (€)"] = _pivot.sum(axis=1)
                            _tbl = _pivot.reset_index().sort_values("Total (€)", ascending=False)

                            _total_row = {"Project no.": "TOTAL"}
                            for _mc in _month_cols:
                                _total_row[_mc] = float(pd.to_numeric(_tbl[_mc], errors="coerce").fillna(0.0).sum())
                            _total_row["Total (€)"] = float(pd.to_numeric(_tbl["Total (€)"], errors="coerce").fillna(0.0).sum())
                            _tbl = pd.concat([_tbl, pd.DataFrame([_total_row])], ignore_index=True)

                            st.dataframe(
                                _tbl,
                                hide_index=True,
                                use_container_width=True,
                                column_config={
                                    "Project no.": st.column_config.TextColumn("Project no."),
                                    **{c: st.column_config.NumberColumn(c, format="€ %,.2f") for c in _month_cols + ["Total (€)"]},
                                },
                            )

            with st.expander("📊 4.4.6 Other Actuals by Project No and Month (€)"):
                _df_other_pno = df_a[df_a["category"].fillna("").str.lower() != "labour"].copy()
                if _df_other_pno.empty:
                    st.info("No other actuals available.")
                else:
                    _df_other_pno["Project no."] = _df_other_pno.get("project_no", "").fillna("").astype(str).str.strip()
                    _df_other_pno.loc[_df_other_pno["Project no."].eq(""), "Project no."] = "(blank)"
                    _df_other_pno["Month"] = pd.to_datetime(_df_other_pno.get("date"), errors="coerce").dt.strftime("%Y-%m")
                    _df_other_pno = _df_other_pno[_df_other_pno["Month"].notna()].copy()

                    if _df_other_pno.empty:
                        st.info("No dated other actuals available for monthly grouping.")
                    else:
                        _all_proj_no = sorted(_df_other_pno["Project no."].astype(str).unique().tolist())
                        _sel_proj_no = st.multiselect(
                            "Filter Other Project no.",
                            _all_proj_no,
                            default=_all_proj_no,
                            key="actuals_projno_filter_446",
                        )
                        if _sel_proj_no:
                            _df_other_pno = _df_other_pno[_df_other_pno["Project no."].isin(_sel_proj_no)].copy()
                        else:
                            _df_other_pno = _df_other_pno.iloc[0:0].copy()

                        _all_months = sorted(_df_other_pno["Month"].astype(str).unique().tolist()) if not _df_other_pno.empty else []
                        _years = sorted({m[:4] for m in _all_months}) if _all_months else []
                        _y1, _y2 = st.columns(2)
                        _sel_years = _y1.multiselect(
                            "Filter Other Year",
                            _years,
                            default=_years,
                            key="actuals_projno_year_filter_446",
                        )
                        _month_opts = [m for m in _all_months if (not _sel_years or m[:4] in _sel_years)]
                        _sel_months = _y2.multiselect(
                            "Filter Other Month",
                            _month_opts,
                            default=_month_opts,
                            key="actuals_projno_month_filter_446",
                        )
                        if _sel_months:
                            _df_other_pno = _df_other_pno[_df_other_pno["Month"].isin(_sel_months)].copy()
                        else:
                            _df_other_pno = _df_other_pno.iloc[0:0].copy()

                        if _df_other_pno.empty:
                            st.info("No rows after filters.")
                        else:
                            _grp = (
                                _df_other_pno.groupby(["Project no.", "Month"], as_index=False)["amount"]
                                .sum()
                                .rename(columns={"amount": "Amount (€)"})
                            )
                            _pivot = _grp.pivot_table(
                                index="Project no.",
                                columns="Month",
                                values="Amount (€)",
                                aggfunc="sum",
                                fill_value=0.0,
                            )
                            _month_cols = sorted(_pivot.columns.tolist()) if len(_pivot.columns) else []
                            if _month_cols:
                                _pivot = _pivot[_month_cols]
                            _pivot["Total (€)"] = _pivot.sum(axis=1)
                            _tbl = _pivot.reset_index().sort_values("Total (€)", ascending=False)

                            _total_row = {"Project no.": "TOTAL"}
                            for _mc in _month_cols:
                                _total_row[_mc] = float(pd.to_numeric(_tbl[_mc], errors="coerce").fillna(0.0).sum())
                            _total_row["Total (€)"] = float(pd.to_numeric(_tbl["Total (€)"], errors="coerce").fillna(0.0).sum())
                            _tbl = pd.concat([_tbl, pd.DataFrame([_total_row])], ignore_index=True)

                            st.dataframe(
                                _tbl,
                                hide_index=True,
                                use_container_width=True,
                                column_config={
                                    "Project no.": st.column_config.TextColumn("Project no."),
                                    **{c: st.column_config.NumberColumn(c, format="€ %,.2f") for c in _month_cols + ["Total (€)"]},
                                },
                            )

            with st.expander("🗑️ 4.4.4 Delete an actual entry"):
                del_options = {}
                for r in actuals:
                    _emp = str(r.get("employee_name") or "").strip() or "-"
                    _rg = str(r.get("resource_group") or "").strip() or "-"
                    _label = (
                        f"[{r['id']}] {r['date']} - {r['category']} | "
                        f"Emp: {_emp} | RG: {_rg} | (€{r['amount']:,.0f})"
                    )
                    del_options[_label] = r["id"]
                sel = st.selectbox("Select entry to delete", list(del_options.keys()))
                if st.button("Delete selected entry"):
                    db.delete_actual(del_options[sel])
                    st.success("Deleted.")
                    st.rerun()

# ════════════════════════════════════════════════════════════════════════════
# 5. MANUAL FORECAST ADJUSTMENT
# ════════════════════════════════════════════════════════════════════════════
elif page == "🔮 5. Manual Forecast Adjustment":
    st.title("🔮 5. Manual Forecast Adjustment")
    st.caption("Reference: 5.1 Estimated to complete adjustment")
    project_id, project = select_project()
    if not project_id:
        st.stop()

    with st.expander("🛠️ 5.1 Estimated to complete adjustment", expanded=True):
        st.caption(
            "Pivot-style table showing actuals for completed months and plan for remaining months. "
            "All columns represent project months with a total column and total row."
        )

        _fc_tasks = db.get_plan_tasks(project_id)
        if not _fc_tasks:
            st.info("No budget plan tasks found for this project.")
        else:
            _fc_vmap = db.get_plan_values_for_project(project_id)
            _fc_tvmap = db.get_plan_text_values_for_project(project_id)
            _fc_cols = db.get_plan_columns(project_id)
            _fc_actuals = db.get_actuals(project_id)
            
            import db_task_mappings
            # Build two-tier mapping dict: (task, mcr) -> plan_task  and  task -> plan_task (catch-all)
            _task_mappings = db_task_mappings.get_all_task_mappings(project_id)
            _task_mapping_exact   = {(m["actual_task_name"], m["actual_mcr"]): m["plan_task_name"] for m in _task_mappings if m["actual_mcr"]}
            _task_mapping_catchall = {m["actual_task_name"]: m["plan_task_name"] for m in _task_mappings if not m["actual_mcr"]}

            _fc_mcr_group_col = _select_best_project_mcr_col(
                _fc_cols,
                _fc_tasks,
                _fc_tvmap,
                _fc_vmap,
            )

            _fc_col_keys = [c.get("col_key") for c in _fc_cols]
            _fc_rg_type_col = next(
                (
                    k for k in _fc_col_keys
                    if _norm_key_tokens(k) in {"sp rg type", "sp rg type t", "rg type"}
                    or "sp rg type" in _norm_key_tokens(k)
                ),
                None,
            )

            if not _fc_mcr_group_col:
                st.info("No Project MCR / Project No. column found for this project.")
            else:
                try:
                    _fs = datetime.date.fromisoformat(project.get("start_date") or "")
                    _fe = datetime.date.fromisoformat(project.get("end_date") or "")
                except Exception:
                    _fs = datetime.date.today().replace(day=1)
                    _fe = _fs.replace(year=_fs.year + 1)

                _months = []
                _cur = _fs.replace(day=1)
                while _cur <= _fe.replace(day=1):
                    _months.append(_cur.strftime("%Y-%m"))
                    if _cur.month == 12:
                        _cur = _cur.replace(year=_cur.year + 1, month=1)
                    else:
                        _cur = _cur.replace(month=_cur.month + 1)

                _financial_risk_key = "Financial risks"
                _financial_risk_bundle = db.compute_project_financial_risk_monthly(project_id, _months)
                _financial_risk_monthly = _financial_risk_bundle.get("monthly_totals", {})
                if _financial_risk_bundle.get("errors"):
                    st.warning("Financial risk validation: " + " | ".join(_financial_risk_bundle.get("errors", [])))

                def _fc_canonical_mcr(_raw):
                    _txt = str(_raw or "").strip()
                    if not _txt:
                        return ""
                    _m = re.search(r"([A-Za-z]{2,}-\d+_\d+)", _txt)
                    return _m.group(1) if _m else _txt

                _rows = []
                _task_lookup = {}
                for _t in _fc_tasks:
                    _tid = int(_t["id"])
                    _mcr_val = str(_fc_tvmap.get((_tid, _fc_mcr_group_col), "") or "").strip()
                    if not _mcr_val:
                        _mcr_val = str(_fc_vmap.get((_tid, _fc_mcr_group_col), "") or "").strip()
                    _mcr_val = _fc_canonical_mcr(_mcr_val)
                    if not _mcr_val:
                        _mcr_val = "(blank)"

                    _rg_type_val = ""
                    if _fc_rg_type_col:
                        _rg_type_val = str(_fc_tvmap.get((_tid, _fc_rg_type_col), "") or "").strip()
                        if not _rg_type_val:
                            _rg_type_val = str(_fc_vmap.get((_tid, _fc_rg_type_col), "") or "").strip()

                    _tn = str(_t.get("task_name") or "")
                    _rows.append(
                        {
                            "Project MCR #": _mcr_val,
                            "Task Name": _tn,
                            "RG type": _rg_type_val,
                            "Resource group": str(_t.get("resource_group") or ""),
                            "__task_id": _tid,
                        }
                    )
                    _task_lookup[_tn] = _tid

                _src_df = pd.DataFrame(_rows)
                _today = datetime.date.today()
                _current_ym = _today.strftime("%Y-%m")
                _month_index = {m: i for i, m in enumerate(_months)}

                _task_mcr_lookup = {}
                for _, _sr in _src_df.iterrows():
                    _tn = str(_sr.get("Task Name") or "").strip()
                    _mv = str(_sr.get("Project MCR #") or "").strip() or "(blank)"
                    if _tn and _tn not in _task_mcr_lookup:
                        _task_mcr_lookup[_tn] = _mv

                # Build monthly actuals data
                # For BM-00110021_004 and BM-00110021_005: aggregate by MCR only (task name mismatch issue)
                # For others: try task-based matching first, applying task name mappings
                _mcrs_without_task_match = {"BM-00110021_004", "BM-00110021_005"}
                _monthly_by_key = {}  # (MCR, task) -> month -> amount
                _monthly_by_mcr = {}  # MCR -> month -> amount (for MCRs without task match)
                
                for _a in _fc_actuals:
                    _dt = pd.to_datetime(_a.get("date"), errors="coerce")
                    if pd.isna(_dt):
                        continue
                    _ym = _dt.strftime("%Y-%m")
                    if _ym not in _month_index or _ym >= _current_ym:
                        continue
                    _amt = float(_a.get("amount", 0.0) or 0.0)
                    _task_name_raw = str(_a.get("task_name") or "").strip()
                    _mcr_from_actual = _fc_canonical_mcr(_a.get("project_no"))
                    # Apply task name mapping: exact (task+MCR) takes priority over catch-all (task only)
                    _task_name_key = (
                        _task_mapping_exact.get((_task_name_raw, _mcr_from_actual))
                        or _task_mapping_catchall.get(_task_name_raw)
                        or _task_name_raw
                        or "(unmapped task)"
                    )
                    if not _mcr_from_actual:
                        _mcr_from_actual = "(blank)"
                    
                    # If this MCR has known task mismatch, aggregate by MCR only
                    if _mcr_from_actual in _mcrs_without_task_match:
                        _monthly_by_mcr.setdefault(_mcr_from_actual, {}).setdefault(_ym, 0.0)
                        _monthly_by_mcr[_mcr_from_actual][_ym] = _monthly_by_mcr[_mcr_from_actual][_ym] + _amt
                    else:
                        # Try task-based matching for other MCRs
                        _mcr_key = _mcr_from_actual or _task_mcr_lookup.get(_task_name_key, "(blank)")
                        _key = (_mcr_key, _task_name_key)
                        _monthly_by_key.setdefault(_key, {})[_ym] = _monthly_by_key.get(_key, {}).get(_ym, 0.0) + _amt

                _mcrs_with_actuals = set(_monthly_by_mcr.keys()) | {k[0] for k in _monthly_by_key.keys()}

                # MCR expand/collapse state (only for MCRs that have task-level data)
                _mcr_values = sorted(set(_src_df["Project MCR #"].astype(str).unique().tolist()))
                _mcr_values_all = _mcr_values + [_financial_risk_key]
                _mcr_expandable = [m for m in _mcr_values if m not in _mcrs_without_task_match]
                _mcr_expanded_key = f"forecast_pivot_expanded__{project_id}"
                if _mcr_expanded_key not in st.session_state:
                    st.session_state[_mcr_expanded_key] = {}

                # Show controls only if there are expandable MCRs
                if _mcr_expandable:
                    _g1, _g2, _g3, _g4 = st.columns([3, 1, 1, 3])
                    _sel_mcr = _g1.selectbox("Project MCR # (expandable only)", _mcr_expandable, key=f"{_mcr_expanded_key}__pick")
                    if _g2.button("Toggle", key=f"{_mcr_expanded_key}__toggle"):
                        _emap = st.session_state[_mcr_expanded_key]
                        _emap[_sel_mcr] = not bool(_emap.get(_sel_mcr, False))
                        st.session_state[_mcr_expanded_key] = _emap
                        st.rerun()
                    if _g3.button("Expand All", key=f"{_mcr_expanded_key}__expand_all"):
                        st.session_state[_mcr_expanded_key] = {k: True for k in _mcr_expandable}
                        st.rerun()
                    if _g4.button("Collapse All", key=f"{_mcr_expanded_key}__collapse_all"):
                        st.session_state[_mcr_expanded_key] = {}
                        st.rerun()
                
                # Info message for non-expandable MCRs
                if _mcrs_without_task_match:
                    st.info(f"📌 **MCRs without task-level breakdown**: {', '.join(sorted(_mcrs_without_task_match))} (shown at aggregated level only, no expand/collapse toggle)")

                # Build pivot table rows
                _pivot_rows = []
                _col_headers = ["Project MCR #", "Task Name", "RG type", "Resource group"] + _months + ["Estimated at Completion (EAC)", "Total Plan", "Δ vs Total Plan"]

                for _mcr in _mcr_values:
                    _is_non_expandable = _mcr in _mcrs_without_task_match
                    _mdf = _src_df[_src_df["Project MCR #"] == _mcr].copy()

                    _task_rows = []
                    # Only build task rows if this MCR allows task-level breakdown
                    if not _is_non_expandable:
                        _task_rows_source = _mdf.sort_values(["Task Name", "__task_id"], na_position="last")
                        _task_name_actual_allocated = set()

                        for _, _tr in _task_rows_source.iterrows():
                            _tn = str(_tr.get("Task Name") or "").strip()
                            _task_name_key = _tn or "(unmapped task)"
                            _tid = int(_tr.get("__task_id") or 0)
                            _task_ids = [_tid] if _tid > 0 else []

                            _row = {
                                "Project MCR #": "",
                                "Task Name": f"↳ {_tn} [ID {_tid}]" if _tid > 0 else f"↳ {_tn}",
                                "RG type": str(_tr.get("RG type") or ""),
                                "Resource group": str(_tr.get("Resource group") or ""),
                                "__mcr_key": _mcr,
                                "__task_id": _tid,
                            }

                            _row_total = 0.0
                            _total_plan = 0.0
                            for _m in _months:
                                if _m < _current_ym:
                                    # Historical actuals are keyed by task name. For duplicate task names,
                                    # allocate actuals to first rendered row only to avoid double counting.
                                    if _mcr not in _mcrs_with_actuals:
                                        _val = 0.0
                                    elif _task_name_key in _task_name_actual_allocated:
                                        _val = 0.0
                                    else:
                                        _key = (_mcr, _task_name_key)
                                        _val = float(_monthly_by_key.get(_key, {}).get(_m, 0.0) or 0.0)
                                else:
                                    # Future months are per task-id plan values (no name-based merge).
                                    _val = float(_fc_vmap.get((_tid, _m), 0.0) or 0.0) if _tid > 0 else 0.0
                                _row[_m] = _val
                                _row_total += _val
                                # Total Plan: sum of all plan values across all months
                                if _tid > 0:
                                    _total_plan += float(_fc_vmap.get((_tid, _m), 0.0) or 0.0)

                            if _task_name_key and _task_name_key not in _task_name_actual_allocated:
                                _task_name_actual_allocated.add(_task_name_key)
                            _row["Estimated at Completion (EAC)"] = _row_total
                            _row["Total Plan"] = _total_plan
                            _row["Δ vs Total Plan"] = _row_total - _total_plan
                            _task_rows.append(_row)

                    # Build MCR-level row with appropriate totals
                    _mcr_row = {
                        "Project MCR #": _mcr,
                        "Task Name": "(MCR Total)" if _is_non_expandable else "",
                        "RG type": "",
                        "Resource group": "",
                        "__mcr_key": _mcr,
                        "__task_id": None,
                    }

                    _mcr_total = 0.0
                    _mcr_total_plan = 0.0
                    for _m in _months:
                        if _is_non_expandable:
                            # Non-expandable MCR: use MCR-level aggregation for all months
                            if _m < _current_ym:
                                # Past months must be actuals-only in 5.1.
                                _m_total = float(_monthly_by_mcr.get(_mcr, {}).get(_m, 0.0) or 0.0)
                            else:
                                # Future months: sum plan values across all tasks for this MCR
                                _m_total = 0.0
                                for _, _sr in _mdf.iterrows():
                                    _tid = int(_sr.get("__task_id") or 0)
                                    _m_total += float(_fc_vmap.get((_tid, _m), 0.0) or 0.0)
                        else:
                            # Expandable MCR: sum from task rows (completed months) or from plan (future months)
                            _m_total = 0.0
                            for _task_row in _task_rows:
                                _m_total += _task_row.get(_m, 0.0)
                        _mcr_row[_m] = _m_total
                        _mcr_total += _m_total
                        # Total Plan: sum of all task plan totals for this MCR
                        for _, _sr in _mdf.iterrows():
                            _tid = int(_sr.get("__task_id") or 0)
                            _mcr_total_plan += float(_fc_vmap.get((_tid, _m), 0.0) or 0.0)
                    _mcr_row["Estimated at Completion (EAC)"] = _mcr_total
                    _mcr_row["Total Plan"] = _mcr_total_plan
                    _mcr_row["Δ vs Total Plan"] = _mcr_total - _mcr_total_plan
                    _pivot_rows.append(_mcr_row)

                    # Only add task rows and expand/collapse if this MCR is expandable
                    if not _is_non_expandable:
                        if bool(st.session_state[_mcr_expanded_key].get(_mcr, False)):
                            _pivot_rows.extend(_task_rows)

                # Dedicated row for project-level financial risks (residual amounts only).
                _risk_row = {
                    "Project MCR #": _financial_risk_key,
                    "Task Name": "",
                    "RG type": "",
                    "Resource group": "",
                    "__mcr_key": _financial_risk_key,
                    "__task_id": None,
                }
                _risk_total = 0.0
                for _m in _months:
                    _rv = float(_financial_risk_monthly.get(_m, 0.0) or 0.0)
                    _risk_row[_m] = _rv
                    _risk_total += _rv
                _risk_row["Estimated at Completion (EAC)"] = _risk_total
                _risk_row["Total Plan"] = 0.0
                _risk_row["Δ vs Total Plan"] = _risk_total
                _pivot_rows.append(_risk_row)

                # Total row
                _total_row = {
                    "Project MCR #": "TOTAL",
                    "Task Name": "",
                    "RG type": "",
                    "Resource group": "",
                    "__mcr_key": "TOTAL",
                    "__task_id": None,
                }
                _grand_total = 0.0
                _grand_total_plan = 0.0
                for _m in _months:
                    _col_total = 0.0
                    for _row in _pivot_rows:
                        _col_total += _row.get(_m, 0.0)
                    _total_row[_m] = _col_total
                    _grand_total += _col_total
                    # Total Plan: sum of all plan values across all MCRs for each month
                    for _mcr in _mcr_values:
                        _mdf = _src_df[_src_df["Project MCR #"] == _mcr]
                        for _, _sr in _mdf.iterrows():
                            _tid = int(_sr.get("__task_id") or 0)
                            _grand_total_plan += float(_fc_vmap.get((_tid, _m), 0.0) or 0.0)
                _total_row["Estimated at Completion (EAC)"] = _grand_total
                _total_row["Total Plan"] = _grand_total_plan
                _total_row["Δ vs Total Plan"] = _grand_total - _grand_total_plan
                _pivot_rows.append(_total_row)

                _pivot_df = pd.DataFrame(_pivot_rows)
                for _c in _col_headers:
                    if _c not in _pivot_df.columns:
                        _pivot_df[_c] = ""
                if "__mcr_key" not in _pivot_df.columns:
                    _pivot_df["__mcr_key"] = _pivot_df["Project MCR #"].astype(str)
                if "__task_id" not in _pivot_df.columns:
                    _pivot_df["__task_id"] = None
                _pivot_df = _pivot_df[_col_headers + ["__mcr_key", "__task_id"]]

                # Load existing overrides and build override lookup
                import db_forecast_overrides
                import db_adjustment_reasons

                # Load existing reasons: (mcr, task_id) -> reason_text
                _reason_map = db_adjustment_reasons.get_reason_map(project_id)
                _all_overrides = db_forecast_overrides.get_all_forecast_overrides(project_id)
                _mcr_has_task0 = set(
                    str(_mcr).strip()
                    for _mcr, _grp in _src_df.groupby("Project MCR #")
                    if any(int(pd.to_numeric(_r.get("__task_id"), errors="coerce") or 0) == 0 for _, _r in _grp.iterrows())
                )
                _override_map = {}  # (row_mcr, row_task_id, month) -> override_amount
                for _ov in _all_overrides:
                    _ov_task_id_raw = _ov.get("task_id")
                    if _ov_task_id_raw is None:
                        _ov_task_id = -1
                    else:
                        _ov_task_id = int(_ov_task_id_raw)
                    # Backward compatibility: historical MCR-level rows may be persisted as 0.
                    if _ov_task_id == 0 and str(_ov.get("mcr") or "").strip() not in _mcr_has_task0:
                        _ov_task_id = -1
                    _key = (_ov["mcr"], _ov_task_id, _ov["month_year"])
                    _override_map[_key] = _ov["override_amount"]

                # MCR-level overrides are only valid for non-expandable MCRs.
                _expandable_mcrs = set(_mcr_values) - set(_mcrs_without_task_match)
                _stale_mcr_override_keys = [
                    (_mcr, _tid, _m)
                    for (_mcr, _tid, _m) in _override_map.keys()
                    if _tid == -1 and _mcr in _expandable_mcrs
                ]
                if _stale_mcr_override_keys:
                    for _mcr, _tid, _m in _stale_mcr_override_keys:
                        _override_map.pop((_mcr, _tid, _m), None)
                        # Cleanup legacy invalid entries created by previous buggy save behavior.
                        db_forecast_overrides.delete_forecast_override(project_id, _tid, _mcr, _m)

                _editor_version_key = f"forecast_editor_version_{project_id}"
                _editor_live_df_key = f"forecast_editor_live_df_{project_id}"
                _editor_live_keys_key = f"forecast_editor_live_keys_{project_id}"
                if _editor_version_key not in st.session_state:
                    st.session_state[_editor_version_key] = 0

                # Create original copy for change detection
                _pivot_df_original = _pivot_df.copy()

                # Apply overrides to the dataframe (only for future months)
                for (_ov_mcr, _ov_task_id, _ov_month), _ov_amount in _override_map.items():
                    if _ov_month < _current_ym:
                        continue
                    # Find matching row: look for row where "Project MCR #" == _ov_mcr
                    for _idx, _row in _pivot_df.iterrows():
                        _row_mcr = str(_row.get("__mcr_key", "")).strip()
                        if _row_mcr == _ov_mcr and _ov_month in _pivot_df.columns:
                            # task_id -1 denotes MCR-level override
                            if _ov_task_id == -1:
                                if _row.get("Task Name") == "(MCR Total)":
                                    _pivot_df.at[_idx, _ov_month] = _ov_amount
                            else:
                                # Task-level override - match by task_id
                                _row_task_id = _row.get("__task_id")
                                _row_task_id_norm = int(_row_task_id) if pd.notna(_row_task_id) else -1
                                if _row_task_id_norm == _ov_task_id:
                                    _pivot_df.at[_idx, _ov_month] = _ov_amount

                # Recalculate row-level EAC after overrides so task rows reflect edited plan values.
                for _idx, _row in _pivot_df.iterrows():
                    if str(_row.get("Project MCR #") or "").strip() == "TOTAL":
                        continue
                    _row_eac = 0.0
                    for _m in _months:
                        _row_eac += float(pd.to_numeric(_pivot_df.at[_idx, _m], errors="coerce") or 0.0)
                    _pivot_df.at[_idx, "Estimated at Completion (EAC)"] = _row_eac

                # Recalculate MCR rollups and TOTAL so task-level overrides are reflected in aggregate rows.
                _mcr_row_idx = {
                    str(_r.get("Project MCR #") or "").strip(): _i
                    for _i, _r in _pivot_df.iterrows()
                    if str(_r.get("Project MCR #") or "").strip() not in {"", "TOTAL"}
                }
                _total_idx_list = _pivot_df.index[_pivot_df["Project MCR #"].astype(str).str.strip() == "TOTAL"].tolist()
                _total_idx = _total_idx_list[0] if _total_idx_list else None

                for _mcr in _mcr_values_all:
                    if _mcr not in _mcr_row_idx:
                        continue
                    _mcr_idx = _mcr_row_idx[_mcr]
                    _mcr_sum_all_months = 0.0

                    if _mcr == _financial_risk_key:
                        _risk_sum_all_months = 0.0
                        for _m in _months:
                            _rv = float(_financial_risk_monthly.get(_m, 0.0) or 0.0)
                            _pivot_df.at[_mcr_idx, _m] = _rv
                            _risk_sum_all_months += _rv
                        _pivot_df.at[_mcr_idx, "Estimated at Completion (EAC)"] = _risk_sum_all_months
                        _pivot_df.at[_mcr_idx, "Total Plan"] = 0.0
                        _pivot_df.at[_mcr_idx, "Δ vs Total Plan"] = _risk_sum_all_months
                        continue

                    _mdf_for_rollup = _src_df[_src_df["Project MCR #"] == _mcr]

                    for _m in _months:
                        if _m < _current_ym:
                            _m_total = float(pd.to_numeric(_pivot_df.at[_mcr_idx, _m], errors="coerce") or 0.0)
                        else:
                            # MCR-level override takes precedence when present.
                            if (_mcr, -1, _m) in _override_map:
                                _m_total = float(_override_map.get((_mcr, -1, _m), 0.0) or 0.0)
                            else:
                                _m_total = 0.0
                                for _, _sr in _mdf_for_rollup.iterrows():
                                    _tid = int(_sr.get("__task_id") or 0)
                                    _base_val = float(_fc_vmap.get((_tid, _m), 0.0) or 0.0)
                                    _m_total += float(_override_map.get((_mcr, _tid, _m), _base_val) or 0.0)

                        _pivot_df.at[_mcr_idx, _m] = _m_total
                        _mcr_sum_all_months += _m_total

                    _pivot_df.at[_mcr_idx, "Estimated at Completion (EAC)"] = _mcr_sum_all_months

                if _total_idx is not None:
                    _grand_total_all_months = 0.0
                    for _m in _months:
                        _col_total = 0.0
                        for _mcr in _mcr_values_all:
                            _idx = _mcr_row_idx.get(_mcr)
                            if _idx is None:
                                continue
                            _col_total += float(pd.to_numeric(_pivot_df.at[_idx, _m], errors="coerce") or 0.0)
                        _pivot_df.at[_total_idx, _m] = _col_total
                        _grand_total_all_months += _col_total
                    _pivot_df.at[_total_idx, "Estimated at Completion (EAC)"] = _grand_total_all_months

                _eac_total_display = 0.0
                _risk_eac_display = 0.0
                _future_total_display = 0.0
                _future_risk_display = 0.0
                if _total_idx is not None:
                    _eac_total_display = float(pd.to_numeric(_pivot_df.at[_total_idx, "Estimated at Completion (EAC)"], errors="coerce") or 0.0)
                    for _m in _months:
                        if _m >= _current_ym:
                            _future_total_display += float(pd.to_numeric(_pivot_df.at[_total_idx, _m], errors="coerce") or 0.0)
                _risk_idx = _mcr_row_idx.get(_financial_risk_key)
                if _risk_idx is not None:
                    _risk_eac_display = float(pd.to_numeric(_pivot_df.at[_risk_idx, "Estimated at Completion (EAC)"], errors="coerce") or 0.0)
                    for _m in _months:
                        if _m >= _current_ym:
                            _future_risk_display += float(pd.to_numeric(_pivot_df.at[_risk_idx, _m], errors="coerce") or 0.0)

                _forecast_eac_display = _eac_total_display - _risk_eac_display
                db.set_section_5_1_eac_components_cache(project_id, _forecast_eac_display, _risk_eac_display, _eac_total_display)
                _future_forecast_display = _future_total_display - _future_risk_display
                _actuals_to_date_display = _forecast_eac_display - _future_forecast_display

                _eac_break_c1, _eac_break_c2, _eac_break_c3, _eac_break_c4 = st.columns(4)
                _eac_break_c1.metric("Total EAC", f"€ {_eac_total_display:,.0f}")
                _eac_break_c2.metric("Forecast EAC", f"€ {_forecast_eac_display:,.0f}")
                _eac_break_c3.metric("Residual Financial Risk", f"€ {_risk_eac_display:,.0f}")
                _eac_break_c4.metric("Actuals to date (derived)", f"€ {_actuals_to_date_display:,.0f}")
                st.caption("Section 5.1 decomposition: Total EAC = Forecast EAC + Residual Financial Risk. Forecast EAC = Actuals to date + future forecast.")

                # Keep deviation column in sync after all EAC/rollup recalculations.
                for _idx, _row in _pivot_df.iterrows():
                    _eac_val = float(pd.to_numeric(_row.get("Estimated at Completion (EAC)"), errors="coerce") or 0.0)
                    _plan_val = float(pd.to_numeric(_row.get("Total Plan"), errors="coerce") or 0.0)
                    _pivot_df.at[_idx, "Δ vs Total Plan"] = _eac_val - _plan_val

                # Inject Adjustment Reason column for task rows (read-only display)
                _pivot_df["Adjustment Reason"] = ""
                for _idx, _row in _pivot_df.iterrows():
                    _rid_task = _row.get("__task_id")
                    _rid_mcr  = str(_row.get("__mcr_key") or "").strip()
                    if _rid_mcr in {"", "TOTAL", _financial_risk_key}:
                        continue
                    _tid_int = int(_rid_task) if pd.notna(_rid_task) else -1
                    _pivot_df.at[_idx, "Adjustment Reason"] = _reason_map.get(
                        (_rid_mcr, _tid_int),
                        _reason_map.get((_rid_mcr, 0), "") if _tid_int == -1 else "",
                    )

                # Determine which columns are editable (future months + reason text)
                _edit_cols = [c for c in _months if c >= _current_ym]
                _editor_df = _pivot_df.drop(columns=["__task_id", "__mcr_key"], errors="ignore")
                _editor_df_base = _editor_df.copy()
                _readonly_cols = [c for c in _editor_df.columns if c not in _edit_cols and c != "Adjustment Reason"]

                # Stable row identity to protect live-cache restore from shape/order drift.
                _current_live_keys = []
                for _i in range(len(_pivot_df)):
                    _kmcr = str(_pivot_df.iloc[_i].get("__mcr_key") or "").strip()
                    _ktid_raw = _pivot_df.iloc[_i].get("__task_id")
                    _ktid = int(_ktid_raw) if pd.notna(_ktid_raw) else -1
                    _ktn = str(_pivot_df.iloc[_i].get("Task Name") or "").strip()
                    _current_live_keys.append((_kmcr, _ktid, _ktn))

                def _recompute_live_metrics(_df_in):
                    _df_out = _df_in.copy()

                    def _f(_v):
                        return float(pd.to_numeric(_v, errors="coerce") or 0.0)

                    for _ri in range(len(_df_out)):
                        _row_eac = 0.0
                        for _m in _months:
                            _row_eac += _f(_df_out.iloc[_ri].get(_m))
                        _df_out.at[_ri, "Estimated at Completion (EAC)"] = _row_eac
                        _plan_v = _f(_df_out.iloc[_ri].get("Total Plan"))
                        _df_out.at[_ri, "Δ vs Total Plan"] = _row_eac - _plan_v

                    # Live rollup for expandable MCR rows from their currently visible task rows.
                    _mcr_row_idx = {}
                    for _ri in range(len(_df_out)):
                        _mcr = str(_df_out.iloc[_ri].get("Project MCR #") or "").strip()
                        if _mcr and _mcr not in {"TOTAL", "Data Type"}:
                            _mcr_row_idx[_mcr] = _ri

                    for _mcr, _mcr_idx in _mcr_row_idx.items():
                        if _mcr == _financial_risk_key:
                            continue

                        _task_indices = []
                        _j = _mcr_idx + 1
                        while _j < len(_df_out):
                            _next_mcr = str(_df_out.iloc[_j].get("Project MCR #") or "").strip()
                            _next_task = str(_df_out.iloc[_j].get("Task Name") or "")
                            if _next_mcr:
                                break
                            if _next_task.strip().startswith("↳"):
                                _task_indices.append(_j)
                                _j += 1
                                continue
                            break

                        # Only roll up when task rows are visible (expanded state).
                        if _task_indices:
                            for _m in _months:
                                _sum_m = 0.0
                                for _ti in _task_indices:
                                    _sum_m += _f(_df_out.iloc[_ti].get(_m))
                                _df_out.at[_mcr_idx, _m] = _sum_m

                            _mcr_plan = 0.0
                            for _ti in _task_indices:
                                _mcr_plan += _f(_df_out.iloc[_ti].get("Total Plan"))
                            _df_out.at[_mcr_idx, "Total Plan"] = _mcr_plan

                            _mcr_eac = 0.0
                            for _m in _months:
                                _mcr_eac += _f(_df_out.iloc[_mcr_idx].get(_m))
                            _df_out.at[_mcr_idx, "Estimated at Completion (EAC)"] = _mcr_eac
                            _df_out.at[_mcr_idx, "Δ vs Total Plan"] = _mcr_eac - _mcr_plan

                    # Live rollup for TOTAL row from all MCR rows (including Financial risks).
                    _total_idx = None
                    for _ri in range(len(_df_out)):
                        if str(_df_out.iloc[_ri].get("Project MCR #") or "").strip() == "TOTAL":
                            _total_idx = _ri
                            break
                    if _total_idx is not None:
                        for _m in _months:
                            _col_total = 0.0
                            for _mcr, _mcr_idx in _mcr_row_idx.items():
                                _col_total += _f(_df_out.iloc[_mcr_idx].get(_m))
                            _df_out.at[_total_idx, _m] = _col_total

                        _total_plan_sum = 0.0
                        for _mcr, _mcr_idx in _mcr_row_idx.items():
                            _total_plan_sum += _f(_df_out.iloc[_mcr_idx].get("Total Plan"))
                        _df_out.at[_total_idx, "Total Plan"] = _total_plan_sum

                        _total_eac = 0.0
                        for _m in _months:
                            _total_eac += _f(_df_out.iloc[_total_idx].get(_m))
                        _df_out.at[_total_idx, "Estimated at Completion (EAC)"] = _total_eac
                        _df_out.at[_total_idx, "Δ vs Total Plan"] = _total_eac - _total_plan_sum

                    return _df_out

                # Rehydrate latest unsaved edits so computed columns stay live in the same grid.
                _live_df = st.session_state.get(_editor_live_df_key)
                _live_keys = st.session_state.get(_editor_live_keys_key)
                _can_restore_live = (
                    isinstance(_live_df, pd.DataFrame)
                    and isinstance(_live_keys, list)
                    and _live_keys == _current_live_keys
                    and len(_live_df) == len(_editor_df)
                )
                if _can_restore_live:
                    for _c in _edit_cols + ["Adjustment Reason"]:
                        if _c in _editor_df.columns and _c in _live_df.columns:
                            _editor_df[_c] = _live_df[_c]
                else:
                    st.session_state.pop(_editor_live_df_key, None)
                    st.session_state.pop(_editor_live_keys_key, None)

                _has_unsaved_local_edits = False
                if _can_restore_live:
                    for _c in _edit_cols + ["Adjustment Reason"]:
                        if _c in _editor_df.columns and _c in _editor_df_base.columns:
                            _left = _editor_df[_c].fillna("").astype(str)
                            _right = _editor_df_base[_c].fillna("").astype(str)
                            if not _left.equals(_right):
                                _has_unsaved_local_edits = True
                                break

                if _has_unsaved_local_edits:
                    _unsaved_c1, _unsaved_c2 = st.columns([5, 2])
                    _unsaved_c1.warning(
                        "Unsaved local edits are currently shown in this grid. These values are from the current browser session and are not saved to DB until you click Save Plan Overrides."
                    )
                    if _unsaved_c2.button("Discard unsaved edits", key=f"forecast_discard_unsaved_{project_id}"):
                        st.session_state.pop(_editor_live_df_key, None)
                        st.session_state.pop(_editor_live_keys_key, None)
                        st.rerun()

                _editor_df = _recompute_live_metrics(_editor_df)

                st.write("**Modify Plan Values for Future Months (Cells with orange background were modified):**")
                st.markdown(
                    """
                    <div style="display:flex; gap:1rem; align-items:center; flex-wrap:wrap; margin:0.15rem 0 0.6rem 0; font-size:0.9rem;">
                        <span>🔵 Actuals months, read-only</span>
                        <span>🟢 Plan months, editable</span>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )
                _currency_cols = _months + ["Estimated at Completion (EAC)", "Total Plan", "Δ vs Total Plan"]

                # Build column config: currency format for numeric cols, text for Adjustment Reason
                _col_config = {}
                for c in _currency_cols:
                    if c in _months:
                        _month_label = f"{'🔵' if c < _current_ym else '🟢'} {c}"
                        _col_config[c] = st.column_config.NumberColumn(_month_label, format="€ %,.0f")
                    else:
                        _col_config[c] = st.column_config.NumberColumn(c, format="€ %,.0f")
                _col_config["Adjustment Reason"] = st.column_config.TextColumn(
                    "Adjustment Reason", help="Reason for adjusting this task's plan values"
                )

                _single_task_mode_key = f"forecast_single_task_mode_{project_id}"
                _single_task_mode = st.toggle(
                    "Single-task month edit",
                    key=_single_task_mode_key,
                    help="Edit one task line across all remaining months, preview the EAC impact, then save once.",
                )

                if _single_task_mode:
                    st.caption(
                        "Select one task, adjust the remaining month values, compare the EAC preview, then save the task line. "
                        "The full grid is hidden in this mode to keep the interaction lighter."
                    )

                    _single_task_records = []
                    for _mcr, _mdf in _src_df.groupby("Project MCR #", dropna=False):
                        _mcr_key = str(_mcr or "").strip()
                        if not _mcr_key or _mcr_key in _mcrs_without_task_match:
                            continue
                        _task_rows_source = _mdf.sort_values(["Task Name", "__task_id"], na_position="last")
                        _task_name_actual_allocated_single = set()

                        for _, _tr in _task_rows_source.iterrows():
                            _primary_tid = int(_tr.get("__task_id") or 0)
                            if _primary_tid <= 0:
                                continue
                            _task_ids = [_primary_tid]
                            _tn = str(_tr.get("Task Name") or "").strip()
                            _task_name_key = _tn or "(unmapped task)"

                            _past_actuals = 0.0
                            _current_future = 0.0
                            _default_future = 0.0
                            _total_plan = 0.0
                            _month_current = {}
                            _month_default = {}
                            for _m in _months:
                                _default_val = 0.0
                                for _tid in _task_ids:
                                    _default_val += float(_fc_vmap.get((_tid, _m), 0.0) or 0.0)
                                _total_plan += _default_val
                                if _m < _current_ym:
                                    if _mcr_key not in _mcrs_with_actuals:
                                        _actual_val = 0.0
                                    elif _task_name_key in _task_name_actual_allocated_single:
                                        _actual_val = 0.0
                                    else:
                                        _actual_val = float(_monthly_by_key.get((_mcr_key, _task_name_key), {}).get(_m, 0.0) or 0.0)
                                    _past_actuals += _actual_val
                                else:
                                    _current_val = float(_override_map.get((_mcr_key, _primary_tid, _m), _default_val) or 0.0)
                                    _month_current[_m] = _current_val
                                    _month_default[_m] = _default_val
                                    _current_future += _current_val
                                    _default_future += _default_val

                            if _task_name_key and _task_name_key not in _task_name_actual_allocated_single:
                                _task_name_actual_allocated_single.add(_task_name_key)

                            _current_eac = _past_actuals + _current_future
                            _single_task_records.append({
                                "label": f"{_mcr_key} | {_tn or '(blank task)'} | ID {_primary_tid}",
                                "mcr": _mcr_key,
                                "task_name": _tn,
                                "task_name_key": _task_name_key,
                                "task_id": _primary_tid,
                                "task_ids": _task_ids,
                                "rg_type": str(_tr.get("RG type") or ""),
                                "resource_group": str(_tr.get("Resource group") or ""),
                                "past_actuals": _past_actuals,
                                "current_future": _current_future,
                                "default_future": _default_future,
                                "current_eac": _current_eac,
                                "total_plan": _total_plan,
                                "month_current": _month_current,
                                "month_default": _month_default,
                            })

                    if not _single_task_records:
                        st.info("No task-level rows are available for single-task editing in the current project view.")
                        st.stop()

                    _single_task_labels = [r["label"] for r in _single_task_records]
                    _single_label_to_record = {r["label"]: r for r in _single_task_records}
                    _single_pick = st.selectbox(
                        "Task line to edit",
                        _single_task_labels,
                        key=f"forecast_single_task_pick_{project_id}",
                    )
                    _single_rec = _single_label_to_record[_single_pick]

                    _single_info = st.columns([2, 2, 2, 2])
                    _single_info[0].metric("MCR Project", _single_rec["mcr"])
                    _single_info[1].metric("Task ID", str(_single_rec["task_id"]))
                    _single_info[2].metric("Actuals to date", f"€ {_single_rec['past_actuals']:,.0f}")
                    _single_info[3].metric("Total plan", f"€ {_single_rec['total_plan']:,.0f}")
                    if _single_rec.get("resource_group") or _single_rec.get("rg_type"):
                        st.caption(
                            f"Resource group: {_single_rec.get('resource_group') or '-'} | RG type: {_single_rec.get('rg_type') or '-'}"
                        )

                    if not _edit_cols:
                        st.info("There are no remaining plan months to edit for the current project month range.")
                        st.stop()

                    _single_editor_df = pd.DataFrame([{_m: _single_rec["month_current"].get(_m, 0.0) for _m in _edit_cols}])
                    _single_col_config = {
                        _m: st.column_config.NumberColumn(f"🟢 {_m}", format="€ %,.0f")
                        for _m in _edit_cols
                    }
                    _single_edited_df = st.data_editor(
                        _single_editor_df,
                        hide_index=True,
                        use_container_width=True,
                        num_rows="fixed",
                        column_config=_single_col_config,
                        key=f"forecast_single_task_editor_{project_id}_{_single_rec['task_id']}__v{st.session_state[_editor_version_key]}",
                    )

                    _single_edited_months = {}
                    for _m in _edit_cols:
                        _single_edited_months[_m] = float(pd.to_numeric(_single_edited_df.iloc[0].get(_m), errors="coerce") or 0.0)
                    _preview_future = sum(_single_edited_months.values())
                    _preview_eac = float(_single_rec["past_actuals"] or 0.0) + _preview_future
                    _current_eac = float(_single_rec["current_eac"] or 0.0)
                    _eac_delta = _preview_eac - _current_eac
                    _future_delta = _preview_future - float(_single_rec["current_future"] or 0.0)

                    _metric_cols = st.columns(4)
                    _metric_cols[0].metric("Current task EAC", f"€ {_current_eac:,.0f}")
                    _metric_cols[1].metric("Preview task EAC", f"€ {_preview_eac:,.0f}")
                    _metric_cols[2].metric("EAC delta", f"€ {_eac_delta:,.0f}", delta=f"€ {_eac_delta:,.0f}")
                    _metric_cols[3].metric("Future plan delta", f"€ {_future_delta:,.0f}", delta=f"€ {_future_delta:,.0f}")
                    st.caption("Preview uses saved actuals for completed months plus the edited values for remaining months. Nothing is saved until you click Save selected task plan values.")

                    _single_has_overrides = any(
                        (_single_rec["mcr"], _single_rec["task_id"], _m) in _override_map
                        for _m in _edit_cols
                    )
                    if _single_has_overrides:
                        st.info("This task already has manual forecast adjustments. Saving here updates or reverts those task-level overrides.")

                    _single_reason_key = (_single_rec["mcr"], _single_rec["task_id"])
                    _single_existing_reason_rec = db_adjustment_reasons.get_reason(project_id, _single_rec["mcr"], _single_rec["task_id"])
                    _single_existing_reason = str((_single_existing_reason_rec or {}).get("reason_text") or _reason_map.get(_single_reason_key, "") or "")
                    _single_existing_cat = str((_single_existing_reason_rec or {}).get("reason_category") or "")
                    _single_reason_categories = ["", "Scope change", "Resource change", "Timeline shift", "Cost correction", "Risk provision", "Other"]
                    _sr_c1, _sr_c2 = st.columns([2, 5])
                    _single_category = _sr_c1.selectbox(
                        "Adjustment category",
                        _single_reason_categories,
                        index=_single_reason_categories.index(_single_existing_cat) if _single_existing_cat in _single_reason_categories else 0,
                        key=f"forecast_single_task_reason_cat_{project_id}_{_single_rec['task_id']}",
                    )
                    _single_reason_text = _sr_c2.text_area(
                        "Adjustment reason",
                        value=_single_existing_reason,
                        height=80,
                        placeholder="Explain why this task line is being adjusted...",
                        key=f"forecast_single_task_reason_text_{project_id}_{_single_rec['task_id']}",
                    )

                    _single_action_c1, _single_action_c2 = st.columns([2, 2])
                    _single_save = _single_action_c1.button("Save selected task plan values", key=f"forecast_single_task_save_{project_id}")
                    _single_revert_task = _single_action_c2.button(
                        "Revert selected task to original plan",
                        key=f"forecast_single_task_revert_{project_id}",
                        disabled=not _single_has_overrides,
                    )
                    if _single_revert_task:
                        _reverted_cells = 0
                        for _m in _edit_cols:
                            if (_single_rec["mcr"], _single_rec["task_id"], _m) in _override_map:
                                db_forecast_overrides.delete_forecast_override(
                                    project_id, _single_rec["task_id"], _single_rec["mcr"], _m
                                )
                                _reverted_cells += 1
                        db_adjustment_reasons.delete_reason(project_id, _single_rec["mcr"], _single_rec["task_id"])
                        if _reverted_cells:
                            st.success(f"Reverted {_reverted_cells} modified month cell(s) for the selected task and cleared its adjustment reason.")
                            st.session_state[_editor_version_key] = st.session_state[_editor_version_key] + 1
                            st.session_state.pop(_editor_live_df_key, None)
                            st.session_state.pop(_editor_live_keys_key, None)
                            st.rerun()
                        else:
                            st.info("No task-level overrides found for the selected task.")

                    if _single_save:
                        _changes_saved = 0
                        _changes_reverted = 0
                        _new_override_count = 0
                        for _m in _edit_cols:
                            _current_val = round(float(_single_rec["month_current"].get(_m, 0.0) or 0.0), 2)
                            _edit_val = round(float(_single_edited_months.get(_m, 0.0) or 0.0), 2)
                            _default_val = round(float(_single_rec["month_default"].get(_m, 0.0) or 0.0), 2)
                            if abs(_current_val - _edit_val) <= 0.01:
                                continue
                            if abs(_edit_val - _default_val) <= 0.01:
                                continue
                            else:
                                _new_override_count += 1

                        if _new_override_count and not str(_single_reason_text or "").strip():
                            st.error("Adjustment reason is required when saving changed task plan values.")
                        else:
                            for _m in _edit_cols:
                                _current_val = round(float(_single_rec["month_current"].get(_m, 0.0) or 0.0), 2)
                                _edit_val = round(float(_single_edited_months.get(_m, 0.0) or 0.0), 2)
                                _default_val = round(float(_single_rec["month_default"].get(_m, 0.0) or 0.0), 2)
                                if abs(_current_val - _edit_val) <= 0.01:
                                    continue
                                if abs(_edit_val - _default_val) <= 0.01:
                                    db_forecast_overrides.delete_forecast_override(
                                        project_id, _single_rec["task_id"], _single_rec["mcr"], _m
                                    )
                                    _changes_reverted += 1
                                else:
                                    db_forecast_overrides.upsert_forecast_override(
                                        project_id, _single_rec["task_id"], _single_rec["mcr"], _m, _edit_val
                                    )
                                    _changes_saved += 1

                            if str(_single_reason_text or "").strip():
                                db_adjustment_reasons.upsert_reason(
                                    project_id,
                                    _single_rec["mcr"],
                                    _single_rec["task_id"],
                                    _single_rec["task_name"] or "(blank task)",
                                    str(_single_reason_text or "").strip(),
                                    _single_category,
                                )

                            if _changes_saved or _changes_reverted:
                                st.success(f"Saved {_changes_saved} override(s) and reverted {_changes_reverted} cell(s) for the selected task.")
                                st.session_state[_editor_version_key] = st.session_state[_editor_version_key] + 1
                                st.session_state.pop(_editor_live_df_key, None)
                                st.session_state.pop(_editor_live_keys_key, None)
                                st.rerun()
                            else:
                                st.info("No month value changes detected for the selected task.")

                    st.stop()

                def _forecast_month_style(_df):
                    _styles = pd.DataFrame("", index=_df.index, columns=_df.columns)
                    for _m in _months:
                        if _m in _styles.columns:
                            _styles[_m] = "background-color: #e7f1ff" if _m < _current_ym else "background-color: #e9f7ef"
                    return _styles

                _editor_display = _editor_df.style.apply(_forecast_month_style, axis=None)

                # Display editable dataframe
                _edited_df = st.data_editor(
                    _editor_display,
                    hide_index=True,
                    use_container_width=True,
                    disabled=_readonly_cols,  # Only plan months are editable
                    key=f"forecast_editor_{project_id}__v{st.session_state[_editor_version_key]}",
                    num_rows="fixed",
                    column_config=_col_config,
                )

                # Capture latest edit-state and trigger a lightweight rerun so computed columns refresh live.
                if _edited_df is not None:
                    _next_live_df = _recompute_live_metrics(_edited_df)
                    _prev_live_df = st.session_state.get(_editor_live_df_key)
                    _prev_live_keys = st.session_state.get(_editor_live_keys_key)
                    _has_changed = not (
                        isinstance(_prev_live_df, pd.DataFrame)
                        and _next_live_df.equals(_prev_live_df)
                        and isinstance(_prev_live_keys, list)
                        and _prev_live_keys == _current_live_keys
                    )
                    if _has_changed:
                        st.session_state[_editor_live_df_key] = _next_live_df
                        st.session_state[_editor_live_keys_key] = _current_live_keys
                        st.rerun()

                # Keep primary save action directly below the input table.
                _save_clicked = st.button("Save Plan Overrides", key=f"forecast_save_{project_id}")

                # Explicit cell-level revert controls for existing overrides
                _override_options = []
                for _idx in range(len(_pivot_df)):
                    _row_mcr = str(_pivot_df.iloc[_idx].get("__mcr_key", "") or "").strip()
                    if _row_mcr in {"", "TOTAL", _financial_risk_key}:
                        continue
                    _row_task_name = str(_pivot_df.iloc[_idx].get("Task Name", "") or "").strip()
                    _row_task_id = _pivot_df.iloc[_idx].get("__task_id")
                    if pd.isna(_row_task_id):
                        _row_task_id = -1
                    else:
                        _row_task_id = int(_row_task_id)
                    for _m in _edit_cols:
                        if (_row_mcr, _row_task_id, _m) in _override_map:
                            _label = f"{_row_mcr} | {_row_task_name or '(MCR Total)'} | {_m}"
                            _override_options.append((
                                _label,
                                (_row_mcr, _row_task_id, _m)
                            ))

                if _override_options:
                    _choice_map = {lbl: key for lbl, key in _override_options}
                    st.write("Revert one modified plan cell to default")
                    _revert_pick_col, _revert_btn_col = st.columns([6, 2])
                    with _revert_pick_col:
                        _selected_override_label = st.selectbox(
                            "Revert one modified plan cell to default",
                            options=list(_choice_map.keys()),
                            key=f"forecast_revert_pick_{project_id}",
                            label_visibility="collapsed",
                        )
                    with _revert_btn_col:
                        if st.button("Revert Selected Cell", key=f"forecast_revert_btn_{project_id}"):
                            _revert_mcr, _revert_task_id, _revert_month = _choice_map[_selected_override_label]
                            db_forecast_overrides.delete_forecast_override(
                                project_id, _revert_task_id, _revert_mcr, _revert_month
                            )
                            st.success("Selected cell reverted to default plan value.")
                            st.session_state[_editor_version_key] = st.session_state[_editor_version_key] + 1
                            st.session_state.pop(_editor_live_df_key, None)
                            st.session_state.pop(_editor_live_keys_key, None)
                            st.rerun()

                # ── Reason capture panel ──────────────────────────────────────────────
                # Build list of adjusted tasks (have at least one future-month override)
                _adjusted_task_keys = set()  # (mcr, task_id, task_name)
                _mcr_rows_with_explicit_total = set(
                    str(_r.get("__mcr_key") or "").strip()
                    for _, _r in _pivot_df.iterrows()
                    if str(_r.get("Task Name") or "").strip() == "(MCR Total)"
                )
                for (_ov_mcr, _ov_tid, _ov_month) in _override_map.keys():
                    if _ov_month >= _current_ym:
                        if _ov_tid == -1:
                            if _ov_mcr in _mcr_rows_with_explicit_total:
                                _adjusted_task_keys.add((_ov_mcr, -1, "(MCR Total)"))
                        else:
                            # Find task_name from pivot
                            for _, _pr in _pivot_df.iterrows():
                                _pr_tid = int(_pr.get("__task_id")) if pd.notna(_pr.get("__task_id")) else -1
                                if str(_pr.get("__mcr_key") or "").strip() == _ov_mcr and _pr_tid == _ov_tid:
                                    _tn_snap = str(_pr.get("Task Name") or "").strip().lstrip("↳").strip()
                                    _adjusted_task_keys.add((_ov_mcr, int(_ov_tid), _tn_snap))
                                    break

                if _adjusted_task_keys:
                    _reason_map_panel = dict(_reason_map)
                    if _edited_df is not None and "Adjustment Reason" in _edited_df.columns:
                        for _idx in range(len(_edited_df)):
                            _row_mcr_raw = str(_pivot_df.iloc[_idx].get("__mcr_key", "") or "").strip()
                            if _row_mcr_raw in {"", "Data Type", "TOTAL", _financial_risk_key}:
                                continue
                            _task_id_chk = _pivot_df.iloc[_idx].get("__task_id")
                            _tid_chk = int(_task_id_chk) if pd.notna(_task_id_chk) else -1
                            _edited_reason = str(_edited_df.iloc[_idx].get("Adjustment Reason", "") or "").strip()
                            _reason_map_panel[(_row_mcr_raw, _tid_chk)] = _edited_reason

                    def _panel_reason(_mcr, _tid):
                        _v = str(_reason_map_panel.get((_mcr, _tid), "") or "").strip()
                        if _v:
                            return _v
                        if _tid == -1:
                            return str(_reason_map_panel.get((_mcr, 0), "") or "").strip()
                        return ""

                    _reason_tasks_sorted = sorted(_adjusted_task_keys, key=lambda x: (x[0], x[2]))
                    _reason_task_labels = [
                        f"{_mcr} | {_tn}" for _mcr, _tid, _tn in _reason_tasks_sorted
                    ]
                    _reason_label_to_key = {
                        f"{_mcr} | {_tn}": (_mcr, _tid, _tn)
                        for _mcr, _tid, _tn in _reason_tasks_sorted
                    }

                    with st.expander("📝 Adjustment Reasons (required for all adjusted tasks)", expanded=True):
                        _reason_col1, _reason_col2 = st.columns([3, 5])
                        with _reason_col1:
                            _sel_reason_label = st.selectbox(
                                "Select adjusted task",
                                _reason_task_labels,
                                key=f"reason_task_sel_{project_id}",
                            )
                            _sel_reason_key = _reason_label_to_key[_sel_reason_label]
                            _sel_mcr, _sel_tid, _sel_tn = _sel_reason_key
                            _existing_reason = _panel_reason(_sel_mcr, _sel_tid)
                            _missing_reasons = [
                                f"{_mcr} | {_tn}"
                                for _mcr, _tid, _tn in _reason_tasks_sorted
                                if not _panel_reason(_mcr, _tid)
                            ]
                            if _missing_reasons:
                                st.warning(f"⚠️ Missing reason for {len(_missing_reasons)} task(s): " + ", ".join(_missing_reasons))
                            else:
                                st.success("✅ All adjusted tasks have reasons.")

                        with _reason_col2:
                            _reason_categories = ["", "Scope change", "Resource change", "Timeline shift", "Cost correction", "Risk provision", "Other"]
                            _existing_cat = ""
                            _existing_reason_rec = db_adjustment_reasons.get_reason(project_id, _sel_mcr, _sel_tid)
                            if _existing_reason_rec:
                                _existing_cat = _existing_reason_rec.get("reason_category", "")
                            _sel_category = st.selectbox(
                                "Category (optional)",
                                _reason_categories,
                                index=_reason_categories.index(_existing_cat) if _existing_cat in _reason_categories else 0,
                                key=f"reason_cat_{project_id}_{_sel_mcr}_{_sel_tid}",
                            )
                            _reason_input = st.text_area(
                                "Reason for adjustment",
                                value=_existing_reason,
                                height=80,
                                placeholder="Explain why the plan values for this task were adjusted...",
                                key=f"reason_text_{project_id}_{_sel_mcr}_{_sel_tid}",
                            )
                            _reason_btn_col1, _reason_btn_col2 = st.columns([2, 3])
                            with _reason_btn_col1:
                                if st.button("Save Reason", key=f"reason_save_{project_id}_{_sel_mcr}_{_sel_tid}"):
                                    if not _reason_input.strip():
                                        st.error("Reason text cannot be empty.")
                                    else:
                                        db_adjustment_reasons.upsert_reason(
                                            project_id, _sel_mcr, _sel_tid, _sel_tn,
                                            _reason_input.strip(), _sel_category,
                                        )
                                        st.success(f"Reason saved for {_sel_tn}.")
                                        st.rerun()
                            with _reason_btn_col2:
                                if _existing_reason and st.button("Clear Reason", key=f"reason_clear_{project_id}_{_sel_mcr}_{_sel_tid}"):
                                    db_adjustment_reasons.delete_reason(project_id, _sel_mcr, _sel_tid)
                                    st.info("Reason cleared.")
                                    st.rerun()

                # Detect changes and save to database only on explicit user action
                if _save_clicked and _edited_df is not None:
                    _pivot_df_to_check = _pivot_df.drop(columns=["__task_id", "__mcr_key"], errors="ignore")
                    _pivot_df_default = _pivot_df_original.drop(columns=["__task_id", "__mcr_key"], errors="ignore")
                    _changes_saved = 0
                    _changes_reverted = 0
                    _reasons_saved = 0
                    _reasons_deleted = 0

                    def _is_save_target_row(_idx):
                        _row_mcr_raw = str(_pivot_df.iloc[_idx].get("__mcr_key", "") or "").strip()
                        if _row_mcr_raw in {"", "Data Type", "TOTAL", _financial_risk_key}:
                            return False
                        _task_name_raw = str(_pivot_df.iloc[_idx].get("Task Name") or "").strip()
                        _task_id_raw = _pivot_df.iloc[_idx].get("__task_id")
                        # Skip computed expandable MCR aggregate rows (Task Name empty, no task_id).
                        if pd.isna(_task_id_raw) and _task_name_raw == "":
                            return False
                        return True

                    # Include inline grid edits for Adjustment Reason in validation context.
                    _reason_map_effective = dict(_reason_map)
                    if "Adjustment Reason" in _edited_df.columns:
                        for _idx in range(len(_edited_df)):
                            if not _is_save_target_row(_idx):
                                continue
                            _row_mcr_raw = str(_pivot_df.iloc[_idx].get("__mcr_key", "") or "").strip()
                            _task_id_chk = _pivot_df.iloc[_idx].get("__task_id")
                            _tid_chk = int(_task_id_chk) if pd.notna(_task_id_chk) else -1
                            _edited_reason = str(_edited_df.iloc[_idx].get("Adjustment Reason", "") or "").strip()
                            _reason_map_effective[(_row_mcr_raw, _tid_chk)] = _edited_reason

                    # Detect which tasks have new/changed cell edits in this save action
                    _newly_adjusted = {}  # (mcr, task_id) -> task_name
                    for _col in _edit_cols:
                        if _col in _edited_df.columns and _col in _pivot_df_to_check.columns:
                            for _idx in range(len(_edited_df)):
                                if not _is_save_target_row(_idx):
                                    continue
                                _row_mcr_raw = str(_pivot_df.iloc[_idx].get("__mcr_key", "") or "").strip()
                                _orig_val = float(pd.to_numeric(_pivot_df_to_check.iloc[_idx][_col], errors="coerce") or 0.0)
                                _edit_val = float(pd.to_numeric(_edited_df.iloc[_idx][_col], errors="coerce") or 0.0)
                                _default_val = float(pd.to_numeric(_pivot_df_default.iloc[_idx][_col], errors="coerce") or 0.0)
                                if abs(_orig_val - _edit_val) > 0.01 and abs(_edit_val - _default_val) > 0.01:
                                    _task_id_chk = _pivot_df.iloc[_idx].get("__task_id")
                                    _tid_chk = int(_task_id_chk) if pd.notna(_task_id_chk) else -1
                                    _tn_chk_raw = str(_pivot_df.iloc[_idx].get("Task Name") or "").strip().lstrip("↳").strip()
                                    _tn_chk = _tn_chk_raw or "(MCR Total)"
                                    _newly_adjusted[(_row_mcr_raw, _tid_chk)] = _tn_chk

                    # Validate: all newly-adjusted tasks must have a reason
                    _missing_on_save = [
                        f"{_mcr} | {_tn}"
                        for (_mcr, _tid), _tn in _newly_adjusted.items()
                        if not _reason_map_effective.get((_mcr, _tid), "").strip()
                    ]
                    if _missing_on_save:
                        st.error(
                            "⛔ Cannot save: the following adjusted tasks are missing a reason. "
                            "Please fill in reasons in the table or the Adjustment Reasons panel before saving:\n\n- "
                            + "\n- ".join(_missing_on_save)
                        )
                    else:
                        # Persist inline reason edits from grid.
                        if "Adjustment Reason" in _edited_df.columns:
                            for _idx in range(len(_edited_df)):
                                if not _is_save_target_row(_idx):
                                    continue
                                _row_mcr_raw = str(_pivot_df.iloc[_idx].get("__mcr_key", "") or "").strip()
                                _task_id_chk = _pivot_df.iloc[_idx].get("__task_id")
                                _tid_chk = int(_task_id_chk) if pd.notna(_task_id_chk) else -1
                                _task_name_chk_raw = str(_pivot_df.iloc[_idx].get("Task Name") or "").strip().lstrip("↳").strip()
                                _task_name_chk = _task_name_chk_raw or "(MCR Total)"

                                _edited_reason = str(_edited_df.iloc[_idx].get("Adjustment Reason", "") or "").strip()
                                _existing_reason = str(_reason_map.get((_row_mcr_raw, _tid_chk), "") or "").strip()
                                if _edited_reason == _existing_reason:
                                    continue

                                if _edited_reason:
                                    _existing_reason_rec = db_adjustment_reasons.get_reason(project_id, _row_mcr_raw, _tid_chk)
                                    _existing_cat = ""
                                    if _existing_reason_rec:
                                        _existing_cat = str(_existing_reason_rec.get("reason_category", "") or "")
                                    db_adjustment_reasons.upsert_reason(
                                        project_id,
                                        _row_mcr_raw,
                                        _tid_chk,
                                        _task_name_chk,
                                        _edited_reason,
                                        _existing_cat,
                                    )
                                    _reasons_saved += 1
                                else:
                                    db_adjustment_reasons.delete_reason(project_id, _row_mcr_raw, _tid_chk)
                                    _reasons_deleted += 1

                        for _col in _edit_cols:
                            if _col in _edited_df.columns and _col in _pivot_df_to_check.columns:
                                for _idx in range(len(_edited_df)):
                                    # Skip non-data rows.
                                    if not _is_save_target_row(_idx):
                                        continue
                                    _row_mcr_raw = str(_pivot_df.iloc[_idx].get("__mcr_key", "") or "").strip()

                                    _orig_val = float(pd.to_numeric(_pivot_df_to_check.iloc[_idx][_col], errors="coerce") or 0.0)
                                    _edit_val = float(pd.to_numeric(_edited_df.iloc[_idx][_col], errors="coerce") or 0.0)
                                    _default_val = float(pd.to_numeric(_pivot_df_default.iloc[_idx][_col], errors="coerce") or 0.0)
                                    if abs(_orig_val - _edit_val) > 0.01:  # Changed
                                        _row_mcr = _row_mcr_raw
                                        # Get task_id from original pivot_df (with __task_id column)
                                        _task_id = _pivot_df.iloc[_idx].get("__task_id")
                                        if pd.isna(_task_id):
                                            _task_id = -1
                                        else:
                                            _task_id = int(_task_id)

                                        # If edited value equals default plan, remove override (cell-level revert).
                                        if abs(_edit_val - _default_val) <= 0.01:
                                            db_forecast_overrides.delete_forecast_override(
                                                project_id, _task_id, _row_mcr, _col
                                            )
                                            _changes_reverted += 1
                                        else:
                                            db_forecast_overrides.upsert_forecast_override(
                                                project_id, _task_id, _row_mcr, _col, _edit_val
                                            )
                                            _changes_saved += 1

                        if _changes_saved or _changes_reverted or _reasons_saved or _reasons_deleted:
                            st.success(
                                f"Saved {_changes_saved} override(s), reverted {_changes_reverted} cell(s), "
                                f"saved {_reasons_saved} reason(s), deleted {_reasons_deleted} reason(s)."
                            )
                            st.session_state[_editor_version_key] = st.session_state[_editor_version_key] + 1
                            st.session_state.pop(_editor_live_df_key, None)
                            st.session_state.pop(_editor_live_keys_key, None)
                            st.rerun()
                        else:
                            st.info("No plan or reason changes detected to save.")

                # Read-only preview with color coding for modified plan cells.
                # Keep the exact same visible columns/order as the input table for UI alignment.
                _preview_df = _pivot_df.drop(columns=["__task_id", "__mcr_key"], errors="ignore").copy()
                _preview_df = _preview_df[_editor_df.columns]

                def _highlight_overrides(_df):
                    _styles = pd.DataFrame("", index=_df.index, columns=_df.columns)
                    for _idx in _df.index:
                        _row_mcr = str(_pivot_df.iloc[_idx].get("__mcr_key", "") or "").strip()
                        _row_task_id = _pivot_df.iloc[_idx].get("__task_id")
                        if pd.isna(_row_task_id):
                            _row_task_id = -1
                        else:
                            _row_task_id = int(_row_task_id)
                        for _m in _edit_cols:
                            if (_row_mcr, _row_task_id, _m) in _override_map:
                                _styles.loc[_idx, _m] = "background-color: #FFE6CC"
                    return _styles

                st.caption("Preview: orange cells are manually overridden values.")
                _styled_preview = _preview_df.style.apply(_highlight_overrides, axis=None)
                _styled_preview = _styled_preview.format(
                    {c: "€ {:,.0f}" for c in _currency_cols},
                    na_rep="€ 0",
                )
                st.dataframe(_styled_preview, hide_index=True, use_container_width=True)

    st.warning(
        "**Financial risk management has moved to the main page.** Open **⚠️ 6. Financial risk** from the sidebar to register risks and coverage mappings."
    )

# ════════════════════════════════════════════════════════════════════════════
elif page == "⚠️ 6. Financial risk":
    st.title("⚠️ 6. Financial risk")
    st.caption("Reference: 6.1 Risk register | 6.2 Coverage mappings | 6.3 Financial risk aggregations | 6.4 Entity relationship summary | 6.5 Risk mitigation control panel")
    project_id, project = select_project()
    if not project_id:
        st.stop()

    st.caption(
        "Register and manage project-level financial risks not yet planned in task-level budget. "
        "Residual (uncovered) risk is distributed monthly and consumed in Forecast 5.1 as a dedicated row."
    )
    st.markdown(
        """
        <style>
        button[aria-label="Delete risk"],
        button[aria-label="Delete mapping"] {
            background-color: #c62828 !important;
            color: #ffffff !important;
            border: 1px solid #8e1b1b !important;
        }
        button[aria-label="Delete risk"]:hover,
        button[aria-label="Delete mapping"]:hover {
            background-color: #b71c1c !important;
            border-color: #7f1313 !important;
        }
        button[aria-label="Delete risk"]:focus,
        button[aria-label="Delete mapping"]:focus {
            box-shadow: 0 0 0 0.2rem rgba(198, 40, 40, 0.35) !important;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )

    try:
        _fr_start = datetime.date.fromisoformat(project.get("start_date") or "")
        _fr_end = datetime.date.fromisoformat(project.get("end_date") or "")
    except Exception:
        _fr_start = datetime.date.today().replace(day=1)
        _fr_end = _fr_start

    _fr_months = []
    _fr_cur = _fr_start.replace(day=1)
    while _fr_cur <= _fr_end.replace(day=1):
        _fr_months.append(_fr_cur.strftime("%Y-%m"))
        if _fr_cur.month == 12:
            _fr_cur = _fr_cur.replace(year=_fr_cur.year + 1, month=1)
        else:
            _fr_cur = _fr_cur.replace(month=_fr_cur.month + 1)

    def _fr_fmt_ym(_ym):
        _s = str(_ym or "").strip()
        if len(_s) == 7 and _s[4] == "-":
            try:
                return datetime.datetime.strptime(_s, "%Y-%m").strftime("%b-%y")
            except Exception:
                return _s
        return _s

    def _fr_parse_month_input(_txt):
        _v = str(_txt or "").strip()
        if not _v:
            return ""
        if len(_v) == 7 and _v[4] == "-":
            try:
                datetime.datetime.strptime(_v, "%Y-%m")
                return _v
            except Exception:
                return ""
        for _fmt in ("%b-%y", "%B-%y"):
            try:
                return datetime.datetime.strptime(_v, _fmt).strftime("%Y-%m")
            except Exception:
                continue
        return ""

    _fr_rows_raw = db.list_financial_risks(project_id)
    _fr_map_rows = db.list_financial_risk_mappings(project_id)
    _fr_bundle = db.compute_project_financial_risk_monthly(project_id, _fr_months)
    if _fr_bundle.get("errors"):
        st.warning("Validation: " + " | ".join(_fr_bundle.get("errors", [])))

    _fr_link_type_labels = {
        "standalone": "Standalone risk",
        "existing_task": "Originates from existing MCR task",
    }
    _fr_link_type_by_label = {v: k for k, v in _fr_link_type_labels.items()}
    _fr_mitigation_type_labels = {
        "standalone": "Standalone mitigation line",
        "existing_task": "Mitigation mapped to existing MCR task",
    }
    _fr_mitigation_type_by_label = {v: k for k, v in _fr_mitigation_type_labels.items()}

    def _fr_norm_link_type(_type_raw):
        _type = str(_type_raw or "standalone").strip().lower() or "standalone"
        if _type in {"existing", "existing mcr task", "linked", "linked_task", "linked_to_existing_task"}:
            return "existing_task"
        if _type in {"standalone", "existing_task"}:
            return _type
        return "standalone"

    def _fr_norm_mitigation_status(_status_raw):
        _status = str(_status_raw or "planned").strip().lower() or "planned"
        if _status == "implemented":
            return "approved"
        if _status == "included_in_plan":
            return "planned"
        if _status in {"identified", "planned", "approved", "cancelled"}:
            return _status
        return "planned"

    _fr_mitigation_status_labels = {
        "identified": "Identified (not reducing EAC)",
        "planned": "Planned (opportunity only)",
        "approved": "Approved (reduces EAC)",
        "cancelled": "Cancelled (not reducing EAC)",
    }
    _fr_status_labels = {
        "identified": "Identified",
        "planned": "Planned",
        "approved": "Approved",
        "cancelled": "Cancelled",
    }
    _fr_norm_status = _fr_norm_mitigation_status
    _fr_mitigation_status_by_label = {v: k for k, v in _fr_mitigation_status_labels.items()}
    _fr_eac_reducing_statuses = {"approved"}

    with st.expander("🧾 6.1 Financial risk register", expanded=True):
        st.caption("Define the risk itself here. Origin fields describe where the risk comes from; mitigation mappings are maintained separately in section 6.2.")
        _risk_options = {"(new)": None}
        for _r in _fr_rows_raw:
            _risk_options[f"[{_r['id']}] {_r.get('risk_name') or ''}"] = int(_r["id"])
        _risk_pick_label = st.selectbox(
            "Select risk to edit",
            list(_risk_options.keys()),
            key=f"fr_risk_pick_{project_id}",
        )
        _risk_pick_id = _risk_options[_risk_pick_label]
        _risk_existing = next((r for r in _fr_rows_raw if int(r["id"]) == int(_risk_pick_id)), None) if _risk_pick_id else None
    
        with st.form(key=f"fr_risk_form_{project_id}"):
            _fr_c1, _fr_c2 = st.columns([2, 1])
            _risk_name = _fr_c1.text_input("Financial risk (name)", value=str((_risk_existing or {}).get("risk_name") or ""))
            _risk_amount = _fr_c2.number_input(
                "Total Initial Amount (€)",
                min_value=0.0,
                step=0.01,
                format="%.2f",
                value=float((_risk_existing or {}).get("total_initial_amount") or 0.0),
            )
            _risk_desc = st.text_area("Description", value=str((_risk_existing or {}).get("description") or ""), height=80)
            _risk_month_display = st.text_input(
                "Month identified (MMM-YY)",
                value=_fr_fmt_ym((_risk_existing or {}).get("month_identified_ym") or ""),
                placeholder="Jan-26",
            )
            _risk_link_type_current = _fr_norm_link_type((_risk_existing or {}).get("link_type"))
            _risk_link_labels = list(_fr_link_type_by_label.keys())
            _risk_link_default_idx = _risk_link_labels.index(_fr_link_type_labels.get(_risk_link_type_current, "Standalone risk")) if _fr_link_type_labels.get(_risk_link_type_current, "Standalone risk") in _risk_link_labels else 0
            _rl_c1, _rl_c2, _rl_c3 = st.columns([2, 2, 3])
            _risk_link_label = _rl_c1.selectbox(
                "Risk origin type",
                _risk_link_labels,
                index=_risk_link_default_idx,
                key=f"fr_risk_link_type_{project_id}_{_risk_pick_id or 'new'}",
            )
            _risk_linked_mcr = _rl_c2.text_input(
                "Origin MCR Project No.",
                value=str((_risk_existing or {}).get("linked_mcr") or ""),
                key=f"fr_risk_linked_mcr_{project_id}_{_risk_pick_id or 'new'}",
            )
            _risk_linked_task = _rl_c3.text_input(
                "Origin task",
                value=str((_risk_existing or {}).get("linked_task_name") or ""),
                key=f"fr_risk_linked_task_{project_id}_{_risk_pick_id or 'new'}",
            )
    
            _save_risk = st.form_submit_button("Save risk")
            if _save_risk:
                _errors = []
                _risk_name_s = str(_risk_name or "").strip()
                _risk_ym = _fr_parse_month_input(_risk_month_display)
                _risk_link_type = _fr_link_type_by_label.get(_risk_link_label, "standalone")
                _risk_linked_mcr_s = str(_risk_linked_mcr or "").strip()
                _risk_linked_task_s = str(_risk_linked_task or "").strip()
                if not _risk_name_s:
                    _errors.append("Financial risk (name) is required.")
                if float(_risk_amount or 0.0) <= 0:
                    _errors.append("Total Initial Amount must be greater than 0.")
                if not _risk_ym:
                    _errors.append("Month identified must be a valid MMM-YY (example Jan-26).")
                elif _fr_months and _risk_ym > _fr_months[-1]:
                    _errors.append("Month identified cannot be after project end month.")
                if _risk_link_type == "existing_task" and (not _risk_linked_mcr_s or not _risk_linked_task_s):
                    _errors.append("Linked risks require both Linked MCR Project No. and Linked task.")
                if _errors:
                    st.error(" ".join(_errors))
                else:
                    if _risk_existing:
                        db.update_financial_risk(
                            _risk_existing["id"],
                            _risk_name_s,
                            _risk_amount,
                            _risk_desc,
                            _risk_ym,
                            _risk_link_type,
                            _risk_linked_mcr_s,
                            _risk_linked_task_s,
                        )
                        st.success("Financial risk updated.")
                    else:
                        db.create_financial_risk(
                            project_id,
                            _risk_name_s,
                            _risk_amount,
                            _risk_desc,
                            _risk_ym,
                            _risk_link_type,
                            _risk_linked_mcr_s,
                            _risk_linked_task_s,
                        )
                        st.success("Financial risk created.")
                    st.rerun()
    
        _fr_mitigation_types_by_risk = {}
        _fr_mappings_by_risk = {}
        _fr_mapped_mcrs_by_risk = {}
        _fr_mapped_tasks_by_risk = {}
        for _m in _fr_map_rows:
            _rid = int(_m.get("risk_id") or 0)
            _fr_mappings_by_risk.setdefault(_rid, []).append(_m)
            _mtype = _fr_norm_link_type(_m.get("mitigation_type") or "existing_task")
            _fr_mitigation_types_by_risk.setdefault(_rid, set()).add(_mtype)
            if _mtype == "existing_task":
                _mapped_mcr = str(_m.get("mapped_mcr") or "").strip()
                _mapped_task = str(_m.get("mapped_task_name") or "").strip()
                if _mapped_mcr:
                    _fr_mapped_mcrs_by_risk.setdefault(_rid, set()).add(_mapped_mcr)
                if _mapped_task:
                    _fr_mapped_tasks_by_risk.setdefault(_rid, set()).add(_mapped_task)
    
        _fr_table_rows = []
        for _rr in _fr_bundle.get("risk_rows", []):
            _risk_id = int(_rr.get("id") or 0)
            _total_initial_amount = float(_rr.get("total_initial_amount") or 0.0)
            _remaining_amount = float(_rr.get("remaining_amount") or 0.0)
            _origin_link_type = _fr_norm_link_type(_rr.get("link_type"))
            _origin_link_label = _fr_link_type_labels.get(_origin_link_type, _fr_link_type_labels["standalone"])
            _mitigation_types = sorted(_fr_mitigation_types_by_risk.get(_risk_id, set()))
            _approved_amount = float(_rr.get("eligible_mitigation_amount") or 0.0)
            _identified_amount = float(_rr.get("identified_mitigation_amount") or 0.0)
            if not _mitigation_types:
                _mitigation_mapping_label = "None"
            elif len(_mitigation_types) == 1:
                _mitigation_mapping_label = _fr_mitigation_type_labels.get(_mitigation_types[0], _mitigation_types[0])
            else:
                _mitigation_mapping_label = "Mixed: " + ", ".join(_fr_mitigation_type_labels.get(_t, _t) for _t in _mitigation_types)
            _origin_mcr_display = str(_rr.get("linked_mcr") or "").strip()
            _origin_task_display = str(_rr.get("linked_task_name") or "").strip()
            _coverage_items = []
            for _m in _fr_mappings_by_risk.get(_risk_id, []):
                _mcr_cov = _canonical_project_mcr(_m.get("mapped_mcr")) or "(blank)"
                _task_cov = str(_m.get("mapped_task_name") or "").strip() or "(blank task)"
                _status_cov = _fr_status_labels.get(_fr_norm_status(_m.get("mitigation_status")), "Planned")
                _amount_cov = float(_m.get("covered_amount") or 0.0)
                _coverage_items.append(f"{_mcr_cov} / {_task_cov}: {_status_cov} (€ {_amount_cov:,.0f})")
            _coverage_max_items = 2
            if _coverage_items:
                _coverage_shown = _coverage_items[:_coverage_max_items]
                _coverage_more = max(len(_coverage_items) - _coverage_max_items, 0)
                _coverage_detail = "; ".join(_coverage_shown)
                if _coverage_more > 0:
                    _coverage_detail += f"; +{_coverage_more} more"
            else:
                _coverage_detail = "No mapped mitigation actions"
            _mitigation_coverage = f"€ {_approved_amount:,.0f} approved + € {_identified_amount:,.0f} planned/identified; {_coverage_detail} -> € {_remaining_amount:,.0f} remaining"
    
            _row = {
                "Financial risk": _rr.get("risk_name") or "",
                "Description": _rr.get("description") or "",
                "Origin link type": _origin_link_label,
                "Mitigation mapping type": _mitigation_mapping_label,
                "Origin MCR Project": _origin_mcr_display,
                "Origin task": _origin_task_display,
                "Total Initial Amount": _total_initial_amount,
                "Month identified": _fr_fmt_ym(_rr.get("month_identified_ym") or ""),
                "Risk status": _rr.get("risk_status") or "",
                "EAC-reducing mitigation": float(_rr.get("eligible_mitigation_amount") or 0.0),
                "Identified mitigation only": float(_rr.get("identified_mitigation_amount") or 0.0),
                "Mitigation coverage": _mitigation_coverage,
            }
            for _m in _fr_months:
                _row[_m] = float((_rr.get("monthly") or {}).get(_m, 0.0) or 0.0)
            _row["Remaining risk amount (Total)"] = _remaining_amount
            _fr_table_rows.append(_row)
    
        _show_fr_month_cols = st.toggle(
            "Show monthly columns in risk summary",
            value=False,
            key=f"fr_show_month_cols_{project_id}",
        )
    
        if _fr_table_rows:
            _fr_df = pd.DataFrame(_fr_table_rows)
            _fr_month_cols = [m for m in _fr_months if m in _fr_df.columns]
            _fr_base_cols = [
                "Financial risk",
                "Description",
                "Origin link type",
                "Origin MCR Project",
                "Origin task",
                "Mitigation mapping type",
                "Total Initial Amount",
                "Month identified",
                "Risk status",
                "EAC-reducing mitigation",
                "Identified mitigation only",
                "Mitigation coverage",
                "Remaining risk amount (Total)",
            ]
            _fr_display_cols = _fr_base_cols + (_fr_month_cols if _show_fr_month_cols else [])
            _fr_df_view = _fr_df[_fr_display_cols].copy()
            _fr_currency_cols = ["Total Initial Amount", "EAC-reducing mitigation", "Identified mitigation only", "Remaining risk amount (Total)"]
            if _show_fr_month_cols:
                _fr_currency_cols += _fr_month_cols
    
            _fr_total_row = {c: "" for c in _fr_display_cols}
            _fr_total_row["Financial risk"] = "TOTAL"
            for _c in _fr_currency_cols:
                _fr_total_row[_c] = _fr_df_view[_c].sum() if _c in _fr_df_view.columns else 0.0
            _fr_df_with_total = pd.concat([_fr_df_view, pd.DataFrame([_fr_total_row])], ignore_index=True)
            st.dataframe(
                _fr_df_with_total,
                hide_index=True,
                use_container_width=True,
                column_config={
                    c: st.column_config.NumberColumn(format="€ %,.2f")
                    for c in _fr_currency_cols
                },
            )
        else:
            st.info("No financial risks yet.")
    
        if _fr_rows_raw:
            _del_risk_options = {f"[{r['id']}] {r.get('risk_name') or ''}": int(r["id"]) for r in _fr_rows_raw}
            _dr_c1, _dr_c2 = st.columns([4, 1])
            _del_risk_pick = _dr_c1.selectbox("Delete risk", list(_del_risk_options.keys()), key=f"fr_del_risk_pick_{project_id}")
            _dr_c2.write("")
            _dr_c2.write("")
            if _dr_c2.button("Delete risk", key=f"fr_del_risk_btn_{project_id}"):
                db.delete_financial_risk(_del_risk_options[_del_risk_pick])
                st.success("Financial risk deleted.")
                st.rerun()
    
    with st.expander("🔗 6.2 Coverage mappings", expanded=True):
        st.info(
            "Use this section to link one financial risk to one or more mitigation lines. A single risk can be mitigated by multiple MCR/Task lines. "
            "Only mitigations with status Approved reduce the risk amount used in EAC. "
            "Planned and Identified mitigations remain visible as opportunity context but do not reduce EAC."
        )
        if not _fr_rows_raw:
            st.info("Create at least one financial risk first.")
        else:
            _fr_name_by_id = {int(r["id"]): str(r.get("risk_name") or "") for r in _fr_rows_raw}
            _map_risk_options = {f"[{r['id']}] {r.get('risk_name') or ''}": int(r["id"]) for r in _fr_rows_raw}
            _map_risk_label = st.selectbox("Mitigate risk", list(_map_risk_options.keys()), key=f"fr_map_risk_{project_id}")
            _map_risk_id = _map_risk_options[_map_risk_label]
            _map_risk_row = next((r for r in _fr_rows_raw if int(r["id"]) == int(_map_risk_id)), None)
            _map_existing = [m for m in _fr_map_rows if int(m.get("risk_id") or 0) == int(_map_risk_id)]
    
            with st.form(key=f"fr_map_form_{project_id}"):
                _fm_c0, _fm_c_status, _fm_c_effective = st.columns([2, 2, 1])
                _map_type_labels = list(_fr_mitigation_type_by_label.keys())
                _map_type_label = _fm_c0.selectbox(
                    "Mitigation type",
                    _map_type_labels,
                    index=_map_type_labels.index("Mitigation mapped to existing MCR task") if "Mitigation mapped to existing MCR task" in _map_type_labels else 0,
                    key=f"fr_map_type_{project_id}",
                )
                _map_status_label = _fm_c_status.selectbox(
                    "Mitigation status",
                    list(_fr_mitigation_status_by_label.keys()),
                    index=list(_fr_mitigation_status_by_label.keys()).index("Planned (opportunity only)"),
                    key=f"fr_map_status_{project_id}",
                )
                _map_effective_month = _fm_c_effective.text_input("Effective month", value="", placeholder="Jan-26")
                _fm_c1, _fm_c2, _fm_c3 = st.columns([2, 2, 1])
                _map_mcr = _fm_c1.text_input("Mapping to MCR Project No.", value="")
                _map_task = _fm_c2.text_input("Mapping to Task", value="")
                _map_amount = _fm_c3.number_input("Covered amount (€)", min_value=0.0, step=0.01, format="%.2f", value=0.0)
                _map_notes = st.text_area("Mitigation notes", value="", height=70)
                _save_map = st.form_submit_button("Add mapping")
                if _save_map:
                    _errors = []
                    _map_type = _fr_mitigation_type_by_label.get(_map_type_label, "existing_task")
                    _map_status = _fr_mitigation_status_by_label.get(_map_status_label, "planned")
                    _effective_ym = _fr_parse_month_input(_map_effective_month) if str(_map_effective_month or "").strip() else ""
                    _mcr = str(_map_mcr or "").strip()
                    _task = str(_map_task or "").strip()
                    _covered = round(float(_map_amount or 0.0), 2)
                    if _map_type == "existing_task" and not _mcr:
                        _errors.append("Mapping to MCR Project No. is required.")
                    if _map_type == "existing_task" and not _task:
                        _errors.append("Mapping to Task is required.")
                    if _covered <= 0:
                        _errors.append("Covered amount must be greater than 0.")
                    if str(_map_effective_month or "").strip() and not _effective_ym:
                        _errors.append("Effective month must be a valid MMM-YY (example Jan-26).")
    
                    _initial = round(float((_map_risk_row or {}).get("total_initial_amount") or 0.0), 2)
                    _already = round(sum(float(m.get("covered_amount") or 0.0) for m in _map_existing), 2)
                    if _already + _covered > _initial + 0.0001:
                        _errors.append("Total covered amount cannot exceed Total Initial Amount.")
    
                    if _errors:
                        st.error(" ".join(_errors))
                    else:
                        db.create_financial_risk_mapping(
                            project_id,
                            _map_risk_id,
                            _mcr,
                            _task,
                            _covered,
                            _map_type,
                            _map_status,
                            _effective_ym,
                            _map_notes,
                        )
                        st.success("Mapping added.")
                        st.rerun()
    
            if _fr_map_rows:
                st.markdown("Edit existing risk mitigation")
                _edit_map_options = {
                    f"[{int(m.get('id') or 0)}] {_fr_name_by_id.get(int(m.get('risk_id') or 0), '')} | {m.get('mapped_mcr') or ''} | {m.get('mapped_task_name') or ''}": int(m.get("id") or 0)
                    for m in _fr_map_rows
                }
                _edit_map_pick = st.selectbox(
                    "Select mitigation to edit",
                    list(_edit_map_options.keys()),
                    key=f"fr_edit_map_pick_{project_id}",
                )
                _edit_mapping_id = _edit_map_options[_edit_map_pick]
                _edit_existing = next((m for m in _fr_map_rows if int(m.get("id") or 0) == int(_edit_mapping_id)), None)
    
                if _edit_existing:
                    _edit_risk_options = {f"[{r['id']}] {r.get('risk_name') or ''}": int(r["id"]) for r in _fr_rows_raw}
                    _edit_current_risk_id = int(_edit_existing.get("risk_id") or 0)
                    _edit_risk_labels = list(_edit_risk_options.keys())
                    _edit_default_risk_idx = 0
                    for _idx, _label in enumerate(_edit_risk_labels):
                        if int(_edit_risk_options[_label]) == _edit_current_risk_id:
                            _edit_default_risk_idx = _idx
                            break
    
                    with st.form(key=f"fr_edit_map_form_{project_id}_{_edit_mapping_id}"):
                        _em_risk_label = st.selectbox(
                            "Financial risk",
                            _edit_risk_labels,
                            index=_edit_default_risk_idx,
                            key=f"fr_edit_map_risk_{project_id}_{_edit_mapping_id}",
                        )
                        _edit_type_current = str(_edit_existing.get("mitigation_type") or "existing_task").strip() or "existing_task"
                        _edit_type_labels = list(_fr_mitigation_type_by_label.keys())
                        _edit_type_default_label = _fr_mitigation_type_labels.get(_edit_type_current, "Mitigation mapped to existing MCR task")
                        _edit_type_default_idx = _edit_type_labels.index(_edit_type_default_label) if _edit_type_default_label in _edit_type_labels else 0
                        _edit_status_current = _fr_norm_mitigation_status(_edit_existing.get("mitigation_status"))
                        _edit_status_labels = list(_fr_mitigation_status_by_label.keys())
                        _edit_status_default_idx = _edit_status_labels.index(_fr_mitigation_status_labels.get(_edit_status_current, "Planned (opportunity only)")) if _fr_mitigation_status_labels.get(_edit_status_current, "Planned (opportunity only)") in _edit_status_labels else 1
                        _em_meta_c1, _em_meta_c2, _em_meta_c3 = st.columns([2, 2, 1])
                        _edit_type_label = _em_meta_c1.selectbox(
                            "Mitigation type",
                            _edit_type_labels,
                            index=_edit_type_default_idx,
                            key=f"fr_edit_map_type_{project_id}_{_edit_mapping_id}",
                        )
                        _edit_status_label = _em_meta_c2.selectbox(
                            "Mitigation status",
                            _edit_status_labels,
                            index=_edit_status_default_idx,
                            key=f"fr_edit_map_status_{project_id}_{_edit_mapping_id}",
                        )
                        _edit_effective_month = _em_meta_c3.text_input(
                            "Effective month",
                            value=_fr_fmt_ym(_edit_existing.get("effective_month_ym") or ""),
                            placeholder="Jan-26",
                            key=f"fr_edit_map_effective_{project_id}_{_edit_mapping_id}",
                        )
                        _em_c1, _em_c2, _em_c3 = st.columns([2, 2, 1])
                        _edit_mcr = _em_c1.text_input(
                            "Mapping to MCR Project No.",
                            value=str(_edit_existing.get("mapped_mcr") or ""),
                            key=f"fr_edit_map_mcr_{project_id}_{_edit_mapping_id}",
                        )
                        _edit_task = _em_c2.text_input(
                            "Mapping to Task",
                            value=str(_edit_existing.get("mapped_task_name") or ""),
                            key=f"fr_edit_map_task_{project_id}_{_edit_mapping_id}",
                        )
                        _edit_amount = _em_c3.number_input(
                            "Covered amount (€)",
                            min_value=0.0,
                            step=0.01,
                            format="%.2f",
                            value=float(_edit_existing.get("covered_amount") or 0.0),
                            key=f"fr_edit_map_amount_{project_id}_{_edit_mapping_id}",
                        )
                        _edit_notes = st.text_area(
                            "Mitigation notes",
                            value=str(_edit_existing.get("notes") or ""),
                            height=70,
                            key=f"fr_edit_map_notes_{project_id}_{_edit_mapping_id}",
                        )
                        _save_edit_map = st.form_submit_button("Save mitigation changes")
                        if _save_edit_map:
                            _errors = []
                            _edit_risk_id = _edit_risk_options[_em_risk_label]
                            _edit_type = _fr_mitigation_type_by_label.get(_edit_type_label, "existing_task")
                            _edit_status = _fr_mitigation_status_by_label.get(_edit_status_label, "planned")
                            _edit_effective_ym = _fr_parse_month_input(_edit_effective_month) if str(_edit_effective_month or "").strip() else ""
                            _mcr = str(_edit_mcr or "").strip()
                            _task = str(_edit_task or "").strip()
                            _covered = round(float(_edit_amount or 0.0), 2)
                            if _edit_type == "existing_task" and not _mcr:
                                _errors.append("Mapping to MCR Project No. is required.")
                            if _edit_type == "existing_task" and not _task:
                                _errors.append("Mapping to Task is required.")
                            if _covered <= 0:
                                _errors.append("Covered amount must be greater than 0.")
                            if str(_edit_effective_month or "").strip() and not _edit_effective_ym:
                                _errors.append("Effective month must be a valid MMM-YY (example Jan-26).")
    
                            _target_risk_row = next((r for r in _fr_rows_raw if int(r["id"]) == int(_edit_risk_id)), None)
                            _initial = round(float((_target_risk_row or {}).get("total_initial_amount") or 0.0), 2)
                            _already = round(
                                sum(
                                    float(m.get("covered_amount") or 0.0)
                                    for m in _fr_map_rows
                                    if int(m.get("risk_id") or 0) == int(_edit_risk_id)
                                    and int(m.get("id") or 0) != int(_edit_mapping_id)
                                ),
                                2,
                            )
                            if _already + _covered > _initial + 0.0001:
                                _errors.append("Total covered amount cannot exceed Total Initial Amount.")
    
                            if _errors:
                                st.error(" ".join(_errors))
                            else:
                                db.update_financial_risk_mapping(
                                    _edit_mapping_id,
                                    _edit_risk_id,
                                    _mcr,
                                    _task,
                                    _covered,
                                    _edit_type,
                                    _edit_status,
                                    _edit_effective_ym,
                                    _edit_notes,
                                )
                                st.success("Risk mitigation updated.")
                                st.rerun()
    
            st.markdown("All risk mitigations")
            st.caption("Risk rows show the risk origin from 6.1. Expanded child rows show mitigation mappings from 6.2.")
            _risk_expand_key = f"fr_mitigation_expanded_{project_id}"
            if _risk_expand_key not in st.session_state:
                st.session_state[_risk_expand_key] = {}
    
            _risk_ids = [int(r.get("id") or 0) for r in _fr_rows_raw]
            if _risk_ids:
                _ex_c1, _ex_c2, _ex_c3, _ex_c4 = st.columns([3, 1, 1, 1])
                _risk_toggle_options = {
                    f"[{int(r.get('id') or 0)}] {r.get('risk_name') or ''}": int(r.get("id") or 0)
                    for r in _fr_rows_raw
                }
                _toggle_label = _ex_c1.selectbox(
                    "Risk drill-down",
                    list(_risk_toggle_options.keys()),
                    key=f"{_risk_expand_key}__pick",
                )
                if _ex_c2.button("Toggle", key=f"{_risk_expand_key}__toggle"):
                    _rid = _risk_toggle_options[_toggle_label]
                    _expanded = dict(st.session_state[_risk_expand_key])
                    _expanded[_rid] = not bool(_expanded.get(_rid, False))
                    st.session_state[_risk_expand_key] = _expanded
                    st.rerun()
                if _ex_c3.button("Expand All", key=f"{_risk_expand_key}__expand_all"):
                    st.session_state[_risk_expand_key] = {rid: True for rid in _risk_ids}
                    st.rerun()
                if _ex_c4.button("Collapse All", key=f"{_risk_expand_key}__collapse_all"):
                    st.session_state[_risk_expand_key] = {}
                    st.rerun()
    
            _maps_by_risk = {}
            for m in _fr_map_rows:
                _maps_by_risk.setdefault(int(m.get("risk_id") or 0), []).append(m)
    
            _mitigation_rows = []
            _risk_initial_total = 0.0
            _risk_covered_total = 0.0
            _risk_identified_total = 0.0
            _risk_remaining_total = 0.0
            for _rr in _fr_bundle.get("risk_rows", []):
                _rid = int(_rr.get("id") or 0)
                _initial = float(_rr.get("total_initial_amount") or 0.0)
                _remaining = float(_rr.get("remaining_amount") or 0.0)
                _covered = float(_rr.get("eligible_mitigation_amount") or max(0.0, _initial - _remaining))
                _identified_only = float(_rr.get("identified_mitigation_amount") or 0.0)
                _risk_initial_total += _initial
                _risk_covered_total += _covered
                _risk_identified_total += _identified_only
                _risk_remaining_total += _remaining
                _is_expanded = bool(st.session_state[_risk_expand_key].get(_rid, False))
                _risk_name = str(_rr.get("risk_name") or "").strip() or f"Risk #{_rid}"
                _risk_mappings = _maps_by_risk.get(_rid, [])
                _prefix = "▼" if _is_expanded and _risk_mappings else ("▶" if _risk_mappings else "")
                _risk_label = f"{_prefix} {_risk_name}".strip()
                _risk_status_raw = str(_rr.get("risk_status") or "").strip().lower()
                if _risk_status_raw == "fully covered":
                    _risk_status_label = "✅ Fully covered"
                elif _risk_status_raw == "partially covered":
                    _risk_status_label = "🟡 Partially covered"
                else:
                    _risk_status_label = "🔴 Not covered"
                _mitigation_rows.append(
                    {
                        "Financial risk": _risk_label,
                        "Link type": _fr_link_type_labels.get(_fr_norm_link_type(_rr.get("link_type")), _fr_link_type_labels["standalone"]),
                        "MCR Project": "",
                        "Task": "",
                        "Initial risk amount": _initial,
                        "EAC-reducing mitigation": _covered,
                        "Identified mitigation only": _identified_only,
                        "Remaining amount": _remaining,
                        "Risk status": _risk_status_label,
                        "Mitigation status": "",
                        "Effective month": "",
                        "Notes": "",
                    }
                )
                if _is_expanded:
                    for _m in _risk_mappings:
                        _mit_status = _fr_norm_mitigation_status(_m.get("mitigation_status"))
                        _is_eac_reducing = _mit_status in _fr_eac_reducing_statuses
                        _mit_amount = float(_m.get("covered_amount") or 0.0)
                        _mitigation_rows.append(
                            {
                                "Financial risk": "    ↳ Covered by",
                                "Link type": _fr_mitigation_type_labels.get(_fr_norm_link_type(_m.get("mitigation_type") or "existing_task"), "Mitigation mapped to existing MCR task"),
                                "MCR Project": str(_m.get("mapped_mcr") or ""),
                                "Task": str(_m.get("mapped_task_name") or ""),
                                "Initial risk amount": None,
                                "EAC-reducing mitigation": _mit_amount if _is_eac_reducing else 0.0,
                                "Identified mitigation only": 0.0 if _is_eac_reducing else _mit_amount,
                                "Remaining amount": None,
                                "Risk status": "",
                                "Mitigation status": _fr_mitigation_status_labels.get(_mit_status, _mit_status),
                                "Effective month": _fr_fmt_ym(_m.get("effective_month_ym") or ""),
                                "Notes": str(_m.get("notes") or ""),
                            }
                        )
    
            if _mitigation_rows:
                _mitigation_total = {
                    "Financial risk": "TOTAL",
                    "Link type": "",
                    "MCR Project": "",
                    "Task": "",
                    "Initial risk amount": _risk_initial_total,
                    "EAC-reducing mitigation": _risk_covered_total,
                    "Identified mitigation only": _risk_identified_total,
                    "Remaining amount": _risk_remaining_total,
                    "Risk status": "",
                    "Mitigation status": "",
                    "Effective month": "",
                    "Notes": "",
                }
                _mitigation_df = pd.DataFrame(_mitigation_rows + [_mitigation_total])
                st.dataframe(
                    _mitigation_df,
                    hide_index=True,
                    use_container_width=True,
                    column_config={
                        "Initial risk amount": st.column_config.NumberColumn(format="€ %,.2f"),
                        "EAC-reducing mitigation": st.column_config.NumberColumn(format="€ %,.2f"),
                        "Identified mitigation only": st.column_config.NumberColumn(format="€ %,.2f"),
                        "Remaining amount": st.column_config.NumberColumn(format="€ %,.2f"),
                    },
                )
                _mitigation_xlsx = BytesIO()
                with pd.ExcelWriter(_mitigation_xlsx, engine="openpyxl") as _writer:
                    _mitigation_df.to_excel(_writer, index=False, sheet_name="Risk mitigation")
                    _ws = _writer.sheets["Risk mitigation"]
                    _apply_excel_currency_format(_ws, _mitigation_df)
                    for _col in _ws.columns:
                        _max_len = max(len(str(_cell.value or "")) for _cell in _col)
                        _ws.column_dimensions[_col[0].column_letter].width = min(max(_max_len + 2, 12), 45)
                _safe_project_name = re.sub(r"[^A-Za-z0-9_-]+", "_", str(project.get("name") or "project")).strip("_") or "project"
                st.download_button(
                    "Download as XLSX",
                    data=_mitigation_xlsx.getvalue(),
                    file_name=f"financial_risk_mitigation_{_safe_project_name}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key=f"fr_mitigation_xlsx_{project_id}",
                )
    
            with st.expander("📊 6.3 Financial risk aggregations", expanded=False):
                st.caption(
                    "Pivot-style summary by mitigation action. Parent rows show mitigation totals; expanded child rows show each mapped financial risk."
                )
    
                _risk_by_id = {int(_r.get("id") or 0): _r for _r in _fr_rows_raw}
                _mit_agg = {}
                for _m in _fr_map_rows:
                    _rid = int(_m.get("risk_id") or 0)
                    _risk_row = _risk_by_id.get(_rid, {})
                    _mapped_mcr = str(_m.get("mapped_mcr") or "").strip()
                    _mapped_task = str(_m.get("mapped_task_name") or "").strip()
                    _mit_type_key = _fr_norm_link_type(_m.get("mitigation_type") or "existing_task")
                    _mit_type_label = _fr_mitigation_type_labels.get(_mit_type_key, _mit_type_key)
                    _covered_amount = float(_m.get("covered_amount") or 0.0)
                    _risk_name = str(_risk_row.get("risk_name") or "").strip() or f"Risk #{_rid}"
                    _risk_initial_amount = float(_risk_row.get("total_initial_amount") or 0.0)
                    _origin_risk_mcr = str(_risk_row.get("linked_mcr") or "").strip()
                    _origin_risk_task = str(_risk_row.get("linked_task_name") or "").strip()
                    _mit_name = _mapped_task or "(Standalone mitigation line)"
    
                    _key = (_mit_name, _mapped_mcr, _mapped_task, _mit_type_label)
                    _mit_agg.setdefault(
                        _key,
                        {
                            "risk_ids": set(),
                            "risk_names": set(),
                            "origin_mcrs": set(),
                            "origin_tasks": set(),
                            "risk_initial_total": 0.0,
                            "covered_total": 0.0,
                            "children": [],
                        },
                    )
                    _mit_agg[_key]["covered_total"] += _covered_amount
                    _mit_agg[_key]["risk_names"].add(_risk_name)
                    if _origin_risk_mcr:
                        _mit_agg[_key]["origin_mcrs"].add(_origin_risk_mcr)
                    if _origin_risk_task:
                        _mit_agg[_key]["origin_tasks"].add(_origin_risk_task)
                    _mit_agg[_key]["children"].append(
                        {
                            "risk_name": _risk_name,
                            "covered_amount": _covered_amount,
                            "risk_initial_amount": _risk_initial_amount,
                            "origin_risk_mcr": _origin_risk_mcr,
                            "origin_risk_task": _origin_risk_task,
                            "risk_type": _mit_type_label,
                        }
                    )
                    if _rid > 0 and _rid not in _mit_agg[_key]["risk_ids"]:
                        _mit_agg[_key]["risk_ids"].add(_rid)
                        _mit_agg[_key]["risk_initial_total"] += _risk_initial_amount
    
                _agg_expand_key = f"fr_agg_expanded_{project_id}"
                if _agg_expand_key not in st.session_state:
                    st.session_state[_agg_expand_key] = {}
    
                _agg_keys = sorted(_mit_agg.keys(), key=lambda _k: (_k[0].lower(), _k[1].lower(), _k[2].lower(), _k[3].lower()))
                if _agg_keys:
                    _ae1, _ae2, _ae3, _ae4 = st.columns([3, 1, 1, 1])
                    _agg_toggle_options = {
                        f"{_k[0]} | {_k[1] or '(blank MCR)'} | {_k[2] or '(blank task)'}": str(_k)
                        for _k in _agg_keys
                    }
                    _agg_pick = _ae1.selectbox(
                        "Mitigation action drill-down",
                        list(_agg_toggle_options.keys()),
                        key=f"{_agg_expand_key}__pick",
                    )
                    if _ae2.button("Toggle", key=f"{_agg_expand_key}__toggle"):
                        _k = _agg_toggle_options[_agg_pick]
                        _expanded = dict(st.session_state[_agg_expand_key])
                        _expanded[_k] = not bool(_expanded.get(_k, False))
                        st.session_state[_agg_expand_key] = _expanded
                        st.rerun()
                    if _ae3.button("Expand All", key=f"{_agg_expand_key}__expand_all"):
                        st.session_state[_agg_expand_key] = {str(_k): True for _k in _agg_keys}
                        st.rerun()
                    if _ae4.button("Collapse All", key=f"{_agg_expand_key}__collapse_all"):
                        st.session_state[_agg_expand_key] = {}
                        st.rerun()
    
                _agg_rows = []
                _agg_mitigation_total = 0.0
                _agg_underlying_total = 0.0
                _dedup_risk_ids = {
                    int(_m.get("risk_id") or 0)
                    for _m in _fr_map_rows
                    if int(_m.get("risk_id") or 0) > 0
                }
                _agg_underlying_total_dedup = sum(
                    float((_risk_by_id.get(_rid) or {}).get("total_initial_amount") or 0.0)
                    for _rid in _dedup_risk_ids
                )
                for _k in _agg_keys:
                    _mit_name, _mapped_mcr, _mapped_task, _mit_type_label = _k
                    _bucket = _mit_agg[_k]
                    _expanded = bool(st.session_state[_agg_expand_key].get(str(_k), False))
                    _prefix = "▼" if _expanded and _bucket.get("children") else ("▶" if _bucket.get("children") else "")
                    _display_name = f"{_prefix} {_mit_name}".strip()
                    _risk_name_list = sorted(_bucket.get("risk_names", set()))
                    _origin_mcr_list = sorted(_bucket.get("origin_mcrs", set()))
                    _origin_task_list = sorted(_bucket.get("origin_tasks", set()))
    
                    _covered_total = float(_bucket.get("covered_total", 0.0) or 0.0)
                    _risk_initial_total = float(_bucket.get("risk_initial_total", 0.0) or 0.0)
                    _agg_mitigation_total += _covered_total
                    _agg_underlying_total += _risk_initial_total
    
                    _agg_rows.append(
                        {
                            "Risk mitigation Name": _display_name,
                            "Risk mitigation amount (€)": _covered_total,
                            "MCR Project #": _mapped_mcr,
                            "MCR Project Task name": _mapped_task,
                            "Origin risk MCR Project #": ", ".join(_origin_mcr_list),
                            "Origin risk Task name": ", ".join(_origin_task_list),
                            "Mapping to financial risk": ", ".join(_risk_name_list),
                            "Financial risk type": _mit_type_label,
                            "Mitigated amount for underlying financial risk (€)": _risk_initial_total,
                        }
                    )
    
                    if _expanded:
                        for _child in _bucket.get("children", []):
                            _agg_rows.append(
                                {
                                    "Risk mitigation Name": "    ↳ risk mapping",
                                    "Risk mitigation amount (€)": float(_child.get("covered_amount") or 0.0),
                                    "MCR Project #": _mapped_mcr,
                                    "MCR Project Task name": _mapped_task,
                                    "Origin risk MCR Project #": str(_child.get("origin_risk_mcr") or ""),
                                    "Origin risk Task name": str(_child.get("origin_risk_task") or ""),
                                    "Mapping to financial risk": str(_child.get("risk_name") or ""),
                                    "Financial risk type": str(_child.get("risk_type") or ""),
                                    "Mitigated amount for underlying financial risk (€)": float(_child.get("risk_initial_amount") or 0.0),
                                }
                            )
    
                if _agg_rows:
                    _agg_k1, _agg_k2, _agg_k3 = st.columns(3)
                    _agg_k1.metric("Total risk mitigation amount", f"€ {_agg_mitigation_total:,.2f}")
                    _agg_k2.metric("Underlying risk total (mapping-centric)", f"€ {_agg_underlying_total:,.2f}")
                    _agg_k3.metric("Underlying risk total (deduplicated)", f"€ {_agg_underlying_total_dedup:,.2f}")
                    st.caption(
                        "Deduplicated underlying risk total counts each linked financial risk once, even if mapped by multiple mitigation actions."
                    )
    
                    _agg_total_row = {
                        "Risk mitigation Name": "TOTAL",
                        "Risk mitigation amount (€)": _agg_mitigation_total,
                        "MCR Project #": "",
                        "MCR Project Task name": "",
                        "Origin risk MCR Project #": "",
                        "Origin risk Task name": "",
                        "Mapping to financial risk": "",
                        "Financial risk type": "",
                        "Mitigated amount for underlying financial risk (€)": _agg_underlying_total,
                    }
                    _agg_df = pd.DataFrame(_agg_rows + [_agg_total_row])
                    st.dataframe(
                        _agg_df,
                        hide_index=True,
                        use_container_width=True,
                        column_config={
                            "Risk mitigation amount (€)": st.column_config.NumberColumn(format="€ %,.2f"),
                            "Mitigated amount for underlying financial risk (€)": st.column_config.NumberColumn(format="€ %,.2f"),
                        },
                    )
                else:
                    st.info("No financial risks yet.")
    
            with st.expander("🔄 6.4 Entity relationship summary", expanded=False):
                st.caption(
                    "Cross-entity overview of Original MCR tasks, Financial risks, and Mitigation mappings using the data currently entered in the app."
                )
        
                _rel_plan_tasks = db.get_plan_tasks(project_id)
                _rel_plan_cols = db.get_plan_columns(project_id)
                _rel_text_values_map = db.get_plan_text_values_for_project(project_id)
                _rel_value_map = db.get_plan_values_for_project(project_id)
                _rel_mcr_col = _select_best_project_mcr_col(_rel_plan_cols, _rel_plan_tasks, _rel_text_values_map, _rel_value_map)
                _rel_total_col = next((c for c in _rel_plan_cols if str(c.get("col_type") or "") == "total"), None)
        
                _rel_origin_risk_links = {}
                _rel_risk_ids_by_task = {}
                for _r in _fr_rows_raw:
                    _rid = int(_r.get("id") or 0)
                    _link_type = _fr_norm_link_type(_r.get("link_type"))
                    if _link_type != "existing_task":
                        continue
                    _omcr = str(_r.get("linked_mcr") or "").strip()
                    _otask = str(_r.get("linked_task_name") or "").strip()
                    if not _omcr and not _otask:
                        continue
                    _key = (_omcr.lower(), _otask.lower())
                    _rel_origin_risk_links.setdefault(_key, []).append(_r)
                    _rel_risk_ids_by_task.setdefault(_key, set()).add(_rid)
        
                _rel_mapped_links = {}
                _rel_approved_mitigation_by_task = {}
                for _m in _fr_map_rows:
                    _mmcr = str(_m.get("mapped_mcr") or "").strip()
                    _mtask = str(_m.get("mapped_task_name") or "").strip()
                    if not _mmcr and not _mtask:
                        continue
                    _mkey = (_mmcr.lower(), _mtask.lower())
                    _rel_mapped_links.setdefault(_mkey, []).append(_m)
                    if _fr_norm_mitigation_status(_m.get("mitigation_status")) in _fr_eac_reducing_statuses:
                        _rel_approved_mitigation_by_task[_mkey] = _rel_approved_mitigation_by_task.get(_mkey, 0.0) + float(_m.get("covered_amount") or 0.0)
        
                _task_summary_rows = []
                for _t in _rel_plan_tasks:
                    _tid = int(_t.get("id") or 0)
                    _task_name = str(_t.get("task_name") or "").strip()
                    _mcr_val = ""
                    if _rel_mcr_col:
                        _mcr_raw = _rel_text_values_map.get((_tid, _rel_mcr_col), "")
                        if not str(_mcr_raw or "").strip():
                            _mcr_raw = _rel_value_map.get((_tid, _rel_mcr_col), "")
                        _mcr_val = _canonical_project_mcr(_mcr_raw)
                    _task_key = (str(_mcr_val or "").lower(), _task_name.lower())
        
                    _origin_risks = _rel_origin_risk_links.get(_task_key, [])
                    _mapped_rows = _rel_mapped_links.get(_task_key, [])
                    _approved_mitigation = float(_rel_approved_mitigation_by_task.get(_task_key, 0.0) or 0.0)
        
                    _plan_total = 0.0
                    if _rel_total_col:
                        _plan_total = float(_rel_value_map.get((_tid, _rel_total_col.get("col_key")), 0.0) or 0.0)
        
                    _task_summary_rows.append(
                        {
                            "Task id": _tid,
                            "Original MCR Project #": _mcr_val,
                            "Original MCR Task name": _task_name,
                            "Plan total (€)": _plan_total,
                            "Origin-linked financial risks (#)": len(_origin_risks),
                            "Origin-linked financial risk amount (€)": sum(float(_r.get("total_initial_amount") or 0.0) for _r in _origin_risks),
                            "Mapped mitigation rows (#)": len(_mapped_rows),
                            "Mapped mitigation covered amount (€)": sum(float(_m.get("covered_amount") or 0.0) for _m in _mapped_rows),
                            "Approved mitigation amount (€)": _approved_mitigation,
                        }
                    )
        
                _standalone_risks = [
                    _r for _r in _fr_rows_raw
                    if _fr_norm_link_type(_r.get("link_type")) == "standalone"
                ]
        
                _relationship_rows = []
                _fr_name_by_id_rel = {int(_r.get("id") or 0): str(_r.get("risk_name") or "") for _r in _fr_rows_raw}
                for _m in _fr_map_rows:
                    _rid = int(_m.get("risk_id") or 0)
                    _risk_row = next((_r for _r in _fr_rows_raw if int(_r.get("id") or 0) == _rid), None)
                    _relationship_rows.append(
                        {
                            "Risk id": _rid,
                            "Financial risk": _fr_name_by_id_rel.get(_rid, ""),
                            "Initial risk amount (€)": float((_risk_row or {}).get("total_initial_amount") or 0.0),
                            "Risk link_type": _fr_norm_link_type((_risk_row or {}).get("link_type")),
                            "Origin MCR Project #": str((_risk_row or {}).get("linked_mcr") or ""),
                            "Origin MCR Task name": str((_risk_row or {}).get("linked_task_name") or ""),
                            "Mitigation mapping id": int(_m.get("id") or 0),
                            "Mitigation type": _fr_norm_link_type(_m.get("mitigation_type")),
                            "Mapped MCR Project #": str(_m.get("mapped_mcr") or ""),
                            "Mapped MCR Task name": str(_m.get("mapped_task_name") or ""),
                            "Covered amount (€)": float(_m.get("covered_amount") or 0.0),
                            "Mitigation status": _fr_norm_mitigation_status(_m.get("mitigation_status")),
                            "Affects EAC": "Yes" if _fr_norm_mitigation_status(_m.get("mitigation_status")) in _fr_eac_reducing_statuses else "No",
                        }
                    )
        
                _r64_k1, _r64_k2, _r64_k3, _r64_k4 = st.columns(4)
                _r64_k1.metric("Original MCR tasks", f"{len(_rel_plan_tasks):,}")
                _r64_k2.metric("Financial risks", f"{len(_fr_rows_raw):,}")
                _r64_k3.metric("Standalone risks", f"{len(_standalone_risks):,}")
                _r64_k4.metric("Mitigation mappings", f"{len(_fr_map_rows):,}")
        
                st.caption("Task-level relationship summary (Original task -> Risks/Mitigations)")
                if _task_summary_rows:
                    _task_rel_df = pd.DataFrame(_task_summary_rows)
                    _task_rel_total = {
                        "Task id": "",
                        "Original MCR Project #": "",
                        "Original MCR Task name": "TOTAL",
                        "Plan total (€)": float(_task_rel_df["Plan total (€)"].sum() if "Plan total (€)" in _task_rel_df.columns else 0.0),
                        "Origin-linked financial risks (#)": int(_task_rel_df["Origin-linked financial risks (#)"].sum() if "Origin-linked financial risks (#)" in _task_rel_df.columns else 0),
                        "Origin-linked financial risk amount (€)": float(_task_rel_df["Origin-linked financial risk amount (€)"].sum() if "Origin-linked financial risk amount (€)" in _task_rel_df.columns else 0.0),
                        "Mapped mitigation rows (#)": int(_task_rel_df["Mapped mitigation rows (#)"].sum() if "Mapped mitigation rows (#)" in _task_rel_df.columns else 0),
                        "Mapped mitigation covered amount (€)": float(_task_rel_df["Mapped mitigation covered amount (€)"].sum() if "Mapped mitigation covered amount (€)" in _task_rel_df.columns else 0.0),
                        "Approved mitigation amount (€)": float(_task_rel_df["Approved mitigation amount (€)"].sum() if "Approved mitigation amount (€)" in _task_rel_df.columns else 0.0),
                    }
                    _task_rel_df = pd.concat([_task_rel_df, pd.DataFrame([_task_rel_total])], ignore_index=True)
                    st.dataframe(
                        _task_rel_df,
                        hide_index=True,
                        use_container_width=True,
                        column_config={
                            "Plan total (€)": st.column_config.NumberColumn(format="€ %,.2f"),
                            "Origin-linked financial risk amount (€)": st.column_config.NumberColumn(format="€ %,.2f"),
                            "Mapped mitigation covered amount (€)": st.column_config.NumberColumn(format="€ %,.2f"),
                            "Approved mitigation amount (€)": st.column_config.NumberColumn(format="€ %,.2f"),
                        },
                    )
                else:
                    st.info("No original plan tasks available for relationship summary.")
        
                st.caption("Mapping-level relationship trace (Financial risk <-> Mitigation mapping <-> MCR task)")
                if _relationship_rows:
                    _rel_df = pd.DataFrame(_relationship_rows)
                    _rel_risk_amount_by_id = {
                        int(_r.get("id") or 0): float(_r.get("total_initial_amount") or 0.0)
                        for _r in _fr_rows_raw
                        if int(_r.get("id") or 0) > 0
                    }
                    _rel_dedup_risk_ids = {
                        int(_rid) for _rid in _rel_df.get("Risk id", pd.Series(dtype=int)).tolist()
                        if str(_rid).strip() and int(_rid or 0) > 0
                    }
                    _rel_initial_total_mapping = float(_rel_df["Initial risk amount (€)"].sum() if "Initial risk amount (€)" in _rel_df.columns else 0.0)
                    _rel_initial_total_dedup = float(sum(_rel_risk_amount_by_id.get(_rid, 0.0) for _rid in _rel_dedup_risk_ids))
                    _rel_covered_total = float(_rel_df["Covered amount (€)"].sum() if "Covered amount (€)" in _rel_df.columns else 0.0)
        
                    _r64_m1, _r64_m2, _r64_m3 = st.columns(3)
                    _r64_m1.metric("Initial risk total (mapping-centric)", f"€ {_rel_initial_total_mapping:,.2f}")
                    _r64_m2.metric("Initial risk total (deduplicated)", f"€ {_rel_initial_total_dedup:,.2f}")
                    _r64_m3.metric("Covered amount total", f"€ {_rel_covered_total:,.2f}")
                    st.caption("Deduplicated initial risk total counts each risk id once even when mapped multiple times.")
        
                    _rel_total = {
                        "Risk id": "",
                        "Financial risk": "TOTAL (mapping-centric)",
                        "Initial risk amount (€)": _rel_initial_total_mapping,
                        "Risk link_type": "",
                        "Origin MCR Project #": "",
                        "Origin MCR Task name": "",
                        "Mitigation mapping id": "",
                        "Mitigation type": "",
                        "Mapped MCR Project #": "",
                        "Mapped MCR Task name": "",
                        "Covered amount (€)": _rel_covered_total,
                        "Mitigation status": "",
                        "Affects EAC": "",
                    }
                    _rel_df = pd.concat([_rel_df, pd.DataFrame([_rel_total])], ignore_index=True)
                    st.dataframe(
                        _rel_df,
                        hide_index=True,
                        use_container_width=True,
                        column_config={
                            "Initial risk amount (€)": st.column_config.NumberColumn(format="€ %,.2f"),
                            "Covered amount (€)": st.column_config.NumberColumn(format="€ %,.2f"),
                        },
                    )
                else:
                    st.info("No mitigation mappings available for relationship trace.")
        
            with st.expander("🎛️ 6.5 Risk mitigation control panel", expanded=False):
                st.caption("View and update the implementation status of all risk mitigation mappings. Status changes save immediately per row.")
        
                if not _fr_map_rows:
                    st.info("No mitigation mappings available. Add mappings in section 6.2.")
                else:
                    _ctrl_approved_total = sum(
                        float(_m.get("covered_amount") or 0.0)
                        for _m in _fr_map_rows
                        if _fr_norm_mitigation_status(_m.get("mitigation_status")) == "approved"
                    )
                    _ctrl_planned_total = sum(
                        float(_m.get("covered_amount") or 0.0)
                        for _m in _fr_map_rows
                        if _fr_norm_mitigation_status(_m.get("mitigation_status")) == "planned"
                    )
                    _ctrl_identified_total = sum(
                        float(_m.get("covered_amount") or 0.0)
                        for _m in _fr_map_rows
                        if _fr_norm_mitigation_status(_m.get("mitigation_status")) == "identified"
                    )
                    _ctrl_k1, _ctrl_k2, _ctrl_k3 = st.columns(3)
                    _ctrl_k1.metric("Approved mitigation (€)", f"€ {_ctrl_approved_total:,.0f}")
                    _ctrl_k2.metric("Planned mitigation (€)", f"€ {_ctrl_planned_total:,.0f}")
                    _ctrl_k3.metric("Identified mitigation (€)", f"€ {_ctrl_identified_total:,.0f}")
        
                    _ctrl_view = st.radio(
                        "View",
                        ["Table", "Board"],
                        horizontal=True,
                        key=f"ctrl_view_{project_id}",
                    )
        
                    _ctrl_all_mcrs = sorted({str(_m.get("mapped_mcr") or "").strip() for _m in _fr_map_rows if str(_m.get("mapped_mcr") or "").strip()})
                    _ctrl_filter_mcr = st.selectbox(
                        "Filter by MCR Project #",
                        ["(All)"] + _ctrl_all_mcrs,
                        key=f"ctrl_filter_mcr_{project_id}",
                    )
                    _ctrl_filter_status = st.multiselect(
                        "Filter by status",
                        ["Approved", "Planned", "Identified", "Cancelled"],
                        default=["Approved", "Planned", "Identified"],
                        key=f"ctrl_filter_status_{project_id}",
                    )
                    _ctrl_filter_status_norm = {_s.lower() for _s in _ctrl_filter_status}
        
                    _ctrl_visible_rows = [
                        _m for _m in _fr_map_rows
                        if (_ctrl_filter_mcr == "(All)" or str(_m.get("mapped_mcr") or "").strip() == _ctrl_filter_mcr)
                        and _fr_norm_mitigation_status(_m.get("mitigation_status")) in _ctrl_filter_status_norm
                    ]
        
                    _ctrl_status_options = ["Identified", "Planned", "Approved", "Cancelled"]
                    _ctrl_status_badge = {
                        "approved": "✅ Approved",
                        "planned": "🟡 Planned",
                        "identified": "🔵 Identified",
                        "cancelled": "❌ Cancelled",
                    }
                    _ctrl_status_color = {
                        "approved": "#c8e6c9",
                        "planned": "#fff9c4",
                        "identified": "#e3f2fd",
                        "cancelled": "#f5f5f5",
                    }
        
                    if _ctrl_view == "Table":
                        if not _ctrl_visible_rows:
                            st.info("No mitigation rows match the current filter.")
                        else:
                            with st.expander(f"⚡ Bulk update ({len(_ctrl_visible_rows)} visible rows)", expanded=False):
                                st.caption(
                                    "Set a new status for all currently visible rows at once. "
                                    "Filter by MCR or status above to narrow the scope before applying."
                                )
                                _bulk_c1, _bulk_c2, _bulk_c3 = st.columns([3, 2, 2])
                                _bulk_new_status_label = _bulk_c1.selectbox(
                                    "Set all visible rows to status",
                                    _ctrl_status_options,
                                    key=f"ctrl_bulk_status_{project_id}",
                                )
                                _bulk_new_status_norm = _bulk_new_status_label.lower()
                                _bulk_affected = [
                                    _m for _m in _ctrl_visible_rows
                                    if _fr_norm_mitigation_status(_m.get("mitigation_status")) != _bulk_new_status_norm
                                ]
                                _bulk_c2.metric(
                                    "Rows that will change",
                                    len(_bulk_affected),
                                    help="Rows already at the target status are skipped.",
                                )
                                _bulk_total_eur = sum(float(_m.get("covered_amount") or 0.0) for _m in _bulk_affected)
                                _bulk_c3.metric(
                                    "Affected coverage (€)",
                                    f"€ {_bulk_total_eur:,.0f}",
                                )
                                if _bulk_affected:
                                    if st.button(
                                        f"Apply: set {len(_bulk_affected)} row(s) → {_ctrl_status_badge.get(_bulk_new_status_norm, _bulk_new_status_label)}",
                                        key=f"ctrl_bulk_apply_{project_id}",
                                        type="primary",
                                    ):
                                        _bulk_updated = 0
                                        for _bm in _bulk_affected:
                                            _bmid = int(_bm.get("id") or 0)
                                            _bmrid = int(_bm.get("risk_id") or 0)
                                            _bm_mcr = str(_bm.get("mapped_mcr") or "").strip()
                                            _bm_task = str(_bm.get("mapped_task_name") or "").strip()
                                            _bm_amount = float(_bm.get("covered_amount") or 0.0)
                                            _bm_type = _fr_norm_link_type(_bm.get("mitigation_type") or "existing_task")
                                            db.update_financial_risk_mapping(
                                                _bmid, _bmrid, _bm_mcr, _bm_task,
                                                _bm_amount, _bm_type, _bulk_new_status_norm,
                                                _bm.get("effective_month_ym") or "",
                                                _bm.get("notes") or "",
                                            )
                                            _bulk_updated += 1
                                        st.success(
                                            f"Bulk update complete: {_bulk_updated} row(s) set to '{_bulk_new_status_label}' "
                                            f"(€ {_bulk_total_eur:,.0f} affected)."
                                        )
                                        st.rerun()
                                else:
                                    st.info("All visible rows are already at the selected target status.")
        
                            st.caption(f"Showing {len(_ctrl_visible_rows)} mitigation mapping(s). Use the dropdowns to change status; changes save immediately.")
                            for _mit in _ctrl_visible_rows:
                                _mid = int(_mit.get("id") or 0)
                                _rid = int(_mit.get("risk_id") or 0)
                                _risk_name = _fr_name_by_id.get(_rid, f"Risk #{_rid}")
                                _mit_mcr = str(_mit.get("mapped_mcr") or "").strip()
                                _mit_task = str(_mit.get("mapped_task_name") or "").strip()
                                _mit_amount = float(_mit.get("covered_amount") or 0.0)
                                _mit_notes = str(_mit.get("notes") or "").strip()
                                _mit_eff = _fr_fmt_ym(_mit.get("effective_month_ym") or "")
                                _mit_type = _fr_norm_link_type(_mit.get("mitigation_type") or "existing_task")
                                _current_status_norm = _fr_norm_mitigation_status(_mit.get("mitigation_status"))
                                _current_status_label = _fr_mitigation_status_labels.get(_current_status_norm, _current_status_norm)
        
                                _row_bg = _ctrl_status_color.get(_current_status_norm, "#ffffff")
                                st.markdown(
                                    f"""
                                    <div style="background:{_row_bg};border-radius:6px;padding:8px 12px;margin-bottom:6px;border:1px solid #ddd;">
                                    <strong>{_mit_task or '(Standalone)'}</strong> &nbsp;|&nbsp; {_mit_mcr} &nbsp;|&nbsp;
                                    Risk: <em>{_risk_name}</em> &nbsp;|&nbsp;
                                    €&nbsp;{_mit_amount:,.0f}
                                    {' &nbsp;|&nbsp; Effective: ' + _mit_eff if _mit_eff else ''}
                                    {' &nbsp;|&nbsp; 📝 ' + _mit_notes[:60] + ('…' if len(_mit_notes) > 60 else '') if _mit_notes else ''}
                                    </div>""",
                                    unsafe_allow_html=True,
                                )
        
                                _tc1, _tc2, _tc3, _tc4, _tc5 = st.columns([3, 2, 1, 1, 1])
                                _new_status_label = _tc1.selectbox(
                                    "Status",
                                    _ctrl_status_options,
                                    index=_ctrl_status_options.index(_current_status_label.split(" ")[-1]) if _current_status_label.split(" ")[-1] in _ctrl_status_options else 1,
                                    key=f"ctrl_status_sel_{project_id}_{_mid}",
                                    label_visibility="collapsed",
                                )
                                _new_status_norm = _new_status_label.lower()
        
                                if _tc2.button(
                                    f"{_ctrl_status_badge.get(_new_status_norm, _new_status_label)} Save",
                                    key=f"ctrl_save_{project_id}_{_mid}",
                                    disabled=(_new_status_norm == _current_status_norm),
                                ):
                                    db.update_financial_risk_mapping(
                                        _mid, _rid, _mit_mcr, _mit_task,
                                        _mit_amount, _mit_type, _new_status_norm,
                                        _mit.get("effective_month_ym") or "",
                                        _mit.get("notes") or "",
                                    )
                                    st.success(f"Status updated to '{_new_status_label}' for '{_mit_task or '(Standalone)'}' (€ {_mit_amount:,.0f}).")
                                    st.rerun()
        
                                if _tc3.button("✅", key=f"ctrl_approve_{project_id}_{_mid}", help="Approve", disabled=(_current_status_norm == "approved")):
                                    db.update_financial_risk_mapping(
                                        _mid, _rid, _mit_mcr, _mit_task,
                                        _mit_amount, _mit_type, "approved",
                                        _mit.get("effective_month_ym") or "",
                                        _mit.get("notes") or "",
                                    )
                                    st.success(f"'{_mit_task or '(Standalone)'}' approved.")
                                    st.rerun()
        
                                if _tc4.button("🟡", key=f"ctrl_plan_{project_id}_{_mid}", help="Mark Planned", disabled=(_current_status_norm == "planned")):
                                    db.update_financial_risk_mapping(
                                        _mid, _rid, _mit_mcr, _mit_task,
                                        _mit_amount, _mit_type, "planned",
                                        _mit.get("effective_month_ym") or "",
                                        _mit.get("notes") or "",
                                    )
                                    st.success(f"'{_mit_task or '(Standalone)'}' marked as planned.")
                                    st.rerun()
        
                                if _tc5.button("❌", key=f"ctrl_cancel_{project_id}_{_mid}", help="Cancel mitigation", disabled=(_current_status_norm == "cancelled")):
                                    db.update_financial_risk_mapping(
                                        _mid, _rid, _mit_mcr, _mit_task,
                                        _mit_amount, _mit_type, "cancelled",
                                        _mit.get("effective_month_ym") or "",
                                        _mit.get("notes") or "",
                                    )
                                    st.warning(f"'{_mit_task or '(Standalone)'}' cancelled.")
                                    st.rerun()
        
                                st.divider()
        
                    else:  # Board view
                        _ctrl_board_statuses = ["identified", "planned", "approved", "cancelled"]
                        _ctrl_board_labels = {
                            "identified": "🔵 Identified",
                            "planned": "🟡 Planned",
                            "approved": "✅ Approved",
                            "cancelled": "❌ Cancelled",
                        }
                        _ctrl_board_cols = st.columns(4)
                        for _bi, _bstatus in enumerate(_ctrl_board_statuses):
                            _bcol = _ctrl_board_cols[_bi]
                            _bcol.markdown(f"**{_ctrl_board_labels[_bstatus]}**")
                            _board_rows = [
                                _m for _m in _ctrl_visible_rows
                                if _fr_norm_mitigation_status(_m.get("mitigation_status")) == _bstatus
                            ]
                            if not _board_rows:
                                _bcol.caption("(none)")
                            for _bm in _board_rows:
                                _bmid = int(_bm.get("id") or 0)
                                _bmrid = int(_bm.get("risk_id") or 0)
                                _bm_risk = _fr_name_by_id.get(_bmrid, f"Risk #{_bmrid}")
                                _bm_mcr = str(_bm.get("mapped_mcr") or "").strip()
                                _bm_task = str(_bm.get("mapped_task_name") or "").strip()
                                _bm_amount = float(_bm.get("covered_amount") or 0.0)
                                _bm_type = _fr_norm_link_type(_bm.get("mitigation_type") or "existing_task")
                                _bm_notes = str(_bm.get("notes") or "").strip()
                                _bm_eff = _fr_fmt_ym(_bm.get("effective_month_ym") or "")
                                _bm_bg = _ctrl_status_color.get(_bstatus, "#ffffff")
                                _bcol.markdown(
                                    f"""
                                    <div style="background:{_bm_bg};border-radius:6px;padding:8px;margin-bottom:8px;border:1px solid #ccc;font-size:0.85em;">
                                    <strong>{_bm_task or '(Standalone)'}</strong><br/>
                                    {_bm_mcr}<br/>
                                    <em style='color:#555'>Risk: {_bm_risk}</em><br/>
                                    <strong>€&nbsp;{_bm_amount:,.0f}</strong>
                                    {('<br/><span style="color:#888">Effective: ' + _bm_eff + '</span>') if _bm_eff else ''}
                                    {('<br/><span style="color:#888" title="' + _bm_notes + '">📝 Notes</span>') if _bm_notes else ''}
                                    </div>""",
                                    unsafe_allow_html=True,
                                )
                                if _bstatus == "identified":
                                    if _bcol.button("→ Mark Planned", key=f"ctrl_b_plan_{project_id}_{_bmid}"):
                                        db.update_financial_risk_mapping(_bmid, _bmrid, _bm_mcr, _bm_task, _bm_amount, _bm_type, "planned", _bm.get("effective_month_ym") or "", _bm.get("notes") or "")
                                        st.success(f"Marked as Planned.")
                                        st.rerun()
                                elif _bstatus == "planned":
                                    if _bcol.button("→ Approve", key=f"ctrl_b_approve_{project_id}_{_bmid}"):
                                        db.update_financial_risk_mapping(_bmid, _bmrid, _bm_mcr, _bm_task, _bm_amount, _bm_type, "approved", _bm.get("effective_month_ym") or "", _bm.get("notes") or "")
                                        st.success(f"Approved.")
                                        st.rerun()
                                elif _bstatus == "approved":
                                    if _bcol.button("↩ Revert to Planned", key=f"ctrl_b_revert_{project_id}_{_bmid}"):
                                        db.update_financial_risk_mapping(_bmid, _bmrid, _bm_mcr, _bm_task, _bm_amount, _bm_type, "planned", _bm.get("effective_month_ym") or "", _bm.get("notes") or "")
                                        st.warning(f"Reverted to Planned.")
                                        st.rerun()
                                elif _bstatus == "cancelled":
                                    if _bcol.button("↩ Reactivate", key=f"ctrl_b_reactivate_{project_id}_{_bmid}"):
                                        db.update_financial_risk_mapping(_bmid, _bmrid, _bm_mcr, _bm_task, _bm_amount, _bm_type, "identified", _bm.get("effective_month_ym") or "", _bm.get("notes") or "")
                                        st.success(f"Reactivated as Identified.")
                                        st.rerun()
                                if _bstatus != "cancelled":
                                    if _bcol.button("❌ Cancel", key=f"ctrl_b_cancel_{project_id}_{_bmid}"):
                                        db.update_financial_risk_mapping(_bmid, _bmrid, _bm_mcr, _bm_task, _bm_amount, _bm_type, "cancelled", _bm.get("effective_month_ym") or "", _bm.get("notes") or "")
                                        st.warning(f"Cancelled.")
                                        st.rerun()
        
            with st.expander("🧪 Mitigation status diagnostics", expanded=False):
                st.caption("Read-only check of mitigation status distribution after normalization (implemented -> approved, included_in_plan -> planned).")
                if not _fr_map_rows:
                    st.info("No mitigation rows available for diagnostics.")
                else:
                    _status_summary = {}
                    for _m in _fr_map_rows:
                        _status_key = _fr_norm_mitigation_status(_m.get("mitigation_status"))
                        _status_label = _fr_mitigation_status_labels.get(_status_key, _status_key)
                        _covered = float(_m.get("covered_amount") or 0.0)
                        _status_summary.setdefault(_status_label, {"rows": 0, "covered": 0.0, "eac_reducing": 0.0})
                        _status_summary[_status_label]["rows"] += 1
                        _status_summary[_status_label]["covered"] += _covered
                        if _status_key in _fr_eac_reducing_statuses:
                            _status_summary[_status_label]["eac_reducing"] += _covered
    
                    _diag_rows = []
                    for _label in sorted(_status_summary.keys()):
                        _v = _status_summary[_label]
                        _diag_rows.append(
                            {
                                "Mitigation status": _label,
                                "Row count": int(_v.get("rows", 0) or 0),
                                "Covered amount": float(_v.get("covered", 0.0) or 0.0),
                                "EAC-reducing covered amount": float(_v.get("eac_reducing", 0.0) or 0.0),
                            }
                        )
    
                    _diag_df = pd.DataFrame(_diag_rows)
                    _diag_totals = {
                        "Mitigation status": "TOTAL",
                        "Row count": int(_diag_df["Row count"].sum() if "Row count" in _diag_df.columns else 0),
                        "Covered amount": float(_diag_df["Covered amount"].sum() if "Covered amount" in _diag_df.columns else 0.0),
                        "EAC-reducing covered amount": float(_diag_df["EAC-reducing covered amount"].sum() if "EAC-reducing covered amount" in _diag_df.columns else 0.0),
                    }
                    _diag_df = pd.concat([_diag_df, pd.DataFrame([_diag_totals])], ignore_index=True)
                    st.dataframe(
                        _diag_df,
                        hide_index=True,
                        use_container_width=True,
                        column_config={
                            "Covered amount": st.column_config.NumberColumn(format="€ %,.2f"),
                            "EAC-reducing covered amount": st.column_config.NumberColumn(format="€ %,.2f"),
                        },
                    )
                    _diag_safe_project_name = re.sub(r"[^A-Za-z0-9_-]+", "_", str(project.get("name") or "project")).strip("_") or "project"
                    st.download_button(
                        "Download diagnostics as CSV",
                        data=_diag_df.to_csv(index=False).encode("utf-8-sig"),
                        file_name=f"mitigation_status_diagnostics_{_diag_safe_project_name}.csv",
                        mime="text/csv",
                        key=f"fr_diag_csv_{project_id}",
                    )
    
            if _fr_map_rows:
                _del_map_options = {
                    f"[{int(m.get('id') or 0)}] {_fr_name_by_id.get(int(m.get('risk_id') or 0), '')} | {m.get('mapped_mcr') or ''} | {m.get('mapped_task_name') or ''}": int(m.get("id") or 0)
                    for m in _fr_map_rows
                }
                _dm_c1, _dm_c2 = st.columns([4, 1])
                _del_map_pick = _dm_c1.selectbox("Delete risk mitigation", list(_del_map_options.keys()), key=f"fr_del_map_pick_{project_id}")
                _dm_c2.write("")
                _dm_c2.write("")
                if _dm_c2.button("Delete risk mitigation", key=f"fr_del_map_btn_{project_id}"):
                    db.delete_financial_risk_mapping(_del_map_options[_del_map_pick])
                    st.success("Mapping deleted.")
                    st.rerun()
    
    # ════════════════════════════════════════════════════════════════════════════
elif page == "🔗 7. Task Mappings":
    st.title("🔗 7. Task Name Mappings")
    st.caption(
        "Map actuals records to plan task names using both Task Name and MCR (Project No.) for precise control. "
        "Leave MCR blank to create a catch-all mapping for a task name across all MCRs."
    )

    import db_task_mappings

    project_id, project = select_project()
    if not project_id:
        st.stop()

    _plan_tasks = db.get_plan_tasks(project_id)
    _plan_task_names = sorted([str(t.get("task_name") or "").strip() for t in _plan_tasks if t.get("task_name")])

    if not _plan_task_names:
        st.warning("No plan tasks found for this project. Please create budget plan tasks first.")
        st.stop()

    _distinct_mcrs = db_task_mappings.get_distinct_actual_mcrs(project_id)
    _mcr_options_with_blank = [""] + _distinct_mcrs  # "" = catch-all

    # ── 1. Diagnostic Report ──────────────────────────────────────────────
    with st.expander("📊 1. Unmapped Actuals (Task + MCR combinations)", expanded=True):
        st.caption(
            "Shows (Task Name, MCR) combinations from actuals that are not yet mapped "
            "and don't directly match a plan task name."
        )
        _unmapped = db_task_mappings.get_unmapped_actuals_tasks(project_id)
        if not _unmapped:
            st.success("✓ All actuals records are either mapped or match plan tasks!")
        else:
            _unmapped_df = pd.DataFrame(_unmapped)
            _unmapped_df.rename(columns={
                "actual_task_name": "Actuals Task Name",
                "actual_mcr": "MCR (Project No.)",
                "record_count": "Records",
                "total_amount": "Total Amount (€)",
            }, inplace=True)
            _unmapped_df["Total Amount (€)"] = _unmapped_df["Total Amount (€)"].apply(lambda x: f"€ {x:,.2f}")
            st.dataframe(_unmapped_df, use_container_width=True, hide_index=True)
            st.info(f"{len(_unmapped)} unmapped combination(s) found. Map them below.")

    # ── 2. Create / Update Mapping ────────────────────────────────────────
    with st.expander("➕ 2. Create or Update Mapping", expanded=False):
        st.caption(
            "Specify the Actuals Task Name and optionally an MCR. "
            "An MCR-specific mapping takes priority over a catch-all mapping for the same task name."
        )
        _mc1, _mc2, _mc3 = st.columns([3, 2, 3])
        with _mc1:
            _actual_task = st.text_input(
                "Actuals Task Name",
                placeholder="e.g., C-Hub XC Series Care_004",
                key="mapping_actual_task",
            )
        with _mc2:
            _actual_mcr = st.selectbox(
                "MCR (blank = catch-all)",
                _mcr_options_with_blank,
                key="mapping_actual_mcr",
                format_func=lambda x: x if x else "(all MCRs — catch-all)",
            )
        with _mc3:
            _plan_task = st.selectbox(
                "Map to Plan Task Name",
                _plan_task_names,
                key="mapping_plan_task",
            )
        if st.button("Save Mapping", key="save_mapping_btn"):
            if _actual_task and _plan_task:
                db_task_mappings.upsert_task_mapping(project_id, _actual_task, _plan_task, actual_mcr=_actual_mcr)
                _scope = f"MCR '{_actual_mcr}'" if _actual_mcr else "all MCRs (catch-all)"
                st.success(f"✓ '{_actual_task}' [{_scope}] → '{_plan_task}'")
                st.rerun()
            else:
                st.error("Please fill in both Actuals Task Name and Plan Task Name.")

    # ── 3. View & Manage Existing Mappings ───────────────────────────────
    with st.expander("📋 3. View & Manage Existing Mappings", expanded=False):
        st.caption("All saved mappings. An empty MCR column means the mapping applies to all MCRs (catch-all).")
        _mappings = db_task_mappings.get_all_task_mappings(project_id)
        if not _mappings:
            st.info("No mappings defined yet.")
        else:
            _mappings_df = pd.DataFrame(_mappings)
            _mappings_df.rename(columns={
                "actual_task_name": "Actuals Task Name",
                "actual_mcr": "MCR (Project No.)",
                "plan_task_name": "Plan Task Name",
            }, inplace=True)
            st.dataframe(_mappings_df, use_container_width=True, hide_index=True)

            st.markdown("#### Delete a Mapping")
            _del_labels = [
                f"{m['actual_task_name']} | {m['actual_mcr'] or '(all MCRs)'}" for m in _mappings
            ]
            _del_idx = st.selectbox(
                "Select mapping to delete",
                range(len(_mappings)),
                format_func=lambda i: _del_labels[i],
                key="delete_mapping_select",
            )
            if st.button("Delete This Mapping", key="delete_mapping_btn"):
                _del_m = _mappings[_del_idx]
                db_task_mappings.delete_task_mapping(project_id, _del_m["actual_task_name"], _del_m["actual_mcr"])
                st.success(f"✓ Deleted mapping for '{_del_m['actual_task_name']}' | MCR: '{_del_m['actual_mcr'] or '(all)'}'")
                st.rerun()

    # ── 4. Quick Map from Diagnostic ─────────────────────────────────────
    with st.expander("⚡ 4. Quick Map from Diagnostic", expanded=False):
        st.caption(
            "Select an unmapped (Task, MCR) combination and map it in one click. "
            "The MCR is pre-filled from the diagnostic; clear it to create a catch-all instead."
        )
        if not _unmapped:
            st.info("No unmapped records.")
        else:
            _qm_labels = [
                f"{u['actual_task_name']} | {u['actual_mcr'] or '(no MCR)'} — €{u['total_amount']:,.0f}"
                for u in _unmapped
            ]
            _qm_idx = st.selectbox(
                "Select unmapped record",
                range(len(_unmapped)),
                format_func=lambda i: _qm_labels[i],
                key="quick_map_actual",
            )
            _qm = _unmapped[_qm_idx]
            _qm_c1, _qm_c2, _qm_c3 = st.columns([3, 2, 3])
            _qm_task = _qm_c1.text_input("Actuals Task Name", value=_qm["actual_task_name"], key="qm_task_inp")
            _qm_mcr_options = [""] + _distinct_mcrs
            _qm_mcr_default = _qm_mcr_options.index(_qm["actual_mcr"]) if _qm["actual_mcr"] in _qm_mcr_options else 0
            _qm_mcr = _qm_c2.selectbox(
                "MCR (blank = catch-all)",
                _qm_mcr_options,
                index=_qm_mcr_default,
                key="qm_mcr_sel",
                format_func=lambda x: x if x else "(all MCRs — catch-all)",
            )
            _qm_plan = _qm_c3.selectbox("Map to Plan Task", _plan_task_names, key="quick_map_plan")
            if st.button("Quick Map", key="quick_map_btn"):
                db_task_mappings.upsert_task_mapping(project_id, _qm_task, _qm_plan, actual_mcr=_qm_mcr)
                _scope = f"MCR '{_qm_mcr}'" if _qm_mcr else "all MCRs (catch-all)"
                st.success(f"✓ '{_qm_task}' [{_scope}] → '{_qm_plan}'")
                st.rerun()

# ════════════════════════════════════════════════════════════════════════════
# ════════════════════════════════════════════════════════════════════════════
# 8. EXPORT
# ════════════════════════════════════════════════════════════════════════════
elif page == "📤 8. Export":
    st.title("📤 8. Export to Excel")
    st.caption("Reference: 8.1 Export scope | 8.2 Master file export")
    project_id, project = select_project()
    if not project_id:
        st.stop()

    st.markdown(f"8.1 Export all data for **{project['name']}** as an Excel workbook with multiple sheets.")

    if st.button("Generate Excel Report"):
        budget_items = db.get_budget_items(project_id)
        actuals = db.get_actuals(project_id)
        forecasts = db.get_forecasts(project_id)
        summary = db.get_project_summary(project_id)

        output = BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            # Summary sheet
            df_sum = pd.DataFrame([{
                "Project": project["name"],
                "Status": project["status"],
                "Start": project["start_date"],
                "End": project["end_date"],
                "Total Budget (€)": summary["planned"],
                "Total Actuals (€)": summary["actual"],
                "ETC (€)": summary["etc"],
                "EAC (€)": summary["eac"],
                "Variance (€)": summary["variance"],
            }])
            df_sum.to_excel(writer, sheet_name="Summary", index=False)
            _apply_excel_currency_format(writer.sheets["Summary"], df_sum)

            # Budget sheet
            if budget_items:
                _budget_export_df = pd.DataFrame(budget_items).drop(columns=["id", "project_id"])
                _budget_export_df.to_excel(writer, sheet_name="Budget Plan", index=False)
                _apply_excel_currency_format(writer.sheets["Budget Plan"], _budget_export_df)

            # Actuals sheet
            if actuals:
                _actuals_export_df = pd.DataFrame(actuals).drop(columns=["id", "project_id"])
                _actuals_export_df.to_excel(writer, sheet_name="Actuals", index=False)
                _apply_excel_currency_format(writer.sheets["Actuals"], _actuals_export_df)

            # Forecast sheet
            if forecasts:
                _forecast_export_df = pd.DataFrame(forecasts).drop(columns=["id", "project_id"])
                _forecast_export_df.to_excel(writer, sheet_name="Forecast", index=False)
                _apply_excel_currency_format(writer.sheets["Forecast"], _forecast_export_df)

        output.seek(0)
        st.download_button(
            label="📥 Download Excel File",
            data=output.getvalue(),
            file_name=f"{project['name'].replace(' ', '_')}_budget_report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        st.success("Report ready — click the button above to download.")

    # ── 8.2 Master file export ────────────────────────────────────────────────
    st.markdown("---")
    st.markdown("📊 **8.2 Master file export**")
    st.caption(
        "Task-level export combining Plan and Actuals by month. "
        "MCR Project No. and Task taken from Budget Planning (section 3)."
    )

    _exp_projects = {p["name"]: p for p in db.get_projects()}
    _exp_proj_name = st.selectbox(
        "Project",
        list(_exp_projects.keys()),
        key="export_master_project_sel",
    )
    _exp_proj = _exp_projects[_exp_proj_name]
    _exp_pid = _exp_proj["id"]

    if st.button("Generate Master Export", key="export_master_btn"):
        # ── load project date range & months ─────────────────────────────
        try:
            _exp_start = datetime.date.fromisoformat(_exp_proj["start_date"])
            _exp_end   = datetime.date.fromisoformat(_exp_proj["end_date"])
        except Exception:
            _exp_start = datetime.date.today().replace(day=1)
            _exp_end   = _exp_start.replace(year=_exp_start.year + 1)

        _exp_months = []
        _mc = _exp_start.replace(day=1)
        while _mc <= _exp_end.replace(day=1):
            _exp_months.append(_mc.strftime("%Y-%m"))
            _mc = _mc.replace(month=_mc.month + 1) if _mc.month < 12 else _mc.replace(year=_mc.year + 1, month=1)

        def _exp_month_label(ym):
            try:
                return datetime.date.fromisoformat(ym + "-01").strftime("%b %y")
            except Exception:
                return ym

        # ── load plan data ────────────────────────────────────────────────
        _exp_tasks = db.get_plan_tasks(_exp_pid)
        _exp_vmap  = db.get_plan_values_for_project(_exp_pid)
        _exp_tvmap = db.get_plan_text_values_for_project(_exp_pid)
        _exp_cols  = db.get_plan_columns(_exp_pid)

        # resolve MCR, RG-type and Organisation column keys
        _exp_mcr_col = None
        _exp_rg_type_col = None
        _exp_org_col = None
        # prefer 'custom_project_mcr' over 'prj_mcr_number' as it holds the canonical MCR value
        for _c in _exp_cols:
            _ck = (_c.get("col_key") or "").lower()
            _cl = (_c.get("col_label") or "").lower()
            if _ck == "custom_project_mcr":
                _exp_mcr_col = _c["col_key"]
                break
        if not _exp_mcr_col:
            for _c in _exp_cols:
                _ck = (_c.get("col_key") or "").lower()
                _cl = (_c.get("col_label") or "").lower()
                if "project mcr" in _cl or "prj mcr number" in _cl or "mcr" in _ck:
                    _exp_mcr_col = _c["col_key"]
                    break
        for _c in _exp_cols:
            _ck = (_c.get("col_key") or "").lower()
            _cl = (_c.get("col_label") or "").lower()
            if "sp_rg_type" in _ck or "rg type" in _cl or "sp rg type" in _cl:
                _exp_rg_type_col = _c["col_key"]
                break
        for _c in _exp_cols:
            _ck = (_c.get("col_key") or "").lower()
            _cl = (_c.get("col_label") or "").lower()
            if "custom_organisation" in _ck or _cl in ("organisation", "organization"):
                _exp_org_col = _c["col_key"]
                break

        def _get_text(tid, col):
            if not col:
                return ""
            v = str(_exp_tvmap.get((tid, col), "") or "").strip()
            if not v:
                v = str(_exp_vmap.get((tid, col), "") or "").strip()
            return v

        # build task → plan monthly dict
        _plan_rows = {}  # task_id → {month: amount}
        for _t in _exp_tasks:
            tid = int(_t["id"])
            _plan_rows[tid] = {m: float(_exp_vmap.get((tid, m), 0.0) or 0.0) for m in _exp_months}

        # ── load actuals & aggregate by (task_name, mcr, month) ──────────
        import db_task_mappings as _dtm
        _exp_actuals = db.get_actuals(_exp_pid)
        _exp_task_mappings = _dtm.get_all_task_mappings(_exp_pid)
        _exp_map_exact = {
            (m["actual_task_name"], m["actual_mcr"]): m["plan_task_name"]
            for m in _exp_task_mappings if m["actual_mcr"]
        }
        _exp_map_catch = {
            m["actual_task_name"]: m["plan_task_name"]
            for m in _exp_task_mappings if not m["actual_mcr"]
        }

        # build plan task name set for case-insensitive lookup
        _exp_plan_case_map = {}
        _exp_plan_case_map_by_rg = {}
        for _t in _exp_tasks:
            _tn = str(_t.get("task_name") or "").strip()
            _rg = str(_t.get("resource_group") or "").strip()
            if _tn:
                _exp_plan_case_map[_tn.lower()] = _tn
                _exp_plan_case_map_by_rg[(_tn.lower(), _rg.lower())] = _tn

        _xc_mcr_set = {"BM-00110021_004", "BM-00110021_005"}

        # actual amounts keyed by (mcr, resolved_task_name, resource_group, month)
        # plus MCR-level monthly totals used for XC aggregated export rows.
        _actual_by_task_month = {}
        _actual_by_mcr_month = {}
        for _a in _exp_actuals:
            _dt = pd.to_datetime(_a.get("date"), errors="coerce")
            if pd.isna(_dt):
                continue
            _ym = _dt.strftime("%Y-%m")
            if _ym not in _exp_months:
                continue
            _task_raw = str(_a.get("task_name") or "").strip()
            _rg_raw = str(_a.get("resource_group") or "").strip()
            _mcr_raw  = _canonical_project_mcr(_a.get("project_no")) or ""
            _mapped   = (
                _exp_map_exact.get((_task_raw, _mcr_raw))
                or _exp_map_catch.get(_task_raw)
                or _task_raw
            )
            _mapped = _exp_plan_case_map_by_rg.get((_mapped.lower(), _rg_raw.lower()), _exp_plan_case_map.get(_mapped.lower(), _mapped))
            _amt = float(_a.get("amount", 0.0) or 0.0)
            _actual_by_mcr_month[(_mcr_raw, _ym)] = _actual_by_mcr_month.get((_mcr_raw, _ym), 0.0) + _amt
            _key = (_mcr_raw, _mapped, _rg_raw, _ym)
            _actual_by_task_month[_key] = _actual_by_task_month.get(_key, 0.0) + _amt

        # plan monthly totals by MCR for XC aggregated export rows
        _plan_by_mcr_month = {}
        for _t in _exp_tasks:
            _tid = int(_t["id"])
            _mcr = _canonical_project_mcr(_get_text(_tid, _exp_mcr_col)) or ""
            for _m in _exp_months:
                _plan_by_mcr_month[(_mcr, _m)] = _plan_by_mcr_month.get((_mcr, _m), 0.0) + float(_plan_rows[_tid].get(_m, 0.0) or 0.0)

        # ── build export rows ─────────────────────────────────────────────
        _export_rows = []
        for _t in _exp_tasks:
            _tid  = int(_t["id"])
            _tname = str(_t.get("task_name") or "").strip()
            _mcr   = _canonical_project_mcr(_get_text(_tid, _exp_mcr_col)) or ""

            # For MCR 004/005 export only MCR-level aggregation (no task breakdown).
            if _mcr in _xc_mcr_set:
                continue

            _rg    = str(_t.get("resource_group") or "").strip()
            _rg_type = _get_text(_tid, _exp_rg_type_col)
            _org   = _get_text(_tid, _exp_org_col)

            _row = {
                "MCR Project No.": _mcr,
                "Organisation":    _org,
                "Task":            _tname,
                "Resource Group":  _rg,
                "RG Type":         _rg_type,
            }

            _plan_total = 0.0
            _actual_total = 0.0
            _plan_monthly = {}
            _actual_monthly = {}
            for _m in _exp_months:
                _lbl = _exp_month_label(_m)
                _pval = _plan_rows[_tid].get(_m, 0.0)
                _aval = _actual_by_task_month.get((_mcr, _tname, _rg, _m), 0.0)
                _plan_monthly[f"Plan {_lbl}"]   = _pval
                _actual_monthly[f"Actual {_lbl}"] = _aval
                _plan_total   += _pval
                _actual_total += _aval

            _row.update(_plan_monthly)
            _row.update(_actual_monthly)
            _row["Total Plan (€)"]         = _plan_total
            _row["Total Actuals YTD (€)"]  = _actual_total
            _export_rows.append(_row)

        # Append XC aggregated rows (MCR-level only) for BM-00110021_004/005.
        for _mcr in sorted(_xc_mcr_set):
            _row = {
                "MCR Project No.": _mcr,
                "Organisation": "XC",
                "Task": "(MCR aggregation - no task breakdown)",
                "Resource Group": "",
                "RG Type": "",
            }
            _plan_total = 0.0
            _actual_total = 0.0
            _has_data = False
            for _m in _exp_months:
                _lbl = _exp_month_label(_m)
                _pval = float(_plan_by_mcr_month.get((_mcr, _m), 0.0) or 0.0)
                _aval = float(_actual_by_mcr_month.get((_mcr, _m), 0.0) or 0.0)
                if abs(_pval) > 0.0 or abs(_aval) > 0.0:
                    _has_data = True
                _row[f"Plan {_lbl}"] = _pval
                _row[f"Actual {_lbl}"] = _aval
                _plan_total += _pval
                _actual_total += _aval

            if _has_data:
                _row["Total Plan (€)"] = _plan_total
                _row["Total Actuals YTD (€)"] = _actual_total
                _export_rows.append(_row)

        _master_df = pd.DataFrame(_export_rows)

        # ── write to Excel with formatting ────────────────────────────────
        _master_buf = BytesIO()
        with pd.ExcelWriter(_master_buf, engine="openpyxl") as _mew:
            _master_df.to_excel(_mew, sheet_name="Master Export", index=False)
            _ws = _mew.sheets["Master Export"]

            from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
            from openpyxl.utils import get_column_letter

            _header_plan_fill   = PatternFill("solid", fgColor="D6E4F0")
            _header_actual_fill = PatternFill("solid", fgColor="D5E8D4")
            _header_total_fill  = PatternFill("solid", fgColor="FFF2CC")
            _bold = Font(bold=True)
            _thin = Side(style="thin")
            _border = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)

            _num_fmt = '€ #,##0.00'

            for _col_idx, _col_name in enumerate(_master_df.columns, start=1):
                _cell = _ws.cell(row=1, column=_col_idx)
                _cell.font = _bold
                _cell.alignment = Alignment(horizontal="center", wrap_text=True)
                _cell.border = _border
                _cn = str(_col_name)
                if _cn.startswith("Plan "):
                    _cell.fill = _header_plan_fill
                elif _cn.startswith("Actual "):
                    _cell.fill = _header_actual_fill
                elif "Total" in _cn:
                    _cell.fill = _header_total_fill

            # format numeric cells & auto-width
            _col_widths = {i: len(str(_master_df.columns[i - 1])) for i in range(1, len(_master_df.columns) + 1)}
            for _r_idx, _r in enumerate(_master_df.itertuples(index=False), start=2):
                for _c_idx, _val in enumerate(_r, start=1):
                    _cell = _ws.cell(row=_r_idx, column=_c_idx)
                    _cell.value = _val
                    _cell.border = _border
                    if isinstance(_val, float):
                        _cell.number_format = _num_fmt
                        _cell.alignment = Alignment(horizontal="right")
                    _col_widths[_c_idx] = max(_col_widths.get(_c_idx, 0), len(str(_val or "")))

            for _c_idx, _width in _col_widths.items():
                _ws.column_dimensions[get_column_letter(_c_idx)].width = min(max(_width + 2, 8), 30)

            _ws.freeze_panes = "E2"

        _master_buf.seek(0)
        _safe_name = _exp_proj["name"].replace(" ", "_")
        st.download_button(
            label="📥 Download Master Export",
            data=_master_buf.getvalue(),
            file_name=f"{_safe_name}_master_export.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        st.success(f"Master export ready — {len(_export_rows)} tasks, {len(_exp_months)} months.")
        st.dataframe(_master_df, use_container_width=True, hide_index=True)

# ════════════════════════════════════════════════════════════════════════════
# 9. OPERATING GUIDE
# ════════════════════════════════════════════════════════════════════════════
elif page == "🧭 9. Operating Guide":
    st.title("🧭 9. Operating Guide")
    st.caption("Reference: 9.1 Data flow overview | 9.2 Monthly update checklist | 9.3 Source files | 9.4 Import data expectations | 9.5 App workflow by section | 9.6 Quality checks before reporting")

    st.info(
        "Use this guide as the monthly operating checklist for updating plans, importing actuals from MCR Excel exports, "
        "validating mappings, reviewing forecast changes, and preparing reporting outputs."
    )

    st.markdown("**9.1 Data flow overview**")
    _flow_cols = st.columns(7)
    _flow_steps = [
        ("MCR Excel exports", "Actual labour and other costs"),
        ("Import actuals", "Section 4"),
        ("Validate mappings", "Section 7"),
        ("Review dashboard", "Section 1"),
        ("Adjust forecast", "Section 5"),
        ("Update risks", "Section 6"),
        ("Export report", "Section 8"),
    ]
    for _idx, (_title, _subtitle) in enumerate(_flow_steps):
        with _flow_cols[_idx]:
            st.markdown(f"**{_idx + 1}. {_title}**")
            st.caption(_subtitle)

    st.markdown("---")
    st.markdown("**9.2 Monthly update checklist**")
    st.caption("Typical update cycle at the beginning of each month, using actual data for the previous month.")
    _monthly_checklist_df = pd.DataFrame(
        [
            {"Step": 1, "Activity": "Export previous-month labour actuals from the MCR system", "App section": "External source", "Expected output": "Labour actuals Excel export is available"},
            {"Step": 2, "Activity": "Export previous-month other costs from the MCR system", "App section": "External source", "Expected output": "Other cost actuals Excel export is available"},
            {"Step": 3, "Activity": "Import monthly actuals", "App section": "4. Actuals", "Expected output": "Actual labour and other costs are loaded for the previous month"},
            {"Step": 4, "Activity": "Resolve or confirm task mappings", "App section": "7. Task Mappings", "Expected output": "No relevant unmapped actuals remain"},
            {"Step": 5, "Activity": "Review dashboard totals and monthly movements", "App section": "1. Dashboard", "Expected output": "Plan, actuals, EAC, and variances look reasonable"},
            {"Step": 6, "Activity": "Update manual forecast adjustments where needed", "App section": "5. Manual Forecast Adjustment", "Expected output": "Future-month adjustments and reasons are current"},
            {"Step": 7, "Activity": "Update financial risks and mitigations", "App section": "6. Financial risk", "Expected output": "Open risks, EAC-reducing mitigations, identified mitigations, and remaining amounts are current"},
            {"Step": 8, "Activity": "Generate reporting export", "App section": "8. Export", "Expected output": "Latest reviewed master export is available"},
        ]
    )
    st.dataframe(_monthly_checklist_df, hide_index=True, use_container_width=True)

    st.markdown("---")
    st.markdown("**9.3 Source files**")
    _source_files_df = pd.DataFrame(
        [
            {"Source file": "Actual labour cost export", "Origin system": "MCR system", "Frequency": "Monthly", "Used in app section": "4.2 Import from CSV/Excel (MCR)", "Purpose": "Load previous-month labour actuals"},
            {"Source file": "Actual other cost export", "Origin system": "MCR system", "Frequency": "Monthly", "Used in app section": "4.2 Import from CSV/Excel (MCR)", "Purpose": "Load previous-month non-labour actuals"},
            {"Source file": "Budget plan / plan update file", "Origin system": "Planning Excel or maintained plan", "Frequency": "Setup and as needed", "Used in app section": "3.2 Import from Excel / 3.1 Plan", "Purpose": "Maintain tasks, MCR buckets, resource groups, and monthly plan values"},
            {"Source file": "Reporting export", "Origin system": "Budget Management Assistant", "Frequency": "After monthly review", "Used in app section": "8. Export", "Purpose": "Create reviewed output for reporting and downstream analysis"},
        ]
    )
    st.dataframe(_source_files_df, hide_index=True, use_container_width=True)

    st.markdown("---")
    st.markdown("**9.4 Import data expectations**")
    st.caption("The app is updated from Excel/XLSX files. Budget Planning imports define the planned structure and monthly plan values; Actuals imports add the realised costs from MCR exports.")
    _import_expectations_df = pd.DataFrame(
        [
            {
                "Target section": "3. Budget Planning",
                "Import purpose": "Create or update the plan baseline",
                "Expected Excel content": "One row per planned task / resource group / MCR bucket, with monthly plan amounts across the project timeline",
                "Important fields": "Task name, Resource group, MCR Project No., RG type / organisation if available, monthly plan values, total plan",
                "Typical timing": "Project setup and whenever the plan structure or future plan values change",
                "After import": "Check section 3.1 table layout and dashboard plan totals before using the plan for forecast or reporting",
            },
            {
                "Target section": "4. Actuals",
                "Import purpose": "Load previous-month realised cost data",
                "Expected Excel content": "MCR export rows for actual labour and other costs posted in the previous month",
                "Important fields": "Posting date / booking month, cost amount, project no. / MCR, task name, resource group or employee, cost category / description if available",
                "Typical timing": "At the beginning of each new month, after the previous month is closed in MCR",
                "After import": "Review monthly actuals, resolve task mappings in section 7, then validate dashboard totals and MCR/task breakdowns",
            },
        ]
    )
    st.dataframe(_import_expectations_df, hide_index=True, use_container_width=True)

    st.warning(
        "Import consequence for forecast adjustments: importing new actuals in section 4 does not erase manual forecast adjustments. "
        "Importing a new plan in section 3 also does not intentionally erase them, but it can recreate plan task IDs. "
        "If task IDs change, existing task-level manual adjustments may no longer attach to the new task rows. "
        "After every plan import, review section 5. Manual Forecast Adjustment and confirm that expected manual adjustments and reasons are still visible."
    )

    st.markdown("---")
    st.markdown("**9.5 App workflow by section**")
    _section_workflow_df = pd.DataFrame(
        [
            {"Section": "1. Dashboard", "Role in workflow": "Review totals, trends, deviations, and financial risk exposure", "When to use": "After imports, mapping updates, and forecast/risk changes"},
            {"Section": "2. Projects", "Role in workflow": "Create or maintain project master data and date range", "When to use": "Project setup or master-data changes"},
            {"Section": "3. Budget Planning", "Role in workflow": "Maintain plan tasks, MCR project buckets, resource groups, and monthly plan values", "When to use": "Project setup, baseline updates, or plan structure changes"},
            {"Section": "4. Actuals", "Role in workflow": "Import and review monthly actual cost records", "When to use": "At the beginning of each month for previous-month actuals"},
            {"Section": "5. Manual Forecast Adjustment", "Role in workflow": "Adjust future forecast values and capture reasons", "When to use": "Monthly forecast review or approved manual updates"},
            {"Section": "6. Financial risk", "Role in workflow": "Register linked or standalone risks and maintain mitigation status; only approved mitigations reduce EAC risk exposure", "When to use": "Monthly review or whenever risk exposure changes"},
            {"Section": "7. Task Mappings", "Role in workflow": "Resolve actual task names to planned task names, including MCR-specific mapping", "When to use": "After actuals import or when unmapped task names appear"},
            {"Section": "8. Export", "Role in workflow": "Generate Excel outputs for reporting", "When to use": "After data checks and review are complete"},
        ]
    )
    st.dataframe(_section_workflow_df, hide_index=True, use_container_width=True)

    st.markdown("---")
    st.markdown("**9.6 Quality checks before reporting**")
    _quality_checks_df = pd.DataFrame(
        [
            {"Check": "Project selection and date range", "Where": "2. Projects", "Expected result": "Project metadata reflects the active reporting scope"},
            {"Check": "Previous-month actuals imported", "Where": "4. Actuals / 1.3 Monthly Actuals vs. Plan", "Expected result": "Monthly actuals include the latest closed month"},
            {"Check": "Unmapped actuals resolved", "Where": "7. Task Mappings", "Expected result": "No relevant unmapped task/MCR combinations remain"},
            {"Check": "MCR-level actuals and EAC reviewed", "Where": "1.5 Actuals by Project MCR / 5.1 Manual Forecast Adjustment", "Expected result": "EAC and forecast adjustments are explainable"},
            {"Check": "Adjustment reasons complete", "Where": "5. Manual Forecast Adjustment", "Expected result": "All manual forecast changes have a reason"},
            {"Check": "Financial risks current", "Where": "6. Financial risk", "Expected result": "Initial risk, EAC-reducing mitigation, identified-only mitigation, and remaining risk amounts are up to date"},
            {"Check": "Export generated after review", "Where": "8. Export", "Expected result": "Master export reflects the reviewed project state"},
        ]
    )
    st.dataframe(_quality_checks_df, hide_index=True, use_container_width=True)




