import streamlit as st
import pandas as pd
import plotly.graph_objects as go
import json
import uuid
from datetime import datetime, date
from pathlib import Path
from io import BytesIO

# ── Page config ───────────────────────────────────────────────────────────────

st.set_page_config(
    page_title="Budget Tracker",
    page_icon="💰",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── Constants ─────────────────────────────────────────────────────────────────

CATS = {
    "food":          {"label": "Food & Dining",    "icon": "🍔", "color": "#f97316"},
    "transport":     {"label": "Transport",         "icon": "🚗", "color": "#3b82f6"},
    "entertainment": {"label": "Entertainment",     "icon": "🎮", "color": "#a855f7"},
    "shopping":      {"label": "Shopping",          "icon": "🛍️", "color": "#ec4899"},
    "health":        {"label": "Health",            "icon": "💊", "color": "#22c55e"},
    "bills":         {"label": "Bills & Utilities", "icon": "📄", "color": "#ef4444"},
    "other":         {"label": "Other",             "icon": "💼", "color": "#94a3b8"},
}

# Flexible alias → canonical key mapping for Excel imports
CAT_ALIASES: dict[str, str] = {
    "food": "food", "food & dining": "food", "food and dining": "food",
    "dining": "food", "restaurant": "food", "groceries": "food",
    "grocery": "food", "coffee": "food", "cafe": "food", "snacks": "food",
    "transport": "transport", "transportation": "transport", "travel": "transport",
    "commute": "transport", "cab": "transport", "taxi": "transport",
    "bus": "transport", "metro": "transport", "fuel": "transport",
    "entertainment": "entertainment", "fun": "entertainment", "leisure": "entertainment",
    "movies": "entertainment", "movie": "entertainment", "games": "entertainment",
    "streaming": "entertainment", "subscriptions": "entertainment",
    "shopping": "shopping", "clothes": "shopping", "clothing": "shopping",
    "online shopping": "shopping", "accessories": "shopping",
    "health": "health", "medical": "health", "pharmacy": "health",
    "doctor": "health", "gym": "health", "fitness": "health",
    "bills": "bills", "bills & utilities": "bills", "bills and utilities": "bills",
    "utilities": "bills", "rent": "bills", "electricity": "bills",
    "water": "bills", "internet": "bills", "insurance": "bills",
    "other": "other", "misc": "other", "miscellaneous": "other", "general": "other",
}

DATA_FILE = Path("data/budget_tracker.json")

# ── Persistence ───────────────────────────────────────────────────────────────

def load_data() -> dict:
    if DATA_FILE.exists():
        try:
            with open(DATA_FILE) as f:
                return json.load(f)
        except Exception:
            pass
    return {"budget": 2000.0, "expenses": []}


def save_data() -> None:
    DATA_FILE.parent.mkdir(parents=True, exist_ok=True)
    with open(DATA_FILE, "w") as f:
        json.dump(
            {"budget": st.session_state.budget, "expenses": st.session_state.expenses},
            f, indent=2,
        )

# ── Session state init ────────────────────────────────────────────────────────

if "initialized" not in st.session_state:
    raw = load_data()
    st.session_state.budget      = float(raw.get("budget", 2000))
    st.session_state.expenses    = raw.get("expenses", [])
    st.session_state.view_month  = datetime.today().strftime("%Y-%m")
    st.session_state.initialized = True

# ── Domain helpers ────────────────────────────────────────────────────────────

def month_expenses(ym: str | None = None) -> list[dict]:
    ym = ym or st.session_state.view_month
    return [e for e in st.session_state.expenses if str(e["date"]).startswith(ym)]


def total_spent(ym: str | None = None) -> float:
    return sum(e["amount"] for e in month_expenses(ym))


def by_category(ym: str | None = None) -> dict[str, float]:
    totals: dict[str, float] = {}
    for e in month_expenses(ym):
        totals[e["category"]] = totals.get(e["category"], 0.0) + e["amount"]
    return totals


def top_category(ym: str | None = None) -> tuple[str | None, float]:
    m = by_category(ym)
    if not m:
        return None, 0.0
    cat = max(m, key=lambda k: m[k])
    return cat, m[cat]


def month_label(ym: str) -> str:
    y, mo = ym.split("-")
    return datetime(int(y), int(mo), 1).strftime("%B %Y")


def shift_month(delta: int) -> None:
    y, mo = map(int, st.session_state.view_month.split("-"))
    mo += delta
    if mo > 12: y += 1; mo = 1
    if mo < 1:  y -= 1; mo = 12
    st.session_state.view_month = f"{y}-{mo:02d}"


def normalize_category(raw: str) -> str:
    return CAT_ALIASES.get(str(raw).lower().strip(), "other")

# ── Callbacks ─────────────────────────────────────────────────────────────────

def cb_delete(exp_id: str) -> None:
    st.session_state.expenses = [e for e in st.session_state.expenses if e["id"] != exp_id]
    save_data()


def cb_add_expense() -> None:
    amount   = st.session_state._form_amount
    category = st.session_state._form_cat
    note     = st.session_state._form_note
    exp_date = st.session_state._form_date

    if not amount or amount <= 0:
        st.session_state._form_error = "Amount must be greater than $0."
        return

    st.session_state.expenses.append({
        "id":       uuid.uuid4().hex[:10],
        "amount":   round(float(amount), 2),
        "category": category,
        "note":     str(note).strip(),
        "date":     str(exp_date),
    })
    save_data()
    st.session_state._form_error = None
    st.session_state._form_amount = None


def cb_save_budget() -> None:
    val = st.session_state._budget_input
    if val is not None and val >= 0:
        st.session_state.budget = float(val)
        save_data()

# ── Excel helpers ─────────────────────────────────────────────────────────────

def parse_excel(file) -> tuple[list[dict] | None, str | None]:
    """Parse an uploaded Excel file into expense dicts.

    Expected columns: Date, Amount, Category, Note (optional).
    Returns (expenses, error_message).
    """
    try:
        df = pd.read_excel(file, engine="openpyxl")
    except Exception as exc:
        return None, f"Could not read file: {exc}"

    df.columns = [c.strip().lower() for c in df.columns]
    required   = {"date", "amount", "category"}
    missing    = required - set(df.columns)
    if missing:
        return None, f"Missing required column(s): {', '.join(sorted(missing))}"

    df["date"]   = pd.to_datetime(df["date"], errors="coerce").dt.strftime("%Y-%m-%d")
    df["amount"] = pd.to_numeric(df["amount"], errors="coerce")
    df           = df.dropna(subset=["date", "amount"])
    df           = df[df["amount"] > 0].copy()

    if df.empty:
        return None, "No valid rows found (check date/amount columns)."

    df["category"] = df["category"].apply(normalize_category)
    df["note"]     = df["note"].fillna("").astype(str) if "note" in df.columns else ""

    expenses = [
        {
            "id":       uuid.uuid4().hex[:10],
            "amount":   round(float(row["amount"]), 2),
            "category": row["category"],
            "note":     row["note"],
            "date":     row["date"],
        }
        for _, row in df.iterrows()
    ]
    return expenses, None


def make_template_excel() -> bytes:
    today = date.today().strftime("%Y-%m-%d")
    df    = pd.DataFrame({
        "Date":     [today, today, today],
        "Amount":   [45.00, 12.50, 9.99],
        "Category": ["Food & Dining", "Transport", "Entertainment"],
        "Note":     ["Weekly groceries", "Metro card top-up", "Netflix"],
    })
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="xlsxwriter") as writer:
        df.to_excel(writer, index=False, sheet_name="Expenses")
        ws  = writer.sheets["Expenses"]
        fmt = writer.book.add_format({"bold": True, "bg_color": "#6366f1", "font_color": "#ffffff"})
        for col, header in enumerate(df.columns):
            ws.write(0, col, header, fmt)
            ws.set_column(col, col, max(16, len(header) + 4))
    return buf.getvalue()

# ── CSS ───────────────────────────────────────────────────────────────────────

st.markdown("""
<style>
/* ── Hide default Streamlit chrome ──────────────────────────── */
#MainMenu, footer, header { visibility: hidden; }

/* ── Page rhythm ─────────────────────────────────────────────── */
.block-container { padding-top: 1.6rem !important; padding-bottom: 3rem !important; }

/* ── Metric cards ────────────────────────────────────────────── */
[data-testid="stMetric"] {
    background: #12152a;
    border: 1px solid #242845;
    border-radius: 14px;
    padding: 18px 20px;
}
[data-testid="stMetricLabel"]  { font-size: 0.72rem !important; text-transform: uppercase; letter-spacing: .07em; color: #64748b !important; }
[data-testid="stMetricValue"]  { font-size: 1.65rem !important; font-weight: 700 !important; letter-spacing: -0.03em; }
[data-testid="stMetricDelta"]  { font-size: 0.78rem !important; }

/* ── Sidebar ─────────────────────────────────────────────────── */
[data-testid="stSidebar"] { background: #0f1120 !important; border-right: 1px solid #1e2235; }
[data-testid="stSidebar"] .block-container { padding-top: 1.2rem !important; }

/* ── Form elements ───────────────────────────────────────────── */
[data-testid="stNumberInput"] input,
[data-testid="stTextInput"]   input,
[data-testid="stDateInput"]   input,
[data-testid="stSelectbox"]   div[data-baseweb="select"] {
    background: #1a1e36 !important;
    border-color: #242845 !important;
    border-radius: 10px !important;
}

/* ── Primary button ──────────────────────────────────────────── */
[data-testid="stFormSubmitButton"] > button,
button[kind="primary"] {
    background: #6366f1 !important;
    border: none !important;
    border-radius: 10px !important;
    font-weight: 600 !important;
    width: 100% !important;
    padding: 0.6rem !important;
    transition: background .15s !important;
}
[data-testid="stFormSubmitButton"] > button:hover,
button[kind="primary"]:hover { background: #4f51d4 !important; }

/* ── Divider ─────────────────────────────────────────────────── */
hr { border-color: #1e2235 !important; }

/* ── Scrollbar ───────────────────────────────────────────────── */
::-webkit-scrollbar       { width: 5px; height: 5px; }
::-webkit-scrollbar-track { background: transparent; }
::-webkit-scrollbar-thumb { background: #242845; border-radius: 99px; }

/* ── Expense row card ────────────────────────────────────────── */
.exp-card {
    display: flex; align-items: center; gap: 12px;
    background: #1a1e36; border: 1px solid #242845;
    border-radius: 12px; padding: 12px 14px; margin-bottom: 8px;
    transition: border-color .15s;
}
.exp-card:hover { border-color: #6366f1; }
.exp-icon {
    width: 36px; height: 36px; border-radius: 10px;
    display: flex; align-items: center; justify-content: center;
    font-size: 16px; flex-shrink: 0;
}
.exp-meta    { flex: 1; min-width: 0; }
.exp-cat     { font-size: 0.72rem; color: #64748b; }
.exp-note    { font-size: 0.85rem; font-weight: 500; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.exp-date    { font-size: 0.68rem; color: #64748b; margin-top: 2px; }
.exp-amount  { font-weight: 700; font-size: 0.9rem; text-align: right; flex-shrink: 0; }

/* ── Progress bar ────────────────────────────────────────────── */
.prog-track {
    height: 10px; background: #1a1e36;
    border-radius: 99px; overflow: hidden; margin: 6px 0 4px;
}
.prog-fill { height: 100%; border-radius: 99px; transition: width .4s ease; }

/* ── Category bar ────────────────────────────────────────────── */
.catbar-track { height: 6px; background: #1a1e36; border-radius: 99px; overflow: hidden; margin-top: 5px; }
.catbar-fill  { height: 100%; border-radius: 99px; }

/* ── Section heading ─────────────────────────────────────────── */
.section-title {
    font-size: 0.72rem; text-transform: uppercase; letter-spacing: .08em;
    color: #64748b; margin-bottom: 14px;
}

/* ── Alert overrides ─────────────────────────────────────────── */
[data-testid="stAlert"] { border-radius: 10px !important; font-size: 0.85rem !important; }
</style>
""", unsafe_allow_html=True)

# ══════════════════════════════════════════════════════════════════════════════
# SIDEBAR
# ══════════════════════════════════════════════════════════════════════════════

with st.sidebar:
    st.markdown("## 💰 Budget Tracker")
    st.caption("Personal finance dashboard")
    st.divider()

    # ── Month navigation ──────────────────────────────────────────────────────
    st.markdown("**Navigate Month**")
    nav_l, nav_mid, nav_r = st.columns([1, 2.4, 1])
    with nav_l:
        if st.button("‹", use_container_width=True, key="prev_month"):
            shift_month(-1)
            st.rerun()
    with nav_mid:
        st.markdown(
            f"<div style='text-align:center;font-weight:600;font-size:.9rem;padding:6px 0'>"
            f"{month_label(st.session_state.view_month)}</div>",
            unsafe_allow_html=True,
        )
    with nav_r:
        if st.button("›", use_container_width=True, key="next_month"):
            shift_month(+1)
            st.rerun()

    st.divider()

    # ── Budget ────────────────────────────────────────────────────────────────
    st.markdown("**Monthly Budget**")
    st.number_input(
        "Budget ($)",
        value=st.session_state.budget,
        min_value=0.0,
        step=50.0,
        format="%.2f",
        key="_budget_input",
        on_change=cb_save_budget,
        label_visibility="collapsed",
    )

    st.divider()

    # ── Excel import ──────────────────────────────────────────────────────────
    st.markdown("**Load Expenses from Excel**")
    st.caption("Required columns: `Date`, `Amount`, `Category`  \nOptional: `Note`")

    uploaded = st.file_uploader(
        "Upload .xlsx",
        type=["xlsx", "xls"],
        label_visibility="collapsed",
        key="excel_upload",
    )

    if uploaded:
        import_mode = st.radio(
            "Import mode",
            ["Append to existing", "Replace this month's data"],
            index=0,
            key="import_mode",
        )
        if st.button("Import", use_container_width=True, type="primary"):
            expenses_in, err = parse_excel(uploaded)
            if err:
                st.error(f"Import failed: {err}")
            else:
                if import_mode == "Replace this month's data":
                    vm = st.session_state.view_month
                    st.session_state.expenses = [
                        e for e in st.session_state.expenses
                        if not str(e["date"]).startswith(vm)
                    ]
                st.session_state.expenses.extend(expenses_in)
                save_data()
                st.success(f"Imported {len(expenses_in)} expense(s).")
                st.rerun()

    st.divider()
    st.download_button(
        label="📥 Download Excel Template",
        data=make_template_excel(),
        file_name="budget_tracker_template.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

    # ── Export current month ──────────────────────────────────────────────────
    st.divider()
    st.markdown("**Export Current Month**")
    exps_for_export = month_expenses()
    if exps_for_export:
        df_export = pd.DataFrame(exps_for_export)[["date", "category", "amount", "note"]]
        df_export.columns = ["Date", "Category", "Amount ($)", "Note"]
        buf = BytesIO()
        with pd.ExcelWriter(buf, engine="xlsxwriter") as writer:
            df_export.to_excel(writer, index=False, sheet_name="Expenses")
        st.download_button(
            label=f"📤 Export {month_label(st.session_state.view_month)}",
            data=buf.getvalue(),
            file_name=f"expenses_{st.session_state.view_month}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    else:
        st.caption("No expenses to export this month.")

# ══════════════════════════════════════════════════════════════════════════════
# MAIN CONTENT
# ══════════════════════════════════════════════════════════════════════════════

# ── Derived values ────────────────────────────────────────────────────────────
spent     = total_spent()
budget    = st.session_state.budget
remaining = budget - spent
pct       = min((spent / budget * 100) if budget > 0 else 0, 100)
cat_totals = by_category()
tc, ta    = top_category()

# ── Page header ───────────────────────────────────────────────────────────────
st.markdown(
    f"<h2 style='margin-bottom:.2rem;letter-spacing:-.02em'>"
    f"💰 {month_label(st.session_state.view_month)}</h2>",
    unsafe_allow_html=True,
)

# ── Stats metrics ─────────────────────────────────────────────────────────────
m1, m2, m3 = st.columns(3)

with m1:
    st.metric("Total Spent", f"${spent:,.2f}", delta=None)

with m2:
    rem_label = f"-${abs(remaining):,.2f} over budget" if remaining < 0 else f"${remaining:,.2f} left"
    rem_delta_color = "normal" if remaining >= 0 else "inverse"
    st.metric("Remaining", f"${remaining:,.2f}", delta=rem_label, delta_color=rem_delta_color)

with m3:
    if tc:
        st.metric(
            "Top Category",
            f"{CATS[tc]['icon']} {CATS[tc]['label']}",
            delta=f"${ta:,.2f}",
            delta_color="off",
        )
    else:
        st.metric("Top Category", "—")

# ── Budget progress bar ───────────────────────────────────────────────────────
if pct >= 100:
    bar_color = "#ef4444"
elif pct >= 80:
    bar_color = "#f59e0b"
elif pct >= 50:
    bar_color = "#6366f1"
else:
    bar_color = "#22c55e"

prog_left  = f"${spent:,.2f} spent"
prog_right = f"${budget:,.2f} budget · {pct:.0f}%"
st.markdown(
    f"""
    <div style="display:flex;justify-content:space-between;font-size:.75rem;color:#64748b;margin-top:14px">
        <span>{prog_left}</span><span>{prog_right}</span>
    </div>
    <div class="prog-track">
        <div class="prog-fill" style="width:{pct}%;background:{bar_color}"></div>
    </div>
    """,
    unsafe_allow_html=True,
)

st.markdown("<div style='margin-bottom:20px'></div>", unsafe_allow_html=True)

# ── Two-column layout: form + expense list ────────────────────────────────────
col_form, col_list = st.columns([5, 7], gap="large")

# ── Add expense form ──────────────────────────────────────────────────────────
with col_form:
    st.markdown('<div class="section-title">Add Expense</div>', unsafe_allow_html=True)

    if st.session_state.get("_form_error"):
        st.error(st.session_state._form_error)

    with st.form("add_expense_form", clear_on_submit=True):
        st.number_input(
            "Amount ($)",
            min_value=0.01,
            step=1.0,
            format="%.2f",
            key="_form_amount",
            placeholder="0.00",
        )
        st.selectbox(
            "Category",
            options=list(CATS.keys()),
            format_func=lambda k: f"{CATS[k]['icon']}  {CATS[k]['label']}",
            key="_form_cat",
        )
        st.text_input("Note (optional)", placeholder="What was this for?", key="_form_note")
        st.date_input("Date", value=date.today(), key="_form_date")

        submitted = st.form_submit_button("＋  Add Expense", use_container_width=True, type="primary")
        if submitted:
            cb_add_expense()
            st.rerun()

# ── Expense list ──────────────────────────────────────────────────────────────
with col_list:
    exps = sorted(month_expenses(), key=lambda e: e["date"], reverse=True)
    st.markdown(
        f'<div class="section-title">Expenses &nbsp;'
        f'<span style="background:#1a1e36;border:1px solid #242845;border-radius:20px;'
        f'font-size:.7rem;padding:2px 10px;color:#94a3b8">'
        f'{len(exps)} entr{"y" if len(exps)==1 else "ies"}</span></div>',
        unsafe_allow_html=True,
    )

    if not exps:
        st.markdown(
            "<div style='text-align:center;padding:40px 20px;color:#64748b;font-size:.875rem'>"
            "<div style='font-size:2rem;margin-bottom:10px;opacity:.4'>📭</div>"
            "No expenses yet this month.<br>Add your first one!</div>",
            unsafe_allow_html=True,
        )
    else:
        for exp in exps:
            cat = CATS.get(exp["category"], CATS["other"])
            note_display = exp["note"] or cat["label"]

            exp_col, del_col = st.columns([10, 1])

            with exp_col:
                st.markdown(
                    f"""<div class="exp-card">
                        <div class="exp-icon" style="background:{cat['color']}22;color:{cat['color']}">{cat['icon']}</div>
                        <div class="exp-meta">
                            <div class="exp-cat">{cat['label']}</div>
                            <div class="exp-note" title="{note_display}">{note_display}</div>
                            <div class="exp-date">{exp['date']}</div>
                        </div>
                        <div class="exp-amount">${exp['amount']:,.2f}</div>
                    </div>""",
                    unsafe_allow_html=True,
                )

            with del_col:
                st.markdown("<div style='margin-top:8px'>", unsafe_allow_html=True)
                st.button(
                    "✕",
                    key=f"del_{exp['id']}",
                    on_click=cb_delete,
                    args=(exp["id"],),
                    help="Delete expense",
                )
                st.markdown("</div>", unsafe_allow_html=True)

# ── Charts ────────────────────────────────────────────────────────────────────
if cat_totals:
    st.divider()
    chart_col, breakdown_col = st.columns([4, 6], gap="large")

    with chart_col:
        st.markdown('<div class="section-title">Spending by Category</div>', unsafe_allow_html=True)

        sorted_cats = sorted(cat_totals.items(), key=lambda x: x[1], reverse=True)
        labels = [CATS.get(k, CATS["other"])["label"] for k, _ in sorted_cats]
        values = [v for _, v in sorted_cats]
        colors = [CATS.get(k, CATS["other"])["color"] for k, _ in sorted_cats]

        fig = go.Figure(data=[go.Pie(
            labels=labels,
            values=values,
            hole=0.72,
            marker=dict(colors=colors, line=dict(color="#0b0d16", width=2)),
            textinfo="none",
            hovertemplate="<b>%{label}</b><br>$%{value:,.2f}<br>%{percent}<extra></extra>",
        )])

        fig.add_annotation(
            text=f"<b>${spent:,.0f}</b><br><span style='font-size:11px;color:#64748b'>TOTAL</span>",
            x=0.5, y=0.5,
            xref="paper", yref="paper",
            showarrow=False,
            font=dict(size=18, color="#e2e8f0"),
            align="center",
        )

        fig.update_layout(
            showlegend=False,
            paper_bgcolor="rgba(0,0,0,0)",
            plot_bgcolor="rgba(0,0,0,0)",
            margin=dict(l=10, r=10, t=10, b=10),
            height=240,
        )
        st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})

    with breakdown_col:
        st.markdown('<div class="section-title">Category Breakdown</div>', unsafe_allow_html=True)
        max_amt = max(cat_totals.values())

        for cat_id, amt in sorted(cat_totals.items(), key=lambda x: x[1], reverse=True):
            cat = CATS.get(cat_id, CATS["other"])
            pct_cat  = (amt / spent * 100) if spent > 0 else 0
            bar_pct  = (amt / max_amt * 100) if max_amt > 0 else 0
            st.markdown(
                f"""
                <div style="margin-bottom:14px">
                    <div style="display:flex;align-items:center;gap:10px;margin-bottom:5px">
                        <div style="width:26px;height:26px;border-radius:8px;
                                    background:{cat['color']}22;color:{cat['color']};
                                    display:flex;align-items:center;justify-content:center;
                                    font-size:13px;flex-shrink:0">{cat['icon']}</div>
                        <div style="flex:1;min-width:0">
                            <div style="display:flex;justify-content:space-between;
                                        font-size:.78rem;margin-bottom:5px">
                                <span style="color:#94a3b8">{cat['label']}</span>
                                <span style="font-weight:600">${amt:,.2f}
                                    <span style="color:#64748b;font-weight:400">&nbsp;{pct_cat:.0f}%</span>
                                </span>
                            </div>
                            <div class="catbar-track">
                                <div class="catbar-fill" style="width:{bar_pct}%;background:{cat['color']}"></div>
                            </div>
                        </div>
                    </div>
                </div>
                """,
                unsafe_allow_html=True,
            )
