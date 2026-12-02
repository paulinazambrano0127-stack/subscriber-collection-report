"""
Subscriber Collection Report - Streamlit app
Convierte el notebook Collection_Delinquent.ipynb en una app web.
Los CSV se suben desde la barra lateral (no se guardan en el repositorio).
"""
from io import BytesIO

import pandas as pd
import plotly.express as px
import streamlit as st
from openpyxl.styles import Border, Font, PatternFill, Side

st.set_page_config(page_title="Subscriber Collection Report", page_icon="⚡", layout="wide",
                   initial_sidebar_state="collapsed")

SEG_LOYAL = "Case 1: Loyal Subscribers"
SEG_CANCEL = "Case 2: Cancelled Subscribers"
SEG_DELINQ = "Case 3: Delinquent Portfolio"
ACTIVE_STATUSES = ["Active", "Pending Activation", "Reserved in Facility"]


# ---------------------------------------------------------------- helpers
def clean_acc(x):
    return str(x).strip().split(".")[0] if pd.notna(x) else "NAN"


def to_num(s: pd.Series) -> pd.Series:
    """Convierte texto como '$1,234.50' o '7,452' a número."""
    return pd.to_numeric(
        s.astype(str).str.replace(r"[$,\s]", "", regex=True), errors="coerce"
    ).fillna(0)


@st.cache_data(show_spinner="Procesando datos...")
def procesar(inv_bytes: bytes, allo_bytes: bytes, fecha_corte, mes_inicio, mes_fin, tasa):
    df_inv = pd.read_csv(BytesIO(inv_bytes))
    df_allo = pd.read_csv(BytesIO(allo_bytes))

    # 1. Carga y limpieza (se quitan filas de totales sin cuenta)
    df_inv = df_inv[df_inv["Account"].notna()].copy()
    df_allo = df_allo[df_allo["Account Number"].notna()].copy()
    df_inv["Account"] = df_inv["Account"].apply(clean_acc)
    df_allo["Account"] = df_allo["Account Number"].apply(clean_acc)

    inv_col = "Invoice Number"
    col_usage = "Estimated Annual Usage (kWh)"
    col_addr, col_city, col_zip = "Billing Address", "Billing City", "Billing Zip"
    status_col, reason_col = "Status", "Cancel Reason"

    for col in ["Due", "Invoice Total", "Paid"]:
        df_inv[col] = to_num(df_inv[col])
    df_allo[col_usage] = to_num(df_allo[col_usage])
    df_allo[col_zip] = df_allo[col_zip].apply(
        lambda z: str(int(z)).zfill(5) if pd.notna(z) else ""
    )

    # 2. Segmentación
    def segmentar(r):
        if "Delinquent" in str(r[reason_col]):
            return SEG_DELINQ
        return SEG_LOYAL if str(r[status_col]) in ACTIVE_STATUSES else SEG_CANCEL

    df_allo["Case Segment"] = df_allo.apply(segmentar, axis=1)

    corte = pd.Timestamp(fecha_corte)
    df_inv["Date"] = pd.to_datetime(df_inv["Date"], errors="coerce")
    dias = (corte - df_inv["Date"].apply(lambda x: x.replace(day=16) if pd.notna(x) else x)).dt.days
    df_inv["Interest"] = (df_inv["Due"] * tasa / 365) * dias.clip(lower=0)

    # 3. Reporte mensual
    rango_meses = pd.date_range(start=mes_inicio, end=mes_fin, freq="MS")
    allo_first = df_allo.drop_duplicates("Account").set_index("Account")
    rows = []
    for acc, d_acc in df_inv.groupby("Account"):
        if acc not in allo_first.index:
            continue
        info = allo_first.loc[acc]
        fila = {
            "Account": acc,
            "Segment": info["Case Segment"],
            "Status": info[status_col],
            "Billing Address": info[col_addr],
        }
        m_count = 0
        for m in rango_meses:
            lbl = m.strftime("%b %Y")
            m_data = d_acc[(d_acc["Date"].dt.month == m.month) & (d_acc["Date"].dt.year == m.year)]
            if not m_data.empty:
                d_val = m_data["Due"].sum()
                fila[f"Inv# ({lbl})"] = ", ".join(m_data[inv_col].astype(str).unique())
                fila[f"Due ({lbl})"] = d_val
                if d_val > 0.01:
                    m_count += 1
            else:
                fila[f"Inv# ({lbl})"], fila[f"Due ({lbl})"] = "", 0
        fila["Months Delinquent"] = m_count
        rows.append(fila)
    df_rep = pd.DataFrame(rows)

    # 4. Cuentas prioritarias
    n_meses = len(rango_meses)
    filtro = ((df_rep["Segment"] == SEG_CANCEL) & (df_rep["Months Delinquent"] > 0)) | (
        (df_rep["Segment"] == SEG_DELINQ) & (df_rep["Months Delinquent"].between(3, max(3, n_meses)))
    )
    acc_prior = df_rep.loc[filtro, "Account"].unique()

    kpis = {
        "critical_debt": df_inv[df_inv["Account"].isin(acc_prior)]["Due"].sum(),
        "critical_usage": df_allo[df_allo["Account"].isin(acc_prior)][col_usage].sum(),
        "critical_accounts": len(acc_prior),
    }

    df_priority = df_inv[df_inv["Account"].isin(acc_prior) & (df_inv["Due"] > 0.01)].merge(
        df_allo[["Account", col_usage, col_addr, col_city, col_zip]], on="Account", how="left"
    )
    consol = []
    for acc in acc_prior:
        det = df_priority[df_priority["Account"] == acc]
        if det.empty or det["Due"].sum() <= 0.01:
            continue
        r = {
            "Account Number": acc,
            "Estimated Annual Usage": det[col_usage].iloc[0],
            "Billing Address": det[col_addr].iloc[0],
            "Total Account Due": det["Due"].sum(),
        }
        for i, (_, ir) in enumerate(det.sort_values("Date").iterrows(), 1):
            r[f"Invoice_{i}"], r[f"Due_{i}"] = ir[inv_col], ir["Due"]
        consol.append(r)
    df_horizontal = pd.DataFrame(consol)

    # 5. Tablas del dashboard por caso
    def tabla_caso(accounts):
        sub = df_inv[df_inv["Account"].isin(accounts)]
        out = []
        for m in rango_meses:
            md = sub[(sub["Date"].dt.month == m.month) & (sub["Date"].dt.year == m.year)]
            deb = md[md["Due"] > 0.01]
            if deb.empty:
                continue
            out.append({
                "Month": m.strftime("%B %Y"),
                "Principal Due": deb["Due"].sum(),
                "Interest": deb["Interest"].sum(),
                "Total Recoverable": deb["Due"].sum() + deb["Interest"].sum(),
                "Usage (kWh)": df_allo[df_allo["Account"].isin(deb["Account"].unique())][col_usage].sum(),
                "Accounts": deb["Account"].nunique(),
            })
        return pd.DataFrame(out)

    casos = {}
    if not df_rep.empty:
        casos["CASE 1: LOYAL SUBSCRIBERS"] = tabla_caso(df_rep[df_rep["Segment"] == SEG_LOYAL]["Account"])
        casos["CASE 2: CANCELLED SUBSCRIBERS"] = tabla_caso(df_rep[df_rep["Segment"] == SEG_CANCEL]["Account"])
        for n in range(1, n_meses + 1):
            accs = df_rep[(df_rep["Segment"] == SEG_DELINQ) & (df_rep["Months Delinquent"] == n)]["Account"]
            casos[f"CASE 3 - {n} MONTH(S)"] = tabla_caso(accs)
    casos = {k: v for k, v in casos.items() if not v.empty}

    return df_rep, df_horizontal, df_priority, casos, kpis


def construir_excel(df_rep, df_horizontal, df_priority, casos, kpis, tasa) -> bytes:
    buf = BytesIO()
    navy = PatternFill(start_color="1B2631", end_color="1B2631", fill_type="solid")
    gold = PatternFill(start_color="D4AF37", end_color="D4AF37", fill_type="solid")
    white = Font(color="FFFFFF", bold=True)
    thin = Border(*(Side(style="thin"),) * 4)
    money = '"$"#,##0.00'

    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        ws = writer.book.create_sheet("Executive Dashboard", 0)
        ws.cell(row=2, column=8, value="STRATEGIC RECOVERY SUMMARY").font = Font(bold=True, size=11)
        for col, txt in ((8, "KPI Description"), (9, "Value")):
            c = ws.cell(row=3, column=col, value=txt)
            c.fill, c.font = navy, white
        ws.cell(row=4, column=8, value="Total Critical Debt (Case 2 & 3)").border = thin
        c = ws.cell(row=4, column=9, value=kpis["critical_debt"])
        c.number_format, c.font, c.border = money, Font(bold=True, color="922B21"), thin
        ws.cell(row=5, column=8, value="Total Critical Usage (kWh)").border = thin
        c = ws.cell(row=5, column=9, value=kpis["critical_usage"])
        c.number_format, c.font, c.border = "#,##0", Font(bold=True), thin

        r = 2
        ws.cell(row=r, column=2, value="EXECUTIVE COLLECTION DASHBOARD").font = Font(bold=True, size=14)
        r += 2
        headers = ["Month", "Principal Due", f"Interest ({tasa:.0%})", "Total Recoverable", "Usage (kWh)"]
        for title, df in casos.items():
            ws.cell(row=r, column=2, value=title).font = Font(bold=True, size=12)
            r += 1
            for i, h in enumerate(headers):
                c = ws.cell(row=r, column=i + 2, value=h)
                c.fill, c.font = (navy if i == 0 else gold), white
            r += 1
            for _, row in df.iterrows():
                ws.cell(row=r, column=2, value=row["Month"])
                for j, k in enumerate(["Principal Due", "Interest", "Total Recoverable"], 3):
                    ws.cell(row=r, column=j, value=row[k]).number_format = money
                ws.cell(row=r, column=6, value=row["Usage (kWh)"]).number_format = "#,##0"
                r += 1
            r += 2
        for col, w in zip("BCDEFGHI", [18, 16, 16, 18, 14, 4, 34, 18]):
            ws.column_dimensions[col].width = w

        df_horizontal.to_excel(writer, sheet_name="Account Consolidation", index=False)
        df_priority.to_excel(writer, sheet_name="Collection Priority Detail", index=False)
        df_rep.to_excel(writer, sheet_name="Reporte Mensual Info", index=False)
    return buf.getvalue()


# ---------------------------------------------------------------- DESIGN
INK, GRAY, LIGHT, PAPER = "#0B0B0B", "#8A8A8A", "#CFCFCF", "#F2F2F2"
GROUP_COLORS = {"Case 3 · Delinquent": INK, "Case 2 · Cancelled": GRAY, "Case 1 · Loyal": LIGHT}

CSS = f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter+Tight:wght@600;700;800&family=Inter:wght@400;500;600&family=JetBrains+Mono:wght@400;500&display=swap');

html, body, .stApp, [data-testid="stMarkdownContainer"], input, button, textarea {{
    font-family: 'Inter', sans-serif;
}}
.stApp {{ background: #FFFFFF; }}
header[data-testid="stHeader"] {{ background: transparent; }}
[data-testid="stSidebar"], [data-testid="stSidebarCollapsedControl"] {{ display: none; }}
.block-container {{ max-width: 1440px; padding-top: 3rem; padding-bottom: 4rem; }}

/* ---------- hero ---------- */
.hero {{
    background-color: {INK};
    background-image: radial-gradient(rgba(255,255,255,.13) 1px, transparent 1px);
    background-size: 20px 20px;
    color: #fff; padding: 64px 60px 52px;
}}
.eyebrow {{
    font-family: 'JetBrains Mono', monospace; font-size: 13px; letter-spacing: .28em;
    text-transform: uppercase; color: #BDBDBD;
}}
.eyebrow.dark {{ color: #6B6B6B; }}
.hero-title {{
    font-family: 'Inter Tight', sans-serif; font-weight: 800; color: #fff;
    font-size: clamp(42px, 4.8vw, 76px); line-height: 1.0; letter-spacing: -0.05em;
    margin: 26px 0 30px;
}}
.hero-text {{ color: #CFCFCF; font-size: 19px; line-height: 1.6; max-width: 660px; margin-bottom: 34px; }}
.tag {{
    display: inline-block; font-family: 'JetBrains Mono', monospace; font-size: 12.5px;
    letter-spacing: .16em; text-transform: uppercase; color: #fff;
    border: 1px solid #6B6B6B; padding: 9px 16px; margin: 0 12px 12px 0;
}}

/* ---------- card ---------- */
.st-key-card {{
    border: 1.5px solid {INK} !important; border-radius: 0 !important;
    padding: 40px 44px 36px !important;
}}
.card-title {{
    font-family: 'Inter Tight', sans-serif; font-weight: 800; color: {INK};
    font-size: 42px; letter-spacing: -0.04em; line-height: 1.05; margin: 14px 0 12px;
}}
.muted {{ color: #6B6B6B; font-size: 16px; line-height: 1.5; margin-bottom: 18px; }}

/* ---------- widgets ---------- */
[data-testid="stWidgetLabel"] p {{ font-size: 16px; color: {INK}; font-weight: 500; }}
[data-baseweb="input"], [data-baseweb="base-input"], [data-baseweb="select"] > div {{
    border-radius: 0 !important; background: {PAPER} !important;
}}
[data-testid="stFileUploaderDropzone"] {{
    border-radius: 0; background: {PAPER}; border: 1px solid #D6D6D6;
}}
[data-testid="stFileUploaderDropzone"] button {{ border-radius: 0; }}
.stButton button, .stDownloadButton button, [data-testid="stFormSubmitButton"] button {{
    background: {INK} !important; color: #fff !important; border: none !important;
    border-radius: 0 !important; min-height: 54px; width: 100%;
    font-size: 16px; font-weight: 500; letter-spacing: .08em; text-transform: uppercase;
}}
.stButton button:hover, .stDownloadButton button:hover,
[data-testid="stFormSubmitButton"] button:hover {{ background: #333 !important; }}
[data-testid="stForm"] {{ border: none; padding: 0; }}
[data-testid="stExpander"] details {{ border-radius: 0; border: 1px solid #D6D6D6; }}
[data-testid="stExpander"] summary p {{
    font-family: 'JetBrains Mono', monospace; letter-spacing: .16em; text-transform: uppercase; font-size: 12.5px;
}}

/* ---------- sections, metrics, tabs, tables ---------- */
.section {{
    font-family: 'JetBrains Mono', monospace; font-size: 12.5px; letter-spacing: .26em;
    text-transform: uppercase; color: #6B6B6B;
    border-top: 1.5px solid {INK}; padding-top: 16px; margin: 56px 0 20px;
}}
[data-testid="stMetric"] {{ border: 1.5px solid {INK}; padding: 24px 26px; border-radius: 0; }}
[data-testid="stMetricLabel"] p {{
    font-family: 'JetBrains Mono', monospace; font-size: 11.5px; letter-spacing: .2em;
    text-transform: uppercase; color: #6B6B6B;
}}
[data-testid="stMetricValue"] {{
    font-family: 'Inter Tight', sans-serif; font-weight: 800; letter-spacing: -0.035em; color: {INK};
}}
[data-baseweb="tab-list"] {{ gap: 6px; }}
[data-baseweb="tab"] p {{
    font-family: 'JetBrains Mono', monospace; font-size: 12.5px; letter-spacing: .16em; text-transform: uppercase;
}}
[data-baseweb="tab-highlight"] {{ background-color: {INK}; }}
.case-title {{
    font-family: 'Inter Tight', sans-serif; font-weight: 700; font-size: 20px;
    letter-spacing: -0.02em; margin: 28px 0 8px; color: {INK};
}}
[data-testid="stDataFrame"] {{ border: 1px solid {INK}; }}
[data-testid="stAlert"] {{ border-radius: 0; }}
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)


def hero():
    st.markdown(
        """
<div class="hero">
  <div class="eyebrow">Collections / Energy Subscribers</div>
  <div class="hero-title">Subscriber debt, measured. Recovery, prioritized.</div>
  <div class="hero-text">Segment loyal, cancelled and delinquent subscribers, calculate interest on
  overdue balances, and rank the accounts that need collection first.</div>
  <span class="tag">Segmentation</span><span class="tag">Interest calc</span>
  <span class="tag">Priority accounts</span><span class="tag">Excel export</span>
</div>""",
        unsafe_allow_html=True,
    )


def section(txt):
    st.markdown(f'<div class="section">{txt}</div>', unsafe_allow_html=True)


def style_fig(fig):
    fig.update_layout(
        font=dict(family="Inter, sans-serif", color=INK, size=13),
        title_font=dict(family="Inter Tight, sans-serif", size=20, color=INK),
        plot_bgcolor="#fff", paper_bgcolor="#fff",
        legend=dict(orientation="h", y=-0.18, title_text=""),
        margin=dict(l=10, r=10, t=60, b=10),
    )
    fig.update_xaxes(showgrid=False, linecolor=INK, title_text="")
    fig.update_yaxes(gridcolor="#E6E6E6", zeroline=False, title_text="")
    return fig


# ---------------------------------------------------------------- SIGN IN (opcional)
def get_password():
    try:
        return st.secrets["password"]
    except Exception:
        return None


PASSWORD = get_password()
if PASSWORD and not st.session_state.get("auth"):
    left, right = st.columns([1.2, 1], gap="large")
    with left:
        hero()
    with right:
        with st.container(border=True, key="card"):
            st.markdown('<div class="eyebrow dark">Sign in</div>'
                        '<div class="card-title">Access the report</div>', unsafe_allow_html=True)
            with st.form("login"):
                pw = st.text_input("Password", type="password")
                if st.form_submit_button("Sign in"):
                    if pw == PASSWORD:
                        st.session_state["auth"] = True
                        st.rerun()
                    else:
                        st.error("Incorrect password.")
    st.stop()


# ---------------------------------------------------------------- UPLOAD
left, right = st.columns([1.2, 1], gap="large")
with left:
    hero()
with right:
    with st.container(border=True, key="card"):
        st.markdown(
            '<div class="eyebrow dark">Step 1 · Upload</div>'
            '<div class="card-title">Load the data</div>'
            '<div class="muted">Upload both exports. Files are processed in memory and never stored.</div>',
            unsafe_allow_html=True,
        )
        f_inv = st.file_uploader("Invoice detail (invoiceDetailList_export.csv)", type="csv")
        f_allo = st.file_uploader("Allocations (allocationList_export.csv)", type="csv")
        with st.expander("Parameters"):
            fecha_corte = st.date_input("Cut-off date", pd.Timestamp("2026-03-01"))
            c_a, c_b = st.columns(2)
            mes_inicio = c_a.date_input("First month", pd.Timestamp("2025-09-01"))
            mes_fin = c_b.date_input("Last month", pd.Timestamp("2026-02-01"))
            tasa = st.number_input("Annual interest (%)", 0.0, 100.0, 10.0, 0.5) / 100

if not (f_inv and f_allo):
    section("Waiting for data")
    st.markdown('<div class="muted">Upload both CSV files above to generate the dashboard, '
                'account tables and the Excel report.</div>', unsafe_allow_html=True)
    st.stop()

mes_inicio = pd.Timestamp(mes_inicio).replace(day=1)
mes_fin = pd.Timestamp(mes_fin).replace(day=1)
if mes_fin < mes_inicio:
    st.error("The last month must be after the first month.")
    st.stop()

try:
    df_rep, df_horizontal, df_priority, casos, kpis = procesar(
        f_inv.getvalue(), f_allo.getvalue(), fecha_corte, mes_inicio, mes_fin, tasa
    )
except KeyError as e:
    st.error(f"Missing expected column in the CSV files: {e}. Check that you uploaded the right exports.")
    st.stop()

# ---------------------------------------------------------------- KPIs
section("01 / Key metrics")
c1, c2, c3, c4 = st.columns(4)
c1.metric("Critical debt · Case 2 & 3", f"${kpis['critical_debt']:,.2f}")
c2.metric("Critical usage · kWh", f"{kpis['critical_usage']:,.0f}")
c3.metric("Priority accounts", f"{kpis['critical_accounts']:,}")
c4.metric("Accounts analyzed", f"{len(df_rep):,}")

# ---------------------------------------------------------------- REPORT
section("02 / Report")
tab1, tab2, tab3, tab4 = st.tabs(
    ["Executive dashboard", "Account consolidation", "Priority detail", "Monthly report"]
)

with tab1:
    if casos:
        def grupo(k):
            if k.startswith("CASE 3"):
                return "Case 3 · Delinquent"
            return "Case 2 · Cancelled" if k.startswith("CASE 2") else "Case 1 · Loyal"

        resumen = pd.concat([df.assign(Group=grupo(k)) for k, df in casos.items()])
        meses = sorted(resumen["Month"].unique(), key=lambda m: pd.to_datetime(m, format="%B %Y"))
        agg = resumen.groupby(["Month", "Group"], as_index=False)["Total Recoverable"].sum()

        g1, g2 = st.columns([2, 1], gap="large")
        with g1:
            fig = px.bar(agg, x="Month", y="Total Recoverable", color="Group", barmode="group",
                         title="Total recoverable by month", color_discrete_map=GROUP_COLORS,
                         category_orders={"Month": meses, "Group": list(GROUP_COLORS)})
            fig.update_yaxes(tickprefix="$")
            st.plotly_chart(style_fig(fig), use_container_width=True)
        with g2:
            seg = df_rep["Segment"].map({SEG_LOYAL: "Case 1 · Loyal", SEG_CANCEL: "Case 2 · Cancelled",
                                         SEG_DELINQ: "Case 3 · Delinquent"}).value_counts().reset_index()
            seg.columns = ["Group", "Accounts"]
            pie = px.pie(seg, names="Group", values="Accounts", hole=0.62, title="Accounts by segment",
                         color="Group", color_discrete_map=GROUP_COLORS)
            pie.update_traces(marker_line_color="#fff", marker_line_width=2,
                              textfont_color=["#fff" if g != "Case 1 · Loyal" else INK for g in seg["Group"]])
            st.plotly_chart(style_fig(pie), use_container_width=True)

        fmt = {"Principal Due": "${:,.2f}", "Interest": "${:,.2f}",
               "Total Recoverable": "${:,.2f}", "Usage (kWh)": "{:,.0f}"}
        for title, df in casos.items():
            st.markdown(f'<div class="case-title">{title.title().replace('(S)', '(s)')}</div>', unsafe_allow_html=True)
            st.dataframe(df.style.format(fmt), hide_index=True, use_container_width=True)
    else:
        st.warning("No outstanding debt in the selected month range.")

with tab2:
    buscar = st.text_input("Search account number")
    d = df_horizontal
    if buscar and not d.empty:
        d = d[d["Account Number"].astype(str).str.contains(buscar.strip())]
    st.dataframe(d, hide_index=True, use_container_width=True)

with tab3:
    st.dataframe(df_priority, hide_index=True, use_container_width=True)

with tab4:
    opts = sorted(df_rep["Segment"].unique())
    segs = st.multiselect("Segment", opts, default=opts)
    st.dataframe(df_rep[df_rep["Segment"].isin(segs)], hide_index=True, use_container_width=True)

# ---------------------------------------------------------------- EXPORT
section("03 / Export")
e1, _ = st.columns([1, 2])
with e1:
    st.download_button(
        "Download Excel report",
        data=construir_excel(df_rep, df_horizontal, df_priority, casos, kpis, tasa),
        file_name="Subscriber_Collection_Report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
