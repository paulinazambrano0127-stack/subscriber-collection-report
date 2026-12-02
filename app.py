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

st.set_page_config(page_title="Subscriber Collection Report", page_icon="⚡", layout="wide")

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


# ---------------------------------------------------------------- UI
st.title("⚡ Subscriber Collection Report")
st.caption("Cartera de suscriptores: deuda por segmento, intereses y cuentas prioritarias de cobranza.")

with st.sidebar:
    st.header("1. Sube tus archivos")
    f_inv = st.file_uploader("invoiceDetailList_export (.csv)", type="csv")
    f_allo = st.file_uploader("allocationList_export (.csv)", type="csv")
    st.header("2. Parámetros")
    fecha_corte = st.date_input("Fecha de corte", pd.Timestamp("2026-03-01"))
    mes_inicio = st.date_input("Primer mes del análisis", pd.Timestamp("2025-09-01"))
    mes_fin = st.date_input("Último mes del análisis", pd.Timestamp("2026-02-01"))
    tasa = st.number_input("Interés anual (%)", 0.0, 100.0, 10.0, 0.5) / 100

if not (f_inv and f_allo):
    st.info("👈 Sube los dos archivos CSV en la barra lateral para generar el reporte.")
    st.stop()

mes_inicio = pd.Timestamp(mes_inicio).replace(day=1)
mes_fin = pd.Timestamp(mes_fin).replace(day=1)
if mes_fin < mes_inicio:
    st.error("El último mes debe ser posterior al primero.")
    st.stop()

try:
    df_rep, df_horizontal, df_priority, casos, kpis = procesar(
        f_inv.getvalue(), f_allo.getvalue(), fecha_corte, mes_inicio, mes_fin, tasa
    )
except KeyError as e:
    st.error(f"Falta una columna esperada en los CSV: {e}. Revisa que subiste los exports correctos.")
    st.stop()

# KPIs
c1, c2, c3, c4 = st.columns(4)
c1.metric("Deuda crítica (Caso 2 y 3)", f"${kpis['critical_debt']:,.2f}")
c2.metric("Consumo crítico (kWh)", f"{kpis['critical_usage']:,.0f}")
c3.metric("Cuentas prioritarias", f"{kpis['critical_accounts']:,}")
c4.metric("Cuentas analizadas", f"{len(df_rep):,}")

tab1, tab2, tab3, tab4 = st.tabs(
    ["📊 Executive Dashboard", "🧾 Account Consolidation", "🎯 Collection Priority Detail", "📅 Reporte Mensual"]
)

with tab1:
    if casos:
        resumen = pd.concat([df.assign(Case=k) for k, df in casos.items()])
        fig = px.bar(
            resumen, x="Month", y="Total Recoverable", color="Case", barmode="group",
            title="Total recuperable por mes y caso",
            category_orders={"Month": list(dict.fromkeys(resumen["Month"]))},
        )
        fig.update_layout(yaxis_tickprefix="$", legend_title_text="")
        st.plotly_chart(fig, use_container_width=True)

        seg = df_rep["Segment"].value_counts().reset_index()
        seg.columns = ["Segment", "Accounts"]
        st.plotly_chart(px.pie(seg, names="Segment", values="Accounts", hole=0.5,
                               title="Cuentas por segmento"), use_container_width=True)

        fmt = {"Principal Due": "${:,.2f}", "Interest": "${:,.2f}",
               "Total Recoverable": "${:,.2f}", "Usage (kWh)": "{:,.0f}"}
        for title, df in casos.items():
            st.subheader(title)
            st.dataframe(df.style.format(fmt), hide_index=True, use_container_width=True)
    else:
        st.warning("No hay deuda en el rango de meses seleccionado.")

with tab2:
    buscar = st.text_input("Buscar número de cuenta", key="b2")
    d = df_horizontal
    if buscar and not d.empty:
        d = d[d["Account Number"].astype(str).str.contains(buscar.strip())]
    st.dataframe(d, hide_index=True, use_container_width=True)

with tab3:
    st.dataframe(df_priority, hide_index=True, use_container_width=True)

with tab4:
    segs = st.multiselect("Segmento", sorted(df_rep["Segment"].unique()), default=sorted(df_rep["Segment"].unique()))
    st.dataframe(df_rep[df_rep["Segment"].isin(segs)], hide_index=True, use_container_width=True)

st.divider()
st.download_button(
    "⬇️ Descargar Subscriber_Collection_Report.xlsx",
    data=construir_excel(df_rep, df_horizontal, df_priority, casos, kpis, tasa),
    file_name="Subscriber_Collection_Report.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    type="primary",
)
