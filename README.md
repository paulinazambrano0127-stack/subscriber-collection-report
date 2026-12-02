# ⚡ Subscriber Collection Report

App de Streamlit que analiza la cartera de suscriptores de energía:

- Segmenta cuentas en **Caso 1 (Leales)**, **Caso 2 (Cancelados)** y **Caso 3 (Morosos)**.
- Calcula deuda principal, interés anual (10% por defecto) y total recuperable por mes.
- Identifica las cuentas prioritarias de cobranza.
- Descarga el reporte en Excel con las 4 hojas: *Executive Dashboard*, *Account Consolidation*, *Collection Priority Detail* y *Reporte Mensual Info*.

## Uso
1. Abre la app.
2. Sube `invoiceDetailList_export.csv` y `allocationList_export.csv` en la barra lateral.
3. Ajusta la fecha de corte, el rango de meses y la tasa de interés si hace falta.

> Los CSV no se guardan en el repositorio: se suben cada vez desde la app.

## Correr en local
```bash
pip install -r requirements.txt
streamlit run app.py
```

## Estructura
```
app.py                       # la app
notebooks/Collection_Delinquent.ipynb   # notebook original
requirements.txt
.streamlit/config.toml       # colores del tema
```
