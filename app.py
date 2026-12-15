"""Conciliación de traslados entre cuentas -> Excel listo para el script de SAP.

Ejecutar:  streamlit run app.py
"""
from pathlib import Path

import pandas as pd
import streamlit as st

import logica as L

RUTA_CUENTAS = Path(__file__).parent / "cuentas_conciliacion.xlsx"

st.set_page_config(page_title="Conciliación de traslados → SAP", layout="wide")
st.title("Conciliación de traslados → Excel para SAP")
st.caption(
    "Carga el Excel de movimientos. La app une cada salida (valor negativo) con su entrada "
    "(valor positivo) del mismo día y monto, y genera una fila por traslado."
)


@st.cache_data
def cargar_cuentas(origen):
    return L.leer_cuentas(origen)


# ── Barra lateral: parámetros ────────────────────────────────────────────────
with st.sidebar:
    st.header("Parámetros")
    cuentas_subidas = st.file_uploader(
        "Relación de cuentas (opcional)",
        type=["xlsx"],
        help="Por defecto se usa cuentas_conciliacion.xlsx incluido con la app. "
        "Súbela solo si cambió una cuenta bancaria o contable.",
    )
    excluidos_txt = st.text_area(
        "Conceptos que NO son traslados (uno por línea)",
        value="\n".join(L.CONCEPTOS_EXCLUIDOS_DEFECTO),
        height=170,
        help="Se comparan sin distinguir mayúsculas. Si aparece un concepto nuevo "
        "(intereses, comisiones, impuestos) agrégalo aquí.",
    )
    fmt = st.selectbox("Formato de fecha en el Excel de salida", ["dd.mm.yyyy", "dd/mm/yyyy", "yyyy-mm-dd"])
    FORMATOS = {"dd.mm.yyyy": "%d.%m.%Y", "dd/mm/yyyy": "%d/%m/%Y", "yyyy-mm-dd": "%Y-%m-%d"}

conceptos_excluidos = [c for c in excluidos_txt.splitlines() if c.strip()]

# ── Relación de cuentas ──────────────────────────────────────────────────────
try:
    cuentas = cargar_cuentas(cuentas_subidas if cuentas_subidas else RUTA_CUENTAS)
except Exception as e:  # noqa: BLE001 - se muestra al usuario
    st.error(f"No se pudo leer la relación de cuentas: {e}")
    st.stop()

choques = L.colisiones_ultimos4(cuentas)
if choques:
    st.warning(
        "Hay cuentas que terminan en los mismos 4 dígitos; la referencia no las distinguiría: "
        + " | ".join(choques)
    )

# ── Carga de movimientos ─────────────────────────────────────────────────────
archivo = st.file_uploader("Excel de movimientos (columnas CUENTA, FECHA, CONCEPTO, VALOR)", type=["xlsx"])
if not archivo:
    st.info("Sube el Excel de movimientos para comenzar.")
    st.stop()

try:
    hojas = L.hojas_validas(archivo)
except Exception as e:  # noqa: BLE001
    st.error(f"No se pudo abrir el Excel: {e}")
    st.stop()
if not hojas:
    st.error("Ninguna hoja tiene las columnas CUENTA, FECHA, CONCEPTO y VALOR.")
    st.stop()

hoja = hojas[0] if len(hojas) == 1 else st.selectbox("Hoja a procesar", hojas)
try:
    mov, avisos = L.leer_movimientos(archivo, hoja)
except Exception as e:  # noqa: BLE001
    st.error(str(e))
    st.stop()
for a in avisos:
    st.warning(a)

res = L.consolidar(mov, cuentas, conceptos_excluidos)

# ── Resumen ──────────────────────────────────────────────────────────────────
c1, c2, c3, c4 = st.columns(4)
c1.metric("Traslados para SAP (movimientos)", f"{len(res.pares)} ({2 * len(res.pares)})")
c2.metric("Valor total", f"{res.pares.valor.sum():,.2f}" if len(res.pares) else "0")
c3.metric("Excepciones (no van a SAP)", len(res.excepciones))
c4.metric("Movimientos sin par", len(res.pendientes))
st.caption(
    f"Movimientos leídos: {len(mov)} · descartados por concepto: {res.excluidos} · "
    f"hoja: {hoja} · rango: {mov.fecha.min():%d.%m.%Y} a {mov.fecha.max():%d.%m.%Y}"
)

if len(res.pares) and res.pares.revisar_ambiguo.any():
    st.warning(
        f"{int(res.pares.revisar_ambiguo.sum())} traslado(s) marcados 'Revisar': mismo monto y fecha "
        "con varias cuentas posibles; la app eligió un cruce, confírmalo antes de cargar a SAP."
    )
if len(res.excepciones):
    st.error(
        f"{len(res.excepciones)} traslado(s) NO se incluyeron en la hoja SAP porque una de sus cuentas "
        "no tiene cuenta contable. Revisa la pestaña Excepciones."
    )

# ── Descarga ─────────────────────────────────────────────────────────────────
if len(res.pares):
    st.download_button(
        "⬇️ Descargar Excel para SAP",
        data=L.a_excel(res, FORMATOS[fmt]),
        file_name=f"Traslados_SAP_{mov.fecha.min():%Y%m%d}_{mov.fecha.max():%Y%m%d}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )
else:
    st.warning("No se encontraron traslados para generar el archivo.")

# ── Detalle ──────────────────────────────────────────────────────────────────
t1, t4, t3, t2 = st.tabs(["Resumen SAP", "Movimientos", "Pendientes por clasificar", "Excepciones"])
fmt_valor = {"Valor": "{:,.2f}"}
with t1:
    st.dataframe(L.tabla_sap(res.pares, FORMATOS[fmt]).style.format(fmt_valor), hide_index=True)
with t4:
    st.caption("Cada traslado con sus dos movimientos del banco (salida y entrada) y la cuenta contable de cada uno.")
    st.dataframe(L.tabla_movimientos(res.pares, FORMATOS[fmt]).style.format(fmt_valor), hide_index=True)
with t2:
    st.caption("Traslados con contraparte encontrada, pero con una cuenta ausente en la relación o sin cuenta contable.")
    st.dataframe(L.tabla_excepciones(res).style.format(fmt_valor), hide_index=True)
with t3:
    st.caption(
        "Movimientos que no encontraron su contrapartida el mismo día (pagos a terceros, ingresos externos, "
        "retiros, etc.). No son errores por sí mismos: revisa que ninguno debiera ser un traslado."
    )
    st.dataframe(L.tabla_pendientes(res).style.format(fmt_valor), hide_index=True)
