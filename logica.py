"""Lógica de conciliación de traslados entre cuentas (sin dependencia de Streamlit).

Flujo:
  1. leer_movimientos()  -> normaliza el Excel de movimientos
  2. leer_cuentas()      -> lee la relación de cuentas (cuenta bancaria -> cuenta contable)
  3. emparejar()         -> une cada salida (valor < 0) con su entrada (valor > 0) del mismo día
  4. consolidar()        -> una fila por traslado, lista para SAP
"""
from __future__ import annotations

import io
from dataclasses import dataclass
from itertools import permutations

import pandas as pd

# Conceptos que NO son traslados entre cuentas (intereses, impuestos, comisiones).
# Se comparan en mayúsculas y sin espacios sobrantes. Son editables desde la app.
CONCEPTOS_EXCLUIDOS_DEFECTO = [
    "RENDIMIENTOS",
    "ABONO INTERESES AHORROS",
    "IMPTO GOBIERNO 4X1000",
    "VALOR IVA",
    "COMIS TRASLADO EN SUCURSAL",
    "GMF",
]

COLUMNAS_REQUERIDAS = ["CUENTA", "FECHA", "CONCEPTO", "VALOR"]


# ───────────────────────── Lectura ─────────────────────────
def _norm_cuenta(x) -> str:
    """3100014938 / 3100014938.0 / ' 3100014938 ' -> '3100014938'."""
    if pd.isna(x):
        return ""
    s = str(x).strip()
    try:
        return str(int(float(s)))
    except ValueError:
        return s


def hojas_validas(archivo) -> list[str]:
    """Hojas del Excel que contienen las columnas requeridas."""
    xls = pd.ExcelFile(archivo)
    validas = []
    for h in xls.sheet_names:
        cols = [str(c).strip().upper() for c in xls.parse(h, nrows=0).columns]
        if all(c in cols for c in COLUMNAS_REQUERIDAS):
            validas.append(h)
    return validas


def leer_movimientos(archivo, hoja: str) -> tuple[pd.DataFrame, list[str]]:
    """Devuelve (movimientos normalizados, advertencias)."""
    df = pd.read_excel(archivo, sheet_name=hoja)
    df.columns = [str(c).strip().upper() for c in df.columns]
    faltan = [c for c in COLUMNAS_REQUERIDAS if c not in df.columns]
    if faltan:
        raise ValueError(f"Faltan columnas en la hoja '{hoja}': {', '.join(faltan)}")

    avisos: list[str] = []
    out = pd.DataFrame(
        {
            "fila_excel": df.index + 2,  # fila real en Excel (encabezado = fila 1)
            "cuenta": df["CUENTA"].map(_norm_cuenta),
            "subolsa": df["SUBOLSAS"].astype(str).str.strip() if "SUBOLSAS" in df else "",
            "fecha": pd.to_datetime(df["FECHA"], errors="coerce", dayfirst=True),
            "concepto": df["CONCEPTO"].astype(str).str.strip(),
            "valor": pd.to_numeric(df["VALOR"], errors="coerce"),
        }
    )
    malas = out[out.fecha.isna() | out.valor.isna() | (out.cuenta == "")]
    if len(malas):
        avisos.append(
            f"{len(malas)} fila(s) sin fecha, valor o cuenta válidos se ignoraron "
            f"(filas Excel: {', '.join(map(str, malas.fila_excel.head(10)))}"
            f"{'…' if len(malas) > 10 else ''})."
        )
        out = out.drop(malas.index)
    out["fecha"] = out["fecha"].dt.normalize()
    # Se trabaja en centavos enteros para evitar errores de redondeo con decimales
    out["centavos"] = (out["valor"] * 100).round().astype("int64")
    return out.reset_index(drop=True), avisos


def leer_cuentas(archivo) -> pd.DataFrame:
    """Lee la 'Relación de cuentas' (formato original del Excel de Credicorp).

    Busca la fila de encabezado ('CUENTA BANCARIA...') y toma las filas cuyo
    número de cuenta sea numérico. Columnas por posición respecto al encabezado:
    cuenta bancaria | nombre | cuenta contable | tipo | banco.
    """
    raw = pd.read_excel(archivo, header=None)
    col_cuenta = fila_enc = None
    for i, fila in raw.iterrows():
        for j, v in fila.items():
            if isinstance(v, str) and v.strip().upper().startswith("CUENTA BANCARIA"):
                fila_enc, col_cuenta = i, j
                break
        if fila_enc is not None:
            break
    if fila_enc is None:
        raise ValueError("No se encontró el encabezado 'CUENTA BANCARIA' en la relación de cuentas.")

    filas = []
    for _, r in raw.iloc[fila_enc + 1:].iterrows():
        cuenta = r.iloc[col_cuenta]
        if pd.isna(cuenta) or not str(cuenta).strip().replace(".0", "").isdigit():
            continue  # filas de sección ('Concesión:', 'Patrim Autonomo 1:') o vacías
        contable = r.iloc[col_cuenta + 2]
        filas.append(
            {
                "cuenta": _norm_cuenta(cuenta),
                "nombre_cuenta": str(r.iloc[col_cuenta + 1]).strip(),
                "cuenta_contable": "" if pd.isna(contable) else _norm_cuenta(contable),
                "tipo": r.iloc[col_cuenta + 3],
                "banco": r.iloc[col_cuenta + 4],
            }
        )
    cuentas = pd.DataFrame(filas)
    if cuentas.empty:
        raise ValueError("La relación de cuentas no contiene cuentas bancarias numéricas.")
    # 'N/A' u otros valores no numéricos => sin cuenta contable utilizable
    cuentas["cuenta_contable"] = cuentas["cuenta_contable"].where(
        cuentas["cuenta_contable"].str.isdigit(), ""
    )
    return cuentas


# ───────────────────────── Emparejamiento ─────────────────────────
def _emparejar_grupo(negs: list[int], pos: list[int], cuenta: dict[int, str]) -> list[tuple[int, int]]:
    """Emparejamiento máximo salida↔entrada sin permitir la misma cuenta (Kuhn)."""
    asignado: dict[int, int] = {}  # índice entrada -> índice salida

    def intentar(n: int, vistos: set[int]) -> bool:
        for p in pos:
            if cuenta[p] == cuenta[n] or p in vistos:
                continue
            vistos.add(p)
            if p not in asignado or intentar(asignado[p], vistos):
                asignado[p] = n
                return True
        return False

    for n in negs:
        intentar(n, set())
    return sorted((n, p) for p, n in asignado.items())


def _es_ambiguo(negs: list[int], pos: list[int], cuenta: dict[int, str], k: int) -> bool:
    """True si el mismo monto y fecha admite más de un cruce distinto de cuentas (salida, entrada).

    Si todas las salidas (o todas las entradas) son de la misma cuenta, el resultado es idéntico
    sin importar el orden y NO es ambiguo. Si las restricciones fuerzan un único cruce, tampoco.
    """
    if len(negs) == 1 and len(pos) == 1:
        return False
    if len(negs) > 7 or len(pos) > 7:
        return True  # grupo grande: no se enumera, se pide revisión
    pequeño, grande, invertido = (negs, pos, False) if len(negs) <= len(pos) else (pos, negs, True)
    if len(pequeño) != k:
        return True  # sobran movimientos de un lado: no se sabe cuál queda sin par
    soluciones = set()
    for perm in permutations(grande, len(pequeño)):
        if any(cuenta[a] == cuenta[b] for a, b in zip(pequeño, perm)):
            continue
        cruce = tuple(
            sorted((cuenta[b], cuenta[a]) if invertido else (cuenta[a], cuenta[b])
                   for a, b in zip(pequeño, perm))
        )
        soluciones.add(cruce)
        if len(soluciones) > 1:
            return True
    return False


@dataclass
class Resultado:
    pares: pd.DataFrame        # un registro por traslado (valor positivo), listo para SAP
    pendientes: pd.DataFrame   # movimientos de traslado sin contraparte
    excepciones: pd.DataFrame  # pares que no pueden ir a SAP (falta cuenta contable)
    excluidos: int             # movimientos descartados por concepto


def emparejar(mov: pd.DataFrame, conceptos_excluidos: list[str]) -> tuple[pd.DataFrame, pd.DataFrame, int]:
    excl = {c.strip().upper() for c in conceptos_excluidos}
    es_excl = mov["concepto"].str.upper().str.strip().isin(excl)
    cand = mov[~es_excl & (mov.centavos != 0)]
    cuenta = cand["cuenta"].to_dict()

    pares, usados = [], set()
    for _, g in cand.groupby(["fecha", cand.centavos.abs()], sort=True):
        negs = g.index[g.centavos < 0].tolist()
        pos = g.index[g.centavos > 0].tolist()
        if not negs or not pos:
            continue
        asignaciones = _emparejar_grupo(negs, pos, cuenta)
        ambiguo = _es_ambiguo(negs, pos, cuenta, len(asignaciones))
        for n, p in asignaciones:
            pares.append((n, p, ambiguo))
            usados.update((n, p))

    filas = []
    for n, p, amb in pares:
        s, e = mov.loc[n], mov.loc[p]
        filas.append(
            {
                "fecha": s.fecha,
                "cuenta_salida": s.cuenta,
                "cuenta_entrada": e.cuenta,
                "valor": abs(s.centavos) / 100,
                "concepto_salida": s.concepto,
                "concepto_entrada": e.concepto,
                "fila_excel_salida": s.fila_excel,
                "fila_excel_entrada": e.fila_excel,
                "revisar_ambiguo": amb,
            }
        )
    pares_df = pd.DataFrame(filas)
    pend = cand.drop(index=list(usados))
    return pares_df, pend, int(es_excl.sum())


def consolidar(mov: pd.DataFrame, cuentas: pd.DataFrame, conceptos_excluidos: list[str]) -> Resultado:
    pares, pend, n_excl = emparejar(mov, conceptos_excluidos)
    if pares.empty:
        return Resultado(pares, pend, pares, n_excl)

    mapa = cuentas.set_index("cuenta")

    def dato(cuenta: str, campo: str) -> str:
        return mapa.at[cuenta, campo] if cuenta in mapa.index else ""

    pares["contable_salida"] = pares.cuenta_salida.map(lambda c: dato(c, "cuenta_contable"))
    pares["contable_entrada"] = pares.cuenta_entrada.map(lambda c: dato(c, "cuenta_contable"))
    pares["nombre_salida"] = pares.cuenta_salida.map(lambda c: dato(c, "nombre_cuenta"))
    pares["nombre_entrada"] = pares.cuenta_entrada.map(lambda c: dato(c, "nombre_cuenta"))
    pares["referencia"] = "Tras " + pares.cuenta_salida.str[-4:] + " a " + pares.cuenta_entrada.str[-4:]

    def motivo(r) -> str:
        m = []
        for lado in ("salida", "entrada"):
            if r[f"cuenta_{lado}"] not in mapa.index:
                m.append(f"cuenta de {lado} {r[f'cuenta_{lado}']} no está en la relación de cuentas")
            elif not r[f"contable_{lado}"]:
                m.append(f"cuenta de {lado} {r[f'cuenta_{lado}']} sin cuenta contable")
        return "; ".join(m)

    pares["motivo_excepcion"] = pares.apply(motivo, axis=1)
    pares = pares.sort_values(["fecha", "cuenta_salida", "cuenta_entrada", "valor"]).reset_index(drop=True)
    exc = pares[pares.motivo_excepcion != ""].reset_index(drop=True)
    ok = pares[pares.motivo_excepcion == ""].reset_index(drop=True)
    ok["par"] = ok.index + 1  # N° de par: une la hoja SAP con la hoja Movimientos
    return Resultado(ok, pend, exc, n_excl)


def colisiones_ultimos4(cuentas: pd.DataFrame) -> list[str]:
    """Cuentas distintas que terminan en los mismos 4 dígitos (la referencia no las distinguiría)."""
    u4 = cuentas.assign(u4=cuentas.cuenta.str[-4:])
    dup = u4[u4.duplicated("u4", keep=False)]
    return [f"{k}: {', '.join(g.cuenta)}" for k, g in dup.groupby("u4")]


# ───────────────────────── Salida SAP ─────────────────────────
def tabla_sap(pares: pd.DataFrame, formato_fecha: str = "%d.%m.%Y") -> pd.DataFrame:
    """Una fila por traslado. Débito = cuenta que recibe; Crédito = cuenta que envía."""
    return pd.DataFrame(
        {
            "Fecha": pares.fecha.dt.strftime(formato_fecha),
            "Referencia": pares.referencia,
            "Cuenta contable débito (entrada)": pares.contable_entrada,
            "Cuenta contable crédito (salida)": pares.contable_salida,
            "Valor": pares.valor,
            "Cuenta bancaria salida": pares.cuenta_salida,
            "Cuenta bancaria entrada": pares.cuenta_entrada,
            "Nombre cuenta salida": pares.nombre_salida,
            "Nombre cuenta entrada": pares.nombre_entrada,
            "Revisar (monto repetido)": pares.revisar_ambiguo.map({True: "SÍ", False: ""}),
            "N° par": pares.par,
        }
    )


def tabla_movimientos(pares: pd.DataFrame, formato_fecha: str = "%d.%m.%Y") -> pd.DataFrame:
    """Todos los movimientos que forman los pares (salida y entrada), con su cuenta contable.

    Cada par genera 2 filas (la salida con valor negativo y la entrada con valor positivo),
    por lo que esta hoja tiene el doble de filas que la hoja SAP.
    """
    if pares.empty:
        return pd.DataFrame()
    comunes = {"N° par": pares.par, "Fecha": pares.fecha.dt.strftime(formato_fecha), "Referencia": pares.referencia}
    salida = pd.DataFrame(
        {**comunes, "Tipo": "Salida", "Cuenta bancaria": pares.cuenta_salida,
         "Cuenta contable": pares.contable_salida, "Nombre cuenta": pares.nombre_salida,
         "Concepto": pares.concepto_salida, "Valor": -pares.valor, "Fila Excel": pares.fila_excel_salida}
    )
    entrada = pd.DataFrame(
        {**comunes, "Tipo": "Entrada", "Cuenta bancaria": pares.cuenta_entrada,
         "Cuenta contable": pares.contable_entrada, "Nombre cuenta": pares.nombre_entrada,
         "Concepto": pares.concepto_entrada, "Valor": pares.valor, "Fila Excel": pares.fila_excel_entrada}
    )
    return pd.concat([salida, entrada]).sort_values(["N° par", "Tipo"], ascending=[True, False]).reset_index(drop=True)


def tabla_excepciones(res: Resultado) -> pd.DataFrame:
    if res.excepciones.empty:
        return pd.DataFrame(columns=["Fecha", "Cuenta salida", "Cuenta entrada", "Valor", "Motivo"])
    e = res.excepciones
    return pd.DataFrame(
        {
            "Fecha": e.fecha.dt.strftime("%d.%m.%Y"),
            "Cuenta salida": e.cuenta_salida,
            "Cuenta entrada": e.cuenta_entrada,
            "Valor": e.valor,
            "Motivo": e.motivo_excepcion,
        }
    )


def tabla_pendientes(res: Resultado) -> pd.DataFrame:
    p = res.pendientes
    if p.empty:
        return pd.DataFrame(columns=["Fila Excel", "Fecha", "Cuenta", "Subolsa", "Concepto", "Valor"])
    return pd.DataFrame(
        {
            "Fila Excel": p.fila_excel,
            "Fecha": p.fecha.dt.strftime("%d.%m.%Y"),
            "Cuenta": p.cuenta,
            "Subolsa": p.subolsa,
            "Concepto": p.concepto,
            "Valor": p.valor,
        }
    )


def a_excel(res: Resultado, formato_fecha: str = "%d.%m.%Y") -> bytes:
    """Excel de salida: 'SAP' (resumen para el script, 1 fila por traslado), 'Movimientos'
    (todas las filas del banco que forman los pares) y 'Pendientes' (sin cruzar).
    'Excepciones' solo se agrega si hay traslados que no pueden ir a SAP."""
    hojas = {
        "SAP": tabla_sap(res.pares, formato_fecha),
        "Movimientos": tabla_movimientos(res.pares, formato_fecha),
        "Pendientes": tabla_pendientes(res),
    }
    if len(res.excepciones):
        hojas["Excepciones"] = tabla_excepciones(res)
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        for nombre, df in hojas.items():
            df.to_excel(w, sheet_name=nombre, index=False)
        for ws in w.book.worksheets:
            ws.freeze_panes = "A2"
            for col in ws.columns:
                ancho = max(len(str(c.value)) if c.value is not None else 0 for c in col)
                ws.column_dimensions[col[0].column_letter].width = min(max(ancho + 2, 10), 48)
            for celda in ws[1]:
                if celda.value == "Valor":
                    for c in ws[celda.column_letter][1:]:
                        c.number_format = "#,##0.00"
    return buf.getvalue()
