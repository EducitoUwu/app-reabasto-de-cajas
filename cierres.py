"""Cierre del día y KPIs (macros GuardarCierreEnBaseDatos y ActualizarKPIsCancelaciones).

Los cierres se guardan en una hoja "Base_Datos" de Google Sheets. Si la app no tiene
configurados los secrets de Google, usa un CSV local (solo sirve para probar en el PC:
en Streamlit Cloud ese archivo se borra cuando la app se reinicia).
"""

from pathlib import Path

import pandas as pd
import streamlit as st

HOJA = "Base_Datos"
COLUMNAS_BD = ["Fecha", "Usuario asignado", "Artículo", "Descripción", "Origen", "Destino",
               "Cantidad", "Estado Final", "Motivo Cancelación"]
ESTADOS = ["Completada", "Cancelada"]
MOTIVOS = ["Problemas en stock de origen", "Ubicación llena",
           "Cantidad a reponer incorrecta", "Tarea repetida"]
ARCHIVO_LOCAL = Path(__file__).parent / "datos" / "cierres.csv"


# ---------------------------------------------------------------- Almacenamiento
def usa_google() -> bool:
    try:
        return "gcp_service_account" in st.secrets and "gsheets" in st.secrets
    except Exception:  # noqa: BLE001 - sin secrets.toml
        return False


@st.cache_resource(show_spinner=False)
def _hoja_google():
    import gspread

    cliente = gspread.service_account_from_dict(dict(st.secrets["gcp_service_account"]))
    libro = cliente.open_by_url(st.secrets["gsheets"]["url"])
    try:
        hoja = libro.worksheet(HOJA)
    except gspread.WorksheetNotFound:
        hoja = libro.add_worksheet(HOJA, rows=1000, cols=len(COLUMNAS_BD))
    if not hoja.row_values(1):
        hoja.append_row(COLUMNAS_BD, value_input_option="RAW")
    return hoja


def url_base() -> str | None:
    """Enlace a la pestaña Base_Datos de la hoja de Google (None si no hay Google configurado)."""
    if not usa_google():
        return None
    try:
        return _hoja_google().url  # incluye #gid=… de la pestaña Base_Datos
    except Exception:  # noqa: BLE001 - si falla la conexión, al menos abrir el documento
        return st.secrets["gsheets"]["url"]


@st.cache_data(ttl=60, show_spinner="Leyendo base de datos…")
def leer_base() -> pd.DataFrame:
    """Todos los cierres guardados, como texto (Fecha en formato AAAA-MM-DD)."""
    if usa_google():
        valores = _hoja_google().get_all_values()
        filas = valores[1:] if valores else []
        df = pd.DataFrame([f + [""] * (len(COLUMNAS_BD) - len(f)) for f in filas],
                          columns=COLUMNAS_BD) if filas else pd.DataFrame(columns=COLUMNAS_BD)
    elif ARCHIVO_LOCAL.exists():
        df = pd.read_csv(ARCHIVO_LOCAL, dtype=str, keep_default_na=False)
    else:
        df = pd.DataFrame(columns=COLUMNAS_BD)
    return df[COLUMNAS_BD]


def guardar(registros: pd.DataFrame) -> None:
    registros = registros[COLUMNAS_BD].astype(str)
    if usa_google():
        # RAW: guarda el texto tal cual (no pierde ceros a la izquierda ni cambia fechas).
        _hoja_google().append_rows(registros.values.tolist(), value_input_option="RAW")
    else:
        ARCHIVO_LOCAL.parent.mkdir(exist_ok=True)
        registros.to_csv(ARCHIVO_LOCAL, mode="a", index=False, header=not ARCHIVO_LOCAL.exists())
    leer_base.clear()


# ---------------------------------------------------------------- Cierre del día
def armar_registros(editado: pd.DataFrame, fecha) -> pd.DataFrame:
    cancelada = editado["Estado Final"] == "Cancelada"
    return pd.DataFrame({
        "Fecha": fecha.isoformat(),
        "Usuario asignado": editado["Usuario asignado"],
        "Artículo": editado["Artículo"],
        "Descripción": editado["Descripción"],
        "Origen": editado["Origen"],
        "Destino": editado["Destino"],
        "Cantidad": editado["Cantidad de recogida"],
        "Estado Final": editado["Estado Final"].fillna("Completada"),
        "Motivo Cancelación": editado["Motivo Cancelación"].where(cancelada, "-").fillna(""),
    })


def faltan_motivos(editado: pd.DataFrame) -> pd.DataFrame:
    motivo = editado["Motivo Cancelación"].fillna("").astype(str).str.strip()
    return editado[(editado["Estado Final"] == "Cancelada") & (motivo == "")]


# ---------------------------------------------------------------- KPIs
def calcular_kpis(bd: pd.DataFrame) -> dict:
    estado = bd["Estado Final"].str.strip().str.lower()
    canceladas = bd[estado == "cancelada"]
    total = len(bd)
    n_cancel = len(canceladas)

    def ranking(col: str, vacio: str) -> pd.DataFrame:
        serie = canceladas[col].str.strip().replace({"": vacio, "-": vacio})
        r = serie.value_counts().rename_axis(col).reset_index(name="Cantidad")
        r["% del total cancelado"] = r["Cantidad"] / n_cancel if n_cancel else 0
        return r

    destinos = ranking("Destino", "Sin destino")
    por_dia = (bd.assign(cancelada=estado == "cancelada")
                 .groupby("Fecha").agg(Tareas=("cancelada", "size"), Canceladas=("cancelada", "sum"))
                 .reset_index())
    por_dia["% cancelación"] = por_dia["Canceladas"] / por_dia["Tareas"]

    por_operario = (bd.assign(cancelada=estado == "cancelada")
                      .groupby("Usuario asignado")
                      .agg(Tareas=("cancelada", "size"), Canceladas=("cancelada", "sum"))
                      .reset_index())
    por_operario["Completadas"] = por_operario["Tareas"] - por_operario["Canceladas"]
    por_operario["% cancelación"] = por_operario["Canceladas"] / por_operario["Tareas"]
    por_operario = por_operario.sort_values(["% cancelación", "Tareas"], ascending=[False, False])

    return {
        "total": total,
        "completadas": total - n_cancel,
        "canceladas": n_cancel,
        "tasa": n_cancel / total if total else 0.0,
        "destino_top": (f"{destinos.iloc[0]['Destino']} ({destinos.iloc[0]['Cantidad']} cancel.)"
                        if len(destinos) else "N/A"),
        "motivos": ranking("Motivo Cancelación", "Sin especificar"),
        "destinos": destinos,
        "por_dia": por_dia,
        "por_operario": por_operario[["Usuario asignado", "Tareas", "Completadas",
                                      "Canceladas", "% cancelación"]],
    }


def excel_base(bd: pd.DataFrame) -> bytes:
    import io

    buf = io.BytesIO()
    salida = bd.copy()
    salida["Fecha"] = pd.to_datetime(salida["Fecha"], errors="coerce").dt.strftime("%d/%m/%Y")
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        salida.to_excel(xw, sheet_name=HOJA, index=False)
        ws = xw.sheets[HOJA]
        for i, col in enumerate(salida.columns, start=1):
            largo = max([len(str(col))] + [len(str(v)) for v in salida[col]])
            ws.column_dimensions[chr(64 + i)].width = min(largo + 3, 50)
    return buf.getvalue()
