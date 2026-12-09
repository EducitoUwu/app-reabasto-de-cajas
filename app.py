"""Reabasto de cajas: versión web de las macros de la planilla.

Paso 1 (ImportarYFormatearTabla): sube Cola_de_trabajos.csv, filtra y limpia.
Paso 2 (ImprimirTareasPorUsuario): un botón que imprime una hoja de ruta por operario.
"""

import html
import io
import re
from datetime import date, datetime
from zoneinfo import ZoneInfo

import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo


OPERACION = "Reabast. de cajas"
ZONA = ZoneInfo("America/Santiago")
COL_ARTICULO = "Artículo\nDescripción\n"
COL_CANTIDAD = "Cantidad de recogida\nUM de recogida\n"
COL_SECUENCIA = "Secuencia de viaje de zona\nSecuencia de viaje de ubicación\n"
COLUMNAS = ["Usuario asignado", COL_ARTICULO, "Origen", "Destino", COL_CANTIDAD, COL_SECUENCIA]

_CONTROL = re.compile(r"[\x00-\x1f\x7f-\x9f]")


def clean(v) -> str:
    """Equivalente a Text.Clean(Text.Trim(_ ?? ""))."""
    return _CONTROL.sub("", str(v if v is not None else "").strip())


def after_lf(v: str) -> str:
    """Si hay salto de línea, toma lo que viene después del primero."""
    return v.split("\n", 1)[1] if "\n" in v else v


def hoy() -> date:
    """Fecha de Chile (el servidor de Streamlit Cloud corre en UTC)."""
    return datetime.now(ZONA).date()


# ---------------------------------------------------------------- Paso 1
def limpiar_csv(archivo) -> pd.DataFrame:
    df = pd.read_csv(archivo, dtype=str, keep_default_na=False, encoding="utf-8-sig")
    df.columns = [c.replace("\r\n", "\n") for c in df.columns]
    df = df.apply(lambda s: s.str.replace("\r\n", "\n"))

    faltantes = [c for c in ["Operación", *COLUMNAS] if c not in df.columns]
    if faltantes:
        legibles = ", ".join(repr(c.replace("\n", " / ").strip(" /")) for c in faltantes)
        raise ValueError(f"Al CSV le faltan estas columnas: {legibles}")

    df = df[df["Operación"].map(clean) == OPERACION][COLUMNAS].copy()

    partes = df[COL_ARTICULO].str.split("\n", expand=False)
    out = pd.DataFrame({
        "Usuario asignado": df["Usuario asignado"].map(
            lambda v: after_lf(v).strip() if "\n" in v else clean(v)),
        "Artículo": partes.map(lambda p: clean(p[0]) if len(p) > 0 else ""),
        "Descripción": partes.map(lambda p: clean(p[1]) if len(p) > 1 else ""),
        "Origen": df["Origen"].map(clean),
        "Destino": df["Destino"].map(clean),
        "Cantidad de recogida": df[COL_CANTIDAD].map(lambda v: v.strip().replace("\n", " ")),
        "Secuencia": df[COL_SECUENCIA].map(lambda v: clean(after_lf(v))),
    })
    out["Secuencia"] = pd.to_numeric(out["Secuencia"], errors="coerce").astype("Int64")
    return out.reset_index(drop=True)


def excel_tabla(df: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        df.to_excel(xw, sheet_name="Cola_de_trabajos", index=False)
        ws = xw.sheets["Cola_de_trabajos"]
        if len(df):
            ref = f"A1:{chr(64 + df.shape[1])}{len(df) + 1}"
            tabla = Table(displayName="Cola_de_trabajos", ref=ref)
            tabla.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
            ws.add_table(tabla)
        centro = Alignment(horizontal="center", vertical="center")
        for fila in ws.iter_rows():
            for celda in fila:
                celda.alignment = centro
        for i, col in enumerate(df.columns, start=1):
            largo = max([len(str(col))] + [len(str(v)) for v in df[col]])
            ws.column_dimensions[chr(64 + i)].width = min(largo + 3, 60)
    return buf.getvalue()


# ---------------------------------------------------------------- Paso 2
def tareas_por_usuario(df: pd.DataFrame) -> dict[str, pd.DataFrame]:
    """Agrupa por usuario (sin distinguir mayúsculas) y ordena por secuencia desc."""
    usuarios = df["Usuario asignado"].fillna("").str.strip()
    grupos: dict[str, pd.DataFrame] = {}
    for clave in dict.fromkeys(u for u in usuarios if u):  # orden de aparición
        if any(clave.lower() == g.lower() for g in grupos):
            continue
        sub = df[usuarios.str.lower() == clave.lower()]
        orden = sub["Secuencia"].fillna(0).astype(int)
        sub = sub.assign(_s=orden).sort_values("_s", ascending=False, kind="stable")
        grupos[clave] = sub.drop(columns="_s")
    return grupos


def boton_imprimir(grupos: dict[str, pd.DataFrame]) -> str:
    """Botón verde que abre el diálogo de impresión con una hoja por operario."""
    e = lambda v: html.escape("" if pd.isna(v) else str(v))  # noqa: E731
    fecha = hoy().strftime("%d/%m/%Y")
    hojas = []
    for usuario, tareas in grupos.items():
        filas = "".join(
            f"<tr><td>{e(t['Artículo'])}</td><td class='izq'>{e(t['Descripción'])}</td>"
            f"<td>{e(t['Origen'])}</td><td>{e(t['Destino'])}</td>"
            f"<td>{e(t['Cantidad de recogida'])}</td><td></td></tr>"
            for _, t in tareas.iterrows())
        hojas.append(f"""
        <section class="hoja">
          <h1>HOJA DE RUTA - REABASTECIMIENTO DE CAJAS</h1>
          <div class="sub"><span>OPERARIO: {e(usuario.upper())}</span><span>Fecha: {fecha}</span></div>
          <table>
            <colgroup><col style="width:12%"><col style="width:40%"><col style="width:12%">
                      <col style="width:12%"><col style="width:12%"><col style="width:12%"></colgroup>
            <thead><tr><th>Artículo</th><th>Descripción</th><th>Origen</th><th>Destino</th>
                       <th>Cantidad</th><th>Check / Obs.</th></tr></thead>
            <tbody>{filas}</tbody>
          </table>
        </section>""")
    n = len(grupos)
    return f"""
    <style>
      body {{ margin: 0; font-family: Inter, Arial, sans-serif; }}
      #imprimir {{
        width: 100%; height: 150px; border: none; border-radius: 18px; cursor: pointer;
        background: linear-gradient(135deg, #00a650 0%, #007a3d 100%); color: #fff;
        box-shadow: 0 8px 22px rgba(0,122,61,.35); border-bottom: 6px solid #111;
        display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 6px;
        transition: background .15s, transform .1s;
      }}
      #imprimir:hover {{ filter: brightness(1.08); }}
      #imprimir:active {{ transform: scale(.98); }}
      #imprimir .grande {{ font-size: 44px; font-weight: 800; letter-spacing: 2px; }}
      #imprimir .chico {{ font-size: 18px; opacity: .9; }}
      .hoja {{ display: none; }}
      @media print {{
        @page {{ size: letter landscape; margin: 0.4in 0.3in; }}
        #imprimir {{ display: none; }}
        .hoja {{ display: block; page-break-after: always; break-after: page; }}
        .hoja:last-child {{ page-break-after: auto; break-after: auto; }}
        h1 {{ font-size: 14pt; margin: 0 0 4px; }}
        .sub {{ display: flex; justify-content: space-between; font-weight: bold;
                font-size: 12pt; margin-bottom: 8px; }}
        table {{ width: 100%; border-collapse: collapse; table-layout: fixed; font-size: 9pt; }}
        th, td {{ border: 1px solid #000; height: 20px; padding: 2px 4px; text-align: center; }}
        th {{ background: #1f4e78; color: #fff; height: 22px;
              -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
        td.izq {{ text-align: left; }}
      }}
    </style>
    <button id="imprimir" onclick="window.print()">
      <span class="grande">🖨️ IMPRIMIR</span>
      <span class="chico">{n} operario{"s" if n != 1 else ""} · una hoja para cada uno</span>
    </button>
    {"".join(hojas)}
    """


# ---------------------------------------------------------------- Interfaz
ESTILO = """
<style>
  .block-container { padding-top: 2rem; max-width: 1200px; }
  header[data-testid="stHeader"] { background: transparent; }

  .banner {
    background: #111; color: #fff; border-radius: 18px; padding: 26px 32px;
    display: flex; align-items: center; gap: 22px; margin-bottom: 28px;
    border-bottom: 6px solid #00a650; box-shadow: 0 10px 30px rgba(0,0,0,.18);
  }
  .banner .icono {
    font-size: 46px; background: #00a650; border-radius: 16px;
    width: 78px; height: 78px; display: flex; align-items: center; justify-content: center;
  }
  .banner h1 { color: #fff; margin: 0; padding: 0; font-size: 2.1rem; font-weight: 800; }
  .banner p { color: #b9e8cc; margin: 2px 0 0; font-size: 1.05rem; }
  .banner .fecha {
    margin-left: auto; text-align: right; color: #fff; font-weight: 700; font-size: 1.05rem;
    background: rgba(255,255,255,.08); padding: 10px 16px; border-radius: 12px;
  }
  .banner .fecha small { display: block; color: #8fd9ae; font-weight: 500; font-size: .8rem; }

  .paso { display: flex; align-items: center; gap: 14px; margin: 8px 0 14px; }
  .paso .num {
    background: #00a650; color: #fff; font-weight: 800; font-size: 1.25rem;
    width: 42px; height: 42px; border-radius: 50%;
    display: flex; align-items: center; justify-content: center; flex-shrink: 0;
  }
  .paso h3 { margin: 0; padding: 0; color: #111; font-weight: 800; }
  .paso span { color: #555; font-size: .95rem; }

  div[data-testid="stFileUploaderDropzone"] {
    border: 2px dashed #00a650; background: #f2fbf6; border-radius: 14px;
  }
  div[data-testid="stMetric"] {
    background: #fff; border: 1px solid #e3efe8; border-left: 6px solid #00a650;
    border-radius: 14px; padding: 14px 18px; box-shadow: 0 2px 10px rgba(0,0,0,.04);
  }
  div[data-testid="stMetricValue"] { color: #111; font-weight: 800; }
  div[data-testid="stDownloadButton"] button {
    background: #111; color: #fff; border: none; border-radius: 10px; font-weight: 700;
    padding: .6rem 1.2rem;
  }
  div[data-testid="stDownloadButton"] button:hover { background: #00a650; color: #fff; }

  .pie { text-align: center; color: #888; font-size: .85rem; margin-top: 40px; }
</style>
"""


def titulo_paso(numero: int, titulo: str, ayuda: str) -> None:
    st.markdown(f'<div class="paso"><div class="num">{numero}</div>'
                f'<div><h3>{titulo}</h3><span>{ayuda}</span></div></div>',
                unsafe_allow_html=True)


st.set_page_config(page_title="Reabasto de cajas · CCU", page_icon="🚚", layout="wide")
st.markdown(ESTILO, unsafe_allow_html=True)
st.markdown(f"""
<div class="banner">
  <div class="icono">🚚</div>
  <div>
    <h1>Reabasto de cajas</h1>
    <p>Centro de distribución CCU · Hojas de ruta por operario</p>
  </div>
  <div class="fecha"><small>Hoy</small>{hoy():%d/%m/%Y}</div>
</div>
""", unsafe_allow_html=True)

with st.container(border=True):
    titulo_paso(1, "Importar cola de trabajos",
                "Sube el archivo Cola_de_trabajos.csv exportado del sistema.")
    archivo = st.file_uploader("Selecciona Cola_de_trabajos.csv", type="csv",
                               label_visibility="collapsed")

    if archivo is None:
        st.info("📂 Arrastra el CSV aquí o haz clic en **Browse files** para empezar.")
        st.stop()

    try:
        tabla = limpiar_csv(archivo)
    except Exception as e:  # noqa: BLE001 - mostrar cualquier problema del CSV al usuario
        st.error(f"No se pudo procesar el archivo: {e}")
        st.stop()

    grupos = tareas_por_usuario(tabla)

    c1, c2, c3 = st.columns(3)
    c1.metric("📦 Tareas de reabasto", len(tabla))
    c2.metric("👷 Operarios asignados", len(grupos))
    c3.metric("🏷️ Artículos distintos", tabla["Artículo"].nunique())

    st.dataframe(tabla, hide_index=True, width="stretch")
    st.download_button("⬇️ Descargar tabla en Excel", excel_tabla(tabla),
                       file_name="Cola_de_trabajos.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

with st.container(border=True):
    titulo_paso(2, "Imprimir hojas de ruta",
                "Una hoja por operario, ordenada por secuencia. Elige la impresora al tocar el botón.")
    if not grupos:
        st.warning("No hay tareas con 'Usuario asignado' para imprimir.")
    else:
        st.iframe(boton_imprimir(grupos), height=180)

st.markdown('<div class="pie">Reabasto de cajas · CCU</div>', unsafe_allow_html=True)
