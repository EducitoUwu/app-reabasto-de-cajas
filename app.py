"""Reabasto de cajas: versión web de las macros de la planilla.

Paso 1 (ImportarYFormatearTabla): sube Cola_de_trabajos.csv, filtra y limpia.
Paso 2 (ImprimirTareasPorUsuario): un botón que imprime una hoja de ruta por operario.
Paso 3 (GuardarCierreEnBaseDatos): marca completadas/canceladas y guarda el cierre.
KPIs (ActualizarKPIsCancelaciones): indicadores de cumplimiento y cancelación.
"""

import html
import io
import re
from datetime import date, datetime
from zoneinfo import ZoneInfo

import altair as alt
import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo

import cierres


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
VERDE = "#00a650"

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

  div[data-testid="stButton"] button[kind="primary"] {
    font-size: 1.2rem; font-weight: 800; padding: .9rem 2rem; border-radius: 12px;
    border-bottom: 4px solid #111;
  }
  button[data-baseweb="tab"] p { font-size: 1.1rem; font-weight: 700; }
  .resumen { display: flex; gap: 10px; margin: 10px 0 6px; }
  .resumen span { padding: 6px 14px; border-radius: 999px; font-weight: 700; font-size: .95rem; }
  .resumen .ok { background: #e6f6ed; color: #0b5a2c; border: 1px solid #b7e4c9; }
  .resumen .no { background: #111; color: #fff; }
  .pie { text-align: center; color: #888; font-size: .85rem; margin-top: 40px; }
</style>
"""


def titulo_paso(numero, titulo: str, ayuda: str) -> None:
    st.markdown(f'<div class="paso"><div class="num">{numero}</div>'
                f'<div><h3>{titulo}</h3><span>{ayuda}</span></div></div>',
                unsafe_allow_html=True)


def pct(v: float) -> str:
    return f"{v:.1%}".replace(".", ",")


def operacion_del_dia() -> None:
    with st.container(border=True):
        titulo_paso(1, "Importar cola de trabajos",
                    "Sube el archivo Cola_de_trabajos.csv exportado del sistema.")
        archivo = st.file_uploader("Selecciona Cola_de_trabajos.csv", type="csv",
                                   label_visibility="collapsed")
        if archivo is None:
            st.info("📂 Arrastra el CSV aquí o haz clic en **Browse files** para empezar.")
            return
        try:
            tabla = limpiar_csv(archivo)
        except Exception as e:  # noqa: BLE001 - mostrar cualquier problema del CSV al usuario
            st.error(f"No se pudo procesar el archivo: {e}")
            return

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

    with st.container(border=True):
        titulo_paso(3, "Cierre del día",
                    "Al terminar el turno, marca qué tareas se cancelaron y por qué. Luego guarda.")
        cierre_del_dia(tabla, f"{archivo.name}-{archivo.size}")


COMPLETADA, CANCELADA = "✅ Completada", "❌ Cancelada"
SIN_MOTIVO = "—"  # se muestra en vez de una celda vacía ("None")
ESTADO_UI = {COMPLETADA: "Completada", CANCELADA: "Cancelada"}


def filtrar(df: pd.DataFrame, buscar: str, operario: str, solo_cancel: bool) -> pd.Series:
    """Filas que coinciden con el buscador (artículo, origen o destino) y los filtros."""
    mascara = pd.Series(True, index=df.index)
    texto = buscar.strip().lower()
    if texto:
        mascara &= (df["Artículo"].str.lower().str.contains(texto, regex=False)
                    | df["Origen"].str.lower().str.contains(texto, regex=False)
                    | df["Destino"].str.lower().str.contains(texto, regex=False))
    if operario != "Todos":
        mascara &= df["Usuario asignado"] == operario
    if solo_cancel:
        mascara &= df["Estado Final"] == CANCELADA
    return mascara


def cierre_del_dia(tabla: pd.DataFrame, clave: str) -> None:
    if not len(tabla):
        st.info("No hay tareas para cerrar.")
        return
    if st.session_state.get("cierre_guardado") == clave:
        st.success(f"✅ Cierre del {hoy():%d/%m/%Y} guardado. Revisa los resultados en la pestaña "
                   "**📊 KPIs de cumplimiento**.")
        return

    # Copia completa con lo que se va marcando: así el buscador no borra cambios ya hechos.
    sk = f"cierre-{clave}"
    if sk not in st.session_state:
        st.session_state[sk] = (tabla.drop(columns="Secuencia")
                                .rename(columns={"Cantidad de recogida": "Cantidad"})
                                .assign(**{"Estado Final": COMPLETADA, "Motivo Cancelación": SIN_MOTIVO}))
    maestro: pd.DataFrame = st.session_state[sk]

    f1, f2, f3 = st.columns([2.2, 1.4, 0.9], vertical_alignment="bottom")
    buscar = f1.text_input("🔎 Buscar", placeholder="Artículo, origen o destino…",
                           key=f"buscar-{clave}")
    operario = f2.selectbox("👷 Operario", ["Todos", *sorted(maestro["Usuario asignado"].unique())],
                            key=f"operario-{clave}")
    solo_cancel = f3.toggle("Solo canceladas", key=f"solo-{clave}")

    vista = maestro[filtrar(maestro, buscar, operario, solo_cancel)]
    editor_key = f"editor-{clave}-{buscar}-{operario}-{solo_cancel}"

    def aplicar_cambios() -> None:
        for pos, valores in st.session_state[editor_key]["edited_rows"].items():
            fila = vista.index[int(pos)]
            for col, valor in valores.items():
                maestro.at[fila, col] = valor
            if maestro.at[fila, "Estado Final"] != CANCELADA or maestro.at[fila, "Motivo Cancelación"] is None:
                maestro.at[fila, "Motivo Cancelación"] = SIN_MOTIVO

    if vista.empty:
        st.info("Ninguna tarea coincide con la búsqueda.")
    else:
        orden = ["Estado Final", "Motivo Cancelación", "Artículo", "Descripción", "Origen",
                 "Destino", "Cantidad", "Usuario asignado"]
        st.data_editor(
            vista, key=editor_key, on_change=aplicar_cambios, hide_index=True, width="stretch",
            height=min(38 + 35 * len(vista), 560), column_order=orden,
            disabled=[c for c in vista.columns if c not in ("Estado Final", "Motivo Cancelación")],
            column_config={
                "Estado Final": st.column_config.SelectboxColumn(
                    "Estado ✏️", options=list(ESTADO_UI), required=True, width=145),
                "Motivo Cancelación": st.column_config.SelectboxColumn(
                    "Motivo de cancelación ✏️", options=[SIN_MOTIVO, *cierres.MOTIVOS], width=235,
                    help="Obligatorio si la tarea quedó Cancelada"),
                "Artículo": st.column_config.TextColumn("Artículo", width=95),
                "Descripción": st.column_config.TextColumn("Descripción", width=270),
                "Origen": st.column_config.TextColumn("Origen", width=100),
                "Destino": st.column_config.TextColumn("Destino", width=105),
                "Cantidad": st.column_config.TextColumn("Cant.", width=65),
                "Usuario asignado": st.column_config.TextColumn("Operario", width=160),
            })
        if len(vista) < len(maestro):
            st.caption(f"Mostrando {len(vista)} de {len(maestro)} tareas. Los cambios se guardan "
                       "aunque cambies la búsqueda.")

    editado = maestro.rename(columns={"Cantidad": "Cantidad de recogida"}).assign(
        **{"Estado Final": maestro["Estado Final"].map(ESTADO_UI),
           "Motivo Cancelación": maestro["Motivo Cancelación"].replace(SIN_MOTIVO, "")})
    n_cancel = int((editado["Estado Final"] == "Cancelada").sum())
    st.markdown(f'<div class="resumen"><span class="ok">✅ {len(editado) - n_cancel} completadas</span>'
                f'<span class="no">❌ {n_cancel} canceladas</span></div>', unsafe_allow_html=True)

    faltan = cierres.faltan_motivos(editado)
    if len(faltan):
        lista = "\n".join(f"- {r['Usuario asignado']} · {r['Artículo']} ({r['Destino']})"
                          for _, r in faltan.iterrows())
        st.error(f"Estas tareas están **Canceladas** pero no tienen motivo:\n{lista}")

    try:
        ya_hoy = int((cierres.leer_base()["Fecha"] == hoy().isoformat()).sum())
    except Exception as e:  # noqa: BLE001
        st.error(f"No se pudo conectar con la base de datos: {e}")
        return
    if ya_hoy:
        st.warning(f"⚠️ Ya hay {ya_hoy} tareas guardadas con fecha de hoy. Si guardas de nuevo "
                   "se sumarán (revisa que no sea el mismo cierre dos veces).")

    revisado = st.checkbox("Confirmo que ya revisé todas las hojas impresas")
    if st.button(f"💾  GUARDAR CIERRE · {len(editado)} tareas · {hoy():%d/%m/%Y}", type="primary",
                 disabled=not revisado or len(faltan) > 0):
        try:
            with st.spinner("Guardando…"):
                cierres.guardar(cierres.armar_registros(editado, hoy()))
        except Exception as e:  # noqa: BLE001
            st.error(f"No se pudo guardar: {e}")
            return
        st.session_state["cierre_guardado"] = clave
        st.rerun()


def grafico_motivos(motivos: pd.DataFrame) -> alt.Chart:
    base = alt.Chart(motivos).encode(
        y=alt.Y("Motivo Cancelación:N", sort="-x", title=None,
                axis=alt.Axis(labelLimit=260, labelFontSize=13, ticks=False, domain=False)),
        x=alt.X("Cantidad:Q", title=None, axis=alt.Axis(tickMinStep=1, grid=True,
                                                         gridColor="#eeeeee", domain=False)),
        tooltip=[alt.Tooltip("Motivo Cancelación:N", title="Motivo"),
                 alt.Tooltip("Cantidad:Q"),
                 alt.Tooltip("% del total cancelado:Q", format=".1%")],
    )
    barras = base.mark_bar(color=VERDE, cornerRadiusEnd=4, height={"band": 0.6})
    etiquetas = base.mark_text(align="left", dx=6, color="#111", fontSize=13,
                               fontWeight="bold").encode(text="Cantidad:Q")
    return (barras + etiquetas).properties(height=max(160, 52 * len(motivos)))


def grafico_tendencia(por_dia: pd.DataFrame) -> alt.Chart:
    datos = por_dia.assign(Fecha=pd.to_datetime(por_dia["Fecha"]))
    base = alt.Chart(datos).encode(
        x=alt.X("Fecha:T", title=None, axis=alt.Axis(format="%d/%m", grid=False, tickCount="day")),
        y=alt.Y("% cancelación:Q", title=None,
                axis=alt.Axis(format=".0%", gridColor="#eeeeee", domain=False)),
        tooltip=[alt.Tooltip("Fecha:T", format="%d/%m/%Y"),
                 alt.Tooltip("Tareas:Q"), alt.Tooltip("Canceladas:Q"),
                 alt.Tooltip("% cancelación:Q", format=".1%")],
    )
    linea = base.mark_line(color=VERDE, strokeWidth=2)
    puntos = base.mark_point(color=VERDE, filled=True, size=90, stroke="white", strokeWidth=2)
    return (linea + puntos).properties(height=260)


def pantalla_kpis() -> None:
    if not cierres.usa_google():
        st.warning("🧪 **Modo prueba:** la app no tiene configurado Google Sheets, así que los "
                   "cierres se guardan en un archivo local. En Streamlit Cloud ese archivo se "
                   "borra al reiniciar. Revisa el README para conectar Google Sheets.")
    else:
        texto, boton = st.columns([3, 1.4], vertical_alignment="center")
        texto.markdown("Los cierres se guardan en Google Sheets, en la pestaña **Base_Datos**.")
        boton.link_button("📄 Abrir base de datos", cierres.url_base(), type="primary",
                          width="stretch")
    try:
        bd = cierres.leer_base()
    except Exception as e:  # noqa: BLE001
        st.error(f"No se pudo leer la base de datos: {e}")
        return
    if bd.empty:
        st.info("Aún no hay cierres guardados. Haz el primero en **📋 Operación del día → paso 3**.")
        return

    fechas = pd.to_datetime(bd["Fecha"], errors="coerce").dt.date
    f1, f2, f3 = st.columns([1.2, 2, 0.6], vertical_alignment="bottom")
    rango = f1.date_input("Período", value=(fechas.min(), fechas.max()),
                          min_value=fechas.min(), max_value=fechas.max(), format="DD/MM/YYYY")
    operarios = f2.multiselect("Operarios", sorted(bd["Usuario asignado"].unique()),
                               placeholder="Todos los operarios")
    if f3.button("🔄 Actualizar", width="stretch"):
        cierres.leer_base.clear()
        st.rerun()

    desde, hasta = (rango if len(rango) == 2 else (rango[0], rango[0]))
    filtro = (fechas >= desde) & (fechas <= hasta)
    if operarios:
        filtro &= bd["Usuario asignado"].isin(operarios)
    datos = bd[filtro]
    if datos.empty:
        st.info("No hay registros para ese filtro.")
        return
    k = cierres.calcular_kpis(datos)

    c = st.columns(4)
    c[0].metric("📋 Tareas registradas", k["total"])
    c[1].metric("✅ Completadas", k["completadas"])
    c[2].metric("❌ Canceladas", k["canceladas"])
    c[3].metric("📉 % cancelación", pct(k["tasa"]))

    izq, der = st.columns(2)
    with izq.container(border=True):
        st.markdown("#### Ranking de motivos de cancelación")
        if k["canceladas"]:
            st.altair_chart(grafico_motivos(k["motivos"]), width="stretch")
        else:
            st.success("Sin tareas canceladas en este período. 🎉")
    with der.container(border=True):
        st.markdown("#### Ubicaciones de destino más canceladas")
        if k["canceladas"]:
            st.markdown(f"📍 Destino con más cancelaciones: **{k['destino_top']}**")
        if k["canceladas"]:
            st.dataframe(k["destinos"].head(10), hide_index=True, width="stretch",
                         column_config={"% del total cancelado": st.column_config.ProgressColumn(
                             format="percent", min_value=0, max_value=1)})
        else:
            st.success("Sin destinos cancelados en este período.")

    if len(k["por_dia"]) > 1:
        with st.container(border=True):
            st.markdown("#### % de cancelación por día")
            st.altair_chart(grafico_tendencia(k["por_dia"]), width="stretch")

    with st.container(border=True):
        st.markdown("#### Cumplimiento por operario")
        st.dataframe(k["por_operario"], hide_index=True, width="stretch",
                     column_config={"% cancelación": st.column_config.ProgressColumn(
                         format="percent", min_value=0, max_value=1)})

    with st.expander(f"🗂️ Ver registros ({len(datos)})"):
        vista = datos.assign(Fecha=pd.to_datetime(datos["Fecha"]).dt.strftime("%d/%m/%Y"))
        st.dataframe(vista, hide_index=True, width="stretch")
    st.download_button("⬇️ Descargar Base_Datos en Excel", cierres.excel_base(bd),
                       file_name=f"Base_Datos_{hoy():%Y-%m-%d}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


st.set_page_config(page_title="Reabasto de cajas · CCU", page_icon="🚚", layout="wide")
st.markdown(ESTILO, unsafe_allow_html=True)
st.markdown(f"""
<div class="banner">
  <div class="icono">🚚</div>
  <div>
    <h1>Reabasto de cajas</h1>
    <p>Centro de distribución CCU · Hojas de ruta y control de cumplimiento</p>
  </div>
  <div class="fecha"><small>Hoy</small>{hoy():%d/%m/%Y}</div>
</div>
""", unsafe_allow_html=True)

tab_operacion, tab_kpis = st.tabs(["📋 Operación del día", "📊 KPIs de cumplimiento"])
with tab_operacion:
    operacion_del_dia()
with tab_kpis:
    pantalla_kpis()

st.markdown('<div class="pie">Reabasto de cajas · CCU</div>', unsafe_allow_html=True)
