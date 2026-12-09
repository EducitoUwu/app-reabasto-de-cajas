# 🚚 Reabasto de cajas

Página en Streamlit que reemplaza los dos botones de la planilla `Planilla Reabasto cajas.xlsm`:

1. **Importar cola de trabajos**: sube `Cola_de_trabajos.csv`, deja solo las tareas de
   "Reabast. de cajas" y limpia las columnas (igual que la macro `ImportarYFormatearTabla`).
   Se puede bajar el resultado en Excel.
2. **Imprimir**: abre el cuadro de impresión con una hoja de ruta por operario, ordenada por
   secuencia de mayor a menor (igual que la macro `ImprimirTareasPorUsuario`).
3. **Cierre del día**: se marca cada tarea como Completada o Cancelada (con motivo) y se guarda
   en la hoja `Base_Datos` de Google Sheets (macro `GuardarCierreEnBaseDatos`).

La pestaña **KPIs de cumplimiento** muestra total de tareas, completadas, canceladas,
% de cancelación, destino con más cancelaciones, ranking de motivos y de destinos,
tendencia diaria y cumplimiento por operario (macro `ActualizarKPIsCancelaciones`).

## Usarla en tu computador

```fish
python3 -m venv .venv
./.venv/bin/pip install -r requirements.txt
./.venv/bin/streamlit run app.py
```

Se abre en http://localhost:8501.

## Conectar Google Sheets (para guardar los cierres)

Sin esta configuración la app funciona en **modo prueba** y guarda en `datos/cierres.csv`,
que en Streamlit Cloud se borra al reiniciar.

1. Crea una hoja de cálculo en Google Drive (ej. "Reabasto - Base de datos") y copia su URL.
2. Entra a https://console.cloud.google.com, crea un proyecto y activa **Google Sheets API**
   (APIs y servicios → Biblioteca).
3. En **IAM y administración → Cuentas de servicio**, crea una cuenta de servicio.
   En su pestaña **Claves** → Agregar clave → JSON. Se descarga un archivo `.json`.
4. Abre la hoja de cálculo → **Compartir** → pega el `client_email` de la cuenta de servicio
   con permiso de **Editor**.
5. Copia `.streamlit/secrets.toml.example` como `.streamlit/secrets.toml` y llénalo con la URL
   y los datos del `.json`. En Streamlit Cloud pega lo mismo en **Settings → Secrets**.

La app crea sola la pestaña `Base_Datos` con sus encabezados la primera vez que guarda.

## Publicarla en Streamlit Community Cloud

1. Sube este repositorio a GitHub (con `app.py`, `requirements.txt` y la carpeta `.streamlit/`).
2. Entra a https://share.streamlit.io con tu cuenta de GitHub.
3. **Create app** → elige el repositorio, la rama `main` y el archivo `app.py`.
4. En **Advanced settings** elige Python 3.12 o superior y presiona **Deploy**.

Cada vez que hagas `git push` a `main`, la app se actualiza sola.

> Los CSV que se suben no se guardan: se procesan en memoria y se descartan al cerrar la página.
