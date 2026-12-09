# 🚚 Reabasto de cajas

Página en Streamlit que reemplaza los dos botones de la planilla `Planilla Reabasto cajas.xlsm`:

1. **Importar cola de trabajos**: sube `Cola_de_trabajos.csv`, deja solo las tareas de
   "Reabast. de cajas" y limpia las columnas (igual que la macro `ImportarYFormatearTabla`).
   Se puede bajar el resultado en Excel.
2. **Imprimir**: abre el cuadro de impresión con una hoja de ruta por operario, ordenada por
   secuencia de mayor a menor (igual que la macro `ImprimirTareasPorUsuario`).

## Usarla en tu computador

```fish
python3 -m venv .venv
./.venv/bin/pip install -r requirements.txt
./.venv/bin/streamlit run app.py
```

Se abre en http://localhost:8501.

## Publicarla en Streamlit Community Cloud

1. Sube este repositorio a GitHub (con `app.py`, `requirements.txt` y la carpeta `.streamlit/`).
2. Entra a https://share.streamlit.io con tu cuenta de GitHub.
3. **Create app** → elige el repositorio, la rama `main` y el archivo `app.py`.
4. En **Advanced settings** elige Python 3.12 o superior y presiona **Deploy**.

Cada vez que hagas `git push` a `main`, la app se actualiza sola.

> Los CSV que se suben no se guardan: se procesan en memoria y se descartan al cerrar la página.
