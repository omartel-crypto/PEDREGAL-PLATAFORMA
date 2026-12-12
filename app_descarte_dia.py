"""App aparte: DESCARTE POR DIA (bayas y racimos por fecha · lote · evaluador, con N° de muestras).
Usa la misma base y la misma conexion que la plataforma (app.py).
En Streamlit Cloud: Create app -> este mismo repo -> Main file path: app_descarte_dia.py"""
import os
import runpy

os.environ["PEDREGAL_SOLO"] = "descarte_dia"
runpy.run_path(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), run_name="__main__")
