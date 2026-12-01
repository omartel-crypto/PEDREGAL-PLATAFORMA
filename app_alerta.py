"""App aparte: ALERTA COSECHA DESVIACION (cosecha optimizado), como la hoja ALERTA del Excel Cosecha - 2026.
Usa la misma base y la misma conexion que la plataforma (app.py).
En Streamlit Cloud: Create app -> este mismo repo -> Main file path: app_alerta.py"""
import os
import runpy

os.environ["PEDREGAL_SOLO"] = "alerta"
runpy.run_path(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), run_name="__main__")
