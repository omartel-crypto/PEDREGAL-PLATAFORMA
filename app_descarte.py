"""App aparte: solo Descarte de bayas y racimos (metodo nuevo y tradicional).
Usa la misma base y la misma conexion que la plataforma (app.py); solo muestra la pagina de descarte.
En Streamlit Cloud: Create app -> este mismo repo -> Main file path: app_descarte.py"""
import os
import runpy

os.environ["PEDREGAL_SOLO"] = "descarte"
runpy.run_path(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), run_name="__main__")
