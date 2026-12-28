"""Lotes del maestro (campana vigente) que NO tienen poligono en el mapa (KML), ej. LOS BRUJOS.L82.
Se agregan como cuarteles 'sin mapa' (geometry None): asi la plataforma reconoce sus muestras y cajas,
salen en listas y buscador, pero no se dibujan en el satelite."""
import functools
import os
import re

MAESTRO = os.path.join("Maestro", "maestro.xlsx")
# solo estos lotes se agregan sin poligono (Oscar 28/12); el resto se revisa luego con el mapa
SOLO = {"LOS BRUJOS.L82", "LOS BRUJOS.L81", "LOS BRUJOS.L79"}


@functools.lru_cache(maxsize=4)
def _extras(firma):
    import pandas as pd
    try:
        v = pd.read_excel(MAESTRO, sheet_name="Compilado V2")
    except Exception:
        return []
    v = v.dropna(subset=["Área de Manejo", "Campaña"])
    v = v[v["Campaña"].astype(str) == sorted(v["Campaña"].astype(str).unique())[-1]]
    out = []
    for cid in v["Área de Manejo"].astype(str).str.strip().unique():
        m = re.match(r"^(.+)\.L(\d+)\.(\w+)$", cid)
        if not m:
            continue
        fundo, num, cu = m.group(1), m.group(2), m.group(3)
        out.append({"cuartel_id": cid, "lote_id": f"{fundo}.L{num}", "fundo": fundo, "lote": f"L{num}",
                    "cuartel": cu, "variedad": "", "area_ha": 0.0, "sin_mapa": True})
    return out


def agregar_sin_mapa(geo):
    """Agrega al geo (en memoria) los cuarteles de lotes que el mapa no tiene. Devuelve el mismo geo."""
    firma = os.path.getmtime(MAESTRO) if os.path.exists(MAESTRO) else 0
    lotes_mapa = {f["properties"]["lote_id"] for f in geo["features"]}
    nuevos = [p for p in _extras(firma) if p["lote_id"] not in lotes_mapa and p["lote_id"] in SOLO]
    geo["features"] = [f for f in geo["features"] if not f["properties"].get("sin_mapa")] + \
        [{"type": "Feature", "properties": dict(p), "geometry": None} for p in nuevos]
    return geo
