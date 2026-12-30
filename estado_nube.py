"""Los estados de lote que se guardan en Admin deben durar.
En Streamlit Cloud el disco se borra cada vez que la app se reinicia o se sube un cambio, por eso
el Excel Maestro/estado_lotes.xlsx se guarda TAMBIEN como archivo del release 'datos' de GitHub
(el mismo lugar donde esta la base) y la app lo vuelve a bajar al iniciar y cada 5 minutos.
Para subirlo hace falta el secret GITHUB_TOKEN (token de GitHub con permiso Contents: Read and write
sobre el repo PEDREGAL-PLATAFORMA)."""
import json
import os
import urllib.request

REPO = "omartel-crypto/PEDREGAL-PLATAFORMA"
NOMBRE = "estado_lotes.xlsx"
URL = f"https://github.com/{REPO}/releases/download/datos/{NOMBRE}"


def bajar(destino):
    """Trae el Excel de estados guardado en GitHub. Si no hay (o falla), se queda el del repositorio."""
    if os.name == "nt":
        return False
    try:
        with urllib.request.urlopen(URL, timeout=20) as r:
            datos = r.read()
        if len(datos) < 200:
            return False
        tmp = destino + ".nube"
        with open(tmp, "wb") as f:
            f.write(datos)
        os.replace(tmp, destino)
        return True
    except Exception:
        return False


def _api(url, metodo="GET", datos=None, tipo="application/json"):
    tok = os.environ.get("GITHUB_TOKEN", "")
    req = urllib.request.Request(url, data=datos, method=metodo, headers={
        "Authorization": f"Bearer {tok}", "Accept": "application/vnd.github+json", "Content-Type": tipo,
        "X-GitHub-Api-Version": "2022-11-28"})
    with urllib.request.urlopen(req, timeout=30) as r:
        txt = r.read()
    return json.loads(txt) if txt else {}


def subir(origen):
    """Sube el Excel de estados al release 'datos'. Devuelve (ok, mensaje)."""
    if not os.environ.get("GITHUB_TOKEN"):
        return False, "falta el secret GITHUB_TOKEN"
    import time
    with open(origen, "rb") as f:
        datos = f.read()
    err = ""
    for intento in range(3):              # a veces GitHub tarda en soltar el archivo anterior: se reintenta
        try:
            rel = _api(f"https://api.github.com/repos/{REPO}/releases/tags/datos")
            for a in rel.get("assets", []):
                if a.get("name") == NOMBRE:
                    _api(f"https://api.github.com/repos/{REPO}/releases/assets/{a['id']}", "DELETE")
            time.sleep(1 + intento)
            _api(f"https://uploads.github.com/repos/{REPO}/releases/{rel['id']}/assets?name={NOMBRE}", "POST", datos,
                 "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            rel = _api(f"https://api.github.com/repos/{REPO}/releases/tags/datos")   # se comprueba que quedo
            if any(a.get("name") == NOMBRE and a.get("size", 0) > 200 for a in rel.get("assets", [])):
                return True, "guardado en GitHub"
            err = "GitHub no confirmó el archivo"
        except Exception as e:
            err = str(e)[:160]
            if getattr(e, "code", None) in (401, 403, 404):   # token vencido o sin permiso: no sirve reintentar
                return False, f"GitHub rechazó el GITHUB_TOKEN ({e.code}): renueva el token en Secrets"
    return False, err
