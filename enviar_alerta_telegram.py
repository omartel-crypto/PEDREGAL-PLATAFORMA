"""Envia la ALERTA COSECHA DESVIACION (limpieza) a un grupo de Telegram, una imagen por lote del dia.
Corre en GitHub Actions (.github/workflows/alerta_telegram.yml) a horas fijas; no usa Streamlit ni la app.

Necesita (en GitHub > Settings > Secrets and variables > Actions):
    TELEGRAM_TOKEN    clave del bot (la da @BotFather)
    TELEGRAM_CHAT_ID  numero del grupo (sale con:  python enviar_alerta_telegram.py --buscar-grupo)
y la base datos/pedregal.duckdb ya actualizada (el workflow baja solo la limpieza de los ultimos 2 dias).

Uso:
    python enviar_alerta_telegram.py                  -> envia la alerta del ultimo dia con muestras
    python enviar_alerta_telegram.py --prueba         -> genera las imagenes en alertas_png/ sin enviar
    python enviar_alerta_telegram.py --buscar-grupo   -> muestra los grupos donde esta el bot y su numero
"""
import json
import os
import sys
import types
import urllib.parse
import urllib.request

# ---------------------------------------------------------------- streamlit "de mentira": las vistas se importan
# sin abrir la app (solo se usan sus funciones de calculo y la plantilla HTML de la alerta)
_st = types.ModuleType("streamlit")
_st.cache_data = lambda *a, **k: (a[0] if a and callable(a[0]) else (lambda f: f))
_st.cache_resource = _st.cache_data
_st.fragment = _st.cache_data
_st.__getattr__ = lambda name: (lambda *a, **k: None)
_comp = types.ModuleType("streamlit.components")
_v1 = types.ModuleType("streamlit.components.v1")
_v1.html = lambda *a, **k: None
_comp.v1 = _v1
_st.components = _comp
sys.modules.update({"streamlit": _st, "streamlit.components": _comp, "streamlit.components.v1": _v1})


AQUI = os.path.dirname(os.path.abspath(__file__))
os.chdir(AQUI)
DB = os.path.join("datos", "pedregal.duckdb")
API = "https://api.telegram.org/bot{token}/{metodo}"
LIM_ROJO = 10.0


def _api(metodo, datos=None, archivo=None, intentos=4):
    """Llama a Telegram. archivo = (campo, nombre, bytes, tipo). Reintenta si la conexion se corta."""
    import time
    import requests
    token = os.environ.get("TELEGRAM_TOKEN", "").strip()
    if not token:
        sys.exit("!! Falta el secret TELEGRAM_TOKEN en GitHub (Settings > Secrets and variables > Actions)")
    url = API.format(token=token, metodo=metodo)
    ultimo = None
    for k in range(intentos):
        try:
            files = None
            if archivo is not None:
                campo, nombre, contenido, tipo = archivo
                files = {campo: (nombre, contenido, tipo)}
            r = requests.post(url, data=datos or {}, files=files, timeout=90)
            j = r.json()
            if j.get("ok") or r.status_code < 500:
                return j                                  # ok, o un error de Telegram que no se arregla reintentando
            ultimo = j
        except Exception as e:                            # conexion cortada, tiempo agotado...
            ultimo = {"ok": False, "description": str(e)}
        time.sleep(3 * (k + 1))
    return ultimo


def buscar_grupo():
    """Lista los grupos donde escribieron hace poco (para sacar el TELEGRAM_CHAT_ID)."""
    yo = _api("getMe").get("result", {})
    print(f"Bot: @{yo.get('username')} (lee mensajes de grupos: {'si' if yo.get('can_read_all_group_messages') else 'solo comandos'})")
    r = _api("getUpdates", {"allowed_updates": json.dumps(["message", "my_chat_member", "chat_member", "channel_post"])})
    res = r.get("result", [])
    print(f"Mensajes recibidos por el bot: {len(res)}")
    vistos = {}
    for u in res:
        for k in ("message", "my_chat_member", "chat_member", "channel_post", "edited_message"):
            ch = (u.get(k) or {}).get("chat") or {}
            if ch:
                print(f"  - {k}: {ch.get('type')} '{ch.get('title') or ch.get('first_name', '')}' id={ch.get('id')}")
            if ch.get("type") in ("group", "supergroup", "channel"):
                vistos[ch["id"]] = ch.get("title", "")
    if not vistos:
        print(f"No encontre grupos. En el grupo escribe:  /hola@{yo.get('username')}  y vuelve a correrlo.")
    for i, t in vistos.items():
        print(f"GRUPO: {t}  ->  TELEGRAM_CHAT_ID = {i}")


def contexto():
    """Lo mismo que arma app.py para las vistas: cuarteles del mapa, variedad y como reconocer el lote."""
    import duckdb
    import pandas as pd
    import vista_cosecha as vc
    from union_mapa import UnionMapa
    with open("cuarteles_pedregal.geojson", encoding="utf-8") as f:
        geo = json.load(f)
    import geo_extra
    geo = geo_extra.agregar_sin_mapa(geo)
    props = pd.DataFrame([f["properties"] for f in geo["features"]])
    props["variedad"] = props["variedad"].fillna("")
    with duckdb.connect(DB, read_only=True) as c:
        try:
            mae = c.execute("SELECT cuartel_id, variedad_cod FROM maestro_cuartel").df()
            props["variedad"] = props["cuartel_id"].map(dict(zip(mae["cuartel_id"], mae["variedad_cod"]))).fillna(props["variedad"])
        except duckdb.Error:
            pass
    un = UnionMapa(geo["features"])

    def mapeo(tabla, col, version=None):
        with duckdb.connect(DB, read_only=True) as c:
            vals = c.execute(f'SELECT "{col}" AS v, count(*) AS n FROM "{tabla}" GROUP BY 1').df()
        res = vals["v"].map(un.resolver)
        vals["lote_id"] = [r[0] for r in res]
        vals["cuartel_id"] = [r[1] for r in res]
        vals["v"] = vals["v"].astype(str)
        return vals

    vc._CTX.update(props=props, mapeo=mapeo, MAE=pd.DataFrame(), VARIEDAD_NOMBRE={}, VARIEDAD_COLOR={})
    vc.DB = DB
    return vc


def imagenes(dia=None):
    """[(lote, texto, html)] una alerta CONSOLIDADA por lote del dia (todas las # alerta juntas)."""
    vc = contexto()
    import alerta
    import pandas as pd
    d0 = vc.tabla("limpieza")
    if d0.empty:
        return None, []
    dias = sorted(d0["_fecha"].dropna().dt.date.unique())
    dia = dia or dias[-1]
    d = alerta.preparar(d0[d0["_fecha"].dt.date == dia])
    d = d[d["_ok"]]
    n = os.environ.get("ALERTA", "").strip()            # 1 = 1ra alerta (9 am), 2 = 2da alerta (12 pm); vacio = todas
    if n:
        d = d[d["_alerta"] == int(n)]
    out = []
    for lote, g in d.groupby("_lote"):
        r = alerta.resumen(g)
        n_al = sorted(int(x) for x in g["_alerta"].unique())
        titulo = (f"{n_al[0]}° ALERTA COSECHA DESVIACIÓN" if len(n_al) == 1 else "CONSOLIDADO ALERTA COSECHA DESVIACIÓN") + f" - LOTE {lote}"
        signo = "🔴" if r["param"] >= LIM_ROJO else "🟠"
        texto = (f"{signo} <b>{titulo}</b>\n📅 {dia:%d/%m/%Y} · {g['_asis'].nunique()} asistente(s) · {r['n']} muestras\n"
                 f"% Parámetros de calidad: <b>{r['param']:.1f}%</b> (condición {r['cond']:.1f}% · calidad {r['cal']:.1f}% · plagas {r['plagas']:.1f}%)")
        out.append((lote, texto, alerta.html_alerta(g, titulo, True)))
    return dia, out


H2C = "https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js"
_h2c = {}


def _html2canvas():
    """La libreria que saca la imagen (la misma del boton 'Imagen HD'); se baja una vez y va dentro de la pagina."""
    if "js" not in _h2c:
        local = os.environ.get("H2C_FILE")
        if local:
            with open(local, encoding="utf-8") as f:
                _h2c["js"] = f.read()
        else:
            with urllib.request.urlopen(H2C, timeout=60) as r:
                _h2c["js"] = r.read().decode("utf-8")
    return _h2c["js"]


def a_imagen(html_txt, pw_page, ancho=2560):
    """Abre la tabla en un navegador sin pantalla y saca la imagen (como el boton 'Imagen HD', con letras grandes).
    2560 px de ancho: es el tamano en que Telegram muestra las fotos (asi no la vuelve a achicar)."""
    html_txt = html_txt.replace(f'<script src="{H2C}"></script>', "<script>" + _html2canvas() + "</script>")
    pw_page.set_content(html_txt, wait_until="load")
    pw_page.wait_for_function("window.html2canvas !== undefined", timeout=30000)
    data = pw_page.evaluate("""async(ancho)=>{const e=document.getElementById('hoja');e.style.overflow='visible';
      e.classList.add('exp');const W=e.scrollWidth+40;
      const c=await html2canvas(e,{scale:Math.max(1,Math.min(3,ancho/W)),backgroundColor:'#ffffff',logging:false,windowWidth:W});
      return c.toDataURL('image/jpeg',0.93)}""", ancho)
    import base64
    return base64.b64decode(data.split(",", 1)[1])


def main():
    if "--buscar-grupo" in sys.argv:
        return buscar_grupo()
    prueba = "--prueba" in sys.argv
    import pandas as pd
    dia, lista = imagenes()
    if not lista:
        print("Sin muestras de limpieza: no se envia nada.")
        return
    hoy = pd.Timestamp.now(tz="America/Lima").date()
    if dia != hoy and not prueba and os.environ.get("SOLO_HOY", "1") == "1":
        print(f"El ultimo dia con muestras es {dia}, no hoy ({hoy}): no se envia nada.")
        return
    from playwright.sync_api import sync_playwright
    os.makedirs("alertas_png", exist_ok=True)
    chat = os.environ.get("TELEGRAM_CHAT_ID", "").strip()
    with sync_playwright() as p:
        b = p.chromium.launch()
        page = b.new_page(viewport={"width": 1800, "height": 1000})
        fallas = 0
        for lote, texto, html_txt in lista:
            img = a_imagen(html_txt, page)
            ruta = os.path.join("alertas_png", f"alerta_lote_{lote}_{dia:%d%m}.jpg")
            with open(ruta, "wb") as f:
                f.write(img)
            print(f"Lote {lote}: imagen lista ({len(img) // 1024} KB)")
            if prueba:
                continue
            # como foto (se ve directo en el chat); si no se puede, va como documento
            r = _api("sendPhoto", {"chat_id": chat, "caption": texto, "parse_mode": "HTML"},
                     ("photo", os.path.basename(ruta), img, "image/jpeg"))
            if not r.get("ok"):
                print(f"  foto no se pudo ({r.get('description')}), la mando como documento")
                r = _api("sendDocument", {"chat_id": chat, "caption": texto, "parse_mode": "HTML"},
                         ("document", os.path.basename(ruta), img, "image/jpeg"))
            if r.get("ok"):
                print("  enviada")
            else:
                fallas += 1
                print(f"  !! no se envio: {r.get('description')}")
        b.close()
    if fallas:
        sys.exit(f"!! {fallas} imagen(es) no se enviaron")


if __name__ == "__main__":
    main()
