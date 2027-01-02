"""Seccion 'Avance de cosecha' al final de Packing: tarjetas grandes (dias de cosecha, proyeccion, ejecutado,
avance) y la tabla por lote con las semanas anteriores y los ultimos 7 dias, lista para compartir como imagen.
No depende de Streamlit: arma una pagina HTML con los datos del Excel diario de packing y el programa de cosecha."""
import re
from html import escape

import pandas as pd

UVA = ("<svg width='44' height='55' viewBox='0 0 48 60'><path d='M24 3v7M24 7c4-4 9-4 13-1' stroke='#9fd45a' "
       "stroke-width='3' fill='none' stroke-linecap='round'/><g fill='#9fd45a' stroke='#5f9e2c' stroke-width='1.2'>"
       + "".join(f"<circle cx='{x}' cy='{y}' r='6'/>" for x, y in
                 [(13, 17), (24, 16), (35, 17), (18, 27), (30, 27), (12, 37), (24, 37), (36, 37), (18, 47), (30, 47), (24, 55)])
       + "</g></svg>")
CSS_BANDA = """.banda{display:grid;grid-template-columns:auto minmax(0,1fr) auto;align-items:center;gap:20px;color:#fff;border-radius:14px;
  padding:16px 28px;margin:0 0 18px;background:linear-gradient(100deg,#c8102e 0%,#a3112a 45%,#5e0d18 100%)}
.banda .mk{display:flex;align-items:center;gap:12px}.banda .wm{font:700 34px/1 Georgia,serif}
.banda .tg{font:italic 600 13px Georgia,serif;text-align:right}
.banda .ttl{text-align:center}.banda h1{margin:0;font-size:30px;font-weight:800;letter-spacing:.04em;text-transform:uppercase;color:#fff}
.banda .sub{font-size:15px;opacity:.92;margin-top:4px}
.banda .der{text-align:right}.banda .der span{display:block;font-size:12px;letter-spacing:.1em;text-transform:uppercase;opacity:.85}
.banda .der b{font-size:30px;font-weight:800}"""


CSS_KPI = """.ks{display:grid;grid-template-columns:repeat(4,minmax(330px,1fr));gap:16px;margin-bottom:18px}
.k{position:relative;overflow:hidden;display:flex;align-items:center;gap:16px;color:#fff;border-radius:14px;padding:18px 22px;
  background:linear-gradient(120deg,#6e0e1c 0%,#9b1326 60%,#b3172c 100%);box-shadow:0 6px 16px rgba(110,14,28,.22)}
.k.dest{background:linear-gradient(120deg,#1b2433 0%,#26344a 60%,#2f4058 100%);box-shadow:0 6px 16px rgba(20,30,50,.25)}
.k:after{content:'';position:absolute;right:-30px;top:-30px;width:110px;height:110px;border-radius:50%;background:rgba(255,255,255,.07)}
.k .v{font-size:50px;font-weight:800;line-height:1;white-space:nowrap;letter-spacing:-.01em;flex:0 0 auto}
.k .v.largo{font-size:42px}
.k .t{border-left:1px solid rgba(255,255,255,.35);padding-left:16px;min-width:0;flex:1;position:relative;z-index:1}.k .d{white-space:nowrap}
.k .l{font-size:17px;font-weight:800;text-transform:uppercase;letter-spacing:.04em;line-height:1.25;color:#fff}
.k .d{font-size:16px;font-weight:800;color:#ffd54f;margin-top:4px}.k .s{font-size:13.5px;opacity:.9;margin-top:2px}
.k .avb{height:8px;border-radius:4px;background:rgba(255,255,255,.25);margin-top:8px;width:100%;max-width:170px}
.k .avb i{display:block;height:8px;border-radius:4px;background:#7ee2a8}"""


CSS_AV = """td.ab{min-width:190px;padding:6px 14px}.abw{display:flex;align-items:center;gap:10px;justify-content:center}
td.ab .bb{display:block;flex:0 0 120px;width:120px;height:14px;border-radius:7px;background:#f3e3e6}
td.ab .bb i{display:block;height:14px;border-radius:7px;background:linear-gradient(90deg,#e7a1ab,#b3172c)}
td.ab span{display:block;width:58px;text-align:left;font-weight:700;font-size:14.5px;color:#8e1023}
td.ab.si .bb{background:#d9f2e2}td.ab.si .bb i{background:linear-gradient(90deg,#7fd8a3,#139a5b)}td.ab.si span{color:#13804a}
td.es{text-align:center}td.es i{display:none}
td.es .b{display:inline-block;padding:3px 12px;border-radius:999px;font-size:13px;font-weight:600;min-width:86px;text-align:center}
td.es.fin .b{background:#e3f4e9;color:#1b7a45}td.es.pro .b{background:#fbe8eb;color:#a3112a}td.es.ini .b{background:#eef0f3;color:#8a919c}
tr.tg td.ab{background:#5e0d18}tr.tg td.ab .bb{background:#86303c}tr.tg td.ab .bb i{background:#fff}tr.tg td.ab span{color:#fff}"""


def _kpi(valor, etiqueta, destacado="", sub="", extra="", cls=""):
    largo = " largo" if len(str(valor)) > 7 else ""         # numeros largos (1,149,579) un poco mas chicos
    return (f"<div class='k {cls}'><div class='v{largo}'>{valor}</div><div class='t'><div class='l'>{escape(etiqueta)}</div>"
            + f"{extra}</div></div>")                     # solo titulo y numero grande (sin letras pequeñas)


def _banda(titulo, sub, et, val):
    return (f"<div class='banda'><div class='mk'><div><div class='wm'>Pedregal</div><div class='tg'>the fruit company</div></div>{UVA}</div>"
            f"<div class='ttl'><h1>{escape(titulo)}</h1>" + (f"<div class='sub'>{escape(sub)}</div>" if sub else "") + "</div>"
            f"<div class='der'><span>{escape(et)}</span><b>{escape(val)}</b></div></div>")


N_SEM = 4                 # semanas que se ven una por una (antes de los ultimos 7 dias)
DIAS = ["Lu", "Ma", "Mi", "Ju", "Vi", "Sá", "Do"]
VAR_NOM = {"TM": "Timpson", "AL": "Allison", "RG": "Red Globe", "CC": "Cotton Candy", "CH": "Candy Hearts",
           "AC": "Autumn Crisp", "SB": "Sable Seedless", "SS": "Sable Seedless", "AP": "Applause"}
VAR_COL = {"Timpson": ("#14804a", "#fff"), "Allison": ("#c62828", "#fff"), "Red Globe": ("#c2185b", "#fff"),
           "Cotton Candy": ("#f5c518", "#3a2c00"), "Candy Hearts": ("#8e44ec", "#fff"), "Autumn Crisp": ("#7cb342", "#fff"),
           "Sable Seedless": ("#1f2430", "#fff"), "Applause": ("#7cb342", "#fff"), "Ensayos": ("#8a919c", "#fff")}
ICO = {"cal": "<svg viewBox='0 0 24 24' width='22' height='22' fill='none' stroke='#fff' stroke-width='2'><rect x='3' y='5' width='18' height='16' rx='2'/><path d='M3 10h18M8 3v4M16 3v4'/></svg>",
       "obj": "<svg viewBox='0 0 24 24' width='22' height='22' fill='none' stroke='#fff' stroke-width='2'><circle cx='12' cy='12' r='9'/><circle cx='12' cy='12' r='5'/><circle cx='12' cy='12' r='1.5' fill='#fff'/></svg>",
       "av": "<svg viewBox='0 0 24 24' width='22' height='22' fill='none' stroke='#fff' stroke-width='2.2'><path d='M4 19V9M10 19V5M16 19v-7M22 19H2'/></svg>",
       "caja": "<svg viewBox='0 0 24 24' width='22' height='22' fill='none' stroke='#fff' stroke-width='2'><path d='M3 7l9-4 9 4v10l-9 4-9-4z'/><path d='M3 7l9 4 9-4M12 11v10'/></svg>"}


def _n(x):
    return "" if x is None or pd.isna(x) or abs(x) < 0.5 else f"{x:,.0f}"


def datos(d, prog=None, estado=None):
    """d: filas del Excel diario (fecha, lote, cajas_eq, variedad). prog: programa (Fundo, _num, total, variedad).
    estado: {numero de lote: 'FIN' | 'PROCESO'} de la plataforma; si falta, FIN = sin packing en los ultimos 3 dias."""
    d = d.copy()
    d["fecha"] = pd.to_datetime(d["fecha"]).dt.normalize()
    d = d[d["cajas_eq"].fillna(0) != 0]
    txt = d["lote"].astype(str).str.upper().str.strip()
    num = txt.str.extract(r"(\d+)")[0]
    ensayo = txt.str.contains(r"282\s*-\s*\w", regex=True)        # lote 282-XX = ensayo del test block
    d["_fila"] = num.fillna("?").str.zfill(3).where(~ensayo, "Ensayos")
    d["_num"] = pd.to_numeric(num, errors="coerce").where(~ensayo)
    fin = d["fecha"].max()
    ini7 = fin - pd.Timedelta(days=6)
    ult = [ini7 + pd.Timedelta(days=i) for i in range(7)]
    lunes = lambda f: f - pd.to_timedelta(f.dt.weekday, unit="D")
    antes = d[d["fecha"] < ini7].copy()
    antes["_sem"] = lunes(antes["fecha"])
    todas = sorted(antes["_sem"].unique()) if len(antes) else []
    viejas, semanas = todas[:-N_SEM], todas[-N_SEM:]      # la tabla no crece: las semanas viejas van juntas en una columna
    antes["_sem"] = antes["_sem"].where(~antes["_sem"].isin(viejas), "ANT")
    if viejas:
        semanas = ["ANT"] + semanas
    filas = []
    for fila, g in d.groupby("_fila"):
        cods = g["variedad"].dropna().astype(str).str.strip()
        cod = cods.mode().iloc[0] if len(cods) else ""
        var = "Ensayos" if fila == "Ensayos" else VAR_NOM.get(cod, cod)
        nlote = g["_num"].iloc[0]
        est = ""
        if fila != "Ensayos" and pd.notna(nlote):
            est = (estado or {}).get(int(nlote)) or ("FIN" if (fin - g["fecha"].max()).days > 3 else "PROCESO")
        a = antes[antes["_fila"] == fila]
        r = {"fila": fila, "var": var, "cod": "ENS" if fila == "Ensayos" else cod, "est": est, "sem": {s: a.loc[a["_sem"] == s, "cajas_eq"].sum() for s in semanas},
             "dia": {x: g.loc[g["fecha"] == x, "cajas_eq"].sum() for x in ult}, "total": g["cajas_eq"].sum(),
             "proy": None, "ini": g["fecha"].min()}
        if prog is not None and fila != "Ensayos" and pd.notna(g["_num"].iloc[0]):
            p = prog.loc[prog["_num"] == g["_num"].iloc[0], "total"]
            r["proy"] = float(p.sum()) if len(p) else None
        filas.append(r)
    filas.sort(key=lambda r: (r["fila"] == "Ensayos", r["fila"]))
    return {"filas": filas, "semanas": semanas, "viejas": viejas, "ult": ult, "fin": fin, "ini7": ini7,
            "dias_cosecha": d["fecha"].nunique(), "total": d["cajas_eq"].sum(),
            "proy_total": float(prog["total"].sum()) if prog is not None else None}


def html(r, nombre_prog=""):
    F, S, U = r["filas"], r["semanas"], r["ult"]
    tot, pt = r["total"], r["proy_total"]
    av = tot / pt * 100 if pt else None
    # ---- tarjetas (estilo de los reportes Power BI de Pedregal)
    barra_av = f"<div class='avb'><i style='width:{min(100, av or 0):.1f}%'></i></div>"
    tarjetas = ("<div class='ks'>"
                + _kpi(f"{r['dias_cosecha']}", "Días de cosecha", "días con packing", f"al {r['fin']:%d/%m/%Y}")
                + _kpi(_n(pt) if pt else "—", "Proyección campaña", "programa 23-Oct", "cajas equivalentes")
                + _kpi(_n(tot), "Cajas ejecutadas", f"+{_n(sum(f['dia'][U[-1]] for f in F))} el {U[-1]:%d/%m}",
                       "cajas equivalentes", cls="dest")
                + _kpi(f"{av:.1f}%" if av is not None else "—", "Avance de campaña",
                       f"faltan {_n(max(0, (pt or 0) - tot))}", "cajas por cosechar", barra_av)
                + "</div>")
    # ---- tabla
    lab_sem = []
    for x in S:
        if x == "ANT":
            v = [pd.Timestamp(w) for w in r["viejas"]]
            a_, b_ = v[0].isocalendar()[1], v[-1].isocalendar()[1]
            lab_sem.append(f"<b>Acumulado</b><small>Sem {a_}" + (f"–{b_}" if b_ != a_ else "") + "</small>")
            continue
        x = pd.Timestamp(x)
        fin_s = min(x + pd.Timedelta(days=6), r["ini7"] - pd.Timedelta(days=1))
        parcial = fin_s < x + pd.Timedelta(days=6)
        lab_sem.append(f"<b>Sem {x.isocalendar()[1]}{'*' if parcial else ''}</b><small>{x:%d/%m}–{fin_s:%d/%m}</small>")
    h1 = ("<tr class='g'><th colspan='2' class='g0'></th>"
          + (f"<th colspan='{len(S)}' class='gs'>Semanas anteriores</th>" if S else "")
          + "<th colspan='7' class='gd'>Últimos 7 días</th><th colspan='4' class='gr'>Resultados y proyección</th></tr>"
          "<tr><th class='lt'>Lote</th><th class='vr'>Var.</th>"
          + "".join(f"<th class='sm{' ant' if k == 'ANT' else ''}'>{x}</th>" for k, x in zip(S, lab_sem))
          + "".join(f"<th class='dd'><b>{DIAS[x.weekday()]}</b><small>{x:%d/%m}</small></th>" for x in U)
          + "<th class='rr'>Total<br>ejecutado</th><th class='rr'>Proyección<br>23-Oct</th><th class='rr'>Avance %</th>"
          "<th class='rr'>Estado</th></tr>")

    def avance(p, total=False):
        if p is None:
            return "<td class='ab'></td>"
        ok = p >= 100                                    # llego o paso la proyeccion: verde suave; si no: rojo suave
        return (f"<td class='ab {'si' if ok else 'no'}'><div class='abw'><div class='bb'><i style='width:{min(100.0, p):.0f}%'></i></div>"
                f"<span>{p:.1f}%{' ✓' if ok else ''}</span></div></td>")

    cuerpo = ""
    for f in F:
        bg, tx = VAR_COL.get(f["var"], ("#8a919c", "#fff"))
        avl = round(f["total"]) / round(f["proy"]) * 100 if f["proy"] else None   # con cajas enteras, como se muestran
        nombre = "Ensayos (282)" if f["fila"] == "Ensayos" else f"Lote {f['fila']}"
        est = f["est"]
        cuerpo += (f"<tr><td class='lt'>{escape(nombre)}</td>"
                   f"<td class='vr'><span class='chip' title='{escape(f['var'])}'>{escape(f['cod'])}</span></td>"
                   + "".join(f"<td class='sm'>{_n(f['sem'][x])}</td>" for x in S)
                   + "".join(f"<td class='dd'>{_n(f['dia'][x])}</td>" for x in U)
                   + f"<td class='rr tt'>{_n(f['total'])}</td><td class='rr'>{_n(f['proy'])}</td>" + avance(avl)
                   + (f"<td class='rr es {'fin' if est == 'FIN' else 'pro'}'><span class='b'>{'Terminado' if est == 'FIN' else 'En proceso'}</span></td>" if est else "<td class='rr es'></td>")
                   + "</tr>")
    sum_p = sum(f["proy"] or 0 for f in F)
    cuerpo += ("<tr class='tg'><td colspan='2'>Total general</td>"
               + "".join(f"<td>{_n(sum(f['sem'][x] for f in F))}</td>" for x in S)
               + "".join(f"<td>{_n(sum(f['dia'][x] for f in F))}</td>" for x in U)
               + f"<td class='tt'>{_n(tot)}</td><td>{_n(sum_p)}</td>"
               + avance(round(tot) / round(sum_p) * 100 if sum_p else None, True) + "<td></td></tr>")
    leyenda = " · ".join(f"<b>{c}</b> {n}" for c, n in sorted({(f["cod"], f["var"]) for f in F if f["cod"] != "ENS"}))
    nota = ("* semana partida: sus últimos días están en «Últimos 7 días» · " if any("*" in x for x in lab_sem) else "")
    return f"""<!doctype html><html><head><meta charset='utf-8'>
<script src="https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js"></script>
<style>
body{{margin:0;background:transparent;font-family:'Segoe UI',Arial,sans-serif}}
.bar{{display:flex;gap:8px;flex-wrap:wrap;margin:0 0 10px;align-items:center}}
.bar button{{font:700 14px 'Segoe UI',Arial;padding:9px 16px;border-radius:10px;border:1px solid #ccc;background:#fff;color:#111;cursor:pointer}}
.bar button.p{{background:#c8102e;color:#fff;border-color:#c8102e}}.bar .msg{{font:600 13px 'Segoe UI',Arial;color:#3ecf7a}}
#hoja{{background:#f5f7fa;color:#1f2430;padding:22px 24px 16px;border-radius:14px;overflow:auto}}
#hoja:fullscreen{{border-radius:0;padding:0;display:flex;align-items:flex-start;justify-content:center;overflow:hidden}}
#hoja:fullscreen #lienzo{{transform-origin:top center}}#hoja.exp{{border-radius:0}}
#lienzo{{display:inline-block;min-width:100%}}
{CSS_BANDA}
{CSS_KPI}
.tb{{background:#fff;border:1px solid #e3e7ee;border-radius:14px;overflow:hidden;box-shadow:0 2px 6px rgba(20,30,50,.06)}}
table{{border-collapse:collapse;font-size:16px;width:100%;color:#14171f}}
th,td{{padding:7px 12px;text-align:center;white-space:nowrap;border-bottom:1px solid #edf0f4}}
td+td,th+th{{border-left:1px solid #edf0f4}}
th{{font-weight:600;text-align:center;vertical-align:bottom;color:#1f2430;background:#f1f3f6}}
th small{{display:block;font-weight:400;font-size:12.5px}}th b{{display:block;font-weight:700}}
tr.g th{{color:#fff;font-weight:700;font-size:14px;letter-spacing:.04em;text-transform:uppercase;padding:9px}}
tr.g th.g0{{background:#f6eef0}}tr.g th.gs{{background:#7a1020}}tr.g th.gd{{background:#a3112a}}tr.g th.gr{{background:#c8102e}}
th.sm,th.dd,th.rr{{background:#f6eef0}}th.sm.ant{{background:#efe2e5}}th small{{color:#7a5a60}}
td.lt,th.lt{{text-align:left}}th.lt{{font-weight:700}}td.lt{{font-weight:600}}td.n{{font-weight:400}}
th.vr,td.vr{{text-align:center}}
.chip{{display:inline-block;min-width:30px;font-size:12.5px;font-weight:700;color:#5b6474;background:none!important}}
td.rr{{background:#fafafb}}td.tt{{font-weight:700}}td{{font-weight:400}}
{CSS_AV}
tr.tg td{{background:#5e0d18;color:#fff;font-weight:700;border-left-color:#7a1a26;font-size:18px;padding:11px 12px}}
tr.tg td:first-child{{text-align:left}}tr.tg td.tt{{background:#e53935;font-size:21px}}

.pie{{font-size:12.5px;color:#7a8291;margin-top:10px;display:flex;justify-content:space-between;gap:10px;flex-wrap:wrap}}
</style></head><body>
<div class='bar'><button class='p' onclick='pant()'>⛶ Pantalla completa</button><button onclick='img()'>⬇ Imagen HD</button>
<button onclick='copiar()'>📋 Copiar imagen</button><span id='msg' class='msg'></span></div>
<div id='hoja'><div id='lienzo'>
{_banda("Status de cajas cosechadas 2026 - 2027", "", "Datos al", f"{r['fin']:%d/%m/%Y}")}
{tarjetas}
<div class='tb'><table>{h1}{cuerpo}</table></div>
<div class='pie'><span>{nota}{leyenda} · Avance = ejecutado ÷ proyección 23-Oct del lote (en verde: llegó o pasó)</span>
<span>El Pedregal · Control de Calidad</span></div>
</div></div>
<script>
function ajustar(){{const h=document.getElementById('hoja'),l=document.getElementById('lienzo');
 if(document.fullscreenElement===h){{l.style.transform='none';const s=Math.min(window.innerWidth/(l.scrollWidth+40),window.innerHeight/(l.scrollHeight+40));
 l.style.transform='scale('+s+')';l.style.marginTop='20px'}}else{{l.style.transform='none';l.style.marginTop='0'}}}}
async function pant(){{const e=document.getElementById('hoja');try{{if(document.fullscreenElement){{await document.exitFullscreen();return}}await e.requestFullscreen()}}catch(x){{}}}}
document.addEventListener('fullscreenchange',()=>setTimeout(ajustar,100));window.addEventListener('resize',()=>setTimeout(ajustar,100));
async function captura(){{const e=document.getElementById('hoja'),l=document.getElementById('lienzo');
// la foto se saca con la hoja suelta, arriba a la izquierda y con ancho fijo: no importa el tamaño de la pantalla ni el scroll
const st=e.getAttribute('style')||'',sl=l.getAttribute('style')||'';window.scrollTo(0,0);l.style.transform='none';l.style.marginTop='0';
e.classList.add('exp');e.style.cssText=st+';overflow:visible;position:absolute;left:0;top:0;z-index:9999;width:4000px';
l.style.minWidth='0';const W=Math.max(l.scrollWidth,1800)+60;l.style.minWidth='';e.style.width=W+'px';await new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)));
const s=Math.max(1.6,Math.min(3,4096/e.offsetWidth));
try{{return await html2canvas(e,{{scale:s,backgroundColor:'#f5f7fa',logging:false,windowWidth:e.offsetWidth+40,
 windowHeight:e.offsetHeight+40,scrollX:0,scrollY:0,x:0,y:0,width:e.offsetWidth,height:e.offsetHeight}})}}
finally{{e.setAttribute('style',st);l.setAttribute('style',sl);e.classList.remove('exp')}}}}
function aviso(t){{const m=document.getElementById('msg');m.textContent=t;clearTimeout(window._t);window._t=setTimeout(()=>m.textContent='',6000)}}
function bajar(c){{const a=document.createElement('a');a.download='status_cajas_cosechadas_{r['fin']:%d%m}.png';a.href=c.toDataURL('image/png');document.body.appendChild(a);a.click();a.remove()}}
async function img(){{if(!window.html2canvas)return;bajar(await captura())}}
async function copiar(){{if(!window.html2canvas)return;aviso('Preparando…');const pr=captura();
try{{await navigator.clipboard.write([new ClipboardItem({{'image/png':pr.then(c=>new Promise(r=>c.toBlob(r,'image/png')))}})]);aviso('✅ Copiada: pégala con Ctrl+V')}}
catch(x){{bajar(await pr);aviso('Tu navegador no deja copiar aquí: se descargó la imagen')}}}}
</script></body></html>"""


# ================================================================ segundo reporte: lote · variedad · test block
# el programa de cosecha trae cruzada la proyeccion de estos dos ensayos (confirmado por Oscar 17/12)
PROY_CORRIGE = {"SUGRA 62": "SUGRA 63", "SUGRA 63": "SUGRA 62"}
SUGRA = {"FN": "SUGRA 49", "RR": "SUGRA 53", "S2": "SUGRA 62", "S6": "SUGRA 60", "SE": "SUGRA 63",
         "FC": "ARD 35", "FV": "SUGRA 57", "BB": "BEBOP", "A6": "ARD 46", "A5": "ARD 45",
         "AP": "SUGRA 54"}   # 282-AP es la SUGRA 54 (ensayo), aunque el diario la trae con variedad AP
# proyeccion del test block = "CAJAS REALES CAMPO" del cuadro CAJAS TEST BLOCK 2026-2027 (Oscar, 18/12)
# estado a mano de los ensayos (manda sobre el automatico de "sin packing en 3 dias") - Oscar 26/12
TB_ESTADO = {"BEBOP": "En proceso", "SUGRA 57": "En proceso", "ARD 46": "Terminado", "ARD 35": "En proceso",
             "ARD 45": "Terminado", "SUGRA 54": "En proceso"}
TB_PROY = {"SUGRA 49": 300, "SUGRA 48": 150, "SUGRA 62": 80, "SUGRA 63": 15, "SUGRA 56": 400, "SUGRA 54": 1900,
           "SUGRA 53": 500, "SUGRA 57": 1500, "BEBOP": 800, "SUGRA 60": 200, "ARD 45": 700, "ARD 46": 1200,
           "SUGRA 61": 30, "GG-708": 15, "MF2225": 1, "ARD 35": 1200}
NOM_PROG = {"Sable Seeblees": "Sable Seedless"}
COD_VAR = {v: k for k, v in VAR_NOM.items() if k != "SS"}


def resumen(d, r, archivo_prog=None):
    """r: resultado de datos(). Agrega por variedad (con la proyeccion de toda la campaña) y el test block por sugra."""
    d = d.copy()
    d["fecha"] = pd.to_datetime(d["fecha"]).dt.normalize()
    fin = d["fecha"].max()
    prog = None
    if archivo_prog:
        prog = pd.read_excel(archivo_prog, sheet_name="bd comercial", header=3)
        prog.columns = [re.sub(r"\s+", " ", str(c)).strip() for c in prog.columns]
        prog = prog.dropna(subset=["Lote"])
        prog["_cxc"] = pd.to_numeric(prog["Cajas x Categorias"], errors="coerce").fillna(0)
        prog["_var"] = prog["Variedad"].astype(str).str.strip().replace(NOM_PROG)
        prog["_num"] = prog["Lote"].astype(str).str.extract(r"(\d+)")[0].astype(float)
    lotes = [f for f in r["filas"] if f["fila"] != "Ensayos"]
    # ---- por variedad
    vari = {}
    for f in lotes:
        v = vari.setdefault(f["var"], {"var": f["var"], "cod": f["cod"], "ejec": 0.0, "proy": 0.0, "est": []})
        v["ejec"] += f["total"]
        v["est"].append(f["est"])
    if prog is not None:
        for nom, g in prog.groupby("_var"):
            if nom == "Test Block":
                continue
            v = vari.setdefault(nom, {"var": nom, "cod": COD_VAR.get(nom, nom[:2].upper()), "ejec": 0.0, "proy": 0.0, "est": []})
            v["proy"] = float(g["_cxc"].sum())
            hechos = {int(f["fila"]) for f in lotes if f["var"] == nom and f["fila"].isdigit()}
            v["pend"] = len(set(g["_num"].dropna().astype(int)) - hechos)       # lotes del programa aun sin cosecha
    # cajas por variedad segun la variedad de CADA fila del Excel (igual que la tabla dinamica de packing)
    txt0 = d["lote"].astype(str).str.upper()
    reales = d[~txt0.str.contains(r"282\s*-\s*\w", regex=True)]   # "LOTE 066 - 067" (Autumn Crisp) si cuenta
    por_cod = reales.groupby(reales["variedad"].astype(str).str.strip())["cajas_eq"].sum()
    for v in vari.values():
        if v["cod"] in por_cod.index:
            v["ejec"] = float(por_cod[v["cod"]])
    for v in vari.values():
        if not v["ejec"]:
            v["estado"] = "Por iniciar"
        elif all(e == "FIN" for e in v["est"]) and not v.get("pend"):
            v["estado"] = "Terminado"
        else:
            v["estado"] = "En proceso"
    variedades = sorted(vari.values(), key=lambda v: -v["ejec"])
    # ---- test block (ensayos del lote 282) con su nombre real
    txt = d["lote"].astype(str).str.upper().str.strip()
    cod = txt.str.extract(r"282\s*-\s*(\w+)")[0]
    e = d[cod.notna()].assign(_s=cod[cod.notna()].map(lambda c: SUGRA.get(c, f"282-{c}")))
    tb = {}
    for s_, g in e.groupby("_s"):
        tb[s_] = {"nom": s_, "ejec": float(g["cajas_eq"].sum()), "proy": None,
                  "estado": TB_ESTADO.get(s_) or ("Terminado" if (fin - g["fecha"].max()).days > 3 else "En proceso")}
    for nom, pr in TB_PROY.items():          # proyeccion = cajas reales campo del cuadro de test block
        x = tb.setdefault(nom, {"nom": nom, "ejec": 0.0, "proy": None, "estado": "Por iniciar"})
        x["proy"] = float(pr)
    con = sorted([t for t in tb.values() if t["ejec"]], key=lambda t: t["nom"])
    sin = [t for t in tb.values() if not t["ejec"]]
    if sin:                                   # los ensayos que aun no se cosechan van juntos en una fila
        con.append({"nom": f"Por iniciar ({len(sin)} ensayos)", "ejec": 0.0, "proy": sum(t["proy"] or 0 for t in sin),
                    "estado": "Por iniciar"})
    # lotes juntos por variedad (mismo orden que la tabla de variedades) y dentro por inicio de cosecha
    ov = {v["var"]: i for i, v in enumerate(variedades)}
    lotes = sorted(lotes, key=lambda f: (ov.get(f["var"], 99), f.get("ini") or pd.Timestamp.max, f["fila"]))
    return {"lotes": lotes, "variedades": variedades, "tb": con, "fin": fin,
            "total": float(d["cajas_eq"].sum())}


def _av_td(ejec, proy):
    if not proy:
        return "<td class='ab'></td>"
    p = round(ejec) / round(proy) * 100      # con las cajas tal como se muestran (enteras): 80 de 80 = 100%
    ok = p >= 100
    return (f"<td class='ab {'si' if ok else 'no'}'><div class='abw'><div class='bb'><i style='width:{min(100.0, p):.0f}%'></i></div>"
            f"<span>{p:.1f}%{' ✓' if ok else ''}</span></div></td>")


def _est_td(est):
    cls = {"Terminado": "fin", "En proceso": "pro", "Por iniciar": "ini"}.get(est, "")
    return f"<td class='es {cls}'><span class='b'>{est}</span></td>" if est else "<td class='es'></td>"


def html_resumen(x):
    def chip(var, cod):
        return f"<span class='chip'>{escape(cod)}</span>"           # sin colores: solo el codigo

    def tabla(titulo, cab, filas, total):
        return (f"<div class='tb'><div class='th'>{titulo}</div><table><tr>{cab}</tr>{filas}{total}</table></div>")

    cab = "<th class='lt'>{}</th><th class='vr'>{}</th><th>Cajas eq.</th><th>Proyección</th><th>Avance</th><th class='lt'>Estado</th>"
    # lotes
    sep = [i > 0 and f["var"] != x["lotes"][i - 1]["var"] for i, f in enumerate(x["lotes"])]   # linea entre variedades
    fl = "".join(f"<tr{' class=sep' if sp else ''}><td class='lt'>Lote {f['fila']}</td><td class='vr'>{chip(f['var'], f['cod'])}</td><td class='n ej'>{_n(f['total'])}</td>"
                 f"<td class='n'>{_n(f['proy'])}</td>{_av_td(f['total'], f['proy'])}"
                 f"{_est_td({'FIN': 'Terminado', 'PROCESO': 'En proceso'}.get(f['est'], ''))}</tr>" for f, sp in zip(x["lotes"], sep))
    te, tp = sum(f["total"] for f in x["lotes"]), sum(f["proy"] or 0 for f in x["lotes"])
    tl = f"<tr class='tg'><td colspan='2'>Total lotes</td><td class='n tt'>{_n(te)}</td><td class='n'>{_n(tp)}</td>{_av_td(te, tp)}<td></td></tr>"
    t1 = tabla("Por lote", cab.format("Lote", "Var."), fl, tl)
    # variedades (+ test block como una variedad mas)
    tbe = sum(t["ejec"] for t in x["tb"])
    tbp = sum(t["proy"] or 0 for t in x["tb"])
    tbest = "Por iniciar" if not tbe else ("Terminado" if all(t["estado"] == "Terminado" for t in x["tb"]) else "En proceso")
    vs = x["variedades"] + [{"var": "Test Block", "cod": "TB", "ejec": tbe, "proy": tbp, "estado": tbest}]
    fv = "".join(f"<tr><td class='lt'>{escape(v['var'])}</td><td class='vr'>{chip(v['var'], v['cod'])}</td><td class='n ej'>{_n(v['ejec'])}</td>"
                 f"<td class='n'>{_n(v['proy'])}</td>{_av_td(v['ejec'], v['proy'])}{_est_td(v['estado'])}</tr>" for v in vs)
    ve, vp = sum(v["ejec"] for v in vs), sum(v["proy"] or 0 for v in vs)
    tv = f"<tr class='tg'><td colspan='2'>Total general</td><td class='n tt'>{_n(ve)}</td><td class='n'>{_n(vp)}</td>{_av_td(ve, vp)}<td></td></tr>"
    t2 = tabla("Por variedad · proyección de toda la campaña", cab.format("Variedad", "Cód."), fv, tv)
    # test block
    ft = "".join(f"<tr><td class='lt'>{escape(t['nom'])}</td><td class='n ej'>{_n(t['ejec'])}</td><td class='n'>{_n(t['proy'])}</td>"
                 f"{_av_td(t['ejec'], t['proy'])}{_est_td(t['estado'])}</tr>" for t in x["tb"])
    tt = f"<tr class='tg'><td>Total test block</td><td class='n tt'>{_n(tbe)}</td><td class='n'>{_n(tbp)}</td>{_av_td(tbe, tbp)}<td></td></tr>"
    nfin = sum(1 for f in x["lotes"] if f["est"] == "FIN")
    vtop = max(x["variedades"], key=lambda v: v["ejec"]) if x["variedades"] else None
    kpis = ("<div class='ks'>"
            + _kpi(_n(ve), "Cajas ejecutadas", f"de {_n(vp)}", "proyectadas", cls="dest")
            + _kpi(f"{ve / vp * 100:.1f}%" if vp else "—", "Avance de campaña", f"faltan {_n(max(0, vp - ve))}", "cajas por cosechar",
                   f"<div class='avb'><i style='width:{min(100, ve / vp * 100 if vp else 0):.1f}%'></i></div>")
            + _kpi(f"{len(x['lotes'])}", "Lotes cosechados", f"{nfin} terminados", f"{len(x['lotes']) - nfin} en proceso")
            + (_kpi(f"{vtop['ejec'] / ve * 100:.0f}%" if ve else "—", "Variedad principal", escape(vtop["var"]),
                    f"{_n(vtop['ejec'])} cajas") if vtop else "")
            + "</div>")
    t3 = tabla("Test block · lote 282", "<th class='lt'>Ensayo</th><th>Cajas eq.</th><th>Proyección</th><th>Avance</th><th class='lt'>Estado</th>", ft, tt)
    return f"""<!doctype html><html><head><meta charset='utf-8'>
<script src="https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js"></script>
<style>
body{{margin:0;background:transparent;font-family:'Segoe UI',Arial,sans-serif}}
.bar{{display:flex;gap:8px;flex-wrap:wrap;margin:0 0 10px;align-items:center}}
.bar button{{font:700 14px 'Segoe UI',Arial;padding:9px 16px;border-radius:10px;border:1px solid #ccc;background:#fff;color:#111;cursor:pointer}}
.bar button.p{{background:#c8102e;color:#fff;border-color:#c8102e}}.bar .msg{{font:600 13px 'Segoe UI',Arial;color:#3ecf7a}}
#hoja{{background:#f5f7fa;color:#1f2430;padding:22px 24px 16px;border-radius:14px;overflow:auto}}
#hoja:fullscreen{{border-radius:0;padding:0;display:flex;align-items:flex-start;justify-content:center;overflow:hidden}}
#hoja:fullscreen #lienzo{{transform-origin:top center}}#hoja.exp{{border-radius:0}}
#lienzo{{display:inline-block;min-width:100%}}
{CSS_BANDA}
{CSS_KPI}
.cols{{display:grid;grid-template-columns:max-content max-content;justify-content:center;gap:22px;align-items:start}}.tb table{{width:100%}}
td.ej{{font-weight:700}}tr.sep td{{border-top:2px solid #c9a7ae}}
.der{{display:flex;flex-direction:column;gap:18px}}
.tb{{background:#fff;border:1px solid #e3e7ee;border-radius:14px;overflow:hidden;box-shadow:0 2px 6px rgba(20,30,50,.06)}}
.th{{background:#a3112a;color:#fff;font-weight:800;font-size:15px;letter-spacing:.04em;text-transform:uppercase;padding:10px 14px}}
table{{border-collapse:collapse;font-size:16.5px;width:100%;color:#14171f}}
th,td{{padding:7px 12px;white-space:nowrap;border-bottom:1px solid #edf0f4;text-align:center}}
th{{background:#f6eef0;font-weight:700;text-align:center}}th.lt,td.lt{{text-align:left}}td.lt{{font-weight:600}}td.n{{font-weight:400}}td.n.ej{{font-weight:700}}
th.vr,td.vr{{text-align:center}}
.chip{{display:inline-block;min-width:30px;font-size:12.5px;font-weight:700;color:#5b6474}}
td.n{{font-variant-numeric:tabular-nums}}
{CSS_AV}
tr.tg td{{background:#5e0d18;color:#fff;font-weight:700;font-size:17px;padding:10px 12px}}
tr.tg td:first-child{{text-align:left}}tr.tg td.tt{{background:#e53935;font-size:19px}}

.pie{{font-size:12.5px;color:#7a8291;margin-top:12px;display:flex;justify-content:space-between;gap:10px;flex-wrap:wrap}}
</style></head><body>
<div class='bar'><button class='p' onclick='pant()'>⛶ Pantalla completa</button><button onclick='img()'>⬇ Imagen HD</button>
<button onclick='copiar()'>📋 Copiar imagen</button><span id='msg' class='msg'></span></div>
<div id='hoja'><div id='lienzo'>
{_banda("STATUS RESUMEN COMPARATIVO - 2026 - 2027", "", "Hasta", f"{x['fin']:%d/%m/%Y}")}
<div class='cols'>{t1}<div class='der'>{t2}{t3}</div></div>
<div class='pie'><span>Test block: FN = Sugra 49 · RR = Sugra 53 · S2 = Sugra 62 · S6 = Sugra 60 · SE = Sugra 63</span>
<span>El Pedregal · Control de Calidad</span></div>
</div></div>
<script>
function ajustar(){{const h=document.getElementById('hoja'),l=document.getElementById('lienzo');
 if(document.fullscreenElement===h){{l.style.transform='none';const s=Math.min(window.innerWidth/(l.scrollWidth+40),window.innerHeight/(l.scrollHeight+40));
 l.style.transform='scale('+s+')';l.style.marginTop='20px'}}else{{l.style.transform='none';l.style.marginTop='0'}}}}
async function pant(){{const e=document.getElementById('hoja');try{{if(document.fullscreenElement){{await document.exitFullscreen();return}}await e.requestFullscreen()}}catch(x){{}}}}
document.addEventListener('fullscreenchange',()=>setTimeout(ajustar,100));window.addEventListener('resize',()=>setTimeout(ajustar,100));
async function captura(){{const e=document.getElementById('hoja'),l=document.getElementById('lienzo');
// la foto se saca con la hoja suelta, arriba a la izquierda y con ancho fijo: no importa el tamaño de la pantalla ni el scroll
const st=e.getAttribute('style')||'',sl=l.getAttribute('style')||'';window.scrollTo(0,0);l.style.transform='none';l.style.marginTop='0';
e.classList.add('exp');e.style.cssText=st+';overflow:visible;position:absolute;left:0;top:0;z-index:9999;width:4000px';
l.style.minWidth='0';const W=Math.max(l.scrollWidth,1200)+60;l.style.minWidth='';e.style.width=W+'px';await new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)));
const s=Math.max(1.6,Math.min(3,4096/e.offsetWidth));
try{{return await html2canvas(e,{{scale:s,backgroundColor:'#f5f7fa',logging:false,windowWidth:e.offsetWidth+40,
 windowHeight:e.offsetHeight+40,scrollX:0,scrollY:0,x:0,y:0,width:e.offsetWidth,height:e.offsetHeight}})}}
finally{{e.setAttribute('style',st);l.setAttribute('style',sl);e.classList.remove('exp')}}}}
function aviso(t){{const m=document.getElementById('msg');m.textContent=t;clearTimeout(window._t);window._t=setTimeout(()=>m.textContent='',6000)}}
function bajar(c){{const a=document.createElement('a');a.download='status_resumen_comparativo_{x['fin']:%d%m}.png';a.href=c.toDataURL('image/png');document.body.appendChild(a);a.click();a.remove()}}
async function img(){{if(!window.html2canvas)return;bajar(await captura())}}
async function copiar(){{if(!window.html2canvas)return;aviso('Preparando…');const pr=captura();
try{{await navigator.clipboard.write([new ClipboardItem({{'image/png':pr.then(c=>new Promise(r=>c.toBlob(r,'image/png')))}})]);aviso('✅ Copiada: pégala con Ctrl+V')}}
catch(x){{bajar(await pr);aviso('Tu navegador no deja copiar aquí: se descargó la imagen')}}}}
</script></body></html>"""


# ---------------------------------------------------------------- tercer reporte: comportamiento por semana y por dia
def datos_lineas(d):
    """Cajas equivalentes procesadas por semana (WEEKNUM 21 = ISO) y por dia con packing."""
    d = d.copy()
    d["fecha"] = pd.to_datetime(d["fecha"]).dt.normalize()
    s = d.groupby("fecha")["cajas_eq"].sum()
    s = s[s > 0].sort_index()
    iso = s.index.isocalendar()
    sem = s.groupby([iso["year"].values, iso["week"].values]).agg(["sum", "size"])
    fin = s.index.max()
    sems = []
    for (a, w), f in sem.iterrows():
        dias = s.index[(iso["year"].values == a) & (iso["week"].values == w)]
        rango = f"{dias.min():%d/%m}" if dias.min() == dias.max() else f"{dias.min():%d/%m}–{dias.max():%d/%m}"
        sems.append({"lab": [f"Sem {w}", rango], "v": round(float(f["sum"])),
                     "dias": int(f["size"]), "curso": bool(fin == dias.max() and fin.weekday() < 6)})
    dias = [{"lab": [DIAS[x.weekday()], f"{x:%d/%m}"], "v": round(float(v))} for x, v in s.items()]
    # grafico "por dia": primero las semanas anteriores (total de la semana, eje izquierdo) y luego los ultimos 7 dias (eje derecho)
    ini7 = fin - pd.Timedelta(days=6)
    a, b = s[s.index < ini7], s[s.index >= ini7]
    ia = a.index.isocalendar()
    mix = []
    for (yy, w), g in a.groupby([ia["year"].values, ia["week"].values]):
        mix.append({"lab": [f"Sem {w}", f"{g.index.min():%d/%m}–{g.index.max():%d/%m}"], "v": round(float(g.sum())),
                    "tot": round(float(g.sum())), "dias": int(len(g))})
    corte = len(mix)
    mix += [{"lab": [DIAS[x.weekday()], f"{x:%d/%m}"], "v": round(float(v))} for x, v in b.items()]
    return {"sem": sems, "dia": dias, "mix": mix, "corte": corte, "fin": fin, "tot": float(s.sum()), "prom": float(s.mean()) if len(s) else 0.0,
            "n": len(s)}


def html_lineas(x):
    import json
    js = json.dumps({"sem": x["sem"], "dia": x["dia"], "mix": x["mix"], "corte": x["corte"]})
    sm = x["sem"][-1] if x["sem"] else None
    return f"""<!doctype html><html><head><meta charset='utf-8'>
<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.min.js"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js"></script>
<style>
body{{margin:0;background:transparent;font-family:'Segoe UI',Arial,sans-serif}}
.bar{{display:flex;gap:8px;flex-wrap:wrap;margin:0 0 10px;align-items:center}}
.bar button{{font:700 14px 'Segoe UI',Arial;padding:9px 16px;border-radius:10px;border:1px solid #ccc;background:#fff;color:#111;cursor:pointer}}
.bar button.p{{background:#c8102e;color:#fff;border-color:#c8102e}}.bar .msg{{font:600 13px 'Segoe UI',Arial;color:#3ecf7a}}
#hoja{{background:#f5f7fa;color:#1f2430;padding:22px 24px 16px;border-radius:14px}}
#hoja:fullscreen{{border-radius:0;overflow:auto}}#hoja.exp{{border-radius:0}}
{CSS_BANDA}
.tb{{background:#fff;border:1px solid #e3e7ee;border-radius:14px;overflow:hidden;box-shadow:0 2px 6px rgba(20,30,50,.06);margin-bottom:18px}}
.exp .tb{{box-shadow:none}}
.th{{background:#a3112a;color:#fff;font-weight:800;font-size:15px;letter-spacing:.04em;text-transform:uppercase;padding:10px 14px;
  display:flex;justify-content:space-between;gap:12px;flex-wrap:wrap}}
.th span{{font-weight:600;text-transform:none;letter-spacing:0;opacity:.9}}
.cv{{position:relative;height:340px;padding:14px 16px 10px}}
.pie{{font-size:12.5px;color:#7a8291;margin-top:4px;display:flex;justify-content:space-between;gap:10px;flex-wrap:wrap}}
.tfila{{padding:14px 18px 0}}.cvd{{height:380px}}
.tot{{position:relative;z-index:3;display:inline-block;background:#5e0d18;color:#fff;border-radius:10px;padding:8px 16px;text-align:left;
  box-shadow:0 2px 6px rgba(20,30,50,.15)}}.exp .tot{{box-shadow:none}}
.th button.hd{{margin-left:14px;font:700 12.5px 'Segoe UI',Arial;padding:4px 12px;border-radius:8px;border:1px solid #fff;
  background:#fff;color:#a3112a;cursor:pointer;text-transform:none;letter-spacing:0}}.exp .th button.hd{{display:none}}
.tot .tl{{font-size:12px;letter-spacing:.06em;text-transform:uppercase;color:#f1d9dd}}
.tot .tv{{font-size:24px;font-weight:800;line-height:30px;color:#fff}}.tot .ts{{font-size:12px;color:#f1d9dd}}
</style></head><body>
<div class='bar'><button class='p' onclick='pant()'>⛶ Pantalla completa</button><button onclick='img()'>⬇ Imagen HD</button>
<button onclick='copiar()'>📋 Copiar imagen</button><span id='msg' class='msg'></span></div>
<div id='hoja'>
{_banda("Cajas procesadas por semana y por día", "", "Hasta", f"{x['fin']:%d/%m/%Y}")}
<div class='tb'><div class='th'>Por semana<span>{"Semana " + sm["lab"][0][4:] + " en curso (" + str(sm["dias"]) + (" día)" if sm["dias"] == 1 else " días)") if sm and sm["curso"] else ""}</span></div>
<div class='cv'><canvas id='cs'></canvas></div></div>
<div class='tb' id='tdia'><div class='th'>Por día · semanas anteriores y últimos 7 días<span>Promedio {x["prom"]:,.0f} cajas por día con packing · {x["n"]} días
<button class='hd' onclick="img('tdia')" title='Descargar solo este gráfico'>⬇ Imagen HD</button></span></div>
<div class='tfila'><div class='tot'><div class='tl'>Total acumulado</div><div class='tv'>{x["tot"]:,.0f}</div><div class='ts'>cajas eq.</div></div></div>
<div class='cv cvd'><canvas id='cd'></canvas></div></div>
<div class='pie'><span>Cajas equivalentes del diario de packing · solo días con packing</span><span>El Pedregal · Control de Calidad</span></div>
</div>
<script>
const D={js}, PROM={x["prom"]:.0f};
const k=v=>v>=1000?(v/1000).toFixed(1).replace('.0','')+'k':v;
const etq={{id:'etq',afterDatasetsDraw(ch){{const m=ch.getDatasetMeta(0),c=ch.ctx,vs=ch.data.datasets[0].data,n=vs.length;
 c.save();c.font='700 '+(n>40?10:12)+'px Segoe UI,Arial';c.fillStyle='#1f2430';c.textAlign='center';
 if(ch.canvas.id=='cd'){{const a=ch.chartArea,y=ch.scales.y.getPixelForValue(PROM);c.strokeStyle='#e0a100';c.lineWidth=2;c.setLineDash([7,5]);
  c.beginPath();c.moveTo(a.left,y);c.lineTo(a.right,y);c.stroke();c.setLineDash([]);c.fillStyle='#b07d00';c.textAlign='left';
  c.fillText('Promedio '+Math.round(PROM).toLocaleString('en-US'),a.left+8,y-6);c.fillStyle='#1f2430';c.textAlign='center';
  const K=D.corte;if(K>0&&K<n){{const xs=(m.data[K-1].x+m.data[K].x)/2;c.strokeStyle='#c9a7ae';c.lineWidth=1.5;c.setLineDash([4,4]);
   c.beginPath();c.moveTo(xs,a.top);c.lineTo(xs,a.bottom);c.stroke();c.setLineDash([]);c.font='700 12px Segoe UI,Arial';c.fillStyle='#7a8291';
   c.fillText('Semanas anteriores · promedio por día',(a.left+xs)/2+60,a.top+12);c.fillText('Últimos 7 días',(xs+a.right)/2,a.top+12);
   c.font='700 12px Segoe UI,Arial';c.fillStyle='#1f2430'}}}}
 c.strokeStyle='#fff';c.lineWidth=4;c.lineJoin='round';
 m.data.forEach((p,i)=>{{if(n>40&&i%2&&i!=n-1)return;const t=ch.canvas.id=='cs'?Math.round(vs[i]).toLocaleString('en-US'):k(vs[i]);c.strokeText(t,p.x,p.y-12);c.fillText(t,p.x,p.y-12)}});c.restore()}}}};
function linea(id,L,V,ult){{return new Chart(document.getElementById(id),{{type:'line',
 data:{{labels:L,datasets:[{{data:V,borderColor:'#a3112a',borderWidth:3,tension:0,fill:true,
  backgroundColor:'rgba(163,17,42,.08)',pointRadius:V.map((v,i)=>i==V.length-1?7:4),
  pointBackgroundColor:V.map((v,i)=>i==V.length-1&&ult?'#fff':'#a3112a'),pointBorderColor:'#a3112a',pointBorderWidth:2}}]}},plugins:[etq],
 options:{{responsive:true,maintainAspectRatio:false,animation:false,layout:{{padding:{{top:24,right:10}}}},
  plugins:{{legend:{{display:false}},tooltip:{{callbacks:{{title:c=>c[0].label.replace(',',' '),label:c=>(c.chart.canvas.id=='cd'&&c.dataIndex<D.corte)?' Promedio '+Math.round(c.parsed.y).toLocaleString('en-US')+' cajas/día · total '+D.mix[c.dataIndex].tot.toLocaleString('en-US')+' ('+D.mix[c.dataIndex].dias+' días)':' '+Math.round(c.parsed.y).toLocaleString('en-US')+' cajas'}}}}}},
  scales:{{x:{{offset:true,ticks:{{color:'#3a4150',font:{{size:11,weight:'600'}},autoSkip:L.length>45,maxRotation:0}},grid:{{display:false}}}},
   y:{{beginAtZero:true,ticks:{{color:'#7a8291',callback:v=>k(v)}},grid:{{color:'#edf0f4'}}}}}}}}}})}}
linea('cs',D.sem.map(s=>s.lab),D.sem.map(s=>s.v),D.sem.length&&D.sem[D.sem.length-1].curso);
(function(){{const K=D.corte,L=D.mix.map(s=>s.lab),W=D.mix.map((s,i)=>i<K?s.v:null),Dd=D.mix.map((s,i)=>i>=K?s.v:null);
 const kk=v=>v>=1000?(v/1000).toFixed(1).replace('.0','')+'k':v;
 const et={{id:'et2',afterDatasetsDraw(ch){{const c=ch.ctx,a=ch.chartArea;c.save();c.textAlign='center';
  const xs=K>0&&K<L.length?(ch.getDatasetMeta(0).data[K-1].x+ch.getDatasetMeta(1).data[K].x)/2:null;
  if(xs){{c.strokeStyle='#c9a7ae';c.lineWidth=1.5;c.setLineDash([4,4]);c.beginPath();c.moveTo(xs,a.top);c.lineTo(xs,a.bottom);c.stroke();c.setLineDash([]);
   c.font='700 12px Segoe UI,Arial';c.fillStyle='#7a8291';c.fillText('Semanas anteriores · total de la semana (eje izq.)',(a.left+xs)/2,a.top-22);
   c.fillText('Últimos 7 días · cajas del día (eje der.)',(xs+a.right)/2,a.top-22);
   const y=ch.scales.yd.getPixelForValue(PROM);c.strokeStyle='#e0a100';c.lineWidth=2;c.setLineDash([7,5]);c.beginPath();c.moveTo(xs,y);c.lineTo(a.right,y);c.stroke();
   c.setLineDash([]);c.fillStyle='#b07d00';c.textAlign='right';c.fillText('Promedio día '+Math.round(PROM).toLocaleString('en-US'),a.right-4,y+16);c.textAlign='center'}}
  c.font='700 12px Segoe UI,Arial';c.fillStyle='#1f2430';
  c.strokeStyle='#fff';c.lineWidth=4;c.lineJoin='round';
  [0,1].forEach(j=>ch.getDatasetMeta(j).data.forEach((p,i)=>{{const v=ch.data.datasets[j].data[i];if(v==null)return;c.strokeText(kk(v),p.x,p.y-12);c.fillText(kk(v),p.x,p.y-12)}}));c.restore()}}}};
 const pt=(V,col)=>({{data:V,borderColor:col,borderWidth:3,tension:0,fill:true,spanGaps:false,backgroundColor:'rgba(163,17,42,.08)',
  pointRadius:V.map((v,i)=>i==V.length-1?7:4),pointBackgroundColor:col,pointBorderColor:col,pointBorderWidth:2}});
 new Chart(document.getElementById('cd'),{{type:'line',data:{{labels:L,datasets:[{{...pt(W,'#5e0d18'),yAxisID:'ys'}},{{...pt(Dd,'#a3112a'),yAxisID:'yd'}}]}},plugins:[et],
  options:{{responsive:true,maintainAspectRatio:false,animation:false,layout:{{padding:{{top:40,right:10}}}},
   plugins:{{legend:{{display:false}},tooltip:{{callbacks:{{title:c=>c[0].label.replace(',',' '),
    label:c=>c.datasetIndex==0?' Total semana '+Math.round(c.parsed.y).toLocaleString('en-US')+' cajas ('+D.mix[c.dataIndex].dias+' días)':' '+Math.round(c.parsed.y).toLocaleString('en-US')+' cajas'}}}}}},
   scales:{{x:{{offset:true,ticks:{{color:'#3a4150',font:{{size:11,weight:'600'}},maxRotation:0,autoSkip:false}},grid:{{display:false}}}},
    ys:{{position:'left',beginAtZero:true,grace:'20%',ticks:{{color:'#5e0d18',callback:v=>kk(v)}},grid:{{color:'#edf0f4'}},title:{{display:true,text:'Total semana',color:'#5e0d18'}}}},
    yd:{{position:'right',beginAtZero:true,grace:'20%',ticks:{{color:'#a3112a',callback:v=>kk(v)}},grid:{{display:false}},title:{{display:true,text:'Cajas del día',color:'#a3112a'}}}}}}}}}});
}})();
async function pant(){{const e=document.getElementById('hoja');try{{if(document.fullscreenElement){{await document.exitFullscreen();return}}await e.requestFullscreen()}}catch(x){{}}}}
async function captura(sel){{const e=document.getElementById('hoja'),t=sel?document.getElementById(sel):e;const st=e.getAttribute('style')||'';window.scrollTo(0,0);
 e.classList.add('exp');e.style.cssText=st+';position:absolute;left:0;top:0;z-index:9999;width:1500px';
 Object.values(Chart.instances).forEach(c=>c.resize());await new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)));
 try{{return await html2canvas(t,sel?{{scale:2.6,backgroundColor:'#ffffff',logging:false,windowWidth:e.offsetWidth+40,windowHeight:e.offsetHeight+40,scrollX:0,scrollY:0}}
  :{{scale:2.6,backgroundColor:'#f5f7fa',logging:false,windowWidth:e.offsetWidth+40,windowHeight:e.offsetHeight+40,
  scrollX:0,scrollY:0,x:0,y:0,width:e.offsetWidth,height:e.offsetHeight}})}}
 finally{{e.setAttribute('style',st);e.classList.remove('exp');Object.values(Chart.instances).forEach(c=>c.resize())}}}}
function aviso(t){{const m=document.getElementById('msg');m.textContent=t;clearTimeout(window._t);window._t=setTimeout(()=>m.textContent='',6000)}}
function bajar(c,sel){{const a=document.createElement('a');a.download=(sel?'cajas_por_dia_':'cajas_semana_dia_')+'{x['fin']:%d%m}.png';a.href=c.toDataURL('image/png');document.body.appendChild(a);a.click();a.remove()}}
async function img(sel){{if(!window.html2canvas)return;bajar(await captura(sel),sel)}}
async function copiar(sel){{if(!window.html2canvas)return;aviso('Preparando…');const pr=captura(sel);
try{{await navigator.clipboard.write([new ClipboardItem({{'image/png':pr.then(c=>new Promise(r=>c.toBlob(r,'image/png')))}})]);aviso('✅ Copiada: pégala con Ctrl+V')}}
catch(x){{bajar(await pr,sel);aviso('Tu navegador no deja copiar aquí: se descargó la imagen')}}}}
</script></body></html>"""


# ---------------------------------------------------------------- cuarto reporte: presentacion por dia (bolsa, clamshell...)
PRES_ORDEN = ["BOLSA", "CLAMSHELL", "BOLSA PAPEL", "PUNNET"]
PRES_NOM = {"BOLSA": "Bolsa", "CLAMSHELL": "Clamshell", "BOLSA PAPEL": "Bolsa papel", "PUNNET": "Punnet"}
PRES_COL = {"BOLSA": "#a3112a", "CLAMSHELL": "#3a4150", "BOLSA PAPEL": "#e39aa5", "PUNNET": "#a9b0bc"}


def datos_presentacion(d, n_dias=7):
    """Cajas eq. por presentacion (TERMINACION) en los ultimos n dias con packing."""
    d = d.copy()
    d["fecha"] = pd.to_datetime(d["fecha"]).dt.normalize()
    p = d.get("presentacion", pd.Series("", index=d.index)).astype(str).str.upper().str.strip()
    d["_p"] = p.replace({"PAPEL": "BOLSA PAPEL"})
    d.loc[~d["_p"].isin(PRES_ORDEN), "_p"] = "OTROS"
    dias = sorted(d.loc[d["cajas_eq"] > 0, "fecha"].unique())[-n_dias:]
    x = d[d["fecha"].isin(dias)].pivot_table(index="fecha", columns="_p", values="cajas_eq", aggfunc="sum", fill_value=0)
    tipos = [t for t in PRES_ORDEN + ["OTROS"] if t in x.columns and x[t].sum() > 0]
    return {"dias": [pd.Timestamp(t) for t in x.index], "tipos": {t: [round(float(v)) for v in x[t]] for t in tipos},
            "fin": pd.Timestamp(x.index.max())}


def html_presentacion(x):
    import json
    T, dias = x["tipos"], x["dias"]
    orden = list(T)
    nom = {**PRES_NOM, "OTROS": "Otros"}
    col = {**PRES_COL, "OTROS": "#d7dbe2"}
    tot = [sum(T[k][i] for k in orden) for i in range(len(dias))]
    ds = [{"label": nom[k], "data": [T[k][i] / tot[i] * 100 if tot[i] else 0 for i in range(len(dias))], "raw": T[k],
           "backgroundColor": col[k]} for k in orden]
    lab = [[DIAS[t.weekday()], f"{t:%d/%m}"] for t in dias]
    filas = ""
    for k in orden:
        filas += (f"<tr><td class='lt'><i style='background:{col[k]}'></i>{nom[k]}</td>"
                  + "".join(f"<td><b>{T[k][i]:,}</b><span>{T[k][i] / tot[i] * 100:.0f}%</span></td>" if T[k][i] else "<td>–</td>"
                            for i in range(len(dias)))
                  + f"<td class='ac'><b>{sum(T[k]):,}</b><span>{sum(T[k]) / sum(tot) * 100:.0f}%</span></td></tr>")
    return f"""<!doctype html><html><head><meta charset='utf-8'>
<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.min.js"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js"></script>
<style>
body{{margin:0;background:transparent;font-family:'Segoe UI',Arial,sans-serif}}
.bar{{display:flex;gap:8px;flex-wrap:wrap;margin:0 0 10px;align-items:center}}
.bar button{{font:700 14px 'Segoe UI',Arial;padding:9px 16px;border-radius:10px;border:1px solid #ccc;background:#fff;color:#111;cursor:pointer}}
.bar button.p{{background:#c8102e;color:#fff;border-color:#c8102e}}.bar .msg{{font:600 13px 'Segoe UI',Arial;color:#3ecf7a}}
#hoja{{background:#f5f7fa;color:#1f2430;padding:22px 24px 16px;border-radius:14px;overflow:auto}}
#hoja:fullscreen{{border-radius:0}}#hoja.exp{{border-radius:0}}
{CSS_BANDA}
.tb{{background:#fff;border:1px solid #e3e7ee;border-radius:14px;overflow:hidden;margin-bottom:18px;box-shadow:0 2px 6px rgba(20,30,50,.06)}}
.exp .tb{{box-shadow:none}}
.th{{background:#a3112a;color:#fff;font-weight:800;font-size:15px;letter-spacing:.04em;text-transform:uppercase;padding:10px 14px}}
.ley{{display:flex;gap:26px;padding:12px 18px 0;font-size:15px;font-weight:600}}
.ley i,td.lt i{{display:inline-block;width:14px;height:14px;border-radius:3px;margin-right:8px;vertical-align:-2px}}
.cv{{position:relative;height:380px;padding:8px 16px 12px}}
table{{border-collapse:collapse;width:100%;font-size:16px;color:#14171f}}
th,td{{padding:9px 12px;border-bottom:1px solid #edf0f4;text-align:center;white-space:nowrap;font-variant-numeric:tabular-nums}}
th{{background:#f6eef0;font-weight:700}}td.lt{{text-align:left;font-weight:600}}td b{{font-weight:600}}
td span{{display:inline-block;min-width:44px;margin-left:8px;color:#a3112a;font-weight:700}}td.ac{{background:#faf3f4}}
tr.tg td{{background:#5e0d18;color:#fff;font-weight:700;font-size:17px;border:0}}tr.tg td.tt{{background:#e53935}}
</style></head><body>
<div class='bar'><button class='p' onclick='pant()'>⛶ Pantalla completa</button><button onclick='img()'>⬇ Imagen HD</button>
<button onclick='copiar()'>📋 Copiar imagen</button><span id='msg' class='msg'></span></div>
<div id='hoja'>
{_banda("Presentación por día · cajas eq.", "", "Hasta", f"{x['fin']:%d/%m/%Y}")}
<div class='tb'><div class='th'>% por presentación · últimos {len(dias)} días</div>
<div class='ley'>{''.join(f"<span><i style='background:{col[k]}'></i>{nom[k]}</span>" for k in orden)}</div>
<div class='cv'><canvas id='c'></canvas></div></div>
<div class='tb'><div class='th'>Cajas eq. y % por presentación</div><table>
<tr><th style='text-align:left'>Presentación</th>{''.join(f"<th>{a} {b}</th>" for a, b in lab)}<th>{len(dias)} días</th></tr>{filas}
<tr class='tg'><td style='text-align:left'>Total día</td>{''.join(f"<td>{t:,}</td>" for t in tot)}<td class='tt'>{sum(tot):,}</td></tr></table></div>
</div>
<script>
const DS={json.dumps(ds)},L={json.dumps(lab)};
const etq={{id:'e',afterDatasetsDraw(ch){{const c=ch.ctx;c.save();c.textAlign='center';c.textBaseline='middle';
 ch.data.datasets.forEach((s,i)=>{{ch.getDatasetMeta(i).data.forEach((b,j)=>{{const v=s.data[j];if(v<4)return;const h=Math.abs(b.base-b.y);
  c.fillStyle=(i>=2)?'#1f2430':'#fff';c.font='800 16px Segoe UI,Arial';c.fillText(Math.round(v)+'%',b.x,(b.y+b.base)/2-(h>44?9:0));
  if(h>44){{c.font='600 13px Segoe UI,Arial';c.fillText((s.raw[j]/1000).toFixed(1)+'k',b.x,(b.y+b.base)/2+10)}}}})}});c.restore()}}}};
new Chart(document.getElementById('c'),{{type:'bar',data:{{labels:L,datasets:DS.map(s=>({{...s,borderWidth:0,barPercentage:.72}}))}},plugins:[etq],
 options:{{responsive:true,maintainAspectRatio:false,animation:false,plugins:{{legend:{{display:false}},
  tooltip:{{callbacks:{{label:c=>' '+c.dataset.label+': '+c.dataset.raw[c.dataIndex].toLocaleString('en-US')+' ('+Math.round(c.parsed.y)+'%)'}}}}}},
  scales:{{x:{{stacked:true,grid:{{display:false}},ticks:{{color:'#3a4150',font:{{size:13,weight:'700'}}}}}},
   y:{{stacked:true,max:100,ticks:{{callback:v=>v+'%',color:'#7a8291'}},grid:{{color:'#edf0f4'}}}}}}}}}});
async function pant(){{const e=document.getElementById('hoja');try{{if(document.fullscreenElement){{await document.exitFullscreen();return}}await e.requestFullscreen()}}catch(x){{}}}}
async function captura(){{const e=document.getElementById('hoja');const st=e.getAttribute('style')||'';window.scrollTo(0,0);
 e.classList.add('exp');e.style.cssText=st+';overflow:visible;position:absolute;left:0;top:0;z-index:9999;width:1500px';
 Object.values(Chart.instances).forEach(c=>c.resize());await new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)));
 try{{return await html2canvas(e,{{scale:2.6,backgroundColor:'#f5f7fa',logging:false,windowWidth:e.offsetWidth+40,windowHeight:e.offsetHeight+40,
  scrollX:0,scrollY:0,x:0,y:0,width:e.offsetWidth,height:e.offsetHeight}})}}
 finally{{e.setAttribute('style',st);e.classList.remove('exp');Object.values(Chart.instances).forEach(c=>c.resize())}}}}
function aviso(t){{const m=document.getElementById('msg');m.textContent=t;clearTimeout(window._t);window._t=setTimeout(()=>m.textContent='',6000)}}
function bajar(c){{const a=document.createElement('a');a.download='presentacion_por_dia_{x['fin']:%d%m}.png';a.href=c.toDataURL('image/png');document.body.appendChild(a);a.click();a.remove()}}
async function img(){{if(!window.html2canvas)return;bajar(await captura())}}
async function copiar(){{if(!window.html2canvas)return;aviso('Preparando…');const pr=captura();
try{{await navigator.clipboard.write([new ClipboardItem({{'image/png':pr.then(c=>new Promise(r=>c.toBlob(r,'image/png')))}})]);aviso('✅ Copiada: pégala con Ctrl+V')}}
catch(x){{bajar(await pr);aviso('Tu navegador no deja copiar aquí: se descargó la imagen')}}}}
</script></body></html>"""
