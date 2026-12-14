"""Seccion 'Avance de cosecha' al final de Packing: tarjetas grandes (dias de cosecha, proyeccion, ejecutado,
avance) y la tabla por lote con las semanas anteriores y los ultimos 7 dias, lista para compartir como imagen.
No depende de Streamlit: arma una pagina HTML con los datos del Excel diario de packing y el programa de cosecha."""
import re
from html import escape

import pandas as pd

DIAS = ["Lu", "Ma", "Mi", "Ju", "Vi", "Sá", "Do"]
VAR_NOM = {"TM": "Timpson", "AL": "Allison", "RG": "Red Globe", "CC": "Cotton Candy", "CH": "Candy Hearts",
           "AC": "Autumn Crisp", "SB": "Sable Seedless", "SS": "Sable Seedless", "AP": "Applause"}
VAR_COL = {"Timpson": "#00B050", "Allison": "#C00000", "Red Globe": "#EA0001", "Cotton Candy": "#FFFF00",
           "Candy Hearts": "#FF00FF", "Autumn Crisp": "#92D050", "Sable Seedless": "#0D0D0D", "Applause": "#92D050"}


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
    ensayo = txt.str.contains(r"\d+\s*-\s*\w", regex=True)
    d["_fila"] = num.fillna("?").str.zfill(3).where(~ensayo, "Ensayos")
    d["_num"] = pd.to_numeric(num, errors="coerce").where(~ensayo)
    fin = d["fecha"].max()
    ini7 = fin - pd.Timedelta(days=6)
    ult = [ini7 + pd.Timedelta(days=i) for i in range(7)]
    lunes = lambda f: f - pd.to_timedelta(f.dt.weekday, unit="D")
    antes = d[d["fecha"] < ini7].copy()
    antes["_sem"] = lunes(antes["fecha"])
    semanas = sorted(antes["_sem"].unique()) if len(antes) else []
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
             "proy": None}
        if prog is not None and fila != "Ensayos" and pd.notna(g["_num"].iloc[0]):
            p = prog.loc[prog["_num"] == g["_num"].iloc[0], "total"]
            r["proy"] = float(p.sum()) if len(p) else None
        filas.append(r)
    filas.sort(key=lambda r: (r["fila"] == "Ensayos", r["fila"]))
    return {"filas": filas, "semanas": semanas, "ult": ult, "fin": fin, "ini7": ini7,
            "dias_cosecha": d["fecha"].nunique(), "total": d["cajas_eq"].sum(),
            "proy_total": float(prog["total"].sum()) if prog is not None else None}


def html(r, nombre_prog=""):
    F, S, U = r["filas"], r["semanas"], r["ult"]
    tot, pt = r["total"], r["proy_total"]
    av = tot / pt * 100 if pt else None
    # ---- tarjetas
    card = lambda lab, val, sub, cls="": (f"<div class='k {cls}'><div class='l'>{lab}</div><div class='v'>{val}</div>"
                                          f"<div class='s'>{sub}</div></div>")
    barra = (f"<div class='av'><i style='width:{min(100, av):.1f}%'></i></div>" if av is not None else "")
    tarjetas = ("<div class='ks'>"
                + card("Días de cosecha", f"{r['dias_cosecha']}", f"días con packing · al {r['fin']:%d/%m/%Y}", "rojo")
                + card("Proyección de la campaña", _n(pt) if pt else "—", "cajas equivalentes · programa 23-Oct")
                + card("Cajas ejecutadas", _n(tot), "cajas equivalentes en packing")
                + card("Avance", f"{av:.1f}%" if av is not None else "—",
                       (f"faltan {_n(max(0, pt - tot))} cajas" if pt else "") + barra, "verde")
                + "</div>")
    # ---- tabla
    lab_sem = []
    for s in S:
        s = pd.Timestamp(s)
        fin_s = min(s + pd.Timedelta(days=6), r["ini7"] - pd.Timedelta(days=1))
        parcial = fin_s < s + pd.Timedelta(days=6)
        lab_sem.append(f"<b>Sem {s.isocalendar()[1]}{'*' if parcial else ''}</b><small>{s:%d/%m}–{fin_s:%d/%m}</small>")
    h1 = ("<tr class='g'><th rowspan='2' class='lt'>Lote</th><th rowspan='2' class='vr'>Var.</th>"
          + (f"<th colspan='{len(S)}' class='gs'>Semanas anteriores</th>" if S else "")
          + f"<th colspan='7' class='gd'>Últimos 7 días</th><th rowspan='2' class='tt'>Total<br>ejecutado</th>"
          "<th rowspan='2' class='gp'>Proyección<br>23-Oct</th><th rowspan='2' class='gp'>Avance</th>"
          "<th rowspan='2' class='gp'>Estado</th></tr><tr>"
          + "".join(f"<th class='sm'>{x}</th>" for x in lab_sem)
          + "".join(f"<th class='dd'><b>{DIAS[x.weekday()]}</b><small>{x:%d/%m}</small></th>" for x in U)
          + "</tr>")

    def barra(p):
        if p is None:
            return "<td class='ab'></td>"
        w = min(100.0, p)
        return (f"<td class='ab'><div class='bb'><i style='width:{w:.0f}%' class='{'ok' if p >= 100 else ''}'></i>"
                f"<span>{p:.0f}%</span></div></td>")

    cuerpo = ""
    for f in F:
        col = VAR_COL.get(f["var"], "#bfbfbf")
        avl = f["total"] / f["proy"] * 100 if f["proy"] else None
        nombre = "Ensayos (282)" if f["fila"] == "Ensayos" else f"Lote {f['fila']}"
        tinta = "#000" if col.upper() in ("#FFFF00", "#92D050", "#00B050", "#FF00FF", "#BFBFBF") else "#fff"
        est = f["est"]
        cuerpo += (f"<tr><td class='lt'>{escape(nombre)}</td>"
                   f"<td class='vr'><span style='background:{col};color:{tinta}' title='{escape(f['var'])}'>{escape(f['cod'])}</span></td>"
                   + "".join(f"<td class='sm'>{_n(f['sem'][s])}</td>" for s in S)
                   + "".join(f"<td class='dd'>{_n(f['dia'][x])}</td>" for x in U)
                   + f"<td class='tt'>{_n(f['total'])}</td><td class='pp'>{_n(f['proy'])}</td>" + barra(avl)
                   + (f"<td class='es {'fin' if est == 'FIN' else 'pro'}'>{est}</td>" if est else "<td class='es'></td>")
                   + "</tr>")
    sum_p = sum(f["proy"] or 0 for f in F)
    cuerpo += ("<tr class='tg'><td colspan='2'>Total general</td>"
               + "".join(f"<td class='sm'>{_n(sum(f['sem'][s] for f in F))}</td>" for s in S)
               + "".join(f"<td class='dd'>{_n(sum(f['dia'][x] for f in F))}</td>" for x in U)
               + f"<td class='tt'>{_n(tot)}</td><td class='pp'>{_n(sum_p)}</td>"
               + barra(tot / sum_p * 100 if sum_p else None) + "<td class='es'></td></tr>")
    leyenda = " · ".join(f"<b>{c}</b> {n}" for c, n in sorted({(f["cod"], f["var"]) for f in F if f["cod"] != "ENS"}))
    nota = ("* semana partida: sus últimos días están en «Últimos 7 días» · " if any("*" in x for x in lab_sem) else "")
    titulo = f"AVANCE DE COSECHA · PACKING · {r['fin']:%d/%m/%Y}"
    return f"""<!doctype html><html><head><meta charset='utf-8'>
<script src="https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js"></script>
<style>
body{{margin:0;background:transparent;font-family:Calibri,Arial,sans-serif}}
.bar{{display:flex;gap:8px;flex-wrap:wrap;margin:0 0 10px;align-items:center}}
.bar button{{font:700 14px 'Segoe UI',Arial;padding:9px 16px;border-radius:10px;border:1px solid #ccc;background:#fff;color:#111;cursor:pointer}}
.bar button.p{{background:#c8102e;color:#fff;border-color:#c8102e}}.bar .msg{{font:600 13px 'Segoe UI',Arial;color:#3ecf7a}}
#hoja{{background:#fff;color:#000;padding:18px 20px 14px;border-radius:12px;overflow:auto}}
#hoja:fullscreen{{border-radius:0;padding:0;display:flex;align-items:flex-start;justify-content:center;overflow:hidden;background:#fff}}
#hoja:fullscreen #lienzo{{transform-origin:top center}}
#lienzo{{display:inline-block;min-width:100%}}
.tit{{display:flex;justify-content:space-between;align-items:center;gap:12px;margin-bottom:12px}}
.tit h1{{margin:0;background:#ff0000;color:#fff;font-size:26px;font-weight:700;padding:6px 18px;letter-spacing:.01em}}
.tit span{{font-size:13px;color:#595959}}
.ks{{display:grid;grid-template-columns:repeat(4,minmax(200px,1fr));gap:12px;margin-bottom:14px}}
.k{{border:1px solid #bfbfbf;padding:10px 14px;background:#fff}}
.k .l{{font-size:14px;font-weight:700;text-transform:uppercase;color:#404040}}
.k .v{{font-size:40px;font-weight:700;line-height:1.1;margin:4px 0}}.k .s{{font-size:13px;color:#595959}}
.k.rojo{{background:#ff0000;border-color:#ff0000}}.k.rojo .l,.k.rojo .v,.k.rojo .s{{color:#fff}}
.k.verde .v{{color:#00863d}}
.av{{height:10px;background:#e7e6e6;margin-top:6px}}.av i{{display:block;height:100%;background:#00b050}}
table{{border-collapse:collapse;font-size:15px;width:auto;margin:0 auto}}
th,td{{border:1px solid #bfbfbf;padding:5px 9px;text-align:right;white-space:nowrap}}
th{{background:#d9d9d9;font-weight:700;text-align:center;vertical-align:bottom}}
th small{{display:block;font-weight:400;font-size:12px}}th b{{display:block}}
tr.g th.gs{{background:#2f5597;color:#fff}}th.sm{{background:#d9e1f2}}th.sm small{{color:#1f3864}}
tr.g th.gd{{background:#c55a11;color:#fff}}th.dd{{background:#fbe5d6}}th.dd small{{color:#843c0c}}
td.lt,th.lt{{text-align:left;font-weight:700}}
th.vr,td.vr{{text-align:center;padding:5px 6px}}
td.vr span{{display:inline-block;min-width:30px;font-size:12px;font-weight:700;padding:1px 5px;border:1px solid #7f7f7f}}
th.tt{{background:#ffc000;color:#000}}td.tt{{background:#fff2cc;font-weight:700;border-left:2px solid #000;border-right:2px solid #000}}
th.gp{{background:#548235;color:#fff}}td.pp{{color:#000}}
td.ab{{padding:3px 6px;min-width:110px}}
.bb{{position:relative;height:20px;background:#f2f2f2}}
.bb i{{position:absolute;left:0;top:0;bottom:0;background:#9bd3a8}}.bb i.ok{{background:#63be7b}}
.bb span{{position:relative;display:block;text-align:right;padding-right:4px;line-height:20px;font-weight:700}}
td.es{{text-align:center;font-weight:700;font-size:13px}}td.es.fin{{background:#e2efda;color:#375623}}td.es.pro{{color:#c55a11}}
tr.tg td{{background:#d9d9d9;font-weight:700;border-top:2px solid #000}}tr.tg td:first-child{{text-align:left}}
tr.tg td.tt{{background:#ffc000}}
.pie{{font-size:12px;color:#7f7f7f;margin-top:8px;display:flex;justify-content:space-between;gap:10px;flex-wrap:wrap}}
#hoja.exp{{border-radius:0}}
</style></head><body>
<div class='bar'><button class='p' onclick='pant()'>⛶ Pantalla completa</button><button onclick='img()'>⬇ Imagen HD</button>
<button onclick='copiar()'>📋 Copiar imagen</button><span id='msg' class='msg'></span></div>
<div id='hoja'><div id='lienzo'>
<div class='tit'><h1>{escape(titulo)}</h1><span>Cajas equivalentes · Excel diario de packing · proyección {escape(nombre_prog)}</span></div>
{tarjetas}
<table>{h1}{cuerpo}</table>
<div class='pie'><span>{nota}{leyenda} · Avance = ejecutado ÷ proyección 23-Oct del lote · FIN = cosecha terminada</span>
<span>El Pedregal · Control de Calidad</span></div>
</div></div>
<script>
function ajustar(){{const h=document.getElementById('hoja'),l=document.getElementById('lienzo');
 if(document.fullscreenElement===h){{l.style.transform='none';const s=Math.min(window.innerWidth/(l.scrollWidth+40),window.innerHeight/(l.scrollHeight+40));
 l.style.transform='scale('+s+')';l.style.marginTop='20px'}}else{{l.style.transform='none';l.style.marginTop='0'}}}}
async function pant(){{const e=document.getElementById('hoja');try{{if(document.fullscreenElement){{await document.exitFullscreen();return}}await e.requestFullscreen()}}catch(x){{}}}}
document.addEventListener('fullscreenchange',()=>setTimeout(ajustar,100));window.addEventListener('resize',()=>setTimeout(ajustar,100));
async function captura(){{const e=document.getElementById('hoja');const w=e.style.overflow;e.style.overflow='visible';e.classList.add('exp');
const W=e.scrollWidth+40,s=Math.max(1.6,Math.min(3,4096/W));
try{{return await html2canvas(e,{{scale:s,backgroundColor:'#ffffff',logging:false,windowWidth:W}})}}finally{{e.style.overflow=w;e.classList.remove('exp')}}}}
function aviso(t){{const m=document.getElementById('msg');m.textContent=t;clearTimeout(window._t);window._t=setTimeout(()=>m.textContent='',6000)}}
function bajar(c){{const a=document.createElement('a');a.download='avance_cosecha_{r['fin']:%d%m}.png';a.href=c.toDataURL('image/png');document.body.appendChild(a);a.click();a.remove()}}
async function img(){{if(!window.html2canvas)return;bajar(await captura())}}
async function copiar(){{if(!window.html2canvas)return;aviso('Preparando…');const pr=captura();
try{{await navigator.clipboard.write([new ClipboardItem({{'image/png':pr.then(c=>new Promise(r=>c.toBlob(r,'image/png')))}})]);aviso('✅ Copiada: pégala con Ctrl+V')}}
catch(x){{bajar(await pr);aviso('Tu navegador no deja copiar aquí: se descargó la imagen')}}}}
</script></body></html>"""
