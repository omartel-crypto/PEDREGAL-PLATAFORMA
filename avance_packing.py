"""Seccion 'Avance de cosecha' al final de Packing: tarjetas grandes (dias de cosecha, proyeccion, ejecutado,
avance) y la tabla por lote con las semanas anteriores y los ultimos 7 dias, lista para compartir como imagen.
No depende de Streamlit: arma una pagina HTML con los datos del Excel diario de packing y el programa de cosecha."""
import re
from html import escape

import pandas as pd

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
    ensayo = txt.str.contains(r"\d+\s*-\s*\w", regex=True)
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
             "proy": None}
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
    # ---- tarjetas: todo centrado, numero grande; el avance con su barra
    card = lambda cls, ico, lab, val, sub, extra="": (
        f"<div class='k'><div class='l {cls}'><span class='ic {cls}'>{ico}</span>{lab}</div>"
        f"<div class='v {cls}'>{val}</div><div class='s'>{sub}</div>{extra}</div>")
    barra_av = (f"<div class='avb'><i style='width:{min(100, av or 0):.1f}%'></i></div>")
    tarjetas = ("<div class='ks'>"
                + card("rojo", ICO["cal"], "Días de cosecha", f"{r['dias_cosecha']}", f"días con packing · al {r['fin']:%d/%m/%Y}")
                + card("azul", ICO["obj"], "Proyección de la campaña", _n(pt) if pt else "—", "cajas equivalentes · programa 23-Oct")
                + card("verde", ICO["caja"], "Cajas ejecutadas", _n(tot), "cajas equivalentes en packing")
                + card("verde", ICO["av"], "Avance de campaña", f"{av:.1f}%" if av is not None else "—",
                       f"faltan {_n(max(0, (pt or 0) - tot))} cajas", barra_av)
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
                f"<span>{p:.0f}%</span></div></td>")

    cuerpo = ""
    for f in F:
        bg, tx = VAR_COL.get(f["var"], ("#8a919c", "#fff"))
        avl = f["total"] / f["proy"] * 100 if f["proy"] else None
        nombre = "Ensayos (282)" if f["fila"] == "Ensayos" else f"Lote {f['fila']}"
        est = f["est"]
        cuerpo += (f"<tr><td class='lt'>{escape(nombre)}</td>"
                   f"<td class='vr'><span class='chip' style='background:{bg};color:{tx}' title='{escape(f['var'])}'>{escape(f['cod'])}</span></td>"
                   + "".join(f"<td class='sm'>{_n(f['sem'][x])}</td>" for x in S)
                   + "".join(f"<td class='dd'>{_n(f['dia'][x])}</td>" for x in U)
                   + f"<td class='rr tt'>{_n(f['total'])}</td><td class='rr'>{_n(f['proy'])}</td>" + avance(avl)
                   + (f"<td class='rr es {'fin' if est == 'FIN' else 'pro'}'><i></i>{'Terminado' if est == 'FIN' else 'En proceso'}</td>" if est else "<td class='rr es'></td>")
                   + "</tr>")
    sum_p = sum(f["proy"] or 0 for f in F)
    cuerpo += ("<tr class='tg'><td colspan='2'>Total general</td>"
               + "".join(f"<td>{_n(sum(f['sem'][x] for f in F))}</td>" for x in S)
               + "".join(f"<td>{_n(sum(f['dia'][x] for f in F))}</td>" for x in U)
               + f"<td class='tt'>{_n(tot)}</td><td>{_n(sum_p)}</td>"
               + avance(tot / sum_p * 100 if sum_p else None, True) + "<td></td></tr>")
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
.tit h1{{margin:0;font-size:28px;font-weight:800;color:#16233b;letter-spacing:.01em}}
.tit p{{margin:4px 0 18px;font-size:15px;color:#5b6474}}
.ks{{display:grid;grid-template-columns:repeat(4,minmax(230px,1fr));gap:16px;margin-bottom:18px}}
.k{{background:#fff;border:1px solid #e3e7ee;border-radius:14px;padding:16px 18px 18px;text-align:center;
  box-shadow:0 2px 6px rgba(20,30,50,.06);display:flex;flex-direction:column;align-items:center;justify-content:center}}
.k .l{{display:flex;align-items:center;justify-content:center;gap:9px;font-size:15px;font-weight:700;text-transform:uppercase;letter-spacing:.03em}}
.ic{{width:34px;height:34px;border-radius:9px;display:inline-flex;align-items:center;justify-content:center}}
.ic.rojo{{background:#ef5350}}.ic.azul{{background:#3b6fe0}}.ic.verde{{background:#1aa36f}}
.l.rojo{{color:#d32f2f}}.l.azul{{color:#2a55b8}}.l.verde{{color:#14804a}}
.k .v{{font-size:52px;font-weight:800;line-height:1.1;margin:8px 0 2px}}.v.rojo{{color:#d32f2f}}.v.azul{{color:#2a55b8}}.v.verde{{color:#14804a}}
.k .s{{font-size:14.5px;color:#5b6474}}
.avb{{width:86%;height:12px;border-radius:6px;background:#e6e9ee;margin-top:10px}}.avb i{{display:block;height:12px;background:#1aa36f;border-radius:6px}}
.tb{{background:#fff;border:1px solid #e3e7ee;border-radius:14px;overflow:hidden;box-shadow:0 2px 6px rgba(20,30,50,.06)}}
table{{border-collapse:collapse;font-size:15px;width:100%}}
th,td{{padding:7px 12px;text-align:right;white-space:nowrap;border-bottom:1px solid #edf0f4}}
td+td,th+th{{border-left:1px solid #edf0f4}}
th{{font-weight:600;text-align:center;vertical-align:bottom;color:#1f2430;background:#f1f3f6}}
th small{{display:block;font-weight:400;font-size:12.5px}}th b{{display:block;font-weight:700}}
tr.g th{{color:#fff;font-weight:700;font-size:14px;letter-spacing:.04em;text-transform:uppercase;padding:9px}}
tr.g th.g0{{background:#f1f3f6}}tr.g th.gs{{background:#2f7fd1}}tr.g th.gd{{background:#e39b17}}tr.g th.gr{{background:#178a4f}}
th.sm{{background:#e3efff}}th.sm.ant{{background:#d2e3fb}}th.sm small{{color:#3f5f8a}}th.dd{{background:#fff4d6}}th.dd b,th.dd small{{color:#8a5a00}}
th.rr{{background:#e4f6ea}}
td.lt,th.lt{{text-align:left}}th.lt{{font-weight:700}}td.lt{{font-weight:600}}
th.vr,td.vr{{text-align:center}}
.chip{{display:inline-block;min-width:34px;font-size:12px;font-weight:800;padding:2px 7px;border-radius:7px}}
td.rr{{background:#f4fbf6}}td.tt{{font-weight:800}}
td.ab{{min-width:170px;padding:6px 12px}}.abw{{display:flex;align-items:center;gap:8px;justify-content:flex-end}}
td.ab .bb{{display:block;flex:0 0 104px;width:104px;height:9px;border-radius:5px;background:#e3e7ee}}
td.ab .bb i{{display:block;height:9px;border-radius:5px}}td.ab span{{display:block;width:48px;text-align:right;font-weight:700;font-size:14px}}
td.ab.no{{background:#fde8e8}}td.ab.no i{{background:#e57373}}td.ab.no span{{color:#c62828}}
td.ab.si{{background:#dff5e6}}td.ab.si i{{background:#1aa36f}}td.ab.si span{{color:#14804a}}
td.es{{text-align:center}}
td.es{{text-align:left;font-weight:600;font-size:14px}}td.es i{{display:inline-block;width:9px;height:9px;border-radius:50%;margin-right:7px;vertical-align:1px}}
td.es.fin{{color:#14804a}}td.es.fin i{{background:#1aa36f}}td.es.pro{{color:#b26a00}}td.es.pro i{{background:#e39b17}}
tr.tg td{{background:#1f2a3a;color:#fff;font-weight:800;border-top:3px solid #e39b17;border-left-color:#2e3b50}}
tr.tg td:first-child{{text-align:left}}tr.tg td.tt{{background:#178a4f}}
tr.tg td.ab{{background:#1f2a3a}}tr.tg td.ab .bb{{background:#3a475c}}tr.tg td.ab span{{color:#fff}}
.pie{{font-size:12.5px;color:#7a8291;margin-top:10px;display:flex;justify-content:space-between;gap:10px;flex-wrap:wrap}}
</style></head><body>
<div class='bar'><button class='p' onclick='pant()'>⛶ Pantalla completa</button><button onclick='img()'>⬇ Imagen HD</button>
<button onclick='copiar()'>📋 Copiar imagen</button><span id='msg' class='msg'></span></div>
<div id='hoja'><div id='lienzo'>
<div class='tit'><h1>REPORTE DE COSECHA Y PACKING</h1><p>Monitoreo de avance y proyección de campaña · actualizado al {r['fin']:%d/%m/%Y}</p></div>
{tarjetas}
<div class='tb'><table>{h1}{cuerpo}</table></div>
<div class='pie'><span>{nota}{leyenda} · Avance = ejecutado ÷ proyección 23-Oct del lote (verde: llegó o pasó · rojo: aún no llega)</span>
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
try{{return await html2canvas(e,{{scale:s,backgroundColor:'#f5f7fa',logging:false,windowWidth:W}})}}finally{{e.style.overflow=w;e.classList.remove('exp')}}}}
function aviso(t){{const m=document.getElementById('msg');m.textContent=t;clearTimeout(window._t);window._t=setTimeout(()=>m.textContent='',6000)}}
function bajar(c){{const a=document.createElement('a');a.download='reporte_cosecha_packing_{r['fin']:%d%m}.png';a.href=c.toDataURL('image/png');document.body.appendChild(a);a.click();a.remove()}}
async function img(){{if(!window.html2canvas)return;bajar(await captura())}}
async function copiar(){{if(!window.html2canvas)return;aviso('Preparando…');const pr=captura();
try{{await navigator.clipboard.write([new ClipboardItem({{'image/png':pr.then(c=>new Promise(r=>c.toBlob(r,'image/png')))}})]);aviso('✅ Copiada: pégala con Ctrl+V')}}
catch(x){{bajar(await pr);aviso('Tu navegador no deja copiar aquí: se descargó la imagen')}}}}
</script></body></html>"""
