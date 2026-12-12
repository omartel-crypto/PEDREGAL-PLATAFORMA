"""App aparte: DESCARTE POR DIA. Como la tabla general de descarte (bayas y racimos), pero dia por dia:
una fila por fecha · lote, con el numero de muestras (jabas evaluadas).
En Streamlit Cloud: Create app -> este mismo repo -> Main file path: app_descarte_dia.py"""
import re
from html import escape

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

import cosecha_calc as cc
import vista_cosecha as vc

TIPOS = {   # clave interna: (tabla, total, buenos, titulo columna buenos, color, titulo, unidad)
    "bayas": ("desc_bayas", "n-bayas-por-jaba", "n-bayas-buenas", "% Bayas buenas", "#7b4fd6",
              "DESCARTE DE BAYAS POR DÍA", "% sobre las bayas evaluadas"),
    "racimos": ("desc_racimos", "racimos-por-jaba", "n-racimos-buenos", "% Racimos buenos", "#1f8a4c",
                "DESCARTE DE RACIMOS POR DÍA", "% sobre los racimos evaluados"),
}
MESES = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]
N_TOP = 10


def evaluador(x):
    """'C.C.C. INS Maritza Marcelo Carlos' -> 'Maritza Marcelo Carlos'."""
    s = re.sub(r"^\s*C\.?\s*C\.?\s*[CP]?\.?\s*(INS|DAILY)?\.?\s*", "", str(x or ""), flags=re.I).strip()
    return s.title() if s.isupper() else (s or "—")


def _datos(lotes, tipo, dias):
    clave, col_t, col_b, *_ = TIPOS[tipo]
    t = vc.tabla(clave)
    if t.empty:
        return pd.DataFrame(), [], {}
    t = t[t["lote_id"].isin(set(lotes)) & t["_fecha"].dt.date.isin(set(dias))].copy()
    if t.empty:
        return pd.DataFrame(), [], {}
    t["_dia"] = t["_fecha"].dt.normalize()
    props = vc._CTX["props"].drop_duplicates("lote_id").set_index("lote_id")["variedad"]
    filas, grupo_de = [], {}
    for (dia, l), g in t.groupby(["_dia", "lote_id"]):
        r = cc.desviacion(g, col_t, vc.grupos(), col_b)
        if not r:
            continue
        var = props.get(l, "")
        fila = {"Dia": dia, "Fundo": l.split(".")[0].title(), "Variedad": vc._CTX["VARIEDAD_NOMBRE"].get(var, var),
                "_color": vc._CTX["VARIEDAD_COLOR"].get(var, "#9a9a8c"), "Lote": f"{vc.num_lote(l)}",
                "Muestras": len(g), "Buenas": r.get("buenos"), "_def": {}}
        for _, x in r["detalle"].iterrows():
            fila["_def"][x["defecto"]] = x["pct"]
            grupo_de[x["defecto"]] = x["grupo"]
        filas.append(fila)
    if not filas:
        return pd.DataFrame(), [], {}
    df = pd.DataFrame(filas)
    prom = pd.DataFrame([f["_def"] for f in filas]).fillna(0).mean().sort_values(ascending=False)
    orden_g = {"Condición": 0, "Calidad": 1, "Plagas": 2}
    top = [k for k in prom.index if prom[k] > 0][:N_TOP]
    top = sorted(top, key=lambda k: (orden_g.get(grupo_de.get(k), 9), -prom[k]))
    for k in top:
        df[k] = [f["_def"].get(k, 0) for f in filas]
    df["Otros"] = [sum(v for kk, v in f["_def"].items() if kk not in top) for f in filas]
    df = df.sort_values(["Dia", "Fundo", "Variedad", "Lote"]).reset_index(drop=True)
    tot = {"Muestras": int(df["Muestras"].sum()), "Buenas": df["Buenas"].mean(), "Otros": df["Otros"].mean(),
           **{k: df[k].mean() for k in top}}
    return df, top, {"grupo": grupo_de, "total": tot}


def _span(df, cols):
    """rowspan de las celdas combinadas (como tabla dinamica): cada nivel depende de los anteriores."""
    out = []
    for i in range(len(cols)):
        claves = [tuple(f) for f in df[cols[:i + 1]].astype(str).values]
        cnt = pd.Series(claves).value_counts().to_dict()
        out.append((claves, cnt))
    return out


def _html(df, top, extra, tipo, titulo_extra):
    _, _, _, t_buenas, color, titulo, sub = TIPOS[tipo]
    gde = extra["grupo"]
    # degradado: UNA escala para toda la tabla, desde 0. Solo el 0% queda blanco; cualquier valor (aunque sea 0.001)
    # ya lleva un color suave, y el valor mas alto de la tabla es el mas intenso
    hi = max([float(df[k].max() or 0) for k in top + ["Otros"]] + [0.0])
    rgbg = {"Condición": "232,38,43", "Calidad": "245,168,0", "Plagas": "155,108,240"}

    def celda(k, v, b=""):
        if v is None or pd.isna(v):
            return "<td>—</td>"
        if v <= 0 or hi <= 0:
            return f"<td>{b}{v:.1f}%</td>"
        a = 0.14 + 0.78 * min(1.0, v / hi)
        return f"<td style='background:rgba({rgbg.get(gde.get(k), '120,120,120')},{a:.2f})'>{v:.1f}%</td>"

    gcols = []
    for k in top:
        g = gde.get(k, "Otros")
        if gcols and gcols[-1][0] == g:
            gcols[-1][1] += 1
        else:
            gcols.append([g, 1])
    gh = lambda g: vc.GRUPO_HEX.get(g, ("#ddd", "#222"))
    h1 = ("<tr><th colspan='5' class='gr0'>Datos generales</th><th class='gr0'></th>"
          + "".join(f"<th colspan='{n}' style='background:{gh(g)[0]};color:{gh(g)[1]}'>Defectos de {g.lower()}</th>" for g, n in gcols)
          + "<th class='gr0'></th></tr>")
    h2 = ("<tr><th>Fecha</th><th>Fundo</th><th>Variedad</th><th>Lote</th><th>N° muestras</th>"
          f"<th class='bu'>{t_buenas}</th>"
          + "".join(f"<th style='background:{gh(gde.get(k))[0]};color:{gh(gde.get(k))[1]}'>{escape(k)}</th>" for k in top)
          + "<th>Otros</th></tr>")
    df = df.assign(_d=df["Dia"].dt.strftime("%Y-%m-%d"))
    sp = _span(df, ["_d", "Fundo", "Variedad"])
    vistos = [set() for _ in sp]
    cuerpo = []
    for i, f in df.iterrows():
        tds = []
        for n, (claves, cnt) in enumerate(sp):
            k = claves[i]
            if k in vistos[n]:
                continue
            vistos[n].add(k)
            if n == 0:
                txt, cls, st_ = f"{f['Dia'].day}-{MESES[f['Dia'].month - 1]}", "fe", ""
            elif n == 1:
                txt, cls, st_ = f["Fundo"].upper(), "fu", ""
            elif n == 2:
                txt, cls, st_ = f["Variedad"], "va", f" style='background:{f['_color']};color:{vc._tinta(f['_color'])}'"
            else:
                txt, cls, st_ = f["Variedad"], "va", f" style='background:{f['_color']};color:{vc._tinta(f['_color'])}'"
            tds.append(f"<td rowspan='{cnt[k]}' class='{cls}'{st_}>{escape(str(txt))}</td>")
        b = f["Buenas"]
        tds += [f"<td class='lo'>{escape(f['Lote'])}</td>", f"<td class='mu'>{f['Muestras']}</td>",
                f"<td class='bu'>{'—' if b is None or pd.isna(b) else f'{b:.1f}%'}</td>"]
        tds += [celda(k, f[k]) for k in top] + [celda("Otros", f["Otros"])]
        cuerpo.append("<tr>" + "".join(tds) + "</tr>")
    t = extra["total"]
    b = t["Buenas"]
    tot = ("<tr class='tot'><td colspan='4'>Promedio</td>"
           f"<td class='mu'>{t['Muestras']}</td><td class='bu'>{'—' if b is None or pd.isna(b) else f'{b:.1f}%'}</td>"
           + "".join(celda(k, t[k]) for k in top) + celda("Otros", t["Otros"]) + "</tr>")   # promedio tambien con degradado
    hoy = pd.Timestamp.now(tz="America/Lima").strftime("%d/%m/%Y %H:%M")
    tit = titulo + (f" · {titulo_extra}" if titulo_extra else "")
    nombre = re.sub(r"[^a-z0-9]+", "_", tit.lower().translate(str.maketrans("áéíóúñ", "aeioun"))).strip("_")
    return f"""<!doctype html><html><head><meta charset='utf-8'>
<script src="https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js"></script>
<style>{vc._CSS_HOJA}
.tt h2{{color:{color}}}
.bar .msg{{font:600 13px 'Segoe UI',Arial;color:#3ecf7a;align-self:center;margin-left:6px}}
table{{border-collapse:collapse;font-size:14px;min-width:100%}}
th,td{{border:1px solid #d7d7d7;padding:7px 9px;text-align:center;white-space:nowrap}}
th{{background:#5f6268;color:#fff;font-size:12.5px;font-weight:800;white-space:normal;min-width:66px;line-height:1.15}}
th.gr0{{background:#3f4247}}th.ev{{min-width:190px}}
th.bu{{background:{color};color:#fff}}td.bu{{font-weight:900;font-size:15px;color:{color};background:{color}14}}
td.fe{{font-weight:900;font-size:15px;background:#fff}}td.fu{{font-weight:900;background:#eef1f6;color:#2b3440}}
td.va{{font-weight:800}}td.lo{{font-weight:900;font-size:15px;background:#fff}}
td.ev{{text-align:left;font-weight:700}}td.mu{{font-weight:800}}
tr.tot td{{font-weight:900;border-top:2px solid #111;background:#f4f4f4}}
.ley{{font-size:11px;color:#666;margin-top:8px}}
.hoja.exp td{{color:#000;font-weight:600}}.hoja.exp tr.tot td,.hoja.exp td.fe,.hoja.exp td.lo,.hoja.exp td.ev{{font-weight:800}}
.hoja.exp td.bu{{color:{color};font-weight:900}}.hoja.exp td.va{{font-weight:800}}
</style></head><body>
<div class='bar'><button class='p' onclick="pant('h')">⛶ Pantalla completa</button><button onclick="img()">⬇ Imagen HD</button>
<button onclick="copiar()">📋 Copiar imagen</button><span id='msg' class='msg'></span></div>
<div id='h' class='hoja'><div class='tt'><h2>{vc._ico(tipo, 34)}{escape(tit)}</h2><span>{sub} · top {len(top)} defectos · {hoy}</span></div>
<table>{h1}{h2}{''.join(cuerpo)}{tot}</table>
<div class='ley'>Una fila por día · lote · N° muestras = jabas evaluadas · 0% en blanco, color más intenso = % más alto de la tabla ·
Otros = suma de los demás defectos · El Pedregal · Control de Calidad</div></div>
<script>
async function pant(id){{const e=document.getElementById(id);try{{if(document.fullscreenElement){{await document.exitFullscreen();return}}await e.requestFullscreen()}}catch(x){{}}}}
async function captura(){{const e=document.getElementById('h');const w=e.style.overflow;e.style.overflow='visible';e.classList.add('exp');
const W=e.scrollWidth+40, s=Math.max(1.6,Math.min(3,4096/W));
try{{return await html2canvas(e,{{scale:s,backgroundColor:'#ffffff',logging:false,windowWidth:W}})}}
finally{{e.style.overflow=w;e.classList.remove('exp')}}}}
function aviso(t){{const m=document.getElementById('msg');m.textContent=t;clearTimeout(window._t);window._t=setTimeout(()=>m.textContent='',6000)}}
function bajar(c){{const a=document.createElement('a');a.download='{nombre}.png';a.href=c.toDataURL('image/png');document.body.appendChild(a);a.click();a.remove()}}
async function img(){{if(!window.html2canvas)return;bajar(await captura())}}
async function copiar(){{if(!window.html2canvas)return;aviso('Preparando…');const pr=captura();
try{{await navigator.clipboard.write([new ClipboardItem({{'image/png':pr.then(c=>new Promise(r=>c.toBlob(r,'image/png')))}})]);
aviso('✅ Copiada: pégala en WhatsApp con Ctrl+V (toca HD antes de enviar)')}}
catch(x){{bajar(await pr);aviso('Tu navegador no deja copiar aquí: se descargó la imagen')}}}}
</script></body></html>"""


def _excel(df, top, extra, tipo):
    import io
    t_buenas = TIPOS[tipo][3]
    out = df[["Dia", "Fundo", "Variedad", "Lote", "Muestras", "Buenas"] + top + ["Otros"]].rename(
        columns={"Dia": "Fecha", "Muestras": "N° muestras", "Buenas": t_buenas})
    out["Fecha"] = out["Fecha"].dt.date
    t = extra["total"]
    out.loc[len(out)] = ["Promedio", "", "", "", t["Muestras"], t["Buenas"]] + [t[k] for k in top] + [t["Otros"]]
    buf = io.BytesIO()
    hoja = "Bayas por dia" if tipo == "bayas" else "Racimos por dia"
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        out.to_excel(w, index=False, sheet_name=hoja)
        ws = w.sheets[hoja]
        for i, c in enumerate(out.columns, 1):
            ws.column_dimensions[ws.cell(1, i).column_letter].width = max(10, min(22, len(str(c)) + 2))
            if i >= 6:
                for r in range(2, len(out) + 2):
                    v = ws.cell(r, i).value
                    if isinstance(v, (int, float)):
                        ws.cell(r, i).value = v / 100
                        ws.cell(r, i).number_format = "0.0%"
    return buf.getvalue()


def _tabla(lotes, tipo, dias, titulo_extra):
    df, top, extra = _datos(lotes, tipo, dias)
    if df.empty:
        return vc.html("<div class='nota'>Sin evaluaciones de este descarte en las fechas y lotes elegidos.</div>")
    components.html(_html(df, top, extra, tipo, titulo_extra), height=min(1600, 230 + 40 * (len(df) + 1)), scrolling=True)
    st.download_button("⬇  Exportar a Excel", _excel(df, top, extra, tipo), key=f"xls_dia_{tipo}",
                       file_name=f"descarte_{tipo}_por_dia.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


def _ultimo(dias):
    st.session_state["dd_fecha"] = [max(dias)] if dias else []


def vista(lotes_visibles, campania=""):
    vc.encabezado(f"Descarte por día · Campaña {campania}", "El Pedregal   ·   Control de Calidad")
    tb, tr = vc.tabla("desc_bayas"), vc.tabla("desc_racimos")
    partes = [t[t["lote_id"].isin(set(lotes_visibles))] for t in (tb, tr) if not t.empty]
    if not partes:
        return vc.sin_datos()
    d0 = pd.concat([p[["lote_id", "_fecha"]] for p in partes])
    dias = sorted(d0["_fecha"].dropna().dt.date.unique())
    lotes = [l for l in vc.orden_lotes(lotes_visibles) if l in set(d0["lote_id"])]
    var_de = {l: vc._CTX["VARIEDAD_NOMBRE"].get(v, v) for l, v in
              vc._CTX["props"].drop_duplicates("lote_id").set_index("lote_id")["variedad"].items()}
    if "dd_fecha" not in st.session_state:
        _ultimo(dias)                                   # por defecto el ultimo dia con descarte
    else:
        st.session_state["dd_fecha"] = [x for x in st.session_state["dd_fecha"] if x in dias]
    vc.html(vc.CSS_NAV_DESC)
    b1, b2 = st.columns([1.2, 4], vertical_alignment="bottom")
    b1.button("📅  Solo el último día", on_click=_ultimo, args=(dias,), use_container_width=True, type="primary")
    if dias:
        b2.caption(f"Último descarte registrado: **{max(dias):%d/%m/%Y}**")
    c1, c2, c3 = st.columns([1.6, 1.2, 1.6])
    fs = c1.multiselect("📅 Fecha", dias, key="dd_fecha", placeholder="Todas las fechas",
                        format_func=lambda x: f"{x:%d/%m/%Y} {vc.DIAS_CORTOS[x.weekday()]}")
    vs = c2.multiselect("🍇 Variedad", sorted({var_de.get(l, "") for l in lotes} - {""}), key="dd_var",
                        placeholder="Todas")
    op = [l for l in lotes if not vs or var_de.get(l) in vs]
    ls = c3.multiselect(":material/location_on: Lote", lotes, key="dd_lote",
                        format_func=lambda l: f"L{vc.num_lote(l)} · {var_de.get(l, '')}", placeholder="Todos los lotes")
    sel = [l for l in op if not ls or l in ls]
    fsel = fs or dias
    extra = (f"{fsel[0]:%d/%m/%Y}" if len(fsel) == 1 else f"{min(fsel):%d/%m} al {max(fsel):%d/%m/%Y}")
    if len(sel) == 1:
        extra = f"LOTE {vc.num_lote(sel[0])} · " + extra
    vc.html("<div class='nav-ayuda'>👇 Toca una pestaña para cambiar de tabla</div>")
    t1, t2 = st.tabs(["🫐  Descarte de bayas", "🍇  Descarte de racimos"])
    with t1:
        _tabla(sel, "bayas", fsel, extra)
    with t2:
        _tabla(sel, "racimos", fsel, extra)
