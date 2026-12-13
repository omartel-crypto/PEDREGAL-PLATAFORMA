"""App aparte: ALERTA COSECHA DESVIACION (cosecha optimizado / limpieza), igual que la tabla dinamica del Excel
Cosecha - 2026 (hoja ALERTA), pero sola: sin descargar, sin ETL y sin copiar/pegar.
% de cada defecto = defecto / racimos por jaba de esa jaba; luego promedio (igual que el ETL + tabla dinamica)."""
from html import escape

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

import vista_cosecha as vc

# (columna en Pedregal, nombre en la tabla)
PLAGAS = [("dg-chanchito-blanco", "Chanchito Blanco"), ("dg-mosca-de-la-fruta", "Mosca de la Fruta"),
          ("dg-insecto-aranas", "Insecto")]
CONDICION = [("dg-hongos-pudricion", "Hongos / Pudrición"), ("dg-excreta-de-aves", "Excreta de Aves"),
             ("dg-dano-por-oidium", "Daño por Oidium"), ("dg-racimos-traslucidos", "Racimos Traslucidos"),
             ("dg-tierra", "Polvo"), ("dmy-dano-mecanico", "Daño Mecánico"), ("dmy-racimos-manchados", "Racimos Manchados"),
             ("dmy-dano-con-trips", "Daño por Trips"), ("dmy-bayas-rajadas", "Bayas Rajadas"), ("dmy-palo-negro", "Palo Negro"),
             ("dmy-racimos-golpeados", "Racimos Golpeados"), ("dmy-bayas-acuosas", "Bayas Acuosas"),
             ("dmy-dano-por-mildiu", "Daño por Mildiu"), ("dmy-micro-fisura", "Micro Fisura"), ("dmn-cachitos", "Cachitos"),
             ("dmy-media-luna", "Media Luna"), ("dmy-raquis-deshidratado", "Raquis Deshidratado"),
             ("dmy-racimos-debiles", "Racimos Débiles")]
CALIDAD = [("dmy-dano-de-sol", "Daño de Sol"), ("dmy-bayas-deshidratadas", "Bayas Deshidratadas"),
           ("dmy-raquis-quemados", "Raquis Quemados"), ("dmn-falta-de-color", "Falta de Color"),
           ("dmn-dano-russet", "Daño Russet"), ("dmn-pedunculo-largo", "Pedúnculo Largo"),
           ("dmn-presencia-de-uvillas-greater-than-5", "Presencia de Uvillas (>5)"),
           ("dmn-raqui-lignificado", "Raqui Lignificado"), ("dmn-raqui-vigoroso", "Raqui Vigoroso"),
           ("dmn-racimos-apretados", "Racimos Apretados"), ("dmn-bajo-calibre", "Bajo Calibre"),
           ("dmn-lenticelas-graves", "Lenticelas Graves"), ("rac-raqui-debil", "Rac. Raqui Débil"),
           ("rac-aureolas-verdes", "Rac. Aureolas Verdes"), ("rac-descarte", "Rac. Descarte")]
OTROS = [("rac-paludos", "Rac. Paludos"), ("rac-pampanos", "Rac. Pampanos")]
GRUPOS = [("plagas", PLAGAS, "#FFF2CC"), ("cond", CONDICION, "#8EE5C0"), ("cal", CALIDAD, "#FFE1E6"), ("otros", OTROS, "#E4DFCC")]
VARD = {"RED_GLOBE": "RG", "CANDY_HEARTS": "CH", "COTTON_CANDY": "CC", "TIMPSON": "TM", "AUTUMN_CRISP": "AC",
        "APPLAUSE": "AP", "SABLE_SEEDLESS": "SS", "ALLISON": "AL"}
LIM_ROJO = 10.0          # % Parametros de calidad: rojo desde 10 %, naranja por debajo


def _num(s):
    return pd.to_numeric(s, errors="coerce").fillna(0)


def preparar(d):
    """Una fila por jaba con sus % (defecto / racimos por jaba). Solo de las jabas que llegan (ya filtradas)."""
    if d.empty:
        return d
    d = d.copy()
    rj = pd.to_numeric(d.get("racimos-por-jaba"), errors="coerce")
    d["_rj"] = rj
    d["_ok"] = rj > 0
    for _, cols, _ in GRUPOS:
        for c, _n in cols:
            d["%" + c] = (_num(d[c]) / rj.where(rj > 0)) * 100 if c in d else 0.0
    d["%cond"] = d[["%" + c for c, _ in CONDICION]].sum(axis=1)
    d["%cal"] = d[["%" + c for c, _ in CALIDAD]].sum(axis=1)
    d["%plagas"] = d[["%" + c for c, _ in PLAGAS]].sum(axis=1)
    d["%param"] = d["%cond"] + d["%cal"] + d["%plagas"]
    d["%higiene"] = (d.get("higiene-de-jaba", pd.Series("", index=d.index)).astype(str).str.strip().str.lower() == "mala") * 100.0
    d["_desg"] = pd.to_numeric(d.get("desgrane-de-bayas"), errors="coerce")
    d["_desg0"] = d["_desg"].fillna(0)
    d["_dia"] = d["_fecha"].dt.normalize()
    props = vc._CTX["props"].drop_duplicates("lote_id").set_index("lote_id")["variedad"]
    d["_vard"] = d["lote_id"].map(props).map(lambda v: VARD.get(v, str(v)[:2]))
    d["_lote"] = d["lote_id"].map(lambda l: vc.num_lote(l))
    d["_cuartel"] = d["lote-cuartel"].astype(str).str.split(".").str[-1]
    d["_asis"] = d.get("asistente|abreviatura-de-nombre", d.get("asistente|nombres-completos", "")).fillna("—").astype(str)
    d["_turno"] = d.get("turno", pd.Series("", index=d.index)).fillna("—").astype(str).str.upper()
    d["_alerta"] = pd.to_numeric(d.get("n-alerta"), errors="coerce").fillna(0).astype(int)
    return d


def resumen(g):
    out = {"n": len(g), "rj": g["_rj"].mean(), "hig": g["%higiene"].mean(), "dprom": g["_desg0"].mean(),
           "dmax": g["_desg"].max(), "dmin": g["_desg"].min(), "param": g["%param"].mean(), "cond": g["%cond"].mean(),
           "cal": g["%cal"].mean(), "plagas": g["%plagas"].mean()}
    for _, cols, _ in GRUPOS:
        for c, _n in cols:
            out[c] = g["%" + c].mean()
    return out


def _fmt(v, d=1, pct=True):
    if v is None or pd.isna(v):
        return "0.0" + ("%" if pct else "")
    return f"{v:.{d}f}" + ("%" if pct else "")


def html_alerta(d, titulo, ocultar_vacias=True):
    filas = d.sort_values(["_dia", "_lote", "_cuartel", "_asis"])
    grp = list(filas.groupby(["_dia", "_vard", "_lote", "_cuartel", "_asis"], sort=False))
    tot = resumen(filas)
    det = []
    for gname, cols, color in GRUPOS:
        vis = [(c, n) for c, n in cols if not ocultar_vacias or (filas["%" + c].fillna(0) > 0).any()]
        det.append((gname, vis, color))
    # degradado como en Excel: UNA sola escala para todas las columnas de defectos de la tabla
    # (el valor mas bajo queda blanco y el mas alto rojo), no columna por columna
    R = [(k, resumen(g)) for k, g in grp]
    vals = [r[c] for _, r in R for _, vis, _ in det for c, _ in vis if r[c] is not None and not pd.isna(r[c])]
    lo, hi = (min(vals), max(vals)) if vals else (0, 0)
    mbar = {k: max([r[k] for _, r in R] + [0.0001]) for k in ("cond", "cal", "plagas")}

    def heat(c, v):
        if not v or pd.isna(v) or v <= 0:
            return ""
        t = max(0.0, min(1.0, v / hi)) if hi > 0 else 1.0     # escala desde 0: solo el 0% queda blanco
        return f" style='background:rgba(248,105,107,{0.14 + 0.78 * t:.2f})'"   # el minimo con valor ya lleva un poco de color

    def barra(k, v, col):
        w = 0 if not v or pd.isna(v) else min(100, v / mbar[k] * 100)
        return f"<td class='db'><i style='width:{w:.0f}%;background:{col}'></i><span>{_fmt(v)}</span></td>"

    def param(v):
        cls = "rojo" if (v or 0) >= LIM_ROJO else "nar"
        return f"<td class='pa {cls}'>{_fmt(v)}</td>"

    # encabezado
    v = lambda cls, t, extra="": f"<th class='v {cls}'{extra}><span>{t}</span></th>"
    th = ("".join(v("hb c0", t) for t in ("Fecha", "Variedad", "Lote", "Cuartel"))
          + "<th class='hb as0'>Asistente</th>"
          + v("hb", "# Mtra.") + v("hg", "Racimos por Jaba") + v("hl", "% Mala Higiene de Jaba") + v("hg", "Prom. Desgrane (# Bayas)")
          + v("hl", "Máx. Desgrane (# Bayas)") + v("hl", "Mín. Desgrane (# Bayas)") + v("hr", "% Parámetros de Calidad")
          + v("hc", "% D. Condición") + v("hk", "% D. Calidad") + v("hp", "% Plagas"))
    for _, vis, color in det:
        th += "".join(v("", f"% {escape(n)}", f" style='background:{color}'") for _, n in vis)
    # cuerpo con celdas combinadas como la tabla dinamica
    def span(nivel):
        cnt = {}
        for k, _ in R:
            cnt[k[:nivel]] = cnt.get(k[:nivel], 0) + 1
        return cnt
    sp = [span(i) for i in (1, 2, 3, 4)]
    vistos = [set() for _ in range(4)]
    cuerpo = []
    for k, r in R:
        tds = []
        for i in range(4):
            if k[:i + 1] not in vistos[i]:
                vistos[i].add(k[:i + 1])
                txt = f"{k[0].day}-{['Ene','Feb','Mar','Abr','May','Jun','Jul','Ago','Sep','Oct','Nov','Dic'][k[0].month - 1]}" if i == 0 else k[i]
                tds.append(f"<td class='m' rowspan='{sp[i][k[:i + 1]]}'>{escape(str(txt))}</td>")
        tds.append(f"<td class='as'>{escape(k[4])}</td>")
        tds += [f"<td>{r['n']}</td>", f"<td>{_fmt(r['rj'], 1, False)}</td>", f"<td>{_fmt(r['hig'])}</td>",
                f"<td>{_fmt(r['dprom'], 1, False)}</td>", f"<td>{_fmt(r['dmax'], 1, False)}</td>", f"<td>{_fmt(r['dmin'], 1, False)}</td>",
                param(r["param"]), barra("cond", r["cond"], "#3ec98a"), barra("cal", r["cal"], "#ff7f9f"),
                barra("plagas", r["plagas"], "#ffc12b")]
        for _, vis, _ in det:
            tds += [f"<td{heat(c, r[c])}>{_fmt(r[c])}</td>" for c, _ in vis]
        cuerpo.append("<tr>" + "".join(tds) + "</tr>")
    t = tot
    tds = [f"<td colspan='5' class='tg'>Total general</td>", f"<td>{t['n']}</td>", f"<td class='gt'>{_fmt(t['rj'], 1, False)}</td>",
           f"<td>{_fmt(t['hig'])}</td>", f"<td class='gt'>{_fmt(t['dprom'], 1, False)}</td>", f"<td>{_fmt(t['dmax'], 1, False)}</td>",
           f"<td>{_fmt(t['dmin'], 1, False)}</td>", param(t["param"]), barra("cond", t["cond"], "#3ec98a"),
           barra("cal", t["cal"], "#ff7f9f"), barra("plagas", t["plagas"], "#ffc12b")]
    for _, vis, _ in det:
        tds += [f"<td{heat(c, t[c])}>{_fmt(t[c])}</td>" for c, _ in vis]      # total tambien con degradado
    cuerpo.append("<tr class='tot'>" + "".join(tds) + "</tr>")
    hoy = pd.Timestamp.now(tz="America/Lima").strftime("%d/%m/%Y %H:%M")
    nombre = "alerta_" + titulo.lower().replace("°", "").replace(" ", "_").replace("-", "").replace("__", "_")
    return f"""<!doctype html><html><head><meta charset='utf-8'>
<script src="https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js"></script>
<style>
body{{margin:0;font-family:Calibri,'Segoe UI',Arial,sans-serif;background:transparent}}
.bar{{display:flex;gap:8px;flex-wrap:wrap;margin:0 0 10px}}
.bar button{{font:700 14px 'Segoe UI',Arial;padding:9px 16px;border-radius:10px;border:1px solid #ccc;background:#fff;color:#111;cursor:pointer}}
.bar button.p{{background:#c8102e;color:#fff;border-color:#c8102e}}
#hoja{{background:#fff;color:#000;padding:14px 16px 12px;overflow:auto;border-radius:12px}}
#hoja:fullscreen{{border-radius:0;padding:24px}}
.top{{display:flex;align-items:center;gap:10px;margin-bottom:8px;flex-wrap:wrap}}
.chip{{font-size:13px;font-weight:800;padding:8px 20px;border-radius:6px;box-shadow:0 1px 2px rgba(0,0,0,.25)}}
.top{{position:relative;min-height:44px}}.top h1{{flex:1;text-align:center;margin:0 0 0 16px;color:#e00000;font-size:28px;font-weight:800;letter-spacing:.01em;white-space:nowrap}}
.top small{{font-size:11px;color:#666}}
table{{border-collapse:collapse;font-size:15px;table-layout:fixed}}
th,td{{border:1px solid #c9c9c9;text-align:center;white-space:nowrap;overflow:hidden}}
td{{height:30px;padding:0 6px}}
th{{background:#d9d9d9;font-weight:700;vertical-align:bottom;height:175px;padding:0;width:64px;min-width:64px;max-width:64px;position:relative}}
th.c0{{width:54px;min-width:54px;max-width:54px}}th.as0{{width:165px;min-width:165px;max-width:165px;font-size:15px;padding-bottom:8px}}
td.as{{max-width:165px;text-overflow:ellipsis}}
th.v span{{position:absolute;left:calc(50% + 8px);bottom:8px;transform-origin:left bottom;transform:rotate(-90deg);
  white-space:nowrap;font-style:italic;font-size:13.5px;line-height:16px}}
th.hg{{background:#808080;color:#fff}}th.hl{{background:#d9d9d9}}th.hb{{background:#d9d9d9}}
th.hr{{background:#ff0000;color:#fff}}th.hc{{background:#22b573;color:#fff;outline:2px dashed #000;outline-offset:-2px}}
th.hk{{background:#ff6680;color:#fff}}th.hp{{background:#ffd34d;color:#000}}
td.m{{font-weight:800;background:#fff;font-size:16px}}td.as{{font-weight:700;text-align:left;padding-left:10px}}
td.pa{{font-weight:700}}td.pa.nar{{background:#ffc000}}td.pa.rojo{{background:#ff0000;color:#fff}}
td.db{{position:relative;text-align:right}}td.db i{{position:absolute;left:2px;top:4px;bottom:4px;opacity:.6;border-radius:2px}}
td.db span{{position:relative}}
tr.tot td{{font-weight:800;border-top:2px solid #000}}td.tg{{text-align:center}}td.gt{{background:#808080;color:#fff}}
.pie{{font-size:10.5px;color:#666;margin-top:6px}}
/* pocos grupos: todo mas grande para que la imagen HD se lea bien */
#hoja.grande table{{font-size:19px}}#hoja.grande td{{height:46px}}#hoja.grande td.m{{font-size:21px}}
#hoja.grande th{{width:80px;min-width:80px;max-width:80px;height:215px}}#hoja.grande th.v span{{font-size:16px;line-height:19px;left:calc(50% + 9px)}}
#hoja.grande th.c0{{width:68px;min-width:68px;max-width:68px}}#hoja.grande th.as0{{width:240px;min-width:240px;max-width:240px;font-size:18px}}
#hoja.grande td.as{{max-width:240px}}#hoja.grande .top{{min-height:56px}}#hoja.grande .top h1{{font-size:36px}}
#hoja.grande .chip{{font-size:15px;padding:10px 24px}}#hoja.grande td.db i{{top:6px;bottom:6px}}
.bar .msg{{font:600 13px 'Segoe UI',Arial;color:#3ecf7a;align-self:center;margin-left:6px}}
/* al exportar: numeros y textos un poco mas gruesos y negros para que se lean nitidos al compartir */
#hoja.exp td{{color:#000;font-weight:600}}#hoja.exp tr.tot td,#hoja.exp td.m,#hoja.exp td.as,#hoja.exp td.pa{{font-weight:800}}
#hoja.exp th.v span{{font-weight:700;font-size:18px;line-height:21px;left:calc(50% + 10px);bottom:10px}}
/* al exportar: cabeceras y numeros mas grandes para que se lean en el celular */
#hoja.exp th{{height:270px;width:74px;min-width:74px;max-width:74px}}#hoja.exp th.c0{{width:64px;min-width:64px;max-width:64px}}
#hoja.exp th.as0{{width:220px;min-width:220px;max-width:220px;font-size:19px}}#hoja.exp td.as{{max-width:220px}}
#hoja.exp table{{font-size:19px}}#hoja.exp td{{height:42px}}#hoja.exp td.m{{font-size:21px}}
#hoja.exp .chip{{box-shadow:none}}#hoja.exp .top h1{{font-size:38px}}#hoja.exp .top{{min-height:58px}}#hoja.exp .chip{{font-size:16px;padding:10px 24px}}
#hoja.exp.grande th{{height:290px;width:84px;min-width:84px;max-width:84px}}#hoja.exp.grande th.v span{{font-size:20px;line-height:23px}}
#hoja.exp.grande table{{font-size:21px}}#hoja.exp.grande td{{height:50px}}#hoja.exp td.pa.rojo{{color:#fff}}#hoja.exp td.gt{{color:#fff}}
</style></head><body>
<div class='bar'><button class='p' onclick='pant()'>⛶ Pantalla completa</button><button onclick='img()'>⬇ Imagen HD</button>
<button id='bcp' onclick='copiar()'>📋 Copiar imagen</button><span id='msg' class='msg'></span></div>
<div id='hoja' class='{"grande" if len(R) <= 8 else ""}'><div class='top'><span class='chip' style='background:#ffe699'>PLAGAS</span>
<span class='chip' style='background:#7fe3b8'>D. CONDICIÓN</span><span class='chip' style='background:#ffc7ce'>D. CALIDAD</span>
<h1>{escape(titulo)}</h1></div>
<table><tr>{th}</tr>{''.join(cuerpo)}</table>
</div>
<script>
async function pant(){{const e=document.getElementById('hoja');try{{if(document.fullscreenElement){{await document.exitFullscreen();return}}await e.requestFullscreen()}}catch(x){{}}}}
// imagen para compartir: ~4096 px de ancho (lo maximo que WhatsApp manda en HD sin volver a achicarla) y texto mas grueso
async function captura(){{const e=document.getElementById('hoja');const w=e.style.overflow;e.style.overflow='visible';e.classList.add('exp');
const W=e.scrollWidth+40, s=Math.max(1.6,Math.min(3,4096/W));
try{{return await html2canvas(e,{{scale:s,backgroundColor:'#ffffff',logging:false,windowWidth:W}})}}
finally{{e.style.overflow=w;e.classList.remove('exp')}}}}
function aviso(t){{const m=document.getElementById('msg');m.textContent=t;clearTimeout(window._t);window._t=setTimeout(()=>m.textContent='',6000)}}
function bajar(c){{const a=document.createElement('a');a.download='{nombre}.png';a.href=c.toDataURL('image/png');document.body.appendChild(a);a.click();a.remove()}}
async function img(){{if(!window.html2canvas)return;bajar(await captura())}}
async function copiar(){{if(!window.html2canvas)return;aviso('Preparando…');
const pr=captura();
try{{await navigator.clipboard.write([new ClipboardItem({{'image/png':pr.then(c=>new Promise(r=>c.toBlob(r,'image/png')))}})]);
aviso('✅ Copiada: pégala en WhatsApp con Ctrl+V (toca HD antes de enviar)')}}
catch(x){{bajar(await pr);aviso('Tu navegador no deja copiar aquí: se descargó la imagen')}}}}
</script></body></html>"""


def _ultimo_dia(dias):
    st.session_state["al_fecha"] = [max(dias)] if dias else []


def vista_alerta(lotes_visibles, campania="", forzar=None, estado=None):
    vc.encabezado(f"Alerta cosecha desviación · Campaña {campania}", "El Pedregal   ·   Control de Calidad")
    d0 = vc.tabla("limpieza")
    if d0.empty:
        return vc.sin_datos()
    d0 = d0[d0["lote_id"].isin(set(lotes_visibles))]
    dias = sorted(d0["_fecha"].dropna().dt.date.unique())
    # opciones FIJAS (de toda la campaña): si cambiaran con cada filtro, Streamlit borra lo elegido
    op_lote = sorted({str(vc.num_lote(l)) for l in d0["lote_id"].unique()})
    op_turno = sorted({str(x).upper() for x in d0.get("turno", pd.Series(dtype=str)).dropna().unique()})
    op_alerta = sorted({int(x) for x in pd.to_numeric(d0.get("n-alerta"), errors="coerce").dropna().unique()})
    if "al_fecha" not in st.session_state:
        _ultimo_dia(dias)                           # por defecto SOLO el ultimo dia (rapido)
    elif any(x not in dias for x in st.session_state["al_fecha"]):
        st.session_state["al_fecha"] = [x for x in st.session_state["al_fecha"] if x in dias]
    b1, b2, b3 = st.columns([1.2, 1.2, 3], vertical_alignment="bottom")
    b1.button("📅  Solo el último día", on_click=_ultimo_dia, args=(dias,), use_container_width=True, type="primary")
    if forzar is not None:
        corriendo = bool(estado and estado.get("corriendo"))
        if b2.button("🔄  Traer datos de ahora", use_container_width=True, disabled=corriendo,
                     help="Baja de Pedregal solo la limpieza de los últimos 2 días (rápido, alrededor de 1 minuto). La tabla se actualiza sola al terminar."):
            forzar()
            st.session_state["al_esperando"] = True
            st.rerun()
        if corriendo:
            st.info("🔄 Bajando la limpieza de los últimos 2 días… (alrededor de 1 minuto). No cierres la página: la tabla se "
                    "actualiza sola al terminar.")
        elif st.session_state.pop("al_esperando", False) and estado:
            if estado.get("ok"):
                st.cache_data.clear()
                st.success(f"✅ Datos actualizados a las {estado.get('hora', '')}.")
                st.session_state.pop("al_fecha", None)          # vuelve a mostrar el ultimo dia (el nuevo)
                st.rerun()
            else:
                st.error(f"⚠️ No se pudo traer datos nuevos: {estado.get('msg', '')}")
    else:
        b2.caption("🔄 Los datos se actualizan solos cada hora.")
    if dias:
        ult = max(dias)
        hh = d0.loc[d0["_fecha"].dt.date == ult, "meta-hora"].astype(str).str[:5].max() if "meta-hora" in d0 else ""
        b3.caption(f"Última jaba registrada en Pedregal: **{ult:%d/%m} · {hh}**")
    c1, c2, c3, c4 = st.columns([1.6, 1.2, 1, 1])
    fs = c1.multiselect("📅 Fecha", dias, key="al_fecha", placeholder="Todas las fechas",
                        format_func=lambda x: f"{x:%d/%m/%Y}")
    ls = c2.multiselect(":material/location_on: Lote", op_lote, key="al_lote", placeholder="Todos")
    ts = c3.multiselect("Turno", op_turno, key="al_turno", placeholder="Todos")
    al = c4.multiselect("# Alerta", op_alerta, key="al_alerta", placeholder="Todas")
    dd = d0[d0["_fecha"].dt.date.isin(set(fs))] if fs else d0
    dd = preparar(dd)                              # solo se calculan las jabas de las fechas elegidas
    dd = dd[dd["_ok"]] if not dd.empty else dd
    if ls:
        dd = dd[dd["_lote"].astype(str).isin(set(ls))]
    if ts:
        dd = dd[dd["_turno"].astype(str).isin(set(ts))]
    if al:
        dd = dd[dd["_alerta"].astype(int).isin(set(al))]
    oc = st.toggle("Ocultar columnas sin datos (para que no se haga extensa)", value=True, key="al_ocultar")
    if dd.empty:
        return st.info("No hay jabas con esos filtros.")
    lotes = sorted(dd["_lote"].unique())
    alertas = sorted(dd["_alerta"].unique())
    # titulo con el numero solo si se eligio UNA alerta en el filtro; si no (ninguna o varias) es el consolidado
    titulo = f"{al[0]}° ALERTA COSECHA DESVIACIÓN" if len(al) == 1 else "CONSOLIDADO ALERTA COSECHA DESVIACIÓN"
    titulo += f" - LOTE {lotes[0]}" if len(lotes) == 1 else (f" - LOTES {', '.join(lotes)}" if len(lotes) <= 4 else "")
    n = dd.groupby(["_dia", "_vard", "_lote", "_cuartel", "_asis"]).ngroups
    components.html(html_alerta(dd, titulo, oc), height=(430 + 48 * (n + 1)) if n <= 8 else min(2600, 360 + 31 * (n + 1)), scrolling=True)
    if forzar is not None and estado and estado.get("corriendo"):
        import time
        time.sleep(5)
        st.rerun()
