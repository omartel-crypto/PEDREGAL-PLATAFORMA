"""Directorio · Proyección vs ejecutado, por lote.
Proyección: Excel del programa de cosecha (hoja 'bd comercial') guardado en Maestro/proyeccion/.
Ejecutado: cajas del Excel diario de packing (Maestro/cajas), peso de baya de la evaluación de peso de racimos.
El descarte ejecutado aún no tiene dato: queda en blanco."""
import glob
import os
import re
from html import escape

import pandas as pd
import streamlit as st

import cosecha_calc as cc

CARPETA = os.path.join("Maestro", "proyeccion")


def _archivo():
    xs = [a for a in glob.glob(os.path.join(CARPETA, "*.xlsx")) if not os.path.basename(a).startswith("~$")]
    return max(xs, key=os.path.getmtime) if xs else None


@st.cache_data(show_spinner=False)
def _leer(ruta, mtime):
    d = pd.read_excel(ruta, sheet_name="bd comercial", header=3)
    d.columns = [re.sub(r"\s+", " ", str(c)).strip() for c in d.columns]
    d = d.dropna(subset=["Lote"])
    d["_num"] = d["Lote"].astype(str).str.extract(r"(\d+)")[0].astype(float)
    d["_dia"] = pd.to_datetime(d["Dia de cosecha"], errors="coerce")
    d["_cxc"] = pd.to_numeric(d["Cajas x Categorias"], errors="coerce").fillna(0)
    peso = next((c for c in d.columns if "peso" in c.lower() and "baya" in c.lower()), None)
    g = d.groupby(["Fundo", "_num"]).agg(variedad=("Variedad", "first"), ha=("Ha Productivas", "first"),
                                         cxh=("Cajas Por Ha", "first"), total=("_cxc", "sum"),
                                         desc=("% Descarte", "first"), ini=("_dia", "min"), fin=("_dia", "max"))
    g["peso"] = d.groupby(["Fundo", "_num"])[peso].first() if peso else None
    return g.reset_index(), d[["Fundo", "_num", "_dia", "_cxc"]]


def datos():
    r = _archivo()
    if not r:
        return None, None, None
    g, dia = _leer(r, os.path.getmtime(r))
    return g, dia, os.path.basename(r)


def _lote_id(fundo, num, lote_ids):
    """El programa dice 'Yaurilla' para todo: se busca el lote por su numero (y por fundo si hay dos iguales)."""
    cand = [l for l in lote_ids if re.search(rf"\.L0*{int(num)}$", str(l))]
    if len(cand) == 1:
        return cand[0]
    f = [l for l in cand if str(l).upper().startswith(str(fundo).upper())]
    return f[0] if f else None


CSS = """<style>
.pv-wrap{overflow-x:auto;border-radius:16px;border:1px solid rgba(255,255,255,.10)}
.pv{border-collapse:collapse;width:100%;min-width:980px;font-variant-numeric:tabular-nums}
.pv th,.pv td{padding:10px 10px;text-align:center;white-space:nowrap;border-bottom:1px solid rgba(255,255,255,.07)}
.pv thead tr.g th{font-size:.78rem;letter-spacing:.08em;text-transform:uppercase;color:#fff;padding:9px}
.pv thead tr.h th{font-size:.72rem;letter-spacing:.04em;text-transform:uppercase;opacity:.75;font-weight:800}
.pv td.lo{text-align:left}.pv td.lo b{font-size:1.15rem;font-weight:900;display:block}
.pv td.lo span{font-size:.8rem;opacity:.8;display:inline-flex;gap:6px;align-items:center}.pv td.lo span i{width:9px;height:9px;border-radius:50%}
.pv td.n{font-size:1.02rem}.pv td.e{font-size:1.15rem;font-weight:900}
.pv td.av{min-width:170px}
.pv .barra{position:relative;height:12px;border-radius:7px;background:rgba(255,255,255,.10);overflow:visible}
.pv .barra i{position:absolute;left:0;top:0;bottom:0;border-radius:7px}
.pv .barra u{position:absolute;top:-4px;bottom:-4px;width:3px;background:#fff;border-radius:2px;opacity:.9}
.pv .pc{font-size:.8rem;margin-top:4px;opacity:.85}
.pv .ok{color:#3ecf7a;font-weight:900}.pv .mal{color:#ff5a5f;font-weight:900}.pv .vac{opacity:.35}
.pv td.cu{font-size:1.15rem;font-weight:900}
.pv .chip{display:inline-block;margin-left:8px;font-size:.66rem;font-weight:800;letter-spacing:.05em;text-transform:uppercase;padding:2px 7px;border-radius:99px}
.pv tr.tot td{font-weight:900;border-top:2px solid rgba(255,255,255,.35);background:rgba(255,255,255,.04)}
.pv-ley{font-size:.78rem;opacity:.7;margin-top:8px}
</style>"""


def _n(x, d=0):
    return "—" if x is None or pd.isna(x) else f"{x:,.{d}f}"


def _dif(x, d=0, suf=""):
    if x is None or pd.isna(x):
        return "<span class='vac'>—</span>"
    return f"<span class='{'ok' if x >= 0 else 'mal'}'>{'+' if x >= 0 else ''}{x:,.{d}f}{suf}</span>"


def vista(lotes_visibles, ctx, resumen_cajas, tabla, num_lote, html, tiles=None, estados=None):
    estados = estados or {}
    g, dia, nombre = datos()
    if g is None:
        st.info("Guarda el Excel del programa de cosecha (con la hoja 'bd comercial') en la carpeta "
                "Maestro\\proyeccion y vuelve a cargar.")
        return
    lote_ids = list(ctx["props"]["lote_id"].unique())
    g["lote_id"] = [_lote_id(f, n, lote_ids) for f, n in zip(g["Fundo"], g["_num"])]
    filas = []
    P = tabla("peso")
    for _, p in g.dropna(subset=["lote_id"]).iterrows():
        l = p["lote_id"]
        if l not in set(lotes_visibles):
            continue
        rc = resumen_cajas(l)
        if not rc or not rc["total"]:
            continue                                       # solo los lotes que ya estamos cosechando
        pp = P[P["lote_id"] == l] if not P.empty else pd.DataFrame()
        rp = cc.peso(pp) if not pp.empty else None
        filas.append({"l": l, "lote": num_lote(l), "var": p["variedad"], "ha": p["ha"], "proy": p["total"],
                      "cxh_p": p["cxh"], "desc_p": p["desc"] * 100 if pd.notna(p["desc"]) and p["desc"] <= 1 else p["desc"],
                      "peso_p": p["peso"], "ejec": rc["total"], "hasta": rc["hasta"], "ini_p": p["ini"], "fin_p": p["fin"],
                      "peso_e": rp["peso_baya_g"] if rp else None, "num": p["_num"]})
    if not filas:
        st.info("Aún no hay lotes del programa con cajas en packing.")
        return
    corte = max(f["hasta"] for f in filas)
    for f in filas:
        f["cxh_e"] = f["ejec"] / f["ha"] if f["ha"] else None
        f["est"] = (estados.get(f["l"]) or {}).get("estado", "En cosecha")
    vars_ = sorted({f["var"] for f in filas})
    c1, c2 = st.columns(2)
    vs = c1.multiselect("🍇 Variedad", vars_, key="pv_var", placeholder="Todas las variedades")
    op = [f["l"] for f in sorted(filas, key=lambda x: x["lote"]) if not vs or f["var"] in vs]
    ls = c2.multiselect(":material/location_on: Lote", op, key="pv_lote", format_func=lambda l: f"Lote {num_lote(l)}",
                        placeholder="Todos los lotes en cosecha")
    filas = [f for f in filas if f["l"] in (set(ls) or set(op))]
    if not filas:
        return st.info("Sin lotes con esos filtros.")
    T = {k: sum(f[k] or 0 for f in filas) for k in ("proy", "ejec", "ha")}
    if tiles:
        cu = T["ejec"] / T["proy"] * 100 if T["proy"] else 0
        dif = T["ejec"] - T["proy"]
        nt = sum(f["est"] == "Terminada" for f in filas)
        tiles([("Cajas proyectadas", f"{T['proy']:,.0f}", f"{len(filas)} lotes · {nt} terminados", "#fff", "caja"),
               ("Cajas ejecutadas", f"{T['ejec']:,.0f}", f"packing al {corte:%d/%m}", "#fff", "check"),
               ("Diferencia", f"{'+' if dif >= 0 else ''}{dif:,.0f}", "ejecutado − proyectado", "#3ecf7a" if dif >= 0 else "#ff5a5f", "alerta"),
               ("Cumplimiento", f"{cu:.1f}%", "ejecutado ÷ proyectado", "#3ecf7a" if cu >= 100 else "#ffb547", "estrella")])
    colv = ctx.get("VARIEDAD_COLOR", {})
    nomv = {v.upper().replace(" ", "_"): k for k, v in ctx.get("VARIEDAD_NOMBRE", {}).items()}

    def color_var(v):
        k = str(v).upper().replace(" ", "_")
        return colv.get(k) or colv.get(nomv.get(k, ""), "#9a9a8c")

    def chip(e):
        if e == "Terminada":
            return "<span class='chip' style='background:#12301f;color:#3ecf7a'>Terminado</span>"
        if e:
            return "<span class='chip' style='background:#3a2a12;color:#ffb547'>En cosecha</span>"
        return ""

    def fila(f, tot=False):
        cu = f["ejec"] / f["proy"] * 100 if f["proy"] else None
        cxh_pct = f["cxh_e"] / f["cxh_p"] * 100 if f.get("cxh_p") and f.get("cxh_e") is not None else None
        dp = f.get("desc_p")
        dp_txt = "—" if dp is None or pd.isna(dp) else f"{dp:.0f}%"
        lo = ("<td class='lo'><b>Total</b></td>" if tot else
              f"<td class='lo'><b>Lote {escape(str(f['lote']))}</b><span><i style='background:{color_var(f['var'])}'></i>"
              f"{escape(str(f['var']))}</span>{chip(f.get('est'))}</td>")
        return (f"<tr{' class=tot' if tot else ''}>{lo}"
                f"<td class='n'>{_n(f['proy'])}</td><td class='e'>{_n(f['ejec'])}</td>"
                f"<td>{_dif(f['ejec'] - f['proy'])}</td>"
                f"<td class='cu' style='color:{'#3ecf7a' if (cu or 0) >= 100 else '#ffb547'}'>{'—' if cu is None else f'{cu:.0f}%'}</td>"
                f"<td class='n'>{_n(f.get('cxh_p'))}</td><td class='e'>{_n(f.get('cxh_e'))}</td>"
                f"<td>{'—' if cxh_pct is None else f'{cxh_pct:.0f}%'}</td>"
                f"<td class='n'>{dp_txt}</td>"
                f"<td class='vac'>—</td>"
                f"<td class='n'>{_n(f.get('peso_p'), 1)}</td><td class='e'>{_n(f.get('peso_e'), 1)}</td>"
                f"<td>{_dif((f.get('peso_e') or 0) - f['peso_p'], 1, ' g') if f.get('peso_p') is not None and not pd.isna(f.get('peso_p')) and f.get('peso_e') else '—'}</td></tr>")

    filas = sorted(filas, key=lambda x: (x["est"] != "Terminada", x["lote"]))      # primero los terminados
    tot = {"proy": T["proy"], "ejec": T["ejec"], "est": None,
           "cxh_p": T["proy"] / T["ha"] if T["ha"] else None, "cxh_e": T["ejec"] / T["ha"] if T["ha"] else None,
           "desc_p": None, "peso_p": None, "peso_e": None}
    cab = ("<thead><tr class='g'><th style='background:#3f4247'></th><th colspan='4' style='background:#c8102e'>📦 Cajas</th>"
           "<th colspan='3' style='background:#a3112a'>Cajas por hectárea</th><th colspan='2' style='background:#7b4fd6'>🗑️ Descarte</th>"
           "<th colspan='3' style='background:#1f8a4c'>🫐 Peso de baya (g)</th></tr>"
           "<tr class='h'><th>Lote</th><th>Proyectado</th><th>Ejecutado</th><th>Diferencia</th><th>Cumplimiento</th><th>Proyectado</th><th>Ejecutado</th><th>% logrado</th><th>Proyectado</th><th>Ejecutado</th>"
           "<th>Proyectado</th><th>Ejecutado</th><th>Diferencia</th></tr></thead>")
    html(CSS + f"<div class='pv-wrap'><table class='pv'>{cab}<tbody>{''.join(fila(f) for f in filas)}{fila(tot, True)}</tbody></table></div>"
         f"<div class='pv-ley'>Proyección: {escape(nombre)} · Ejecutado: Excel diario de packing (cajas equivalentes) al {corte:%d/%m}"
         " · Primero los lotes terminados · Cumplimiento = ejecutado ÷ proyectado"
         " · Cajas por ha sobre las ha productivas del programa · Descarte ejecutado y peso de baya proyectado: sin dato aún.</div>")
