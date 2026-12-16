"""Reporte PDF «Repuestos asociados a TBO» (por TBO y consolidado sin duplicados)."""
from __future__ import annotations

import datetime as dt
from xml.sax.saxutils import escape

from reportlab.lib import colors
from reportlab.lib.pagesizes import landscape, letter
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.lib.utils import ImageReader
from reportlab.platypus import KeepTogether, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from .resumen_pdf import BORDE, EST, GRIS, NAVY, NAVY2, VERDE, _chip, _p, _seccion, _tabla, marco_pagina
from .util import fmt_fecha, fmt_num

AMBAR = colors.HexColor("#E0A100")
COL_REL = {"Alta": VERDE, "Media": AMBAR, "Baja": GRIS}
CLARO_REL = {"Alta": colors.HexColor("#DFF3E6"), "Media": colors.HexColor("#FFF1CC"),
             "Baja": colors.HexColor("#ECEFF3")}
PAG = landscape(letter)
ANCHO = PAG[0] - 2 * 15 * mm
OBS = ParagraphStyle("obs", parent=EST["celda"], fontSize=7, leading=8.5)


def _kpis(r):
    datos = [(len(r["bloques"]), "TBO consultados", NAVY2), (len(r["consolidado"]), "Repuestos sin duplicados", NAVY2),
             (r["total_alta"], "Relación Alta", VERDE), (r["total_media"], "Relación Media", AMBAR)]
    if r["incluir_baja"]:
        datos.append((r["total_baja"], "Relación Baja", GRIS))
    celdas = []
    for v, lbl, col in datos:
        st = ParagraphStyle("kk", parent=EST["kpi"], textColor=col if v else NAVY)
        celdas.append([Paragraph(str(v), st), _p(lbl, "kpil")])
    w = ANCHO / len(datos)
    t = Table([celdas], colWidths=[w] * len(datos), rowHeights=[44])
    est = [("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("LEFTPADDING", (0, 0), (-1, -1), 12)]
    for i, (_, _, col) in enumerate(datos):
        est += [("BOX", (i, 0), (i, 0), 0.6, BORDE), ("LINEBEFORE", (i, 0), (i, 0), 4, col),
                ("BACKGROUND", (i, 0), (i, 0), colors.white)]
    t.setStyle(TableStyle(est))
    return t


CLARO_PROC = {"Con procedimiento": (colors.HexColor("#DFF3E6"), VERDE),
              "Por confirmar": (colors.HexColor("#FFF1CC"), AMBAR),
              "Sin procedimiento": (colors.HexColor("#FADBD8"), colors.HexColor("#D64545"))}


def _ficha(b):
    """Tabla con la ficha de procedimiento del TBO (vacía si no se cargó el archivo de procedimientos)."""
    from .tbo_analisis import lineas_ficha
    if not b.get("con_proc"):
        return []
    if not b.get("fichas"):
        return [_p("Procedimiento: — no figura en «NP vencidos y próximos» (no está vencido ni próximo, o no se "
                   "revisó).", "chico"), Spacer(1, 4)]
    out = []
    for f in b["fichas"]:
        bg, col = CLARO_PROC.get(f["situacion"], (colors.HexColor("#ECEFF3"), GRIS))
        izq = [_chip(f["situacion"].upper(), col),
               _p(f"Flota {escape(f.get('flota', '-'))}" + (f" · {escape(f['estado'])}" if f.get("estado") else "")
                  + (f" · {fmt_num(f['horas'])} h restantes" if isinstance(f.get("horas"), (int, float)) else ""),
                  "chico")]
        det = Table([[_p(f"<b>{escape(et)}:</b>", "celda"), _p(escape(str(v)), "celda")] for et, v in lineas_ficha(f)],
                    colWidths=[ANCHO * 0.14, ANCHO * 0.66])
        det.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP"), ("TOPPADDING", (0, 0), (-1, -1), 1),
                                 ("BOTTOMPADDING", (0, 0), (-1, -1), 1), ("LEFTPADDING", (0, 0), (-1, -1), 3)]))
        t = Table([[izq, det]], colWidths=[ANCHO * 0.18, ANCHO * 0.82])
        t.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP"), ("BACKGROUND", (0, 0), (0, 0), bg),
                               ("BOX", (0, 0), (-1, -1), 0.6, BORDE), ("TOPPADDING", (0, 0), (-1, -1), 4),
                               ("BOTTOMPADDING", (0, 0), (-1, -1), 4)]))
        out += [t, Spacer(1, 3)]
    return out + [Spacer(1, 3)]


def _bloque(b, incluir_baja, stk=False):
    from .tbo_analisis import texto_stock
    rs = b["resumen"]
    tit = escape(f"{b['np']}  ·  {b['desc']}") + ("   <font color='#F28C28'>[CPH]</font>" if b.get("cph") else "")
    cab = Table([[_p(tit, "pmtit"),
                  _p(f"<font color='#C5D0DE'>Equipos {escape(rs['equipos'] or '-')} · {fmt_num(rs['cambios'])} cambios"
                     f" registrados · Alta {b['n_alta']} · Media {b['n_media']}"
                     + (f" · Baja {b['n_baja']}" if incluir_baja else "")
                     + (f" · <b>Stock: {escape(texto_stock(b.get('stock')) or '-')}</b>" if stk else "")
                     + "</font>", "celda")]],
                colWidths=[ANCHO * 0.55, ANCHO * 0.45], rowHeights=[22])
    cab.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), NAVY), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                             ("LEFTPADDING", (0, 0), (0, 0), 8), ("ALIGN", (1, 0), (1, 0), "RIGHT")]))
    ficha = _ficha(b)
    if not b["filas"]:
        return KeepTogether([cab, Spacer(1, 4)] + ficha + [_p("Sin repuestos asociados con la relación seleccionada.",
                                                               "chico"), Spacer(1, 10)])
    filas, extra = [], []
    for i, f in enumerate(b["filas"], start=1):
        st = [_p(escape(texto_stock(f.get("stock"), ubic=False)) + "<br/><font color='#6B7785'>"
                 + escape((f.get("stock") or {}).get("ubic", "")) + "</font>")] if stk else []
        filas.append([_p(escape(f["np"])), _p(escape(f["desc"])), _p(escape(f["tipo"])), fmt_num(f["cantidad"]),
                      f"{fmt_num(f['juntos'])} de {fmt_num(f['cambios'])}", f"{fmt_num((f['pct'] or 0) * 100)}%",
                      _chip(f["relacion"], COL_REL.get(f["relacion"], GRIS))] + st + [Paragraph(escape(f["obs"]), OBS)])
        extra.append(("BACKGROUND", (6, i), (6, i), CLARO_REL.get(f["relacion"], colors.white)))
    enc = ["NP asociado", "Descripción", "Tipo", "Cant.", "Veces juntos", "% coinc.", "Relación"] + \
        (["Stock / ubic."] if stk else []) + ["Observación"]
    anchos = (0.10, 0.17, 0.10, 0.05, 0.08, 0.07, 0.08) + ((0.10, 0.25) if stk else (0.35,))
    t = _tabla(enc, filas, [ANCHO * x for x in anchos], extra + [("VALIGN", (0, 1), (-1, -1), "TOP")])
    if len(filas) <= 3:
        return KeepTogether([cab, Spacer(1, 4)] + ficha + [t, Spacer(1, 12)])
    return [KeepTogether([cab, Spacer(1, 4)] + ficha), t, Spacer(1, 12)]


def exportar_tbo_pdf(r: dict, ruta: str, usuario: str, fuente: str = ""):
    from .tema import dibujar
    logo = ImageReader(dibujar("logo").resize((128, 128)))
    emitido = dt.datetime.now()
    subt = " · ".join(b["np"] for b in r["bloques"])
    pagina = marco_pagina("REPUESTOS ASOCIADOS A TBO", subt,
                          f"Planificación PM · Asociados TBO · {fmt_fecha(emitido)}", usuario, emitido, logo)

    doc = SimpleDocTemplate(ruta, pagesize=PAG, leftMargin=15 * mm, rightMargin=15 * mm, topMargin=95,
                            bottomMargin=45, title="Repuestos asociados a TBO", author=usuario)
    h = _seccion("Resumen")
    h.append(_kpis(r))
    h.append(Spacer(1, 6))
    h.append(_p(f"Relación según el análisis de coincidencias «{escape(fuente)}»: Alta = coincidió en 2 o más cambios, "
                "en al menos el 50 % de los cambios del TBO y 3 veces sobre lo esperable por azar; Media = 2 o más "
                "cambios, al menos 25 % y 2 veces sobre lo esperable.", "chico"))
    h += _seccion("Repuestos asociados por TBO")
    for b in r["bloques"]:
        x = _bloque(b, r["incluir_baja"], bool(r.get("con_stock")))
        h.extend(x if isinstance(x, list) else [x])
    h += _seccion("Consolidado sin duplicados")
    from .tbo_analisis import texto_stock
    stk = bool(r.get("con_stock"))
    filas, extra = [], []
    for i, c in enumerate(r["consolidado"], start=1):
        st = []
        if stk:
            fal = c.get("faltante")
            st = [_p(escape(texto_stock(c.get("stock"), ubic=False)) + "<br/><font color='#6B7785'>"
                     + escape((c.get("stock") or {}).get("ubic", "")) + "</font>"),
                  _chip(fmt_num(fal), colors.HexColor("#D64545")) if fal else ("0" if c.get("stock") else "-")]
            if fal:
                extra.append(("BACKGROUND", (8, i), (8, i), colors.HexColor("#FADBD8")))
        filas.append([_p(escape(c["np"])), _p(escape(c["desc"])), _p(escape(c["tipo"])), fmt_num(c["cantidad"]),
                      _chip(c["relacion"], COL_REL.get(c["relacion"], GRIS)), f"{fmt_num(c['pct_max'] * 100)}%",
                      _p(escape(", ".join(c["tbos"])))] + st)
        extra.append(("BACKGROUND", (4, i), (4, i), CLARO_REL.get(c["relacion"], colors.white)))
    if filas:
        enc = ["NP asociado", "Descripción", "Tipo", "Cantidad total", "Mejor relación", "% máx.", "Se usa en (TBO)"] + \
            (["Stock / ubic.", "Faltante"] if stk else [])
        anchos = (0.12, 0.26, 0.13, 0.09, 0.10, 0.08, 0.22) if not stk else \
            (0.11, 0.22, 0.11, 0.08, 0.09, 0.06, 0.16, 0.10, 0.07)
        h.append(_tabla(enc, filas, [ANCHO * x for x in anchos], extra))
    else:
        h.append(_p("Sin repuestos para mostrar.", "normal"))
    h.append(Spacer(1, 6))
    h.append(_p(f"Cantidad total = suma de las cantidades típicas en cada TBO. Emitido el {emitido:%d-%m-%Y %H:%M}.",
                "chico"))
    doc.build(h, onFirstPage=pagina, onLaterPages=pagina)


__all__ = ["exportar_tbo_pdf"]
