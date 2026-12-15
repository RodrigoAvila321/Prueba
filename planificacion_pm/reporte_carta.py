"""Reporte PDF «Carta de lubricación» de un modelo, con la PM elegida resaltada y sus aceites a cambiar."""
from __future__ import annotations

import datetime as dt
from xml.sax.saxutils import escape

from reportlab.lib import colors
from reportlab.lib.pagesizes import landscape, letter
from reportlab.lib.units import mm
from reportlab.lib.utils import ImageReader
from reportlab.platypus import KeepTogether, SimpleDocTemplate, Spacer, Table, TableStyle

from . import carta
from .resumen_pdf import ACENTO, AZUL, NAVY2, VERDE, _chip, _p, _tabla, marco_pagina
from .util import fmt_fecha, fmt_num

PAG = landscape(letter)
ANCHO = PAG[0] - 2 * 15 * mm
CLARO_PM = colors.HexColor("#FDEBD8")
CLARO_X = colors.HexColor("#DFF3E6")
CLARO_DIAL = colors.HexColor("#DCEAF7")
COMPACTO = [("TOPPADDING", (0, 0), (-1, -1), 1.2), ("BOTTOMPADDING", (0, 0), (-1, -1), 1.6)]


def _seccion(titulo):
    t = Table([["", _p(titulo, "sec")]], colWidths=[4, ANCHO - 4], rowHeights=[20])
    t.setStyle(TableStyle([("BACKGROUND", (0, 0), (0, 0), ACENTO), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                           ("LEFTPADDING", (1, 0), (1, 0), 8)]))
    return [Spacer(1, 8), t, Spacer(1, 6)]


def _litros(v):
    return f"{fmt_num(v)} L" if v is not None else "-"


def exportar_carta_pdf(m: dict, tipo: int, ruta: str, usuario: str, fuente: str = ""):
    from .tema import dibujar
    logo = ImageReader(dibujar("logo").resize((128, 128)))
    emitido = dt.datetime.now()
    r = carta.para_pm(m, tipo)
    pagina = marco_pagina(f"CARTA DE LUBRICACIÓN · {m['modelo']}", f"PM {tipo} resaltada · {m['titulo']}",
                          f"Planificación PM · Carta de lubricación {m['modelo']} · {fmt_fecha(emitido)}", usuario,
                          emitido, logo)
    doc = SimpleDocTemplate(ruta, pagesize=PAG, leftMargin=15 * mm, rightMargin=15 * mm, topMargin=92,
                            bottomMargin=42, title=f"Carta de lubricación {m['modelo']}", author=usuario)
    h = []
    # ---- aceites a cambiar en la PM elegida
    h += _seccion(f"Aceites a cambiar en la PM {tipo} · {len(r['cambios'])} sistemas · {fmt_num(r['total_litros'])} L")
    filas = [[_p(escape(f["sistema"]), "celdab"), _p(escape(f["lubricante"])), f["parte"], _litros(f["cantidad"])]
             for f in r["cambios"]]
    izq = _tabla(["Sistema", "Lubricante", "N° de parte", "Cantidad"], filas or [["-", "-", "-", "-"]],
                 [ANCHO * x for x in (0.20, 0.20, 0.08, 0.08)], COMPACTO + [("ALIGN", (3, 1), (3, -1), "RIGHT")])
    filas_t = [[_p(escape(x["lubricante"]), "celdab"), x["parte"], str(x["sistemas"]), _litros(x["litros"])]
               for x in r["totales"]]
    filas_t.append([_p("<b>TOTAL</b>"), "", str(len(r["cambios"])), _litros(r["total_litros"])])
    der = _tabla(["Total por lubricante", "N° de parte", "Sistemas", "Litros"], filas_t,
                 [ANCHO * x for x in (0.20, 0.08, 0.06, 0.08)],
                 COMPACTO + [("ALIGN", (2, 1), (3, -1), "RIGHT"), ("BACKGROUND", (0, len(filas_t)), (-1, len(filas_t)),
                                                          colors.HexColor("#E3EAF3"))])
    bloque = Table([[izq, der]], colWidths=[ANCHO * 0.57, ANCHO * 0.43])
    bloque.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP"), ("LEFTPADDING", (0, 0), (-1, -1), 0),
                                ("RIGHTPADDING", (0, 0), (0, 0), 10)]))
    h.append(bloque)
    if r["dialisis"]:
        h.append(Spacer(1, 6))
        h.append(_p("<font color='#1F6FB2'><b>Diálisis (no se cambia):</b></font> "
                    + escape(", ".join(f"{f['sistema']} ({f['lubricante']})" for f in r["dialisis"])), "normal"))
    if r["notas"]:
        h.append(_p("<b>Otras indicaciones:</b> " + escape(", ".join(
            f"{f['sistema']}: {f['marcas'][str(tipo)]}" for f in r["notas"])), "normal"))
    # ---- carta completa
    sec = _seccion(f"Carta completa {m['modelo']} · {m['titulo']}")
    tipos = m["tipos"]
    enc = ["Sistema", "Lubricante", "Cantidad", "N° de parte"] + [f"PM {t}" for t in tipos]
    filas, extra = [], []
    col_pm = 4 + tipos.index(tipo) if tipo in tipos else None
    for i, f in enumerate(m["filas"], start=1):
        fila = [_p(escape(f["sistema"]), "celdab"), _p(escape(f["lubricante"])), _litros(f["cantidad"]), f["parte"]]
        for j, t in enumerate(tipos):
            v = f["marcas"].get(str(t), "")
            k = carta.tipo_marca(v)
            c = 4 + j
            if k == "cambio":
                fila.append(_chip("X", VERDE))
                extra.append(("BACKGROUND", (c, i), (c, i), CLARO_X))
            elif k == "dialisis":
                fila.append(_chip("DIÁLISIS", AZUL))
                extra.append(("BACKGROUND", (c, i), (c, i), CLARO_DIAL))
            else:
                fila.append(_p(escape(v)) if v else "")
        if f["color"]:
            extra.append(("BACKGROUND", (1, i), (1, i), colors.HexColor(f["color"])))
        filas.append(fila)
    if col_pm is not None:
        extra += [("BACKGROUND", (col_pm, 0), (col_pm, 0), ACENTO),
                  ("BOX", (col_pm, 0), (col_pm, len(filas)), 2, ACENTO)]
        extra += [("BACKGROUND", (col_pm, i), (col_pm, i), CLARO_PM) for i, f in enumerate(m["filas"], start=1)
                  if not carta.tipo_marca(f["marcas"].get(str(tipo), ""))]
    n = len(tipos)
    anchos = [ANCHO * 0.24, ANCHO * 0.22, ANCHO * 0.08, ANCHO * 0.09] + [ANCHO * 0.37 / n] * n
    extra += COMPACTO + [("ALIGN", (2, 0), (-1, -1), "CENTER")]
    h.append(KeepTogether(sec + [_tabla(enc, filas, anchos, extra)]))
    h.append(Spacer(1, 6))
    h.append(_p("X = se cambia el aceite en esa PM · DIÁLISIS = se dializa el aceite, no se cambia. "
                f"Columna naranja = PM {tipo}. Fuente: {escape(fuente or 'carta de lubricación')}.", "chico"))
    doc.build(h, onFirstPage=pagina, onLaterPages=pagina)
    return r


__all__ = ["exportar_carta_pdf", "NAVY2"]
