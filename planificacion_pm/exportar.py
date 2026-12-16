"""Exportaciones a Excel (.xlsx): ExportarCompra, ExportarSemanas, ExportarListado y
ExportarSolicitudAnalisis del libro original."""
from __future__ import annotations

import datetime as dt
import io
from collections import OrderedDict

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .motor import Motor, categoria_suelto
from .util import ORIGEN_FUERA, ORIGEN_IND, ORIGEN_NO, ORIGEN_PM, es_num, fmt_fecha, fmt_pct, fmt_tipo

AZUL = "1F3864"
GRIS = "595959"
FMT_N = "#,##0"
FMT_GUION = '#,##0;-#,##0;"-"'
FMT_F = "dd-mm-yyyy"
FMT_PESOS = '"$"#,##0'
FLOTA = "FLOTA"


def _flota(m: Motor) -> str:
    return " · ".join(m.lista_equipos())


def _libro():
    wb = openpyxl.Workbook()
    return wb, wb.active


def _hoja(wb, nombre):
    return wb.create_sheet(nombre)


def _fuente_base(ws, filas: int, cols: int):
    f = Font(name="Arial", size=10)
    for r in ws.iter_rows(min_row=1, max_row=filas, max_col=cols):
        for c in r:
            if c.font == Font() or c.font.name == "Calibri":
                c.font = f


def _titulo(ws, celda: str, texto: str, tam=14):
    ws[celda] = texto
    ws[celda].font = Font(name="Arial", size=tam, bold=True, color=AZUL)


def _nota(ws, celda: str, texto: str, cursiva=False, color=GRIS):
    ws[celda] = texto
    ws[celda].font = Font(name="Arial", size=10, italic=cursiva, color=color)


def formato_tabla(ws, r1: int, c1: int, r2: int, c2: int, filas_total: int = 1):
    """FormatoTabla de VBA: encabezado azul, bordes y fila de total destacada."""
    lado = Side(style="thin", color="BFBFBF")
    borde = Border(left=lado, right=lado, top=lado, bottom=lado)
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cel = ws.cell(r, c)
            cel.border = borde
            h = "center" if c >= c1 + 2 and r > r1 else cel.alignment.horizontal
            cel.alignment = Alignment(vertical="center", horizontal=h, wrap_text=cel.alignment.wrap_text)
            if cel.font.name != "Arial":
                cel.font = Font(name="Arial", size=10)
    for c in range(c1, c2 + 1):
        cel = ws.cell(r1, c)
        cel.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
        cel.fill = PatternFill("solid", fgColor=AZUL)
        cel.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[r1].height = 30
    for r in range(r2 - filas_total + 1, r2 + 1):
        for c in range(c1, c2 + 1):
            cel = ws.cell(r, c)
            cel.font = Font(name="Arial", size=10, bold=True, color=AZUL)
            cel.fill = PatternFill("solid", fgColor="DDEBF7")


def _anchos(ws, anchos: dict):
    for col, w in anchos.items():
        ws.column_dimensions[col].width = w


def _formato_num(ws, r1, c1, r2, c2, fmt):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            ws.cell(r, c).number_format = fmt


def _destacar_tarros(ws, r1, r2, col):
    for r in range(r1, r2 + 1):
        c = ws.cell(r, col)
        c.fill = PatternFill("solid", fgColor="FCE4D6")
        c.font = Font(name="Arial", size=10, bold=True, color="C55A11")


def _cabecera(ws, d1, d2, titulo, linea3, m: Motor, usuario: str, origen: str, extra=""):
    _titulo(ws, "A1", titulo)
    _nota(ws, "A2", extra or f"Período: {fmt_fecha(d1)} al {fmt_fecha(d2)} ({(d2 - d1).days + 1} días)")
    _nota(ws, "A3", linea3)
    _nota(ws, "A4", f"Margen de seguridad: {fmt_pct(m.p['margen'])}  ·  Tarro: {fmt_tipo(m.p['tarro'])} L")
    _nota(ws, "A5", f"Exportado el {dt.datetime.now():%d-%m-%Y %H:%M} por {usuario}  ·  Origen: {origen}")


# =========================================================================== kits
def escribir_kits(ws, m: Motor, ks: dict, campo: str, titulo: str, criterio: str = ""):
    _titulo(ws, "A1", titulo, 13)
    _nota(ws, "A2", (criterio or "Solo PM proyectadas desde hoy.") +
          " Un kit por PM (DR412i PM 500: BG00954918 para D14 y BG01171477 para D15 - D16). "
          "Repuestos sueltos = cantidad por PM × N° de PM.", cursiva=True)
    r0 = 4
    for j, h in enumerate(["N° de kit", "Modelo · PM", "Equipos", "Ubicación", "Cantidad"]):
        ws.cell(r0, 1 + j, h)
    r, tot = r0, 0.0
    for k in ks["kits"]:
        if k[campo] > 0:
            r += 1
            for j, v in enumerate([k["kit"], k["etiqueta"], k["equipos"], k["ubic"], k[campo]]):
                ws.cell(r, 1 + j, v)
            tot += k[campo]
    if r == r0:
        r += 1
        ws.cell(r, 1, "Sin PM proyectadas en este período.")
    r += 1
    ws.cell(r, 1, "TOTAL KITS")
    ws.cell(r, 5, tot)
    formato_tabla(ws, r0, 1, r, 5)
    for rr in range(r0 + 1, r + 1):
        ws.cell(rr, 3).alignment = Alignment(horizontal="left", vertical="center")
    r0 = r + 3
    ws.cell(r0 - 1, 1, "REPUESTOS SUELTOS (adicionales, pedir por separado y tomar de bodega)").font = \
        Font(name="Arial", size=10, bold=True, color=AZUL)
    for j, h in enumerate(["N° de parte", "Ubicación", "Origen", "Cantidad"]):
        ws.cell(r0, 1 + j, h)
    r, tot, n = r0, 0.0, 0
    for x in ks["repuestos"]:
        if x[campo] > 0:
            r += 1
            n += 1
            c = ws.cell(r, 1, str(x["np"]))
            c.number_format = "@"
            ws.cell(r, 2, x["ubic"])
            ws.cell(r, 3, x["origen"])
            ws.cell(r, 4, x[campo])
            tot += x[campo]
    if n == 0:
        r += 1
        ws.cell(r, 1, "Sin repuestos sueltos en este período.")
    r += 1
    ws.cell(r, 1, "TOTAL UNIDADES")
    ws.cell(r, 4, tot)
    formato_tabla(ws, r0, 1, r, 4)
    for rr in range(r0 + 1, r + 1):
        ws.cell(rr, 3).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    _anchos(ws, {"A": 16, "B": 18, "C": 70, "D": 14, "E": 14})


# ================================================================ compra de aceites
def exportar_compra(m: Motor, d1: dt.date, d2: dt.date, ruta: str, usuario: str, origen: str) -> dict:
    per = m.periodo(d1, d2)
    tarro, margen = float(m.p["tarro"]), float(m.p["margen"])
    fin_ej = min(d2, m.hoy)
    wb, ws1 = _libro()
    ws1.title = "Resumen"
    ws2 = _hoja(wb, "Por equipo")
    ws4 = _hoja(wb, "Mes a mes")
    ws3 = _hoja(wb, "PM incluidas")

    # ---- Resumen
    _cabecera(ws1, d1, d2, f"COMPRA DE ACEITES · FLOTA {_flota(m)}", m.texto_tramos(d1, d2), m, usuario, origen)
    hdr = ["N° parte", "Lubricante", "Ejecutado (L)", "Proyectado (L)", "Total período (L)",
           f"Margen {fmt_pct(margen)} (L)", "Total con margen (L)", f"Tarros ({fmt_tipo(tarro)} L)", "Litros sobrantes",
           "Precio unitario (por tarro)", "Total $ (precio × tarros)"]
    for j, h in enumerate(hdr):
        ws1.cell(7, 1 + j, h)
    for i, f in enumerate(per["filas"]):
        r = 8 + i
        for j, v in enumerate([f["parte"], f["nombre"], f["ejec"], f["proy"], f["total"], f["margen"],
                               f["con_margen"], f["tarros"], f["sobrante"], f["precio"], f["valor"]]):
            ws1.cell(r, 1 + j, v)
    r = 8 + len(per["filas"])
    ws1.cell(r, 1, "TOTAL")
    for j in list(range(3, 10)) + [11]:
        ws1.cell(r, j, sum(ws1.cell(k, j).value or 0 for k in range(8, r)))
    ws1.cell(r + 2, 1, f"PM ejecutadas en el período: {per['n_ej_total']}  ·  PM proyectadas: {per['n_pr_total']}"
                       f"  ·  Total: {per['n_ej_total'] + per['n_pr_total']}")
    formato_tabla(ws1, 7, 1, r, 11, 2)
    _formato_num(ws1, 8, 3, r, 9, FMT_N)
    _formato_num(ws1, 8, 10, r, 11, FMT_PESOS)
    _destacar_tarros(ws1, 8, r, 8)
    _destacar_tarros(ws1, 8, r, 11)
    _anchos(ws1, {"A": 12, "B": 32, **{get_column_letter(c): 15 for c in range(3, 10)}, "J": 18, "K": 20})

    # ---- Por equipo
    eqs = per["equipos"]
    _titulo(ws2, "A1", f"LITROS POR EQUIPO (sin margen) · {fmt_fecha(d1)} al {fmt_fecha(d2)}", 13)
    ws2.cell(3, 1, "N° parte")
    ws2.cell(3, 2, "Lubricante")
    for j, eq in enumerate(eqs):
        ws2.cell(3, 3 + j, eq)
    ct = 3 + len(eqs)
    ws2.cell(3, ct, "Total período (L)")
    for i, f in enumerate(per["filas"]):
        r = 4 + i
        ws2.cell(r, 1, f["parte"])
        ws2.cell(r, 2, f["nombre"])
        for j, v in enumerate(f["por_eq"]):
            ws2.cell(r, 3 + j, v)
        ws2.cell(r, ct, f["total"])
    r = 4 + len(per["filas"])
    ws2.cell(r, 1, "TOTAL")
    for j in range(3, ct + 1):
        ws2.cell(r, j, sum(ws2.cell(k, j).value or 0 for k in range(4, r)))
    ws2.cell(r + 1, 2, "N° de PM")
    for j, v in enumerate(per["n_pm"]):
        ws2.cell(r + 1, 3 + j, v)
    ws2.cell(r + 1, ct, sum(per["n_pm"]))
    formato_tabla(ws2, 3, 1, r + 1, ct, 2)
    _formato_num(ws2, 4, 3, r + 1, ct, FMT_N)
    _anchos(ws2, {"A": 12, "B": 32, **{get_column_letter(c): 14 for c in range(3, ct + 1)}})

    # ---- PM incluidas (lubricantes que dependen de las PM)
    pm_partes = [f["parte"] for f in per["filas"] if f["parte"] in m.partes_pm()]
    diarias = [f for f in per["filas"] if f["parte"] not in pm_partes and m.tasa_diaria(f["parte"]) > 0]
    filas = []
    for h in m.hist:
        eq = h["equipo"].strip()
        if eq and h["fecha"] and d1 <= h["fecha"] <= fin_ej:
            modelo = m.modelo_de(eq)
            lit = [m.litros_pm(modelo, h["tipo"], pt) for pt in pm_partes]
            filas.append([h["equipo"], modelo, h["tipo"], h["fecha"], h["horo"], "Ejecutada", *lit, sum(lit)])
    for x in m.proyeccion_flota():
        if d1 <= x["fecha"] <= d2:
            lit = [x["litros"].get(pt, 0.0) for pt in pm_partes]
            filas.append([x["equipo"], x["modelo"], x["tipo"], x["fecha"], x["horo"], "Proyectada", *lit, sum(lit)])
    filas.sort(key=lambda f: (f[3], str(f[0])))
    nP = len(pm_partes)
    for j, h in enumerate(["Equipo", "Modelo", "Tipo PM", "Fecha", "Horómetro", "Estado"]
                          + [f"{pt} (L)" for pt in pm_partes] + ["Total (L)"]):
        ws3.cell(1, 1 + j, h)
    for i, f in enumerate(filas):
        for j, v in enumerate(f):
            ws3.cell(2 + i, 1 + j, v)
    r = len(filas) + 2
    ws3.cell(r, 1, f"TOTAL ({len(filas)} PM)")
    for j in range(7, 8 + nP):
        ws3.cell(r, j, sum(ws3.cell(k, j).value or 0 for k in range(2, r)))
    formato_tabla(ws3, 1, 1, r, 7 + nP)
    _formato_num(ws3, 2, 4, r, 4, FMT_F)
    _formato_num(ws3, 2, 5, r, 5, FMT_N)
    _formato_num(ws3, 2, 7, r, 7 + nP, FMT_GUION)
    _anchos(ws3, {get_column_letter(c): 12 for c in range(1, 8 + nP)})
    suma_l = ws3.cell(r, 7 + nP).value or 0
    if diarias:
        _nota(ws3, f"A{r + 2}", "Consumo diario no asociado a PM (incluido en Resumen, Por equipo y Mes a mes): "
              + "; ".join(f"{f['parte']} {f['nombre']}" for f in diarias) + ".", cursiva=True, color="000000")
    suma_hoja = sum(f["total"] for f in per["filas"] if f["parte"] in pm_partes)
    aviso = ""
    if abs(suma_l - suma_hoja) > 0.5:
        aviso = (f"Atención: la suma de la lista de PM ({suma_l:,.0f} L) no coincide con el total del período "
                 f"({suma_hoja:,.0f} L). Revise PM sin modelo o tipos fuera de la cartilla.")
        _nota(ws3, f"A{r + 3}", aviso, color="C00000")

    # ---- Mes a mes
    partes = per["partes"]
    nL = len(partes)
    primero = d1.replace(day=1)
    nM = (d2.year - d1.year) * 12 + d2.month - d1.month + 1
    _titulo(ws4, "A1", f"DETALLE MES A MES (litros sin margen) · {fmt_fecha(d1)} al {fmt_fecha(d2)}", 13)
    ws4.cell(3, 1, "Mes")
    ws4.cell(3, 2, "PM ejecutadas")
    ws4.cell(3, 3, "PM proyectadas")
    for j, f in enumerate(per["filas"]):
        ws4.cell(3, 4 + j, f"{f['parte']}\n{f['nombre']}")
    ws4.cell(3, 4 + nL, "Total litros")
    for i in range(nM):
        mi = dt.date(primero.year + (primero.month - 1 + i) // 12, (primero.month - 1 + i) % 12 + 1, 1)
        mf = (dt.date(mi.year + mi.month // 12, mi.month % 12 + 1, 1) - dt.timedelta(days=1))
        a, b = max(mi, d1), min(mf, d2)
        de_mes = [f for f in filas if a <= f[3] <= b]
        r = 4 + i
        ws4.cell(r, 1, mi)
        ws4.cell(r, 2, sum(1 for f in de_mes if f[5] == "Ejecutada"))
        ws4.cell(r, 3, sum(1 for f in de_mes if f[5] != "Ejecutada"))
        tot = 0.0
        for j, pt in enumerate(partes):
            if pt in pm_partes:
                k = pm_partes.index(pt)
                v = sum(f[6 + k] for f in de_mes)
            else:
                v = ((b - a).days + 1) * m.tasa_diaria(pt)
            ws4.cell(r, 4 + j, v)
            tot += v
        ws4.cell(r, 4 + nL, tot)
    r = 4 + nM
    ws4.cell(r, 1, "TOTAL")
    for j in range(2, 5 + nL):
        ws4.cell(r, j, sum(ws4.cell(k, j).value or 0 for k in range(4, r)))
    formato_tabla(ws4, 3, 1, r, 4 + nL)
    ws4.row_dimensions[3].height = 42
    _formato_num(ws4, 4, 1, r - 1, 1, "mmmm yyyy")
    for k in range(4, r + 1):
        ws4.cell(k, 1).alignment = Alignment(horizontal="left", vertical="center")
    _formato_num(ws4, 4, 2, r, 4 + nL, FMT_GUION)
    _anchos(ws4, {"A": 16, "B": 11, "C": 11, **{get_column_letter(c): 14 for c in range(4, 5 + nL)}})
    _nota(ws4, f"A{r + 2}", "Meses parciales: solo se cuentan los días dentro del período. El consumo diario usa "
          "los litros por día de la Configuración.", cursiva=True, color="000000")

    # ---- Kits a solicitar
    sem_cfg = m.repo.get_config("periodos", {})
    sem = m.semanas(_f(sem_cfg.get("sem_ini")), sem_cfg.get("sem_n") or 4)
    ks = m.kits_solicitar(per, sem)
    escribir_kits(_hoja(wb, "Kits a solicitar"), m, ks, "n_per",
                  f"KITS A SOLICITAR · PERÍODO {fmt_fecha(d1)} al {fmt_fecha(d2)}")
    wb.active = 0
    wb.save(ruta)
    return dict(per=per, n_pm=len(filas), aviso=aviso)


def _f(s):
    try:
        return dt.date.fromisoformat(s) if s else None
    except ValueError:
        return None


# ================================================================ necesidad neta
def escribir_necesidad_neta(ws, m: Motor, s: dict, nn: dict):
    tarro = fmt_tipo(m.p["tarro"])
    _titulo(ws, "A1", f"NECESIDAD NETA DE ACEITES · {fmt_fecha(s['ini'])} al {fmt_fecha(s['fin'])} "
                      f"({s['n']} {'semana' if s['n'] == 1 else 'semanas'})", 13)
    if nn.get("modo") == "inventario":
        _nota(ws, "A2", f"Plazo desde el {fmt_fecha(s['ini'])} · {s['n']} semana(s) · descontando el inventario "
              "ingresado (stock en bodega, solicitado pendiente y en tránsito a faena).")
        _nota(ws, "A3", f"Disponible = stock (L) + (solicitado + en tránsito) × {tarro} L. Necesidad con margen = consumo del "
              f"plazo + margen {fmt_pct(m.p['margen'])}. Falta comprar = necesidad con margen − disponible (0 si alcanza). "
              f"Tarros a pedir = falta comprar / {tarro} L, redondeado hacia arriba.")
        hdr = ["N° parte", "Lubricante", "Consumo del plazo (L)", f"+ Margen {fmt_pct(m.p['margen'])} (L)",
               "Necesidad del plazo con margen (L)", "Tarros sin descontar",
               "Stock en bodega (L)", "Solicitado pendiente (tarros)", "En tránsito a faena (tarros)",
               "Disponible (L)", "Falta comprar (L)", "Tarros a pedir", "Tarros ahorrados",
               "Precio unitario (por tarro)", "Total $ (precio × tarros a pedir)"]
        claves = ["parte", "nombre", "consumo_plazo", "margen", "necesidad", "tarros_brutos", "stock", "solicitado",
                  "transito", "disponible", "neta", "tarros", "ahorro", "precio", "valor"]
        _tabla_neta(ws, m, nn, hdr, claves)
        return
    if nn["hay"]:
        _nota(ws, "A2", f"① Proyección anterior: {fmt_fecha(nn['ant_ini'])} al {fmt_fecha(nn['ant_fin'])}   ·   "
              f"② Proyección actual desde el {fmt_fecha(s['ini'])}   ·   ③ {s['n']} semana(s)   ·   "
              f"{nn['solape']} día(s) en común")
        _nota(ws, "A3", f"Saldo disponible = tarros pedidos en la proyección anterior × {tarro} L − consumo entre el "
              f"{fmt_fecha(nn['ant_ini'])} y el {fmt_fecha(nn['fin_cons'])} (PM ejecutadas + proyectadas + consumo diario).")
        _nota(ws, "A4", f"Necesidad con margen = consumo del plazo + margen {fmt_pct(m.p['margen'])}. Falta comprar = "
              f"necesidad con margen − saldo disponible (0 si alcanza). Tarros a pedir = falta comprar / {tarro} L, "
              "redondeado hacia arriba. Así no se vuelve a pedir lo que ya cubría el pedido anterior.")
    else:
        _nota(ws, "A2", "Sin proyección anterior: lo que falta comprar es la necesidad del plazo con margen "
              f"(consumo del plazo + margen {fmt_pct(m.p['margen'])}).")
    hdr = ["N° parte", "Lubricante", "Consumo del plazo (L)", f"+ Margen {fmt_pct(m.p['margen'])} (L)",
           "Necesidad del plazo con margen (L)", "Tarros sin descontar",
           "Tarros pedidos en la proyección anterior", f"Litros pedidos (tarros × {tarro} L)",
           "Consumo desde la proyección anterior (L)", "Saldo disponible (L)", "Falta comprar (L)",
           "Tarros a pedir", "Tarros ahorrados", "Precio unitario (por tarro)", "Total $ (precio × tarros a pedir)"]
    claves = ["parte", "nombre", "consumo_plazo", "margen", "necesidad", "tarros_brutos", "tarros_ant", "pedido_ant",
              "consumo", "saldo", "neta", "tarros", "ahorro", "precio", "valor"]
    _tabla_neta(ws, m, nn, hdr, claves)


def _tabla_neta(ws, m: Motor, nn: dict, hdr: list, claves: list):
    r0 = 6
    for j, h in enumerate(hdr):
        ws.cell(r0, 1 + j, h)
    for i, f in enumerate(nn["filas"]):
        for j, k in enumerate(claves):
            ws.cell(r0 + 1 + i, 1 + j, f[k])
    r = r0 + 1 + len(nn["filas"])
    nc = len(claves)
    c_prec, c_val, c_tar = 1 + claves.index("precio"), 1 + claves.index("valor"), 1 + claves.index("tarros")
    ws.cell(r, 1, "TOTAL")
    for j in range(3, nc + 1):
        if j != c_prec:
            ws.cell(r, j, sum(ws.cell(k, j).value or 0 for k in range(r0 + 1, r)))
    formato_tabla(ws, r0, 1, r, nc)
    ws.row_dimensions[r0].height = 46
    _formato_num(ws, r0 + 1, 3, r, c_prec - 1, FMT_N)
    _formato_num(ws, r0 + 1, c_prec, r, nc, FMT_PESOS)
    _destacar_tarros(ws, r0 + 1, r, c_tar)
    _destacar_tarros(ws, r0 + 1, r, c_val)
    _nota(ws, f"A{r + 2}", f"Sin descontar: {sum(f['tarros_brutos'] for f in nn['filas'])} tarros · "
          f"${nn['total_bruto']:,.0f}".replace(",", ".") + f"   ·   Con descuento: {nn['total_tarros']} tarros · "
          f"${nn['total_valor']:,.0f}".replace(",", ".") + f"   ·   Ahorro: {nn['total_ahorro']} tarro(s) · "
          f"${nn['total_bruto'] - nn['total_valor']:,.0f}".replace(",", "."), color="000000")
    _anchos(ws, {"A": 12, "B": 32, **{get_column_letter(c): 15 for c in range(3, c_prec)},
                 get_column_letter(c_prec): 18, get_column_letter(c_val): 22})


# ================================================================ pedido (inventario y necesidad neta)
def escribir_calculo_pedido(ws, m: Motor, s: dict, nn: dict):
    """Hoja «Cálculo del pedido»: consumo final del plazo → margen → necesidad → disponible → falta → tarros → $."""
    c = m.calculo_pedido(s, nn)
    inv = c["modo"] == "inventario"
    t = fmt_tipo(c["tarro"])
    _titulo(ws, "A1", f"CÁLCULO DEL PEDIDO · {fmt_fecha(s['ini'])} al {fmt_fecha(s['fin'])}", 13)
    ws["A2"] = c["nota"]
    ws["A2"].font = Font(name="Arial", size=10, italic=True, color=GRIS)
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    hdr = ["N° parte", "Lubricante", "Consumo final del plazo (L)", f"+ Margen {fmt_pct(c['margen'])} (L)",
           "= Necesidad (L)"] + (["Stock hoy (L)", "En camino (L)"] if inv else []) + \
          ["− Disponible (L)" if inv else "− Saldo anterior (L)", "Queda (+) / falta (−) sin margen (L)",
           "= Falta (L)", f"Tarros a pedir ({t} L)", "Precio unitario", "Total $"]
    nc = len(hdr)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=nc)
    ws.row_dimensions[2].height = 58
    for j, h in enumerate(hdr, start=1):
        ws.cell(4, j, h)
    for i, f in enumerate(c["filas"], start=5):
        vals = [f["parte"], f["nombre"], f["consumo"], f["margen"], f["necesidad"]] + \
            ([f["stock"], f["camino"]] if inv else []) + \
            [f["disponible"], f["queda"], f["falta"], f["tarros"], f["precio"], f["valor"]]
        for j, v in enumerate(vals, start=1):
            ws.cell(i, j, v)
    fin = 5 + len(c["filas"])
    tt = c["total"]
    vals = ["TOTAL", "", tt["consumo"], tt["margen"], tt["necesidad"]] + ([tt["stock"], tt["camino"]] if inv else []) + \
        [tt["disponible"], tt["queda"], tt["falta"], tt["tarros"], None, tt["valor"]]
    for j, v in enumerate(vals, start=1):
        ws.cell(fin, j, v)
    formato_tabla(ws, 4, 1, fin, nc)
    _formato_num(ws, 5, 3, fin, nc - 3, "#,##0")
    _formato_num(ws, 5, nc - 1, fin, nc, '"$"#,##0')
    cq = nc - 4                                    # columna «Queda / falta»
    for r in range(5, fin + 1):
        v = ws.cell(r, cq).value or 0
        ws.cell(r, cq).fill = PatternFill("solid", fgColor="DFF3E6" if v >= 0 else "FADBD8")
        ws.cell(r, cq).font = Font(name="Arial", size=10, bold=True, color="1D6B3D" if v >= 0 else "A12A2A")
        ws.cell(r, cq).number_format = '+#,##0;-#,##0;0'
    ws.row_dimensions[4].height = 34
    anch = {"A": 11, "B": 30}
    for j in range(3, nc + 1):
        anch[get_column_letter(j)] = 15
    _anchos(ws, anch)
    ws.freeze_panes = "C5"
    return c


def exportar_pedido(m: Motor, ini: dt.date, n: int, ruta: str, usuario: str) -> dict:
    """Excel de una hoja con el inventario ingresado y lo que hay que pedir (tarros, precio y total $)."""
    s = m.semanas(ini, n)
    per_cfg = m.repo.get_config("periodos", {})
    nn = m.necesidad_neta(s, _f(per_cfg.get("ant_desde")), _f(per_cfg.get("ant_hasta")))
    wb, ws = _libro()
    ws.title = "Pedido"
    escribir_necesidad_neta(ws, m, s, nn)
    _titulo(ws, "A1", f"PEDIDO DE ACEITES · {fmt_fecha(s['ini'])} al {fmt_fecha(s['fin'])} "
                      f"({s['n']} {'semana' if s['n'] == 1 else 'semanas'})", 13)
    _nota(ws, "A5", f"Emitido el {dt.datetime.now():%d-%m-%Y %H:%M} por {usuario}  ·  Tarros a pedir: "
          f"{nn['total_tarros']}  ·  Total: ${nn['total_valor']:,.0f}".replace(",", "."))
    ws.freeze_panes = "C7"
    escribir_calculo_pedido(_hoja(wb, "Cálculo del pedido"), m, s, nn)
    wb.save(ruta)
    return dict(sem=s, nn=nn)


# ================================================================ aceites por semanas
def exportar_semanas(m: Motor, ini: dt.date, n: int, ruta: str, usuario: str, origen: str) -> dict:
    s = m.semanas(ini, n)
    d1, d2, n = s["ini"], s["fin"], s["n"]
    tarro, margen = float(m.p["tarro"]), float(m.p["margen"])
    eqs, partes = s["equipos"], s["partes"]
    nE, nL = len(eqs), len(partes)
    wb, ws1 = _libro()
    ws1.title = "Resumen"
    ws2 = _hoja(wb, "Semana a semana")
    ws3 = _hoja(wb, "PM incluidas")
    diarias = [pt for pt in partes if m.tasa_diaria(pt) > 0 and pt not in m.partes_pm()]
    sem_txt = f"{n} {'semana' if n == 1 else 'semanas'}"
    _cabecera(ws1, d1, d2, f"ACEITES POR SEMANAS · FLOTA {_flota(m)}",
              ("PM ejecutadas (Historial) hasta hoy + PM proyectadas desde hoy" if d1 <= m.hoy else "PM proyectadas")
              + (". " + ", ".join(f"{pt} {m.nombre_parte(pt).replace(' (consumo diario)', '')}" for pt in diarias)
                 + " suma su consumo diario por cada día del plazo." if diarias else "."),
              m, usuario, origen, extra=f"Plazo: {fmt_fecha(d1)} al {fmt_fecha(d2)} ({sem_txt}, {7 * n} días)")
    hdr = ["N° parte", "Lubricante", *eqs, "Total plazo (L)", f"Margen {fmt_pct(margen)} (L)", "Total con margen (L)",
           f"Tarros ({fmt_tipo(tarro)} L)", "Litros sobrantes", "Precio unitario (por tarro)",
           "Total $ (precio × tarros)"]
    for j, h in enumerate(hdr):
        ws1.cell(7, 1 + j, h)
    for i, f in enumerate(s["filas"]):
        r = 8 + i
        vals = [f["parte"], f["nombre"], *f["por_eq"], f["total"], f["margen"], f["con_margen"], f["tarros"],
                f["sobrante"], f["precio"], f["valor"]]
        for j, v in enumerate(vals):
            ws1.cell(r, 1 + j, v)
    r = 8 + nL
    nc = len(hdr)
    ws1.cell(r, 1, "TOTAL")
    for j in range(3, nc + 1):
        if j != nc - 1:
            ws1.cell(r, j, sum(ws1.cell(k, j).value or 0 for k in range(8, r)))
    ws1.cell(r + 1, 2, "N° de PM proyectadas")
    for j, v in enumerate(s["n_pm"]):
        ws1.cell(r + 1, 3 + j, v)
    ws1.cell(r + 1, 3 + nE, s["n_pm_total"])
    formato_tabla(ws1, 7, 1, r + 1, nc, 2)
    _formato_num(ws1, 8, 3, r + 1, nc - 2, FMT_N)
    _formato_num(ws1, 8, nc - 1, r, nc, FMT_PESOS)
    _destacar_tarros(ws1, 8, r, nc - 3)
    _destacar_tarros(ws1, 8, r, nc)
    _anchos(ws1, {"A": 12, "B": 32, **{get_column_letter(c): 14 for c in range(3, nc + 1)},
                  get_column_letter(nc - 1): 18, get_column_letter(nc): 20})

    # ---- Necesidad neta (descontando la proyección anterior)
    per_cfg = m.repo.get_config("periodos", {})
    a1, a2 = _f(per_cfg.get("ant_desde")), _f(per_cfg.get("ant_hasta"))
    nn = m.necesidad_neta(s, a1, a2)
    escribir_necesidad_neta(wb.create_sheet("Necesidad neta", 1), m, s, nn)
    escribir_calculo_pedido(wb.create_sheet("Cálculo del pedido", 2), m, s, nn)

    # ---- Semana a semana
    _titulo(ws2, "A1", f"SEMANA A SEMANA (litros sin margen) · {fmt_fecha(d1)} al {fmt_fecha(d2)}", 13)
    _nota(ws2, "A2", "Columnas de equipos: PM del equipo en la semana (tipo · fecha); «(ejec.)» = registrada en el "
          "Historial; «(+1)» indica una segunda PM en la misma semana.", cursiva=True)
    hdr = ["Semana", "Período", "Sem. ISO", *eqs, "N° PM", *partes, "Total (L)"]
    for j, h in enumerate(hdr):
        ws2.cell(4, 1 + j, h)
    for i, w in enumerate(s["semanas"]):
        vals = [w["sem"], w["periodo"], w["iso"], *w["celdas"], w["n_pm"], *[w["litros"][pt] for pt in partes],
                w["total"]]
        for j, v in enumerate(vals):
            ws2.cell(5 + i, 1 + j, v)
    r = 5 + n
    ws2.cell(r, 1, "TOTAL")
    for j, v in enumerate(s["n_pm"]):
        ws2.cell(r, 4 + j, f"{v} PM")
    c_npm = 4 + nE
    for j in range(c_npm, len(hdr) + 1):
        ws2.cell(r, j, sum(ws2.cell(k, j).value or 0 for k in range(5, r)))
    formato_tabla(ws2, 4, 1, r, len(hdr))
    ws2.row_dimensions[4].height = 42
    _formato_num(ws2, 5, c_npm + 1, r, len(hdr), FMT_GUION)
    for k in range(5, r + 1):
        ws2.cell(k, 2).alignment = Alignment(horizontal="left", vertical="center")
    _anchos(ws2, {"A": 9, "B": 22, "C": 10, **{get_column_letter(c): 17 for c in range(4, c_npm)},
                  **{get_column_letter(c): 13 for c in range(c_npm, len(hdr) + 1)}})

    # ---- PM incluidas
    pm_partes = m.partes_pm()
    nP = len(pm_partes)
    fin_ej = min(d2, m.hoy)
    filas = []
    for h in m.hist:
        if h["equipo"].strip() and h["fecha"] and d1 <= h["fecha"] <= fin_ej:
            nw = (h["fecha"] - d1).days // 7 + 1
            lit = [m.litros_pm(h["modelo"], h["tipo"], pt) for pt in pm_partes]
            filas.append([nw, s["semanas"][nw - 1]["iso"], "Ejecutada", h["equipo"], h["modelo"], h["tipo"],
                          h["fecha"], h["horo"], *lit, sum(lit)])
    for x in s["proyectadas"]:
        lit = [x["litros"].get(pt, 0.0) for pt in pm_partes]
        filas.append([x["sem"], s["semanas"][x["sem"] - 1]["iso"], "Proyectada", x["equipo"], x["modelo"], x["tipo"],
                      x["fecha"], x["horo"], *lit, sum(lit)])
    filas.sort(key=lambda f: (f[6], str(f[3])))
    _titulo(ws3, "A1", f"PM DEL PLAZO (ejecutadas hasta hoy + proyectadas) · {fmt_fecha(d1)} al {fmt_fecha(d2)}", 13)
    for j, h in enumerate(["Semana", "Sem. ISO", "Estado", "Equipo", "Modelo", "Tipo PM", "Fecha", "Horómetro"]
                          + [f"{pt} (L)" for pt in pm_partes] + ["Total (L)"]):
        ws3.cell(3, 1 + j, h)
    for i, f in enumerate(filas):
        for j, v in enumerate(f):
            ws3.cell(4 + i, 1 + j, v)
    r = len(filas) + 4
    ws3.cell(r, 1, f"TOTAL ({len(filas)} PM)")
    for j in range(9, 10 + nP):
        ws3.cell(r, j, sum(ws3.cell(k, j).value or 0 for k in range(4, r)))
    formato_tabla(ws3, 3, 1, r, 9 + nP)
    _formato_num(ws3, 4, 7, r, 7, FMT_F)
    _formato_num(ws3, 4, 8, r, 8, FMT_N)
    _formato_num(ws3, 4, 9, r, 9 + nP, FMT_GUION)
    _anchos(ws3, {get_column_letter(c): 12 for c in range(1, 10 + nP)})
    if diarias:
        _nota(ws3, f"A{r + 2}", "Consumo diario no asociado a PM (incluido en Resumen y Semana a semana): "
              + "; ".join(f"{pt} {m.nombre_parte(pt).replace('(consumo diario)', '').strip()}" for pt in diarias) + ".",
              cursiva=True, color="000000")
    suma_pm = ws3.cell(r, 9 + nP).value or 0
    tot_hoja = sum(f["total"] for f in s["filas"] if f["parte"] in pm_partes)
    aviso = ""
    if abs(suma_pm - tot_hoja) > 0.5:
        aviso = (f"Atención: la suma de la lista de PM ({suma_pm:,.0f} L) no coincide con el total del plazo sin "
                 f"consumo diario ({tot_hoja:,.0f} L). Revise la cartilla de consumo en Configuración.")
        _nota(ws3, f"A{r + 3}", aviso, color="C00000")

    # ---- Kits a solicitar
    per_cfg = m.repo.get_config("periodos", {})
    per = m.periodo(_f(per_cfg.get("desde")), _f(per_cfg.get("hasta")))
    ks = m.kits_solicitar(per, s)
    escribir_kits(_hoja(wb, "Kits a solicitar"), m, ks, "n_sem",
                  f"KITS A SOLICITAR · PLAZO {fmt_fecha(d1)} al {fmt_fecha(d2)} ({sem_txt})",
                  "PM ejecutadas (Historial) hasta hoy + PM proyectadas desde hoy.")
    wb.active = 0
    wb.save(ruta)
    return dict(sem=s, n_pm=len(filas), aviso=aviso)


# ======================================================= listado de repuestos (Kits PM)
def exportar_listado(m: Motor, ruta: str, origen: str) -> dict:
    cuadros = m.cuadros_kit()
    if not cuadros:
        raise ValueError("La tabla «Kits PM» no tiene kits.")
    cols = list(cuadros.values())
    mt: dict = {}
    for c in cols:
        mt[(c["modelo"], c["tipo"])] = mt.get((c["modelo"], c["tipo"]), 0) + 1
    hdr_s, hdr_c = [], []
    for c in cols:
        s = f"PM {fmt_tipo(c['tipo'])}"
        if mt[(c["modelo"], c["tipo"])] > 1:
            s += f" ({c['equipos_limpio']})"
        hdr_s.append(s)
        hdr_c.append(f"{c['modelo']} {s}")
    rep: OrderedDict = OrderedDict()
    cat = "suelto"
    for ci, c in enumerate(cols):
        for ln in c["lineas"]:
            tl = ln["tipo_linea"]
            if tl == "SUB":
                cat = "kit" if ln["linea"] == 1 else categoria_suelto(ln["com"])
            elif tl in ("KIT", "ADIC") and ln["np"]:
                r = rep.setdefault(ln["np"], dict(q=[0.0] * len(cols), rol=[[] for _ in cols], ub=[]))
                if es_num(ln["cant"]):
                    r["q"][ci] += float(ln["cant"])
                rol = "kit" if tl == "KIT" else cat
                if rol not in r["rol"][ci]:
                    r["rol"][ci].append(rol)
                u = (ln["ubic"] or "").strip()
                if u and u != "-" and u not in r["ub"]:
                    r["ub"].append(u)
    orden = sorted(rep)
    wb, ws = _libro()
    ws.title = "Listado"
    _titulo(ws, "A1", "LISTADO DE REPUESTOS Y KITS SIN DUPLICADOS · KITS PM")
    _nota(ws, "A2", f"Generado el {dt.datetime.now():%d-%m-%Y %H:%M} desde «Kits PM» de {origen}. Cantidad por PM = "
          "unidades que usa una PM de ese tipo (caja del kit + repuestos sueltos).")
    _nota(ws, "A3", f"{len(cols)} kits · {len(orden)} repuestos")
    for j, h in enumerate(["N° de parte", "Tipo", "Descripción", "Ubicación", "Dónde se usa", *hdr_c]):
        ws.cell(5, 1 + j, h)
    r = 5
    for ci, c in enumerate(cols):
        r += 1
        ws.cell(r, 1, c["kit"]).number_format = "@"
        ws.cell(r, 2, "Kit")
        ws.cell(r, 3, f"Kit {hdr_c[ci]}")
        ws.cell(r, 4, c["ubic_kit"])
        ws.cell(r, 5, f"{hdr_c[ci]} · equipos {c['equipos_limpio']}")
        ws.cell(r, 6 + ci, 1)
        for cc in range(1, 6 + len(cols)):
            ws.cell(r, cc).fill = PatternFill("solid", fgColor="DDEBF7")
    for np_ in orden:
        x = rep[np_]
        r += 1
        ub = list(x["ub"])
        if "SIN UBIC." in ub and len(ub) > 1:
            ub.remove("SIN UBIC.")
        modelos: OrderedDict = OrderedDict()
        for ci, c in enumerate(cols):
            if x["rol"][ci]:
                t = f"{hdr_s[ci]} ({' + '.join(x['rol'][ci])})"
                modelos[c["modelo"]] = (modelos[c["modelo"]] + ", " + t) if c["modelo"] in modelos else t
        ws.cell(r, 1, np_).number_format = "@"
        ws.cell(r, 2, "Repuesto")
        if np_ in m.descripciones:
            ws.cell(r, 3, m.descripciones[np_])
        ws.cell(r, 4, " / ".join(ub))
        ws.cell(r, 5, "; ".join(f"{k}: {v}" for k, v in modelos.items()))
        for ci, q in enumerate(x["q"]):
            if q:
                ws.cell(r, 6 + ci, q)
    nc = 5 + len(cols)
    lado = Side(style="thin", color="BFBFBF")
    for rr in range(5, r + 1):
        for cc in range(1, nc + 1):
            cel = ws.cell(rr, cc)
            cel.border = Border(left=lado, right=lado, top=lado, bottom=lado)
            h = "center" if cc in (1, 2, 4) or cc >= 6 else None
            cel.alignment = Alignment(vertical="center", horizontal=h, wrap_text=(cc == 5 or rr == 5))
            cel.font = Font(name="Arial", size=10, bold=(cc == 1 and rr > 5))
    for cc in range(1, nc + 1):
        cel = ws.cell(5, cc)
        cel.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
        cel.fill = PatternFill("solid", fgColor=AZUL)
        cel.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[5].height = 32
    _anchos(ws, {"A": 14, "B": 10, "C": 36, "D": 16, "E": 70,
                 **{get_column_letter(c): 11 for c in range(6, nc + 1)}})
    ws.auto_filter.ref = f"A5:{get_column_letter(nc)}{r}"
    ws.freeze_panes = "B6"
    wb.save(ruta)
    return dict(n_kits=len(cols), n_rep=len(orden))


# ======================================================== solicitud de análisis
def _fecha_de(v):
    if isinstance(v, dt.datetime):
        return v.date()
    return v if isinstance(v, dt.date) else None


def cambios_posteriores(m: Motor, eq: str) -> tuple[dict, dict]:
    """Última PM ejecutada del equipo y, por componente (en minúsculas), el cambio de aceite individual
    más reciente registrado después de esa PM."""
    filas = m.hist_eq.get(eq, [])
    if not filas:
        raise ValueError(f"El equipo {eq} no tiene PM ejecutadas en el Historial.")
    ult = max(filas, key=lambda f: f["id"])
    horo_pm = float(ult["horo"] or 0)
    seq_pm = max((a["seq"] for a in m.ac if a["id_pm"] == ult["id"] and a.get("seq") is not None), default=0)
    post: dict = {}
    for a in m.ac:
        if a["equipo"].strip() != eq or a["origen"] != ORIGEN_IND or not es_num(a["horo"]):
            continue
        h = float(a["horo"])
        if h < horo_pm or (h == horo_pm and (a.get("seq") or 0) <= seq_pm):
            continue
        clave = (a["comp"] or "").strip().lower()
        previo = post.get(clave)
        if previo is None or (h, a.get("seq") or 0) > (float(previo["horo"]), previo.get("seq") or 0):
            post[clave] = a
    return ult, post


def exportar_solicitud(m: Motor, eq: str, ruta: str) -> dict:
    """«Actualizar solicitud de aceites». Con cambios individuales posteriores a la última PM, marca SI solo
    esos aceites (horómetro del cambio y horas del aceite retirado); el resto va en NO con las horas
    acumuladas hasta el horómetro de hoy. Sin cambios posteriores, la solicitud es la de la última PM
    (como el libro original)."""
    modelo = m.modelo_de(eq)
    datos = m.repo.plantilla(modelo)
    if not datos:
        raise ValueError(f"No se encontró el formato de la solicitud para el modelo «{modelo}». "
                         "Impórtelo desde Configuración > Importar formato.")
    ult, post = cambios_posteriores(m, eq)
    id_pm, tipo, fecha, horo = ult["id"], ult["tipo"], ult["fecha"], float(ult["horo"] or 0)
    actualizada = bool(post)
    hoy = m.hoy
    horo_hoy = m.estado(eq)["horo_hoy"] if actualizada else None
    wb = openpyxl.load_workbook(io.BytesIO(datos))
    ws = wb.worksheets[0]
    ws.title = f"Solicitud {eq}"[:31]
    n_si = n_filas = 0
    detalle = []
    r = 7
    while str(ws.cell(r, 6).value or "").strip():
        comp = str(ws.cell(r, 16).value or "").strip()
        if actualizada:
            camb = post.get(comp.lower())
            if camb is not None:
                n_si += 1
                ws.cell(r, 7, "SI")
                horo_fila = float(camb["horo"])
                horas = camb["horas_ac"] if camb["horas_ac"] not in (None, "") else "Sin registro"
                f = _fecha_de(camb["reg_el"])
                detalle.append(f"{comp} a {horo_fila:,.0f} h".replace(",", ".") + (f" el {fmt_fecha(f)}" if f else ""))
            else:
                ws.cell(r, 7, "NO")
                u = m.ultimo_horo_aceite(eq, comp)
                horo_fila = horo_hoy
                horas = horo_hoy - u if u > 0 and es_num(horo_hoy) else "Sin registro"
        else:
            encontrado, origen, horas_pm, u = False, "", None, 0.0
            for a in m.ac:
                if a["equipo"].strip() == eq and (a["comp"] or "").strip().lower() == comp.lower():
                    if a["id_pm"] == id_pm:
                        encontrado, origen, horas_pm = True, a["origen"], a["horas_ac"]
                    if a["origen"] != ORIGEN_NO and es_num(a["horo"]) and u < a["horo"] <= horo:
                        u = float(a["horo"])
            horo_fila = horo
            if encontrado and origen in (ORIGEN_PM, ORIGEN_FUERA):
                n_si += 1
                ws.cell(r, 7, "SI")
                horas = horas_pm if horas_pm not in (None, "") else ("Sin registro" if u > 0 else "Sin cambio anterior")
            else:
                ws.cell(r, 7, "NO")
                horas = horo - u if u > 0 else "Sin registro"
        ws.cell(r, 5, eq)
        ws.cell(r, 8, horo_fila)
        ws.cell(r, 9, horas)
        ws.cell(r, 10, horas)
        ws.cell(r, 11, hoy)
        for c in (8, 9, 10):
            ws.cell(r, c).number_format = FMT_N
        ws.cell(r, 11).number_format = FMT_F
        n_filas += 1
        r += 1
    for rr in range(1, ws.max_row + 1):
        ws.cell(rr, 16).value = None
    ws.column_dimensions["P"].hidden = True
    comentario = (f"PM {fmt_tipo(tipo)} ejecutada el {fmt_fecha(fecha)} · horómetro "
                  f"{horo:,.0f} h".replace(",", "."))
    if detalle:
        comentario += ". Cambios posteriores: " + "; ".join(detalle)
    for rr in range(1, 81):
        b = str(ws.cell(rr, 2).value or "")
        if "cantidad de muestras" in b.lower():
            ws.cell(rr, 4, n_si)
        if "fecha de env" in b.lower():
            ws.cell(rr, 4, hoy).number_format = FMT_F
        if "comentarios generales" in str(ws.cell(rr, 7).value or "").lower():
            c = ws.cell(rr + 1, 7, comentario)
            c.alignment = Alignment(horizontal="left", vertical=c.alignment.vertical, wrap_text=c.alignment.wrap_text)
    wb.save(ruta)
    return dict(tipo=tipo, fecha=fecha, horo=horo, n_si=n_si, n_filas=n_filas, actualizada=actualizada,
                detalle=detalle, horo_hoy=horo_hoy)


# ======================================================== asociados TBO
COLOR_PROC = {"Con procedimiento": ("DFF3E6", "1D6B3D"), "Por confirmar": ("FFF1CC", "7A5200"),
              "Sin procedimiento": ("FADBD8", "8E1B1B")}


def _ficha_proc_excel(ws, fila: int, b: dict) -> int:
    """Escribe la ficha de procedimiento del TBO desde `fila`; devuelve la fila siguiente libre."""
    from .tbo_analisis import lineas_ficha
    if not b.get("con_proc"):
        return fila
    if not b.get("fichas"):
        _nota(ws, f"A{fila}", "Procedimiento: — no figura en «NP vencidos y próximos».", cursiva=True)
        return fila + 1
    for f in b["fichas"]:
        bg, fg = COLOR_PROC.get(f["situacion"], ("ECEFF3", "333333"))
        c = ws.cell(fila, 1, f"PROCEDIMIENTO: {f['situacion'].upper()}")
        c.fill = PatternFill("solid", fgColor=bg)
        c.font = Font(name="Arial", size=10, bold=True, color=fg)
        ws.cell(fila, 2, f"Flota {f.get('flota', '-')}" + (f" · {f['estado']}" if f.get("estado") else "")
                + (f" · {fmt_tipo(f['horas'])} h restantes" if es_num(f.get("horas")) else "")).font = \
            Font(name="Arial", size=10, bold=True)
        fila += 1
        for et, v in lineas_ficha(f):
            ws.cell(fila, 1, et).font = Font(name="Arial", size=9, bold=True, color="6B7785")
            c = ws.cell(fila, 2, v)
            c.font = Font(name="Arial", size=9)
            c.alignment = Alignment(wrap_text=False, vertical="top")
            fila += 1
    return fila


def exportar_tbo_excel(r: dict, ruta: str, usuario: str):
    """Excel con el consolidado sin duplicados y el detalle por TBO (resultado de tbo.consultar)."""
    color = {"Alta": ("DFF3E6", "1D6B3D"), "Media": ("FFF1CC", "7A5200"), "Baja": ("ECEFF3", "595959")}

    def pintar_rel(ws, fila, col, rel):
        bg, fg = color.get(rel, ("FFFFFF", "000000"))
        c = ws.cell(fila, col)
        c.fill = PatternFill("solid", fgColor=bg)
        c.font = Font(name="Arial", size=10, bold=True, color=fg)

    wb, ws = _libro()
    ws.title = "Consolidado"
    tbos_txt = " · ".join(f"{b['np']} {b['desc']}" + (" (CPH)" if b.get("cph") else "") for b in r["bloques"])
    _titulo(ws, "A1", "REPUESTOS ASOCIADOS A TBO · CONSOLIDADO SIN DUPLICADOS")
    _nota(ws, "A2", f"TBO: {tbos_txt}")
    _nota(ws, "A3", "Relación: Alta y Media" + (" y Baja" if r["incluir_baja"] else "") + ". Cantidad total = suma de "
          "las cantidades típicas en cada TBO; si un repuesto se repite se muestra su mejor relación.")
    _nota(ws, "A4", f"Exportado el {dt.datetime.now():%d-%m-%Y %H:%M} por {usuario}")
    from .tbo_analisis import texto_stock
    stk = bool(r.get("con_stock"))
    hdr = ["NP asociado", "Descripción", "Tipo de repuesto", "Cantidad total", "Mejor relación",
           "% máx. de coincidencia", "Se usa en (TBO)"] + (["Stock bodega", "Ubicación", "Faltante"] if stk else [])
    ncol = len(hdr)
    for j, h in enumerate(hdr):
        ws.cell(6, 1 + j, h)
    rojo = PatternFill("solid", fgColor="FADBD8")
    for i, c in enumerate(r["consolidado"]):
        fila = 7 + i
        extra = []
        if stk:
            st = c.get("stock")
            extra = [texto_stock(st, ubic=False), (st or {}).get("ubic", ""), c.get("faltante")]
        for j, v in enumerate([c["np"], c["desc"], c["tipo"], c["cantidad"], c["relacion"], c["pct_max"],
                               ", ".join(c["tbos"])] + extra):
            ws.cell(fila, 1 + j, v)
        ws.cell(fila, 1).number_format = "@"
        pintar_rel(ws, fila, 5, c["relacion"])
    r_tot = 7 + len(r["consolidado"])
    ws.cell(r_tot, 1, f"TOTAL ({len(r['consolidado'])} repuestos · Alta {r['total_alta']} · Media {r['total_media']}"
            + (f" · Baja {r['total_baja']}" if r["incluir_baja"] else "") + ")")
    ws.cell(r_tot, 4, sum(c["cantidad"] for c in r["consolidado"]))
    if stk:
        ws.cell(r_tot, 10, sum(c.get("faltante") or 0 for c in r["consolidado"]))
    formato_tabla(ws, 6, 1, r_tot, ncol)
    for k in range(7, r_tot):
        pintar_rel(ws, k, 5, ws.cell(k, 5).value)
        ws.cell(k, 7).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        if stk and (ws.cell(k, 10).value or 0) > 0:
            ws.cell(k, 10).fill = rojo
            ws.cell(k, 10).font = Font(name="Arial", size=10, bold=True, color="A12A2A")
    _formato_num(ws, 7, 4, r_tot, 4, '#,##0.##')
    _formato_num(ws, 7, 6, r_tot - 1, 6, "0%")
    if stk:
        _formato_num(ws, 7, 10, r_tot, 10, '#,##0.##')
    _anchos(ws, {"A": 16, "B": 36, "C": 22, "D": 14, "E": 14, "F": 16, "G": 48, "H": 18, "I": 12, "J": 11})
    ws.freeze_panes = "A7"

    ws2 = _hoja(wb, "Por TBO")
    _titulo(ws2, "A1", "REPUESTOS ASOCIADOS POR TBO", 13)
    hdr = ["NP asociado", "Descripción", "Tipo de repuesto", "Cantidad típica", "Veces juntos", "Cambios del TBO",
           "% de coincidencia", "Veces sobre lo esperable", "Relación"] + (["Stock bodega", "Ubicación"] if stk else []) \
        + ["Observación"]
    n2 = len(hdr)
    fila = 3
    for b in r["bloques"]:
        rs = b["resumen"]
        c = ws2.cell(fila, 1, f"{b['np']} · {b['desc']}" + ("   [CPH]" if b.get("cph") else "")
                     + (f"   {b['categoria']}" if b.get("categoria") else ""))
        c.font = Font(name="Arial", size=12, bold=True, color="FFFFFF")
        for col in range(1, n2 + 1):
            ws2.cell(fila, col).fill = PatternFill("solid", fgColor=AZUL)
        _nota(ws2, f"A{fila + 1}", f"Equipos: {rs['equipos'] or '-'} · Cambios registrados: {fmt_tipo(rs['cambios'])}"
              + (f" · {fmt_fecha(rs['primero'])} a {fmt_fecha(rs['ultimo'])}" if rs["primero"] else "")
              + f" · Alta {b['n_alta']} · Media {b['n_media']}" + (f" · Baja {b['n_baja']}" if r["incluir_baja"]
                                                                  else "")
              + (f" · Stock en bodega del TBO: {texto_stock(b.get('stock')) or '-'}" if stk else ""))
        fila += 2
        fila = _ficha_proc_excel(ws2, fila, b)
        fila += 1
        if not b["filas"]:
            _nota(ws2, f"A{fila - 1}", "Sin repuestos asociados con la relación seleccionada.", cursiva=True)
            fila += 1
            continue
        for j, h in enumerate(hdr):
            ws2.cell(fila, 1 + j, h)
        for i, f in enumerate(b["filas"]):
            k = fila + 1 + i
            extra = [texto_stock(f.get("stock"), ubic=False), (f.get("stock") or {}).get("ubic", "")] if stk else []
            for j, v in enumerate([f["np"], f["desc"], f["tipo"], f["cantidad"], f["juntos"], f["cambios"], f["pct"],
                                   f["veces_esperable"], f["relacion"]] + extra + [f["obs"]]):
                ws2.cell(k, 1 + j, v)
            ws2.cell(k, 1).number_format = "@"
        fin = fila + len(b["filas"])
        formato_tabla(ws2, fila, 1, fin, n2, 0)
        for k in range(fila + 1, fin + 1):
            pintar_rel(ws2, k, 9, ws2.cell(k, 9).value)
            ws2.cell(k, n2).alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            ws2.row_dimensions[k].height = 64
        _formato_num(ws2, fila + 1, 7, fin, 7, "0%")
        _formato_num(ws2, fila + 1, 8, fin, 8, "#,##0.0")
        fila = fin + 3
    _anchos(ws2, {"A": 16, "B": 32, "C": 20, "D": 11, "E": 10, "F": 11, "G": 12, "H": 12, "I": 10, "J": 80}
            if not stk else {"A": 16, "B": 32, "C": 20, "D": 11, "E": 10, "F": 11, "G": 12, "H": 12, "I": 10,
                             "J": 16, "K": 11, "L": 80})
    wb.active = 0
    wb.save(ruta)
