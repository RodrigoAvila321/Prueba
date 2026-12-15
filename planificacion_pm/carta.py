"""Carta de lubricación: qué aceites se cambian en cada tipo de PM, por modelo.

Los datos vienen incluidos en el programa (carta_datos.py, tomados de la cartilla «Libro1») y pueden
reemplazarse importando un Excel con el mismo formato; la versión importada se guarda en la base local
(config «carta_datos»)."""
from __future__ import annotations

from collections import OrderedDict

import openpyxl

from .util import es_num

TITULO = "CARTILLA DE MANTENIMIENTO"


def _txt(v) -> str:
    return "" if v is None else " ".join(str(v).split())


def _color(c) -> str:
    """Color de relleno de la celda (#RRGGBB) o "" si no tiene / es un color de tema."""
    try:
        if c.fill is None or c.fill.fill_type != "solid":
            return ""
        rgb = c.fill.fgColor.rgb
    except Exception:
        return ""
    if not isinstance(rgb, str) or len(rgb) != 8 or rgb[2:].upper() in ("FFFFFF", "000000"):
        return ""
    return "#" + rgb[2:].upper()


def clave_modelo(m: str) -> str:
    return "".join(str(m or "").split()).lower()


def tipo_marca(v: str) -> str:
    """'cambio' (X), 'dialisis' o 'nota' (otro texto); "" si la celda está vacía."""
    t = _txt(v).upper()
    if not t:
        return ""
    if t == "X":
        return "cambio"
    if "DIALISIS" in t.replace("Á", "A"):
        return "dialisis"
    return "nota"


def leer_excel(ruta) -> dict:
    """Busca en todas las hojas los bloques «CARTILLA DE MANTENIMIENTO <modelo>» y devuelve
    {'modelos': [{'modelo', 'titulo', 'tipos', 'filas'}], 'fuente'}."""
    wb = openpyxl.load_workbook(ruta, data_only=True)
    modelos = OrderedDict()
    for ws in wb.worksheets:
        r = 1
        while r <= ws.max_row:
            a = _txt(ws.cell(r, 1).value)
            if not a.upper().startswith(TITULO):
                r += 1
                continue
            modelo = a[len(TITULO):].strip()
            titulo = _txt(ws.cell(r + 1, 2).value) or f"Cambio de aceites {modelo}"
            # fila de encabezados (SISTEMA | LUBRICANTES | CANTIDAD | N° parte | tipos de PM…)
            enc = next((k for k in range(r + 1, min(r + 5, ws.max_row) + 1)
                        if _txt(ws.cell(k, 1).value).upper() == "SISTEMA"), None)
            if enc is None:
                r += 1
                continue
            cols_tipo = []
            for c in range(5, ws.max_column + 1):
                v = ws.cell(enc, c).value
                if es_num(v):
                    cols_tipo.append((c, int(float(v))))
            filas = []
            k = enc + 1
            while k <= ws.max_row:
                sis = _txt(ws.cell(k, 1).value)
                if not sis or sis.upper().startswith(TITULO):
                    break
                cant = ws.cell(k, 3).value
                filas.append({
                    "sistema": sis, "lubricante": _txt(ws.cell(k, 2).value),
                    "cantidad": float(cant) if es_num(cant) else None, "parte": _txt(ws.cell(k, 4).value),
                    "color": _color(ws.cell(k, 2)),
                    "marcas": {str(t): _txt(ws.cell(k, c).value) for c, t in cols_tipo}})
                k += 1
            if filas and cols_tipo:
                modelos[clave_modelo(modelo)] = {"modelo": modelo, "titulo": titulo,
                                                 "tipos": [t for _, t in cols_tipo], "filas": filas}
            r = k
    if not modelos:
        raise ValueError("No se encontró ninguna cartilla. Cada carta debe tener un título "
                         f"«{TITULO} <modelo>» y una fila de encabezados que empiece con «SISTEMA».")
    nombre = getattr(ruta, "name", str(ruta)).replace("\\", "/").split("/")[-1]
    return {"modelos": list(modelos.values()), "fuente": nombre}


def cargar(repo) -> dict:
    """Carta importada por el usuario (si existe) o la incluida en el programa."""
    d = repo.get_config("carta_datos") if repo is not None else None
    if d:
        return dict(d, origen="importado")
    from .carta_datos import DATOS
    return dict(DATOS, origen="incluido")


def modelo(datos: dict, nombre: str) -> dict | None:
    k = clave_modelo(nombre)
    return next((m for m in datos["modelos"] if clave_modelo(m["modelo"]) == k), None)


def para_pm(m: dict, tipo: int) -> dict:
    """Aceites que se cambian (X), los de diálisis y otras notas en la PM `tipo`, con litros por lubricante."""
    t = str(int(tipo))
    cambios, dialisis, notas = [], [], []
    for f in m["filas"]:
        marca = tipo_marca(f["marcas"].get(t, ""))
        if marca == "cambio":
            cambios.append(f)
        elif marca == "dialisis":
            dialisis.append(f)
        elif marca == "nota":
            notas.append(f)
    tot = OrderedDict()
    for f in cambios:
        clave = (f["lubricante"].upper(), f["parte"])
        x = tot.setdefault(clave, {"lubricante": f["lubricante"], "parte": f["parte"], "litros": 0.0, "sistemas": 0})
        x["litros"] += f["cantidad"] or 0
        x["sistemas"] += 1
    totales = sorted(tot.values(), key=lambda x: (x["parte"], x["lubricante"]))
    return {"modelo": m["modelo"], "tipo": int(tipo), "cambios": cambios, "dialisis": dialisis, "notas": notas,
            "totales": totales, "total_litros": sum(x["litros"] for x in totales)}


def tipo_sugerido(m: dict, tipo) -> int:
    """El tipo de PM pedido si está en la carta; si no, el más cercano por debajo (o el primero)."""
    tipos = m["tipos"]
    if es_num(tipo) and int(float(tipo)) in tipos:
        return int(float(tipo))
    if es_num(tipo):
        menores = [t for t in tipos if t <= float(tipo)]
        if menores:
            return max(menores)
    return tipos[0]
