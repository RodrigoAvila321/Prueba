"""Repuestos asociados a los TBO (análisis de coincidencias del archivo «Repuestos_asociados_TBO.xlsx»).

Los datos vienen incluidos en el programa (tbo_datos.py) y pueden reemplazarse importando un Excel actualizado
con el mismo formato; la versión importada se guarda en la base local (config «tbo_datos»)."""
from __future__ import annotations

import datetime as dt
from collections import OrderedDict

import openpyxl

from .util import es_num

MAX_SELECCION = 5
ORDEN_REL = {"Alta": 0, "Media": 1, "Baja": 2}
CAMPOS = ["np_tbo", "desc_tbo", "equipos", "np", "desc", "tipo", "es_tbo", "juntos", "cambios", "pct",
          "fuera", "veces_esperable", "cantidad", "relacion", "obs"]


def _txt(v) -> str:
    return "" if v is None else str(v).strip()


def _num(v):
    return float(v) if es_num(v) else None


def _filas(ws, desde=5, ncol=15):
    out = []
    for r in range(desde, ws.max_row + 1):
        v = [ws.cell(r, c).value for c in range(1, ncol + 1)]
        if _txt(v[0]):
            out.append(v)
    return out


def leer_excel(ruta) -> dict:
    """Lee el Excel del análisis y devuelve {'tbos', 'asociados', 'registro', 'fuente'}."""
    wb = openpyxl.load_workbook(ruta, data_only=True, read_only=True)
    falta = [h for h in ("Asociados (Alta-Media)", "Listas") if h not in wb.sheetnames]
    if falta:
        raise ValueError(f"El archivo no tiene las hojas {', '.join(falta)} del análisis de repuestos asociados a TBO.")
    wb.close()
    wb = openpyxl.load_workbook(ruta, data_only=True)
    tbos = OrderedDict()
    for r in range(1, wb["Listas"].max_row + 1):
        v = _txt(wb["Listas"].cell(r, 1).value)
        if v:
            np_, _, desc = v.partition(" | ")
            tbos[np_.strip()] = {"np": np_.strip(), "desc": desc.strip()}
    asociados = []
    hojas = ["Asociados (Alta-Media)"] + (["Coincidencias baja"] if "Coincidencias baja" in wb.sheetnames else [])
    for h in hojas:
        for v in _filas(wb[h]):
            f = dict(zip(CAMPOS, v))
            for k in ("juntos", "cambios", "pct", "fuera", "veces_esperable", "cantidad"):
                f[k] = _num(f[k])
            for k in ("np_tbo", "desc_tbo", "equipos", "np", "desc", "tipo", "es_tbo", "relacion", "obs"):
                f[k] = _txt(f[k])
            asociados.append(f)
            tbos.setdefault(f["np_tbo"], {"np": f["np_tbo"], "desc": f["desc_tbo"]})
    registro = []
    if "TBO en Registro" in wb.sheetnames:
        ws = wb["TBO en Registro"]
        for r in range(5, ws.max_row + 1):
            v = [ws.cell(r, c).value for c in range(1, 12)]
            if not _txt(v[1]):
                continue
            fecha = lambda x: x.date().isoformat() if isinstance(x, dt.datetime) else (  # noqa: E731
                x.isoformat() if isinstance(x, dt.date) else None)
            registro.append({"equipo": _txt(v[0]), "np": _txt(v[1]), "np_sup": _txt(v[2]), "desc": _txt(v[3]),
                             "categoria": _txt(v[4]), "estado": _txt(v[5]), "cambios": _num(v[6]),
                             "primero": fecha(v[7]), "ultimo": fecha(v[8]), "n_alta": _num(v[9]),
                             "n_media": _num(v[10])})
    if not asociados:
        raise ValueError("El archivo no tiene repuestos asociados.")
    return {"tbos": list(tbos.values()), "asociados": asociados, "registro": registro,
            "fuente": f"{getattr(ruta, 'name', str(ruta)).split('/')[-1].split(chr(92))[-1]}"}


def cargar(repo) -> dict:
    """Análisis calculado con los archivos cargados (o importado) si existe; si no, el incluido en el programa.
    Agrega a cada TBO la marca CPH y, si se cargó el archivo de procedimientos, sus fichas."""
    from . import tbo_analisis as ta
    d = repo.get_config("tbo_datos") if repo is not None else None
    if d:
        d.setdefault("origen", "importado")
    else:
        from .tbo_datos import DATOS
        d = dict(DATOS, origen="incluido")
    cats = {}
    for r in d.get("registro", []):
        if r.get("categoria"):
            cats.setdefault(r["np"], set()).add(r["categoria"])
    for t in d["tbos"]:
        if "cph" not in t:
            c = cats.get(t["np"], set())
            t["cph"] = any("CPH" in x.upper() for x in c)
            t["categoria"] = next((x for x in c if "CPH" in x.upper()), next(iter(c), ""))
        t.setdefault("alias", [])
        t.setdefault("np_sup", "")
    estados = {}
    for r in d.get("registro", []):
        e = nombre_estado(r.get("estado"))
        if e and r.get("equipo"):
            lst = estados.setdefault(r["np"], OrderedDict()).setdefault(e, [])
            if r["equipo"] not in lst:
                lst.append(r["equipo"])
    for t in d["tbos"]:
        t["estados"] = {e: sorted(eqs) for e, eqs in estados.get(t["np"], {}).items()}
    proc = repo.get_config("tbo_fuente_proc") if repo is not None else None
    idx = ta.indice_procedimientos(proc)
    for t in d["tbos"]:
        t["fichas"] = ta.fichas_de(t, idx)
        t["proc"] = ta.estado_procedimiento(t["fichas"]) if proc else ""
    d["con_proc"] = bool(proc)
    stock = repo.get_config("tbo_fuente_stock") if repo is not None else None
    d["stock_idx"] = ta.indice_stock(stock)
    d["con_stock"] = bool(stock)
    d["stock_fuente"] = (stock or {}).get("fuente", "")
    d["stock_cargado"] = (stock or {}).get("cargado", "")
    for t in d["tbos"]:
        t["stock"] = ta.stock_de(t["np"], d["stock_idx"], t.get("alias", [])) if stock else None
    return d


ESTADOS_TBO = ("Vencido", "Próximo", "OK")
FILTROS_ESTADO = ("Todos", "Vencido o próximo", "Vencido", "Próximo", "OK")
FILTROS_PROC = ("Todos", "Con procedimiento", "Por confirmar", "Sin procedimiento", "Sin registro (—)")
FILTROS_STOCK = ("Todos", "Con stock", "Sin stock", "No está en bodega")


def nombre_estado(v) -> str:
    """«VENCIDO» -> «Vencido», «PRÓXIMO»/«PROXIMO» -> «Próximo», «OK» -> «OK»."""
    t = str(v or "").strip().upper().replace("Ó", "O")
    return {"VENCIDO": "Vencido", "PROXIMO": "Próximo", "OK": "OK"}.get(t, str(v or "").strip().capitalize())


def texto_estado(t: dict) -> str:
    """«Vencido (D10, D11) · Próximo (D14) · OK (D15)», sin jerarquía entre estados."""
    est = t.get("estados") or {}
    orden = [e for e in ESTADOS_TBO if e in est] + [e for e in est if e not in ESTADOS_TBO]
    return " · ".join(f"{e} ({', '.join(est[e])})" for e in orden)


def cumple_estado(t: dict, filtro: str) -> bool:
    est = t.get("estados") or {}
    if not filtro or filtro == "Todos":
        return True
    if filtro == "Vencido o próximo":
        return "Vencido" in est or "Próximo" in est
    return filtro in est


def cumple_proc(t: dict, filtro: str) -> bool:
    if not filtro or filtro == "Todos":
        return True
    sit = {f["situacion"] for f in t.get("fichas", [])}
    if filtro.startswith("Sin registro"):
        return not sit
    return filtro in sit


def etiqueta(t: dict) -> str:
    return f"{t['np']} | {t['desc']}"


def buscar(datos: dict, texto: str, solo_cph: bool = False, estado: str = "Todos",
           proc: str = "Todos", stock: str = "Todos") -> list[dict]:
    """Filtra por texto (N° de parte, supersedido o descripción), CPH, estado en algún equipo, procedimiento y stock."""
    from .tbo_analisis import cumple_stock
    t = (texto or "").strip().lower()
    return [x for x in datos["tbos"]
            if (not solo_cph or x.get("cph")) and cumple_estado(x, estado) and cumple_proc(x, proc)
            and cumple_stock(x.get("stock"), stock)
            and (not t or t in x["np"].lower() or t in x["desc"].lower()
                 or any(t in a.lower() for a in x.get("alias", [])))]


def resumen_tbo(datos: dict, np_tbo: str) -> dict:
    regs = [r for r in datos.get("registro", []) if r["np"] == np_tbo]
    asoc = [a for a in datos["asociados"] if a["np_tbo"] == np_tbo]
    equipos = sorted({r["equipo"] for r in regs} | {e.strip() for a in asoc for e in a["equipos"].split(",")
                                                    if e.strip()})
    fechas_i = [r["primero"] for r in regs if r["primero"]]
    fechas_u = [r["ultimo"] for r in regs if r["ultimo"]]
    por_eq = {}
    for r in regs:                       # un TBO puede aparecer 2 veces en el mismo equipo (izq./der.)
        por_eq[r["equipo"]] = max(por_eq.get(r["equipo"], 0), r["cambios"] or 0)
    cambios = sum(por_eq.values()) or max((a["cambios"] or 0 for a in asoc), default=0)
    return {"equipos": ", ".join(equipos), "cambios": cambios, "primero": min(fechas_i) if fechas_i else None,
            "ultimo": max(fechas_u) if fechas_u else None, "estados": ", ".join(sorted({r["estado"] for r in regs
                                                                                       if r["estado"]}))}


def consultar(datos: dict, seleccion: list[str], incluir_baja: bool = False) -> dict:
    """Bloques por TBO y consolidado sin duplicados para los TBO elegidos (máximo 5)."""
    if len(seleccion) > MAX_SELECCION:
        raise ValueError(f"Puede elegir como máximo {MAX_SELECCION} TBO.")
    from . import tbo_analisis as ta
    validas = ("Alta", "Media", "Baja") if incluir_baja else ("Alta", "Media")
    por_np = {t["np"]: t for t in datos["tbos"]}
    sidx = datos.get("stock_idx") if datos.get("con_stock") else None
    bloques = []
    for np_tbo in seleccion:
        filas = [a for a in datos["asociados"] if a["np_tbo"] == np_tbo and a["relacion"] in validas]
        filas.sort(key=lambda a: (ORDEN_REL.get(a["relacion"], 9), -(a["pct"] or 0), -(a["juntos"] or 0), a["np"]))
        t = por_np.get(np_tbo, {"np": np_tbo, "desc": ""})
        filas = [dict(f, stock=ta.stock_de(f["np"], sidx) if sidx else None) for f in filas]
        bloques.append({"stock": t.get("stock"), "np": np_tbo, "desc": t["desc"], "resumen": resumen_tbo(datos, np_tbo), "filas": filas,
                        "cph": bool(t.get("cph")), "categoria": t.get("categoria", ""), "alias": t.get("alias", []),
                        "fichas": t.get("fichas", []), "con_proc": bool(datos.get("con_proc")),
                        "cambios_tbo": t.get("cambios"),
                        "n_alta": sum(1 for f in filas if f["relacion"] == "Alta"),
                        "n_media": sum(1 for f in filas if f["relacion"] == "Media"),
                        "n_baja": sum(1 for f in filas if f["relacion"] == "Baja")})
    cons: OrderedDict = OrderedDict()
    for b in bloques:
        for f in b["filas"]:
            c = cons.setdefault(f["np"], {"np": f["np"], "desc": f["desc"], "tipo": f["tipo"], "cantidad": 0.0,
                                          "relacion": f["relacion"], "tbos": [], "pct_max": 0.0})
            c["cantidad"] += f["cantidad"] or 0
            c["stock"] = f.get("stock")
            if ORDEN_REL.get(f["relacion"], 9) < ORDEN_REL.get(c["relacion"], 9):
                c["relacion"] = f["relacion"]
            c["pct_max"] = max(c["pct_max"], f["pct"] or 0)
            if b["np"] not in c["tbos"]:
                c["tbos"].append(b["np"])
    consolidado = sorted(cons.values(), key=lambda c: (ORDEN_REL.get(c["relacion"], 9), -len(c["tbos"]), c["np"]))
    for c in consolidado:
        s = c.get("stock")
        c["faltante"] = max(0.0, (c["cantidad"] or 0) - (s["total"] if s else 0)) if s is not None else None
    return {"bloques": bloques, "consolidado": consolidado, "incluir_baja": incluir_baja, "con_stock": bool(sidx),
            "total_alta": sum(1 for c in consolidado if c["relacion"] == "Alta"),
            "total_media": sum(1 for c in consolidado if c["relacion"] == "Media"),
            "total_baja": sum(1 for c in consolidado if c["relacion"] == "Baja")}
