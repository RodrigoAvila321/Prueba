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
    """Datos importados por el usuario (si existen) o los incluidos en el programa."""
    d = repo.get_config("tbo_datos") if repo is not None else None
    if d:
        d.setdefault("origen", "importado")
        return d
    from .tbo_datos import DATOS
    return dict(DATOS, origen="incluido")


def etiqueta(t: dict) -> str:
    return f"{t['np']} | {t['desc']}"


def buscar(datos: dict, texto: str) -> list[dict]:
    t = (texto or "").strip().lower()
    return [x for x in datos["tbos"] if not t or t in x["np"].lower() or t in x["desc"].lower()]


def resumen_tbo(datos: dict, np_tbo: str) -> dict:
    regs = [r for r in datos.get("registro", []) if r["np"] == np_tbo]
    asoc = [a for a in datos["asociados"] if a["np_tbo"] == np_tbo]
    equipos = sorted({r["equipo"] for r in regs} | {e.strip() for a in asoc for e in a["equipos"].split(",")
                                                    if e.strip()})
    fechas_i = [r["primero"] for r in regs if r["primero"]]
    fechas_u = [r["ultimo"] for r in regs if r["ultimo"]]
    cambios = sum(r["cambios"] or 0 for r in regs) or max((a["cambios"] or 0 for a in asoc), default=0)
    return {"equipos": ", ".join(equipos), "cambios": cambios, "primero": min(fechas_i) if fechas_i else None,
            "ultimo": max(fechas_u) if fechas_u else None, "estados": ", ".join(sorted({r["estado"] for r in regs
                                                                                       if r["estado"]}))}


def consultar(datos: dict, seleccion: list[str], incluir_baja: bool = False) -> dict:
    """Bloques por TBO y consolidado sin duplicados para los TBO elegidos (máximo 5)."""
    if len(seleccion) > MAX_SELECCION:
        raise ValueError(f"Puede elegir como máximo {MAX_SELECCION} TBO.")
    validas = ("Alta", "Media", "Baja") if incluir_baja else ("Alta", "Media")
    por_np = {t["np"]: t for t in datos["tbos"]}
    bloques = []
    for np_tbo in seleccion:
        filas = [a for a in datos["asociados"] if a["np_tbo"] == np_tbo and a["relacion"] in validas]
        filas.sort(key=lambda a: (ORDEN_REL.get(a["relacion"], 9), -(a["pct"] or 0), -(a["juntos"] or 0), a["np"]))
        t = por_np.get(np_tbo, {"np": np_tbo, "desc": ""})
        bloques.append({"np": np_tbo, "desc": t["desc"], "resumen": resumen_tbo(datos, np_tbo), "filas": filas,
                        "n_alta": sum(1 for f in filas if f["relacion"] == "Alta"),
                        "n_media": sum(1 for f in filas if f["relacion"] == "Media"),
                        "n_baja": sum(1 for f in filas if f["relacion"] == "Baja")})
    cons: OrderedDict = OrderedDict()
    for b in bloques:
        for f in b["filas"]:
            c = cons.setdefault(f["np"], {"np": f["np"], "desc": f["desc"], "tipo": f["tipo"], "cantidad": 0.0,
                                          "relacion": f["relacion"], "tbos": [], "pct_max": 0.0})
            c["cantidad"] += f["cantidad"] or 0
            if ORDEN_REL.get(f["relacion"], 9) < ORDEN_REL.get(c["relacion"], 9):
                c["relacion"] = f["relacion"]
            c["pct_max"] = max(c["pct_max"], f["pct"] or 0)
            if b["np"] not in c["tbos"]:
                c["tbos"].append(b["np"])
    consolidado = sorted(cons.values(), key=lambda c: (ORDEN_REL.get(c["relacion"], 9), -len(c["tbos"]), c["np"]))
    return {"bloques": bloques, "consolidado": consolidado, "incluir_baja": incluir_baja,
            "total_alta": sum(1 for c in consolidado if c["relacion"] == "Alta"),
            "total_media": sum(1 for c in consolidado if c["relacion"] == "Media"),
            "total_baja": sum(1 for c in consolidado if c["relacion"] == "Baja")}
