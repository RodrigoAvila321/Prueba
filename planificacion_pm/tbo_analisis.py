"""Análisis de repuestos asociados a los TBO a partir de los archivos de la faena.

- «Registro total de consumos» (.xlsm/.xlsx): hoja «Registro» (FECHA, N/P, DESCRIPCION, CANTIDAD, EQUIPO) y hoja
  «CPH» (N° de parte original y supersedido).
- «Proyección TBO»: hoja «Proyección» (un renglón por equipo y N° de parte TBO).
- «NP vencidos y próximos con procedimientos»: hojas «Con procedimiento», «Por confirmar» y «Sin procedimiento».

Regla de coincidencia (la misma del análisis original): un repuesto coincide con un cambio del TBO si se consumió
el mismo día y en el mismo equipo. Alta = 2 o más coincidencias, en al menos el 50 % de los cambios y 3 veces sobre
lo esperable por azar; Media = 2 o más, al menos 25 % y 2 veces sobre lo esperable; el resto, Baja.

Los datos cargados se guardan solo en la base local (config «tbo_fuente_*» y el resultado en «tbo_datos»)."""
from __future__ import annotations

import datetime as dt
import re
import statistics
from collections import Counter, OrderedDict, defaultdict

import openpyxl

from .util import es_num

ESTADOS_PROC = ("Con procedimiento", "Por confirmar", "Sin procedimiento")
HOJAS_PROC = {"Con procedimiento": "con", "Por confirmar": "por", "Sin procedimiento": "sin"}


# ------------------------------------------------------------------ utilidades
def np_txt(v) -> str:
    """N° de parte como texto (Excel puede guardar 504801 como número)."""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip().upper()


def _txt(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return " ".join(str(v).split())


def _fecha(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    return None


def equipo_txt(v) -> str:
    """10 -> «D10»; «d16» -> «D16»; textos como «SIN EQUIPO» quedan tal cual."""
    t = _txt(v).upper()
    if re.fullmatch(r"\d+", t):
        return f"D{t}"
    return t


def _nombre(ruta) -> str:
    return str(getattr(ruta, "name", ruta)).replace("\\", "/").split("/")[-1]


def _encabezados(ws, fila_max=10, requeridos=()):
    """Busca la fila de encabezados (la primera que contiene todos los `requeridos`) y devuelve (fila, {texto: col})."""
    for r in range(1, fila_max + 1):
        vals = {_txt(ws.cell(r, c).value).lower(): c for c in range(1, ws.max_column + 1) if ws.cell(r, c).value}
        if all(any(q in k for k in vals) for q in requeridos):
            return r, vals
    raise ValueError(f"No se encontró la fila de encabezados ({', '.join(requeridos)}) en la hoja «{ws.title}».")


def _col(cols: dict, *claves) -> int | None:
    for q in claves:
        for k, c in cols.items():
            if q in k:
                return c
    return None


# ------------------------------------------------------------------ lectura de archivos
def leer_registro(ruta) -> dict:
    wb = openpyxl.load_workbook(ruta, data_only=True, read_only=True)
    if "Registro" not in wb.sheetnames:
        raise ValueError("El archivo no tiene la hoja «Registro» (registro total de consumos).")
    ws = wb["Registro"]
    filas_iter = ws.iter_rows(values_only=True)
    enc = [_txt(x).lower() for x in next(filas_iter)]

    def idx(*claves):
        for q in claves:
            for i, k in enumerate(enc):
                if q == k or q in k:
                    return i
        raise ValueError(f"La hoja «Registro» no tiene la columna {claves[0].upper()}.")
    i_f, i_np, i_d, i_c, i_e = idx("fecha"), idx("n/p", "n° parte", "np"), idx("descrip"), idx("cantidad"), idx("equipo")
    filas = []
    for r in filas_iter:
        if not r or len(r) <= max(i_f, i_np, i_d, i_c, i_e):
            continue
        np_, f = np_txt(r[i_np]), _fecha(r[i_f])
        if not np_ or f is None:
            continue
        cant = float(r[i_c]) if es_num(r[i_c]) else 1.0
        filas.append([f.isoformat(), np_, _txt(r[i_d]), cant, equipo_txt(r[i_e])])
    cph = []
    if "CPH" in wb.sheetnames:
        for r in wb["CPH"].iter_rows(min_row=2, values_only=True):
            if r and np_txt(r[0]):
                cph.append([np_txt(r[0]), np_txt(r[1]) if len(r) > 1 else "", _txt(r[2]) if len(r) > 2 else ""])
    wb.close()
    if not filas:
        raise ValueError("La hoja «Registro» no tiene consumos con fecha y N° de parte.")
    return {"filas": filas, "cph": cph, "fuente": _nombre(ruta)}


def leer_proyeccion(ruta) -> dict:
    wb = openpyxl.load_workbook(ruta, data_only=True, read_only=True)
    if "Proyección" not in wb.sheetnames:
        raise ValueError("El archivo no tiene la hoja «Proyección» (proyección de TBO / overhaul de la flota).")
    wb.close()
    wb = openpyxl.load_workbook(ruta, data_only=True)
    ws = wb["Proyección"]
    fila_enc, cols = _encabezados(ws, 10, ("equipo", "parte", "descrip"))
    c_eq, c_tipo = _col(cols, "equipo"), _col(cols, "tipo equipo")
    c_np = next((c for k, c in cols.items() if "parte" in k and "supers" not in k), None)
    c_sup = _col(cols, "supersedido")
    c_desc, c_cat = _col(cols, "descrip"), _col(cols, "categor")
    c_est = _col(cols, "estado\nproyectado", "estado proyectado")
    c_rest = _col(cols, "horas\nrestantes", "horas restantes")
    c_vida = _col(cols, "vida")
    c_fecha = _col(cols, "fecha estimada")
    filas = []
    for r in range(fila_enc + 1, ws.max_row + 1):
        np_ = np_txt(ws.cell(r, c_np).value)
        if not np_:
            continue
        g = lambda c: ws.cell(r, c).value if c else None  # noqa: E731
        f = _fecha(g(c_fecha))
        filas.append({"equipo": equipo_txt(g(c_eq)), "tipo_eq": _txt(g(c_tipo)), "np": np_, "np_sup": np_txt(g(c_sup)),
                      "desc": _txt(g(c_desc)), "categoria": _txt(g(c_cat)), "estado": _txt(g(c_est)),
                      "horas_rest": float(g(c_rest)) if es_num(g(c_rest)) else None,
                      "vida": float(g(c_vida)) if es_num(g(c_vida)) else None,
                      "fecha_prox": f.isoformat() if f else None})
    if not filas:
        raise ValueError("La hoja «Proyección» no tiene N° de parte.")
    return {"filas": filas, "fuente": _nombre(ruta)}


def leer_procedimientos(ruta) -> dict:
    wb = openpyxl.load_workbook(ruta, data_only=True)
    falta = [h for h in HOJAS_PROC if h not in wb.sheetnames]
    if len(falta) == len(HOJAS_PROC):
        raise ValueError("El archivo no tiene las hojas «Con procedimiento», «Por confirmar» ni «Sin procedimiento».")
    campos = {  # clave -> textos posibles del encabezado
        "flota": ("flota",), "np": ("np",), "np_sup": ("supersedido",), "desc": ("descrip",), "estado": ("estado",),
        "horas": ("horas restantes",), "procedimiento": ("procedimiento candidato", "procedimiento"),
        "seccion": ("sección", "seccion"), "accion": ("acción", "accion"), "cita": ("cita",),
        "observacion": ("observ",), "carpeta": ("carpeta",), "duda": ("duda",), "que_confirmar": ("qué confirmar", "que confirmar"),
        "valido": ("válido", "valido"), "comentario": ("comentario",), "motivo": ("motivo",)}
    out = []
    for hoja, est in ((h, h) for h in HOJAS_PROC if h in wb.sheetnames):
        ws = wb[hoja]
        fila_enc, cols = _encabezados(ws, 10, ("np", "descrip"))
        mapa = {}
        for clave, textos in campos.items():
            for t in textos:
                c = next((c for k, c in cols.items() if (k == t if clave == "np" else t in k)
                          and c not in mapa.values()), None)
                if clave == "np_sup":
                    c = next((c for k, c in cols.items() if "supersedido" in k), None)
                if c:
                    mapa[clave] = c
                    break
        for r in range(fila_enc + 1, ws.max_row + 1):
            np_ = np_txt(ws.cell(r, mapa["np"]).value) if "np" in mapa else ""
            if not np_:
                continue
            d = {"situacion": est}
            for clave, c in mapa.items():
                v = ws.cell(r, c).value
                d[clave] = np_txt(v) if clave in ("np", "np_sup") else (float(v) if clave == "horas" and es_num(v)
                                                                        else _txt(v))
            out.append(d)
    if not out:
        raise ValueError("No se encontraron N° de parte en las hojas de procedimientos.")
    return {"filas": out, "fuente": _nombre(ruta)}


# ------------------------------------------------------------------ clasificación de repuestos
_SELLO = ("O-RING", "ORING", "SEAL", "GASKET", "WIPER", "EMPAQUETADURA", "U-SEAL", "SELLO", "RETEN")
_FIJ = ("CAPSCREW", "SCREW", "BOLT", "WASHER", "LOCKWASHER", "NUT", "PIN", "CIRCLIP", "RETAINING RING", "STUD",
        "CLEVIS", "RIVET", "KEY,", "PERNO", "TUERCA", "GOLILLA")
_CONEX = ("CLAMP", "HOSE", "ADAPTER", "ELBOW", "FITTING", "COUPLING", "CONNECTOR", "UNION", "TEE", "NIPPLE",
          "QUICK", "EXTENSION", "MANGUERA", "ABRAZADERA")
_CONS = ("FILTER", "ELEMENT", "BREATHER", "MOBIL", "15W40", "GREASE", "OIL", "LUBE", "COOLANT", "FILTRO", "ACEITE")


def clasificar(desc: str, es_tbo: bool) -> str:
    if es_tbo:
        return "Otro TBO"
    d = " " + desc.upper() + " "
    primera = re.split(r"[ ,]", desc.upper().strip())[0] if desc.strip() else ""

    def hay(palabras):
        return any(re.search(r"(?<![A-Z])" + re.escape(p.strip(",")) + r"(?![A-Z])", d) for p in palabras)
    if hay(_CONS) and not hay(("PUMP", "COOLER", "MOTOR")):
        return "Consumible PM"
    if hay(_SELLO):
        return "Sello"
    if primera in ("SCREW", "CAPSCREW", "BOLT", "WASHER", "NUT", "PIN", "CIRCLIP", "LOCKWASHER", "STUD") or hay(_FIJ[:6]):
        return "Fijación"
    if hay(_CONEX):
        return "Conexión"
    if hay(_FIJ):
        return "Fijación"
    return "Pieza del conjunto"


_FRASE_TIPO = {
    "Fijación": "Es un elemento de fijación (perno, tuerca, golilla, pasador): se suele renovar al desmontar y montar "
                "el componente.",
    "Sello": "Es un sello: se renueva cada vez que se abre el conjunto.",
    "Conexión": "Es una conexión (manguera, abrazadera, adaptador) que se interviene al desmontar el componente.",
    "Consumible PM": "Es un consumible de mantención (filtro, lubricante); puede coincidir por una PM hecha el mismo "
                     "día más que por el TBO.",
    "Otro TBO": "Es otro componente TBO: se cambió en la misma intervención (cambio conjunto o reparación mayor).",
    "Pieza del conjunto": "Es otra pieza que se interviene junto al TBO (del mismo conjunto o del mismo trabajo); "
                          "revisar en el detalle por evento si corresponde al mismo sistema.",
}
_CONCLUSION = {"Alta": "repuesto asociado; conviene incluirlo en el BKL/kit del TBO.",
               "Media": "posible asociado; confirmar con el técnico si se requiere siempre.",
               "Baja": "coincidencia débil o casual."}


def relacion(juntos: int, pct: float, lift: float) -> str:
    if juntos >= 2 and pct >= 0.5 and lift >= 3:
        return "Alta"
    if juntos >= 2 and pct >= 0.25 and lift >= 2:
        return "Media"
    return "Baja"


def _fmt(x) -> str:
    return f"{x:,.0f}".replace(",", ".") if abs(x - round(x)) < 0.05 else f"{x:,.1f}".replace(",", "X").replace(
        ".", ",").replace("X", ".")


# ------------------------------------------------------------------ análisis
def analizar(registro: dict, proyeccion: dict) -> dict:
    """Recalcula TBO, repuestos asociados y resumen por equipo. Devuelve el formato de tbo.cargar()."""
    proy = proyeccion["filas"]
    # TBO (N° de parte únicos) y sus alias (supersedidos de la proyección y de la hoja CPH)
    tbos: OrderedDict = OrderedDict()
    for f in proy:
        t = tbos.setdefault(f["np"], {"np": f["np"], "desc": f["desc"], "np_sup": "", "categorias": [], "equipos": []})
        if f["np_sup"] and not t["np_sup"]:
            t["np_sup"] = f["np_sup"]
        if f["categoria"] and f["categoria"] not in t["categorias"]:
            t["categorias"].append(f["categoria"])
        if f["equipo"] and f["equipo"] not in t["equipos"]:
            t["equipos"].append(f["equipo"])
    alias = {np_: {np_} for np_ in tbos}
    for np_, t in tbos.items():
        if t["np_sup"]:
            alias[np_].add(t["np_sup"])
    cph_np = set()
    for a, b, _ in registro.get("cph", []):
        cph_np.update(x for x in (a, b) if x)
        for np_ in tbos:
            if a in alias[np_] and b:
                alias[np_].add(b)
            elif b in alias[np_] and a:
                alias[np_].add(a)
    de_alias = {}
    for np_, als in alias.items():
        for x in als:
            de_alias.setdefault(x, np_)
    for np_, t in tbos.items():
        t["cph"] = any("CPH" in c.upper() for c in t["categorias"]) or bool(alias[np_] & cph_np)
        cats = t.pop("categorias")
        t["categoria"] = next((c for c in cats if "CPH" in c.upper()), cats[0] if cats else ("CPH" if t["cph"] else ""))
        t["alias"] = sorted(alias[np_] - {np_})
    # consumos por (equipo, día)
    dia = defaultdict(lambda: defaultdict(float))          # (eq, fecha) -> {np: cantidad}
    desc_np: dict = {}
    dias_np = defaultdict(set)                              # np -> {(eq, fecha)}
    dias_eq = defaultdict(set)                              # eq -> {fecha}
    for fecha, np_, desc, cant, eq in registro["filas"]:
        if not eq or eq.startswith("SIN"):
            continue
        k = (eq, fecha)
        dia[k][np_] += cant
        dias_np[np_].add(k)
        dias_eq[eq].add(fecha)
        if desc:
            desc_np[np_] = desc
    asociados, resumen_eq = [], []
    for np_tbo, t in tbos.items():
        als = alias[np_tbo]
        eventos = sorted({k for x in als for k in dias_np.get(x, ())}, key=lambda k: (k[1], k[0]))
        cambios = len(eventos)
        t["cambios"] = cambios
        equipos = sorted({k[0] for k in eventos})
        # resumen por equipo (proyección + registro)
        for f in (p for p in proy if p["np"] == np_tbo):
            ev = [k for k in eventos if k[0] == f["equipo"]]
            resumen_eq.append({"equipo": f["equipo"], "np": np_tbo, "np_sup": f["np_sup"], "desc": f["desc"],
                               "categoria": f["categoria"], "estado": f["estado"], "cambios": float(len(ev)),
                               "primero": ev[0][1] if ev else None, "ultimo": ev[-1][1] if ev else None,
                               "horas_rest": f["horas_rest"], "fecha_prox": f["fecha_prox"]})
        if not cambios:
            continue
        n_dias = sum(len(dias_eq[e]) for e in equipos) or 1
        juntos = defaultdict(list)                          # np -> [(evento, cantidad)]
        for k in eventos:
            for np_, cant in dia[k].items():
                if np_ in als:
                    continue
                juntos[np_].append((k, cant))
        for np_, lst in juntos.items():
            j = len(lst)
            d_p = sum(1 for k in dias_np[np_] if k[0] in equipos)
            fuera = max(0, d_p - j)
            pct = j / cambios
            base = d_p / n_dias if n_dias else 0
            lift = pct / base if base else 0.0
            rel = relacion(j, pct, lift)
            es_tbo = np_ in de_alias
            tipo = clasificar(desc_np.get(np_, ""), es_tbo)
            cant = statistics.median(c for _, c in lst)
            obs = (f"Se consumió el mismo día y en el mismo equipo que el TBO en {j} de {cambios} cambios "
                   f"({pct * 100:.0f}%). Aparece {_fmt(lift)} veces más de lo esperable por azar (fuera de esos días "
                   f"se consumió {fuera} {'vez' if fuera == 1 else 'veces'}). {_FRASE_TIPO[tipo]} "
                   f"Conclusión: {_CONCLUSION[rel]}")
            asociados.append({"np_tbo": np_tbo, "desc_tbo": t["desc"], "equipos": ", ".join(sorted({k[0] for k, _ in lst})),
                              "np": np_, "desc": desc_np.get(np_, ""), "tipo": tipo, "es_tbo": "Sí" if es_tbo else "No",
                              "juntos": float(j), "cambios": float(cambios), "pct": pct, "fuera": float(fuera),
                              "veces_esperable": round(lift, 1), "cantidad": float(round(cant, 2)), "relacion": rel,
                              "obs": obs})
    cuenta = defaultdict(Counter)
    for a in asociados:
        cuenta[a["np_tbo"]][a["relacion"]] += 1
    for r in resumen_eq:
        r["n_alta"] = float(cuenta[r["np"]]["Alta"])
        r["n_media"] = float(cuenta[r["np"]]["Media"])
    fechas = [f[0] for f in registro["filas"]]
    return {"tbos": list(tbos.values()), "asociados": asociados, "registro": resumen_eq,
            "fuente": f"{proyeccion['fuente']} + {registro['fuente']}", "origen": "calculado",
            "periodo": [min(fechas), max(fechas)] if fechas else None,
            "calculado": dt.datetime.now().replace(microsecond=0).isoformat(sep=" ")}


# ------------------------------------------------------------------ procedimientos
def indice_procedimientos(proc: dict | None) -> dict:
    """N° de parte (y su supersedido) -> lista de fichas de procedimiento (una por flota y situación)."""
    idx = defaultdict(list)
    for f in (proc or {}).get("filas", []):
        for clave in {f.get("np", ""), f.get("np_sup", "")} - {""}:
            idx[clave].append(f)
    return idx


def fichas_de(tbo: dict, idx: dict) -> list[dict]:
    vistas, out = set(), []
    for clave in [tbo["np"], *tbo.get("alias", []), tbo.get("np_sup", "")]:
        for f in idx.get(clave, []):
            k = (f["situacion"], f.get("flota", ""), f.get("np", ""))
            if k not in vistas:
                vistas.add(k)
                out.append(f)
    return sorted(out, key=lambda f: (f.get("flota", ""), ESTADOS_PROC.index(f["situacion"])
                                      if f["situacion"] in ESTADOS_PROC else 9))


def estado_procedimiento(fichas: list[dict]) -> str:
    """Texto corto para la lista: la situación (o «Varios» si difiere entre flotas); «—» si no aparece."""
    sit = {f["situacion"] for f in fichas}
    if not sit:
        return "—"
    if len(sit) == 1:
        return sit.pop()
    return " / ".join(f"{f.get('flota', '')}: {f['situacion'].split()[0]}" for f in fichas)


def lineas_ficha(f: dict) -> list[tuple[str, str]]:
    """Campos a mostrar según la situación (pedido del usuario)."""
    if f["situacion"] == "Con procedimiento":
        claves = [("Descripción", "desc"), ("Procedimiento", "procedimiento"), ("Acción indicada", "accion"),
                  ("Observación", "observacion"), ("Carpeta", "carpeta")]
    elif f["situacion"] == "Por confirmar":
        claves = [("Descripción", "desc"), ("Procedimiento candidato", "procedimiento"), ("Duda", "duda"),
                  ("Qué confirmar", "que_confirmar"), ("Carpeta", "carpeta")]
    else:
        claves = [("Descripción", "desc"), ("Motivo", "motivo")]
    return [(et, f.get(k, "") or "-") for et, k in claves]


# ------------------------------------------------------------------ stock de bodega
def _equivalentes_txt(v) -> list[tuple[str, float | None, str]]:
    """«031122-053 (stock 0, SIN UBIC.) | 42206630» -> [(np, stock anotado o None, ubicación anotada)]."""
    out = []
    for tok in re.split(r"[|;]", _txt(v)):
        tok = tok.strip()
        if not tok:
            continue
        m = re.match(r"([^(]+?)\s*(?:\((.*)\))?$", tok)
        np_ = np_txt(m.group(1)) if m else np_txt(tok)
        st, ub = None, ""
        if m and m.group(2):
            ms = re.search(r"stock\s*([\d.,]+)", m.group(2), re.I)
            if ms:
                st = float(ms.group(1).replace(".", "").replace(",", ".")) if "," in ms.group(1) else float(ms.group(1))
            partes = [p.strip() for p in m.group(2).split(",")]
            ub = next((p for p in partes if not p.lower().startswith("stock")), "")
        if np_:
            out.append((np_, st, ub))
    return out


def leer_stock(ruta) -> dict:
    wb = openpyxl.load_workbook(ruta, data_only=True, read_only=True)
    ws = wb["CONSULTA"] if "CONSULTA" in wb.sheetnames else wb.worksheets[0]
    filas_it = ws.iter_rows(values_only=True)
    enc = None
    for _ in range(10):
        r = next(filas_it, None)
        if r is None:
            break
        t = [_txt(x).lower() for x in r]
        if any(x in ("n/p", "np", "n° parte") for x in t) and any("stock" in x for x in t):
            enc = t
            break
    if enc is None:
        wb.close()
        raise ValueError("No se encontró la fila de encabezados (N/P … STOCK ACTUAL) en la consulta de stock.")

    def idx(*claves, obligatoria=True):
        for q in claves:
            for i, k in enumerate(enc):
                if k == q or (len(q) > 3 and q in k):
                    return i
        if obligatoria:
            raise ValueError(f"La consulta de stock no tiene la columna {claves[0].upper()}.")
        return None
    i_np, i_st = idx("n/p", "np", "n° parte"), idx("stock actual", "stock")
    i_d, i_u = idx("descripcion", "descripción", obligatoria=False), idx("ubicacion", "ubicación", obligatoria=False)
    i_un, i_c = idx("unidad", obligatoria=False), idx("condicion", "condición", obligatoria=False)
    i_eq = idx("equivalentes", obligatoria=False)
    g = lambda r, i: r[i] if i is not None and i < len(r) else None  # noqa: E731
    filas = []
    for r in filas_it:
        np_ = np_txt(g(r, i_np))
        if not np_:
            continue
        cond = _txt(g(r, i_c))
        reemplazo = np_txt(cond.split("->", 1)[1]) if "->" in cond else ""
        filas.append({"np": np_, "desc": _txt(g(r, i_d)), "ubic": _txt(g(r, i_u)), "unidad": _txt(g(r, i_un)),
                      "stock": float(g(r, i_st)) if es_num(g(r, i_st)) else 0.0, "condicion": cond,
                      "reemplazo": reemplazo, "equiv": [list(e) for e in _equivalentes_txt(g(r, i_eq))]})
    wb.close()
    if not filas:
        raise ValueError("La consulta de stock no tiene N° de parte.")
    return {"filas": filas, "fuente": _nombre(ruta)}


def indice_stock(stock: dict | None) -> dict:
    """{'fila': np -> fila, 'eq': np -> {equivalentes (ambos sentidos)}, 'anotado': np -> (stock, ubic)}."""
    if not stock:
        return {}
    fila, eq, anot = {}, defaultdict(set), {}
    for f in stock["filas"]:
        fila[f["np"]] = f
    for f in stock["filas"]:
        otros = {e[0] for e in f["equiv"]} | ({f["reemplazo"]} if f["reemplazo"] else set())
        for o in otros - {f["np"]}:
            eq[f["np"]].add(o)
            eq[o].add(f["np"])
        for np_, st, ub in f["equiv"]:
            if np_ not in fila and st is not None:
                anot[np_] = (st, ub)
    return {"fila": fila, "eq": eq, "anotado": anot}


def stock_de(np_: str, idx: dict, alias=()) -> dict | None:
    """Stock del N° exacto y de sus equivalentes (los alias del TBO cuentan como equivalentes)."""
    if not idx:
        return None
    f = idx["fila"].get(np_)
    otros = (set(idx["eq"].get(np_, set())) | set(alias)) - {np_}
    for a in alias:
        otros |= idx["eq"].get(a, set())
    otros.discard(np_)
    equiv = []
    for o in sorted(otros):
        fo = idx["fila"].get(o)
        if fo:
            equiv.append({"np": o, "stock": fo["stock"], "ubic": fo["ubic"]})
        elif o in idx["anotado"]:
            st, ub = idx["anotado"][o]
            equiv.append({"np": o, "stock": st, "ubic": ub})
    propio = f["stock"] if f else None
    eq_st = sum(e["stock"] or 0 for e in equiv)
    return {"en_bodega": f is not None, "stock": propio, "ubic": f["ubic"] if f else "",
            "unidad": f["unidad"] if f else "", "condicion": f["condicion"] if f else "", "equiv": equiv,
            "equiv_stock": eq_st, "total": (propio or 0) + eq_st, "conocido": f is not None or bool(equiv)}


def texto_stock(s: dict | None, ubic: bool = True) -> str:
    """«1 (1E4)», «0 · +2 equiv.», «No está en bodega»."""
    if s is None:
        return ""
    if not s["conocido"]:
        return "No está en bodega"
    base = (f"{_fmt(s['stock'])}" + (f" ({s['ubic']})" if ubic and s["ubic"] else "")) if s["en_bodega"] else "—"
    if s["equiv_stock"]:
        con = [e["np"] for e in s["equiv"] if e["stock"]]
        base += f" · +{_fmt(s['equiv_stock'])} equiv. ({', '.join(con[:2])}{'…' if len(con) > 2 else ''})"
    return base


def cumple_stock(s: dict | None, filtro: str) -> bool:
    if not filtro or filtro == "Todos":
        return True
    if s is None:
        return False
    if filtro == "Con stock":
        return s["total"] > 0
    if filtro == "Sin stock":
        return s["conocido"] and s["total"] <= 0
    return not s["conocido"]                       # «No está en bodega»
