"""Pruebas que no requieren el libro original."""
import datetime as dt
import io
import sys
import openpyxl
import pytest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from planificacion_pm.acciones import Acciones  # noqa: E402
from planificacion_pm.db import Repositorio  # noqa: E402
from planificacion_pm.motor import Motor  # noqa: E402
from planificacion_pm.util import fmt_num, parse_fecha, parse_num, redondear, redondear_arriba  # noqa: E402


def test_redondeo_excel():
    assert redondear(2.5) == 3 and redondear(-2.5) == -3 and redondear(0.125, 2) == 0.13
    assert redondear_arriba(2.01) == 3 and redondear_arriba(2.0) == 2 and redondear_arriba(0) == 0


def test_parseo():
    assert parse_fecha("01-11-2026") == dt.date(2026, 11, 1)
    assert parse_fecha("1/11/26") == dt.date(2026, 11, 1)
    assert parse_fecha("31-02-2026") is None
    assert parse_num("10.803") == 10.803 and parse_num("1.234,5") == 1234.5 and parse_num("abc") is None
    assert fmt_num(15073) == "15.073"


def test_posicion_ciclo():
    assert Acciones.posicion_ciclo(1500, 2, 3, "1500,3000,5000") == 3
    assert Acciones.posicion_ciclo(500, 3, 3, "1500") == 1
    assert Acciones.posicion_ciclo(1000, 1, 4, "2000") == 2


def _repo(tmp_path):
    r = Repositorio(tmp_path / "t.db")
    r.set_config("equipos", [{"equipo": "X1", "modelo": "M", "faena": "F"}])
    r.set_config("ciclos", [{"modelo": "M", "pos1": 500, "pos2": 1000, "pos3": 1500, "pos4": None, "largo": 3,
                             "cierres": "1500"}])
    r.set_config("tipos", [{"modelo": "M", "tipos": "250,500,1000,1500"}])
    r.set_config("aceites_cfg", [{"modelo": "M", "componente": "Motor", "frecuencia": 250, "texto": ""}])
    r.set_config("consumo_tipos", [250, 500, 1000, 1500])
    r.set_config("consumo", [{"modelo": "M", "sistema": "Motor", "lubricante": "L1", "parte": "P1", "litros": 50,
                              "250": 1, "500": 1, "1000": 1, "1500": 1}])
    r.set_config("diario", [])
    return r


def test_ciclo_y_proyeccion(tmp_path):
    r = _repo(tmp_path)
    hoy = dt.date(2026, 1, 31)
    for i, (t, h, d) in enumerate([(250, 250, 1), (500, 500, 11), (250, 750, 21), (1000, 1000, 31)]):
        r.agregar_historial({"id": i + 1, "equipo": "X1", "modelo": "M", "faena": "F", "tipo": t,
                             "fecha": dt.date(2026, 1, d), "horo": h, "pos": {500: 1, 1000: 2}.get(t)})
    r.set_lectura("X1", 1100, hoy, "u")
    m = Motor(r, hoy=hoy)
    e = m.estado("X1")
    assert e["sugerido"] == 250 and e["posterior"] == 1500 and e["proyectado"] == 1250
    assert e["promedio"] == 13  # menos de 6 PM: horas/día por defecto
    tipos = [x["tipo"] for x in m.proyeccion("X1", 6)]
    assert tipos == [250, 1500, 250, 500, 250, 1000]
    assert m.proyeccion("X1", 1)[0]["litros"]["P1"] == 50


def test_resumen_pdf(tmp_path):
    from planificacion_pm.resumen_pdf import datos_resumen, exportar_resumen_pdf
    r = _repo(tmp_path)
    hoy = dt.date(2026, 1, 31)
    for i, (t, h, d) in enumerate([(250, 250, 1), (500, 520, 11), (250, 740, 21)]):
        r.agregar_historial({"id": i + 1, "equipo": "X1", "modelo": "M", "faena": "F", "tipo": t,
                             "fecha": dt.date(2026, 1, d), "horo": h, "pos": {500: 1}.get(t)})
        r.agregar_aceite({"id_pm": i + 1, "equipo": "X1", "comp": "Motor", "horo": h, "origen": "En PM",
                          "horas_ac": 270.0 if i == 1 else 220.0})
    m = Motor(r, hoy=hoy)
    res = datos_resumen(m, dt.date(2026, 1, 10), hoy)
    assert [p["est_h"] for p in res["pms"]] == ["Atrasada 20 h", "Adelantada 30 h"]
    assert [a["estado"] for p in res["pms"] for a in p["aceites"]] == ["Atrasado 20 h", "Adelantado 30 h"]
    exportar_resumen_pdf(m, dt.date(2026, 1, 10), hoy, "Turno A", str(tmp_path / "r.pdf"), "u")
    assert (tmp_path / "r.pdf").stat().st_size > 2000


def test_restaurar_respaldo(tmp_path):
    import sqlite3
    import pytest
    origen = _repo(tmp_path)
    origen.agregar_historial({"id": 1, "equipo": "X1", "modelo": "M", "tipo": 250, "fecha": dt.date(2026, 1, 1),
                              "horo": 250})
    origen.cx.commit()
    resp = tmp_path / "respaldo.db"
    dst = sqlite3.connect(resp)
    origen.cx.backup(dst)
    dst.close()
    nuevo = Repositorio(tmp_path / "nuevo.db")
    r = nuevo.restaurar_desde(resp)
    assert r["historial"] == 1 and nuevo.get_config("equipos")[0]["equipo"] == "X1"
    malo = tmp_path / "malo.db"
    malo.write_bytes(b"no es una base")
    with pytest.raises(ValueError):
        nuevo.restaurar_desde(malo)
    otro = sqlite3.connect(tmp_path / "otro.db")
    otro.execute("CREATE TABLE x(a)")
    otro.close()
    with pytest.raises(ValueError):
        nuevo.restaurar_desde(tmp_path / "otro.db")
    assert len(nuevo.historial()) == 1


def test_versiones_y_script():
    from pathlib import Path

    from planificacion_pm import actualizar
    assert actualizar.es_mas_nueva("v10.3", "10.2")
    assert actualizar.es_mas_nueva("v11", "10.9.9")
    assert not actualizar.es_mas_nueva("v10.2", "10.2")
    assert not actualizar.es_mas_nueva("v10.1", "10.2")
    bat = actualizar.script_reemplazo(Path("C:/a/nuevo.exe"), Path("C:/a/PlanificacionPM.exe"))
    assert "move /Y" in bat and 'start ""' in bat and "\r\n" in bat


def test_precios_y_necesidad_neta(tmp_path):
    r = _repo(tmp_path)
    r.set_config("diario", [{"equipo": "X1", "parte": "P9", "lubricante": "Diario", "litros_dia": 20}])
    r.set_config("precios", [{"parte": "P9", "lubricante": "Diario", "precio": 1000}])
    hoy = dt.date(2026, 1, 15)
    m = Motor(r, hoy=hoy)
    s = m.semanas(dt.date(2026, 1, 15), 1)          # 7 días x 20 L = 140 L + 20 % = 168 L -> 1 tarro
    f = [x for x in s["filas"] if x["parte"] == "P9"][0]
    assert f["tarros"] == 1 and f["valor"] == 1000
    sin = m.necesidad_neta(s, None, None)
    assert sin["total_tarros"] == 1 and not sin["hay"]
    # Antes se pidió para 08-01 al 21-01: 14 x 20 = 280 + 20 % = 336 L -> 2 tarros (416 L).
    # Consumo 08-01 al 14-01 = 140 L -> saldo 276 L >= 168 L -> no hay que pedir.
    nn = m.necesidad_neta(s, dt.date(2026, 1, 8), dt.date(2026, 1, 21))
    g = [x for x in nn["filas"] if x["parte"] == "P9"][0]
    assert (g["tarros_ant"], g["consumo"], g["saldo"], g["tarros"], g["ahorro"]) == (2, 140, 276, 0, 1)
    assert nn["solape"] == 7 and nn["total_valor"] == 0


def test_entorno_limpio_para_reiniciar():
    from planificacion_pm import actualizar
    env = actualizar.entorno_limpio({"PATH": "x", "_PYI_APPLICATION_HOME_DIR": "C:/t/_MEI1",
                                     "_PYI_PARENT_PROCESS_LEVEL": "1", "_MEIPASS2": "C:/t/_MEI1"})
    assert env == {"PATH": "x", "PYINSTALLER_RESET_ENVIRONMENT": "1"}
    from pathlib import Path
    bat = actualizar.script_reemplazo(Path("C:/a/n.exe"), Path("C:/a/p.exe"))
    assert "set PYINSTALLER_RESET_ENVIRONMENT=1" in bat and "set _PYI_APPLICATION_HOME_DIR=" in bat
    assert 'start "" "%SystemRoot%\\explorer.exe" "C:\\a\\p.exe"' in bat.replace("/", "\\")


def test_inventario_manual_y_reporte_horas(tmp_path):
    r = _repo(tmp_path)
    r.set_config("diario", [{"equipo": "X1", "parte": "P9", "lubricante": "Diario", "litros_dia": 20}])
    hoy = dt.date(2026, 1, 15)
    m = Motor(r, hoy=hoy)
    s = m.semanas(hoy, 2)                       # 14 x 20 = 280 L + 20 % = 336 L -> 2 tarros
    assert not m.inventario_activo()
    r.set_config("inventario", {"P9": {"stock": 50.0, "solicitado": None, "transito": 1.0}})
    m.recargar()
    nn = m.necesidad_neta(s, None, None)
    g = [x for x in nn["filas"] if x["parte"] == "P9"][0]
    assert nn["modo"] == "inventario" and g["disponible"] == 258 and g["tarros"] == 1   # 336 - 258 = 78 L
    # Reporte de horas: equipo con 4 PM y lectura
    for i, (t, h, d) in enumerate([(250, 250, 1), (500, 500, 5), (250, 750, 9), (1000, 1000, 13)]):
        r.agregar_historial({"id": i + 1, "equipo": "X1", "modelo": "M", "tipo": t, "fecha": dt.date(2026, 1, d),
                             "horo": h, "pos": {500: 1, 1000: 2}.get(t)})
    r.set_lectura("X1", 1180, hoy, "u")
    m.recargar()
    f = m.horas_pm(["X1"])[0]
    assert f["faltan"] == 70 and f["objetivo"] == 1250 and not f["programada"]
    from planificacion_pm.reporte_horas import exportar_horas_pdf
    exportar_horas_pdf(m, ["X1"], str(tmp_path / "h.pdf"), "u")
    assert (tmp_path / "h.pdf").stat().st_size > 2000


def test_exportar_pedido(tmp_path):
    import openpyxl

    from planificacion_pm.exportar import exportar_pedido
    r = _repo(tmp_path)
    r.set_config("diario", [{"equipo": "X1", "parte": "P9", "lubricante": "Diario", "litros_dia": 20}])
    r.set_config("precios", [{"parte": "P9", "lubricante": "Diario", "precio": 1000}])
    r.set_config("inventario", {"P9": {"stock": 100.0, "solicitado": None, "transito": None}})
    m = Motor(r, hoy=dt.date(2026, 1, 15))
    exportar_pedido(m, dt.date(2026, 1, 15), 1, str(tmp_path / "p.xlsx"), "u")
    wb = openpyxl.load_workbook(tmp_path / "p.xlsx")
    assert wb.sheetnames == ["Pedido"]
    ws = wb["Pedido"]
    assert str(ws["A1"].value).startswith("PEDIDO DE ACEITES")
    hdr = [c.value for c in ws[5]]
    assert not any(str(h).startswith(("=", "+")) for h in hdr if h)              # sin #NOMBRE?
    assert "Consumos total (L)" in hdr and "Tarros (208 L) a pedir" in hdr and "Precio unitario (referencial)" in hdr
    fila = next(r for r in ws.iter_rows(min_row=6, values_only=True) if r[0] == "P9")
    d = dict(zip(hdr, fila))
    mg = float(m.p["margen"])
    assert d["Consumos total (L)"] == 140 and d["Stock bodega (L)"] == 100
    assert abs(d["Falta (L)"] - (140 * (1 + mg) - 100)) < 1e-6
    sp = next(k for k in hdr if k and str(k).startswith("Saldo post (21-01-2026)"))
    assert hdr.index(sp) == hdr.index("Disponible (L)") + 1
    assert abs(d[sp] - (100 - 140 * (1 + mg))) < 1e-6                       # disponible − total con margen
    # plan: 20 L/día y 100 L de stock -> se acaba al 6.° día (20-01); con 14 días de demora ya hay que pedir
    s = m.semanas(dt.date(2026, 1, 15), 1)
    plan = m.plan_pedido(s, m.necesidad_neta(s, None, None))
    p9 = next(f for f in plan["filas"] if f["parte"] == "P9")
    assert p9["agota"] == dt.date(2026, 1, 20) and p9["estado"] == "ya" and m.texto_cuando(p9)[1] == "¡Pedir ya!"
    assert "se acaba el 20-01-2026" in m.detalle_pedido(p9, plan)
    plan2 = m.plan_pedido(s, m.necesidad_neta(s, None, None), dias=2)
    assert next(f for f in plan2["filas"] if f["parte"] == "P9")["pedir"] == dt.date(2026, 1, 18)


def test_pantalla_de_carga(tmp_path):
    from planificacion_pm import splash
    im = splash.cuadro(1.0, "Cargando datos")
    assert im.size == (splash.W, splash.H)
    assert splash.cuadro(0.5).tobytes() != splash.cuadro(1.5).tobytes()   # la perforadora se mueve
    splash.guardar_png(str(tmp_path / "s.png"))
    assert (tmp_path / "s.png").stat().st_size > 5000


def test_datos_de_ejemplo(tmp_path):
    from planificacion_pm.demo import crear_demo
    r = Repositorio(tmp_path / "demo.db")
    res = crear_demo(r, hoy=dt.date(2026, 11, 27))
    assert res["historial"] > 100 and res["aceites"] > 500
    m = Motor(r, hoy=dt.date(2026, 11, 27))
    assert m.lista_equipos() == ["D10", "D11", "D14", "D15", "D16"]
    for eq in m.lista_equipos():
        e = m.estado(eq)
        assert e["n"] > 10 and e["con_lectura"] and len(m.proyeccion(eq)) == 120
    assert not any("Rodrigo" in str(f["reg_por"]) for f in m.hist)   # solo datos ficticios


def test_asociados_tbo(tmp_path):
    from planificacion_pm import tbo
    from planificacion_pm.exportar import exportar_tbo_excel
    from planificacion_pm.reporte_tbo import exportar_tbo_pdf
    r = Repositorio(tmp_path / "t.db")
    datos = tbo.cargar(r)
    assert len(datos["tbos"]) > 50 and datos["origen"]
    sel = ["BH00013765", "BG00791347"]
    res = tbo.consultar(datos, sel, incluir_baja=False)
    assert [b["np"] for b in res["bloques"]] == sel
    assert {f["relacion"] for b in res["bloques"] for f in b["filas"]} <= {"Alta", "Media"}
    nps = [f["np"] for f in res["consolidado"]]
    assert len(nps) == len(set(nps))                       # consolidado sin duplicados
    con_baja = tbo.consultar(datos, sel, incluir_baja=True)
    assert con_baja["total_baja"] > 0 and len(con_baja["consolidado"]) > len(nps)
    with pytest.raises(ValueError):                         # máximo 5 TBO
        tbo.consultar(datos, [t["np"] for t in datos["tbos"][:6]], False)
    assert tbo.buscar(datos, "bearing")
    exportar_tbo_excel(res, str(tmp_path / "t.xlsx"), "u")
    assert openpyxl.load_workbook(tmp_path / "t.xlsx").sheetnames == ["Consolidado", "Por TBO"]
    exportar_tbo_pdf(res, str(tmp_path / "t.pdf"), "u", datos.get("fuente", ""))
    assert (tmp_path / "t.pdf").read_bytes()[:4] == b"%PDF"


def test_solicitud_considera_cambios_posteriores(tmp_path):
    from planificacion_pm.exportar import exportar_solicitud
    r = _repo(tmp_path)
    r.set_config("aceites_cfg", [{"modelo": "M", "componente": c, "frecuencia": 500, "texto": ""}
                                 for c in ("Motor", "Hidráulico")])
    # Formato mínimo del laboratorio: filas desde la 7 (F = muestra, P = componente).
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["B2"], ws["B3"], ws["G20"] = "Cantidad de muestras", "Fecha de envío", "Comentarios generales"
    for i, c in enumerate(("Motor", "Hidráulico")):
        ws.cell(7 + i, 6, f"Muestra {c}")
        ws.cell(7 + i, 16, c)
    buf = io.BytesIO()
    wb.save(buf)
    r.set_plantilla("M", buf.getvalue())
    hoy = dt.date(2026, 2, 10)
    for i, (h, d) in enumerate([(250, 1), (500, 20)]):
        r.agregar_historial({"id": i + 1, "equipo": "X1", "modelo": "M", "faena": "F", "tipo": 250,
                             "fecha": dt.date(2026, 1, d), "horo": h})
        for c in ("Motor", "Hidráulico"):
            r.agregar_aceite({"id_pm": i + 1, "equipo": "X1", "comp": c, "horo": h, "origen": "En PM",
                              "horas_ac": 250.0 if i else "Sin cambio anterior"})
    r.set_lectura("X1", 700, hoy, "u")

    def leer(nombre):
        m = Motor(r, hoy=hoy)
        res = exportar_solicitud(m, "X1", str(tmp_path / nombre))
        ws = openpyxl.load_workbook(tmp_path / nombre).active
        return res, {ws.cell(f, 6).value: (ws.cell(f, 7).value, ws.cell(f, 8).value, ws.cell(f, 9).value)
                     for f in (7, 8)}, ws

    # Sin cambios posteriores: la solicitud es la de la última PM.
    res, filas, _ = leer("a.xlsx")
    assert not res["actualizada"] and res["n_si"] == 2
    assert filas["Muestra Motor"] == ("SI", 500, 250)
    # Cambio individual del Motor después de la PM: solo ese aceite va con SI.
    r.agregar_aceite({"id_pm": 0, "equipo": "X1", "comp": "Motor", "horo": 620, "origen": "Cambio individual",
                      "reg_el": dt.datetime(2026, 2, 5), "horas_ac": 120.0})
    res, filas, ws = leer("b.xlsx")
    assert res["actualizada"] and res["n_si"] == 1 and ws["D2"].value == 1
    assert filas["Muestra Motor"] == ("SI", 620, 120)
    assert filas["Muestra Hidráulico"] == ("NO", 700, 200)          # 700 h de hoy − 500 h de la PM
    assert "Cambios posteriores: Motor a 620 h el 05-02-2026" in ws["G21"].value


def test_carta_lubricacion(tmp_path):
    from planificacion_pm import carta
    from planificacion_pm.reporte_carta import exportar_carta_pdf
    # Datos incluidos (Libro1): DR412i PM 1000 = 11 sistemas, el hidráulico se cambia y en PM 250 va a diálisis.
    d = carta.cargar(None)
    dr = carta.modelo(d, "DR 412i")
    assert dr["tipos"] == [250, 500, 1000, 2000] and len(dr["filas"]) == 12
    r = carta.para_pm(dr, 1000)
    assert len(r["cambios"]) == 11 and r["total_litros"] == 1942
    assert [f["sistema"] for f in carta.para_pm(dr, 250)["dialisis"]] == ["HIDRAULICO"]
    assert carta.tipo_sugerido(dr, 1500) == 1000 and carta.tipo_sugerido(dr, 2000) == 2000
    # Importar un Excel con el mismo formato
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"], ws["B2"] = "CARTILLA DE MANTENIMIENTO M1", "CAMBIO DE ACEITES M1"
    for c, v in enumerate(["SISTEMA", "LUBRICANTES", "CANTIDAD", "Número de parte", 250, 500], start=1):
        ws.cell(3, c, v)
    ws.append(["MOTOR", "ACEITE A", 40, "P-1", "X", "X"])
    ws.append(["HIDRAULICO", "ACEITE B", 300, "P-2", "DIALISIS", "X"])
    ws.append(["MANDO", "ACEITE A", 10, "P-1", None, "X"])
    wb.save(tmp_path / "c.xlsx")
    d2 = carta.leer_excel(tmp_path / "c.xlsx")
    m1 = carta.modelo(d2, "m1")
    r = carta.para_pm(m1, 500)
    assert d2["fuente"] == "c.xlsx" and len(r["cambios"]) == 3
    assert [(x["parte"], x["litros"]) for x in r["totales"]] == [("P-1", 50.0), ("P-2", 300.0)]
    assert [f["sistema"] for f in carta.para_pm(m1, 250)["dialisis"]] == ["HIDRAULICO"]
    rep = Repositorio(tmp_path / "t.db")
    rep.set_config("carta_datos", d2)
    assert carta.cargar(rep)["origen"] == "importado"
    exportar_carta_pdf(dr, 1000, str(tmp_path / "c.pdf"), "u", d["fuente"])
    assert (tmp_path / "c.pdf").read_bytes()[:4] == b"%PDF"


def _libros_tbo(tmp_path):
    """Registro, Proyección y NP vencidos mínimos (datos inventados) con el formato de los archivos de faena."""
    d0 = dt.datetime(2025, 1, 1)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Registro"
    ws.append(["FECHA", "N/P", "DESCRIPCION", "CANTIDAD", "EQUIPO", "HOROMETRO"])
    # TBO-A se cambia 3 veces en D1; PERNO va siempre con él; SELLO solo 1 vez; FILTRO aparece todos los días.
    for k in range(3):
        f = d0 + dt.timedelta(days=30 * k)
        ws.append([f, "TBO-A", "BOMBA", 1, "D1", None])
        ws.append([f, "PERNO-1", "CAPSCREW, HX HD", 8, "D1", None])
        if k == 0:
            ws.append([f, "SELLO-1", "O-RING", 2, "D1", None])
    for k in range(40):
        ws.append([d0 + dt.timedelta(days=k + 1), "FILTRO-1", "FILTER ELEMENT", 1, "D1", None])
        ws.append([d0 + dt.timedelta(days=k + 1), "X-1", "TORNILLO", 1, "D2", None])
    ws.append([d0, "TBO-B", "MOTOR", 1, "SIN EQUIPO", None])
    cph = wb.create_sheet("CPH")
    cph.append(["N° Parte", "N° Parte supersedido", "Descripción"])
    cph.append(["TBO-A", "TBO-A2", "BOMBA"])
    wb.save(tmp_path / "reg.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Proyección"
    ws.append(["Proyección de componentes"])
    ws.append([])
    ws.append([])
    ws.append(["Equipo", "Tipo Equipo", "N° Parte", "N° Parte supersedido", "Descripción", "Categoría POC",
               "Estado\nProyectado"])
    ws.append([1, "DR412i", "TBO-A", None, "BOMBA", "CPH - Major Item", "VENCIDO"])
    ws.append([2, "DR412i", "TBO-A", None, "BOMBA", "CPH - Major Item", "OK"])
    ws.append([1, "DR412i", "TBO-B", None, "MOTOR", "POC - Critical Item", "OK"])
    wb.save(tmp_path / "proy.xlsx")
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    enc = {"Con procedimiento": ["Flota", "NP", "NP supersedido", "Descripción", "Estado", "Horas restantes",
                                 "Procedimiento", "Sección", "Acción indicada", "¿Cita el NP?", "Observación", "Carpeta"],
           "Por confirmar": ["Flota", "NP", "NP supersedido", "Descripción", "Estado", "Horas restantes",
                             "Procedimiento candidato", "Duda", "Qué confirmar", "Carpeta", "¿Válido?"],
           "Sin procedimiento": ["Flota", "NP", "NP supersedido", "Descripción", "Estado", "Horas restantes", "Motivo"]}
    filas = {"Con procedimiento": ["DR412i", "TBO-A", None, "BOMBA", "Vencido", -50, "SOP-1.pdf", "6.1", "Cambio", "Sí",
                                   "Cambiar completa", "03 - DR412i"],
             "Por confirmar": ["DI650i", "TBO-A", None, "BOMBA", "Próximo", 20, "SOP-2.doc", "Es de otro modelo",
                               "¿Aplica?", "01 - DI"],
             "Sin procedimiento": ["DR412i", "TBO-B", None, "MOTOR", "Vencido", -10, "No se encontró"]}
    for h, e in enc.items():
        ws = wb.create_sheet(h)
        ws.append([h])
        ws.append([])
        ws.append([])
        ws.append(e)
        ws.append(filas[h])
    wb.save(tmp_path / "np.xlsx")


def test_tbo_desde_archivos(tmp_path):
    from planificacion_pm import tbo, tbo_analisis as ta
    from planificacion_pm.exportar import exportar_tbo_excel
    from planificacion_pm.reporte_tbo import exportar_tbo_pdf
    _libros_tbo(tmp_path)
    reg = ta.leer_registro(tmp_path / "reg.xlsx")
    proy = ta.leer_proyeccion(tmp_path / "proy.xlsx")
    proc = ta.leer_procedimientos(tmp_path / "np.xlsx")
    assert len(proy["filas"]) == 3 and proy["filas"][0]["equipo"] == "D1" and len(proc["filas"]) == 3
    d = ta.analizar(reg, proy)
    por = {t["np"]: t for t in d["tbos"]}
    assert list(por) == ["TBO-A", "TBO-B"] and por["TBO-A"]["cph"] and not por["TBO-B"]["cph"]
    assert por["TBO-A"]["cambios"] == 3 and por["TBO-B"]["cambios"] == 0      # «SIN EQUIPO» no cuenta
    assert "TBO-A2" in por["TBO-A"]["alias"]
    rel = {a["np"]: a for a in d["asociados"] if a["np_tbo"] == "TBO-A"}
    assert rel["PERNO-1"]["relacion"] == "Alta" and rel["PERNO-1"]["tipo"] == "Fijación"
    assert rel["PERNO-1"]["cantidad"] == 8 and rel["PERNO-1"]["juntos"] == 3
    assert rel["SELLO-1"]["relacion"] == "Baja" and rel["SELLO-1"]["tipo"] == "Sello"
    assert ta.relacion(2, 0.5, 3) == "Alta" and ta.relacion(2, 0.25, 2) == "Media" and ta.relacion(1, 1, 99) == "Baja"
    # en la app: datos cargados + procedimientos
    r = Repositorio(tmp_path / "t.db")
    r.set_config("tbo_datos", d)
    r.set_config("tbo_fuente_proc", proc)
    datos = tbo.cargar(r)
    a = next(t for t in datos["tbos"] if t["np"] == "TBO-A")
    assert a["proc"] == "DI650i: Por / DR412i: Con" and len(a["fichas"]) == 2
    assert next(t for t in datos["tbos"] if t["np"] == "TBO-B")["proc"] == "Sin procedimiento"
    assert [t["np"] for t in tbo.buscar(datos, "", solo_cph=True)] == ["TBO-A"]
    assert [t["np"] for t in tbo.buscar(datos, "tbo-a2")] == ["TBO-A"]
    lineas = dict(ta.lineas_ficha(a["fichas"][1]))
    assert lineas["Procedimiento"] == "SOP-1.pdf" and lineas["Acción indicada"] == "Cambio"
    assert dict(ta.lineas_ficha(a["fichas"][0]))["Qué confirmar"] == "¿Aplica?"
    res = tbo.consultar(datos, ["TBO-A", "TBO-B"])
    assert res["bloques"][0]["cph"] and res["bloques"][0]["fichas"]
    exportar_tbo_excel(res, str(tmp_path / "t.xlsx"), "u")
    exportar_tbo_pdf(res, str(tmp_path / "t.pdf"), "u", datos["fuente"])
    assert (tmp_path / "t.pdf").read_bytes()[:4] == b"%PDF"


def test_tbo_filtros_estado_y_procedimiento(tmp_path):
    from planificacion_pm import tbo, tbo_analisis as ta
    _libros_tbo(tmp_path)
    reg, proy = ta.leer_registro(tmp_path / "reg.xlsx"), ta.leer_proyeccion(tmp_path / "proy.xlsx")
    r = Repositorio(tmp_path / "t.db")
    r.set_config("tbo_datos", ta.analizar(reg, proy))
    r.set_config("tbo_fuente_proc", ta.leer_procedimientos(tmp_path / "np.xlsx"))
    d = tbo.cargar(r)
    a = next(t for t in d["tbos"] if t["np"] == "TBO-A")
    assert tbo.texto_estado(a) == "Vencido (D1) · OK (D2)"
    nps = lambda **k: [t["np"] for t in tbo.buscar(d, "", **k)]  # noqa: E731
    assert nps(estado="Vencido") == ["TBO-A"] and nps(estado="Vencido o próximo") == ["TBO-A"]
    assert nps(estado="OK") == ["TBO-A", "TBO-B"]            # independiente: TBO-A también está OK en D2
    assert nps(estado="Próximo") == []
    assert nps(proc="Con procedimiento") == ["TBO-A"] and nps(proc="Por confirmar") == ["TBO-A"]
    assert nps(proc="Sin procedimiento") == ["TBO-B"] and nps(proc="Sin registro (—)") == []
    assert nps(estado="Vencido", proc="Sin procedimiento") == []
    assert tbo.nombre_estado("PRÓXIMO") == "Próximo" and tbo.nombre_estado("VENCIDO") == "Vencido"


def test_tbo_stock_bodega(tmp_path):
    from planificacion_pm import tbo, tbo_analisis as ta
    from planificacion_pm.exportar import exportar_tbo_excel
    from planificacion_pm.reporte_tbo import exportar_tbo_pdf
    _libros_tbo(tmp_path)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "CONSULTA"
    ws.append(["CONSULTA DE STOCK - BODEGA"])
    ws.append(["Actualizado: hoy"])
    ws.append([])
    ws.append(["N/P", "DESCRIPCION", "UBICACION", "UNIDAD", "STOCK ACTUAL", "CONDICION", "N/P EQUIVALENTES"])
    ws.append(["TBO-A", "BOMBA", "1A1", "UN", 0, "VIGENTE", "TBO-A9 (stock 2, 3B4)"])
    ws.append(["PERNO-1", "CAPSCREW", "1D2", "UN", 5, "VIGENTE", ""])
    ws.append(["SELLO-0", "O-RING", "1F1", "UN", 4, "SUPERSEDIDO -> SELLO-1", ""])
    wb.save(tmp_path / "stock.xlsx")
    st = ta.leer_stock(tmp_path / "stock.xlsx")
    assert len(st["filas"]) == 3 and st["filas"][2]["reemplazo"] == "SELLO-1"
    idx = ta.indice_stock(st)
    a = ta.stock_de("TBO-A", idx)
    assert a["stock"] == 0 and a["equiv_stock"] == 2 and a["total"] == 2
    assert ta.texto_stock(a) == "0 (1A1) · +2 equiv. (TBO-A9)"
    s1 = ta.stock_de("SELLO-1", idx)                      # no está, pero su supersedido sí
    assert not s1["en_bodega"] and s1["total"] == 4 and ta.cumple_stock(s1, "Con stock")
    assert ta.texto_stock(ta.stock_de("NADA", idx)) == "No está en bodega"
    r = Repositorio(tmp_path / "t.db")
    r.set_config("tbo_datos", ta.analizar(ta.leer_registro(tmp_path / "reg.xlsx"),
                                          ta.leer_proyeccion(tmp_path / "proy.xlsx")))
    r.set_config("tbo_fuente_stock", st)
    d = tbo.cargar(r)
    assert [t["np"] for t in tbo.buscar(d, "", stock="Con stock")] == ["TBO-A"]
    assert [t["np"] for t in tbo.buscar(d, "", stock="No está en bodega")] == ["TBO-B"]
    res = tbo.consultar(d, ["TBO-A"], incluir_baja=True)
    assert res["con_stock"] and res["bloques"][0]["stock"]["total"] == 2
    cons = {c["np"]: c for c in res["consolidado"]}
    assert cons["PERNO-1"]["faltante"] == 3            # cantidad típica 8 − stock 5
    assert cons["SELLO-1"]["faltante"] == 0            # 2 pedidos, 4 en su supersedido
    exportar_tbo_excel(res, str(tmp_path / "t.xlsx"), "u")
    assert openpyxl.load_workbook(tmp_path / "t.xlsx")["Consolidado"]["J6"].value == "Faltante"
    exportar_tbo_pdf(res, str(tmp_path / "t.pdf"), "u", d["fuente"])
    assert (tmp_path / "t.pdf").read_bytes()[:4] == b"%PDF"


def test_escala_de_pantalla(monkeypatch):
    from planificacion_pm import escala
    monkeypatch.setattr(escala, "FACTOR", 1.5)
    assert escala.px(20) == 30 and escala._escalar((4, 0, "3")) == (6, 0, "3")
    monkeypatch.setattr(escala, "FACTOR", 1.0)
    assert escala.px(7) == 7


def test_bordes_suavizados():
    from planificacion_pm import tema
    chico = tema.redondeado(20, 20, 8, "#FFFFFF", "#000000", "#FF0000")
    grande = tema.ampliar(chico, 9, 300, 120)
    assert grande.size == (300, 120)
    caja = (0, 0, 9, 9)
    assert grande.crop(caja).tobytes() == chico.crop(caja).tobytes()          # las esquinas no se deforman
    assert grande.getpixel((150, 60)) == (255, 255, 255)
    assert len({chico.getpixel((x, 2)) for x in range(9)}) > 3                 # hay tonos intermedios (sin escalones)


def test_titulos_de_seccion():
    from planificacion_pm.widgets import titulo_normal
    assert titulo_normal("2. COMPRA DEL PERÍODO 01-12-2026 · FLOTA COMPLETA (litros)") == \
        "2. Compra del período 01-12-2026 · flota completa (litros)"
    assert titulo_normal("KIT DE MANTENIMIENTO · PM 250 · DR412i") == "Kit de mantenimiento · PM 250 · DR412i"


@pytest.mark.parametrize("factor", ["1", "1.5"])
def test_ventana_no_se_congela(tmp_path, factor):
    """Abre y redimensiona la app real: un ciclo de reacomodo la dejaría pegada."""
    import subprocess
    r = subprocess.run([sys.executable, str(Path(__file__).with_name("captura.py")), str(tmp_path), factor],
                       capture_output=True, text=True, timeout=90)
    if r.returncode == 3:
        pytest.skip("sin pantalla")
    assert r.returncode == 0 and "ok escala" in r.stdout, r.stdout + r.stderr
