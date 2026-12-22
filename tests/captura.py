"""Abre la app con datos de ejemplo, la redimensiona y guarda capturas. Uso: python tests/captura.py CARPETA [ESCALA].

Sirve para dos cosas: comprobar en Windows real que se ve nítida, y detectar ciclos de reacomodo (la app congelada)."""
import datetime as dt
import sys
import tkinter as tk
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from planificacion_pm import escala  # noqa: E402
from planificacion_pm.app import App  # noqa: E402
from planificacion_pm.db import Repositorio  # noqa: E402
from planificacion_pm.demo import crear_demo  # noqa: E402

PESTANAS = ("Panel", "Aceites por semanas", "Asociados TBO", "Carta de lubricación")


def main(carpeta: Path, factor: float | None):
    carpeta.mkdir(parents=True, exist_ok=True)
    hoy = dt.date(2026, 12, 16)
    db = carpeta / "demo.db"
    db.unlink(missing_ok=True)
    r = Repositorio(db)
    crear_demo(r, hoy=hoy)
    r.cx.commit()
    r.cx.close()
    App._al_abrir = lambda *_a: None
    try:
        a = App(db, hoy=hoy, carga=False, escala=factor)
    except tk.TclError as ex:
        print("sin pantalla:", ex)
        sys.exit(3)
    a.report_callback_exception = lambda *e: (print("ERROR", *e), a.destroy(), sys.exit(4))
    p = escala.px
    for w in range(1000, 1700, 70):
        a.geometry(f"{p(w)}x{p(620 + w % 260)}")
        a.update()
    a.geometry(f"{min(p(1440), a.winfo_screenwidth())}x{min(p(900), a.winfo_screenheight() - 60)}+0+0")
    v = tk.IntVar(a)
    for i, n in enumerate(PESTANAS):
        a.nb.select(a.tabs[n])
        a.after(500, lambda: v.set(v.get() + 1))
        a.wait_variable(v)
        if len(sys.argv) > 1:
            try:
                from PIL import ImageGrab
                a.attributes("-topmost", True)
                a.update()
                x, y = a.winfo_rootx(), a.winfo_rooty()
                ImageGrab.grab((x, y, x + a.winfo_width(), y + a.winfo_height())).save(
                    carpeta / f"{i}_{int((factor or escala.FACTOR) * 100)}.png")
            except OSError as ex:
                print("sin captura:", ex)
    print("ok escala", escala.FACTOR)
    a.destroy()


if __name__ == "__main__":
    main(Path(sys.argv[1]), float(sys.argv[2]) if len(sys.argv) > 2 else None)
