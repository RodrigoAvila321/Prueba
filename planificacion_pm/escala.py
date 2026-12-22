"""Nitidez en pantallas de alta resolución (Windows al 125 %, 150 %…).

Sin declararse compatible, Windows dibuja la ventana al 100 % y la estira como una imagen: las letras salen borrosas.
`declarar_nitidez()` lo evita; a cambio, la app debe agrandar sus medidas. Las letras (en puntos) las escala Tk; las
medidas en píxeles las escalan `px()` y `activar()`, que ajusta márgenes, anchos y altos en un solo lugar."""
from __future__ import annotations

import sys
import tkinter as tk
from tkinter import ttk

FACTOR = 1.0
# opciones de Tk expresadas en píxeles (los anchos de Label, Entry y Button van en caracteres y no se tocan)
_PIXELES = {"padx", "pady", "ipadx", "ipady", "wraplength", "highlightthickness", "borderwidth", "bd", "padding",
            "minsize", "x", "y", "spacing1", "spacing2", "spacing3"}
_MARCOS = (tk.Frame, ttk.Frame, tk.Toplevel)
_original = tk.Misc._options


def declarar_nitidez():
    """Avisa a Windows que la app maneja su propia escala. Debe llamarse antes de crear la primera ventana."""
    if not sys.platform.startswith("win"):
        return
    import ctypes
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)      # escala del monitor principal
    except (AttributeError, OSError):
        try:
            ctypes.windll.user32.SetProcessDPIAware()       # Windows 7
        except (AttributeError, OSError):
            pass


def px(n):
    """Medida de diseño (pensada al 100 %) convertida a píxeles de esta pantalla."""
    return n if FACTOR == 1 else int(round(n * FACTOR))


def _escalar(v):
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return px(v)
    if isinstance(v, (tuple, list)):
        return tuple(_escalar(x) for x in v)
    return v


def _options(self, cnf, kw=None):
    cnf = tk._cnfmerge((cnf, kw)) if kw else tk._cnfmerge(cnf)
    marco = isinstance(self, _MARCOS)
    cnf = {k: _escalar(v) if (k.rstrip("_") in _PIXELES or (marco and k in ("width", "height"))) else v
           for k, v in cnf.items()}
    return _original(self, cnf)


def activar(root: tk.Tk, factor: float | None = None):
    """Calcula la escala de la pantalla y la aplica a todas las medidas en píxeles (`factor` la fuerza, para pruebas)."""
    global FACTOR
    if factor:
        root.tk.call("tk", "scaling", factor * 96 / 72)      # letras
    f = factor or root.winfo_fpixels("1i") / 96
    FACTOR = 1.0 if abs(f - 1) < 0.08 else max(1.0, min(3.0, round(f, 2)))
    tk.Misc._options = _options if FACTOR != 1 else _original
    return FACTOR
