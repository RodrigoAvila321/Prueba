"""Componentes de interfaz reutilizables (Tkinter) con el tema corporativo."""
from __future__ import annotations

import math
import time
import tkinter as tk
from tkinter import font as tkfont
from tkinter import messagebox, ttk

from PIL import Image, ImageDraw, ImageTk

from . import TITULO, tema
from .escala import px
from .tema import ACENTO, BORDE, FONDO, FUENTE, NAVY, NEUTRO, RIEL, SUAVE, SUAVE_FONDO, TARJETA, TEXTO
from .util import es_num, fmt_num, parse_num

AZUL = NAVY
ROJO = tema.ROJO
VERDE = tema.VERDE
NARANJA = ACENTO


class Boton(ttk.Button):
    """Botón «Principal», «Secundario» o «Peligro» que cambia de color de forma gradual al pasar el mouse."""

    _turno = 0

    def __init__(self, parent, text="", command=None, tipo="Secundario", **kw):
        self._detras = "Fondo." if _fondo_de(parent) == FONDO else ""
        self._tipo = tipo
        self._est = f"{self._detras}{tipo}.TButton"
        super().__init__(parent, text=text, command=command, style=self._est, cursor="hand2", **kw)
        self._paso, self._tarea, self._ranura = 0, None, 0
        self.bind("<Enter>", lambda _e: self._ir(tema.PASOS), add="+")
        self.bind("<Leave>", lambda _e: self._ir(0), add="+")

    def _ir(self, meta):
        if self._tarea:
            self.after_cancel(self._tarea)
            self._tarea = None
        elif self._paso != meta:
            Boton._turno += 1
            self._ranura = Boton._turno % 2
        self._cuadro(meta)

    def _cuadro(self, meta):
        self._tarea = None
        if self._paso == meta or self.instate(["disabled"]) or self.instate(["pressed"]):
            self._paso = meta
            self.configure(style=self._est)      # el estilo normal ya muestra el color final
            return
        self._paso += 1 if meta > self._paso else -1
        clave = f"{self._detras}{self._tipo}.anim{self._ranura}"
        detras = FONDO if self._detras else TARJETA
        foto = tema._fotos.get((clave, "x"))
        if foto is not None:
            foto.paste(tema._img_boton(self._tipo, detras, self._paso / tema.PASOS))
            self.configure(style=f"Anim{self._ranura}.{self._est}")
        self._tarea = self.after(16, lambda: self._cuadro(meta))


def _fondo_de(w) -> str:
    try:
        return str(w.cget("background")).upper()
    except tk.TclError:
        return str(ttk.Style().lookup(w.cget("style") or w.winfo_class(), "background")).upper()


class Barra(ttk.Scrollbar):
    """Barra de desplazamiento que se esconde cuando todo cabe."""

    _visible, _cambios, _tarea = False, (), None

    def colocar(self, **kw):
        """Reserva su lugar en la grilla, escondida hasta que haga falta."""
        self.grid(**kw)
        self.grid_remove()

    def set(self, a, b):
        super().set(a, b)
        # se decide al terminar de llenar la tabla, no en cada fila
        if self._tarea is None and self._falta() != self._visible:
            self._tarea = self.after_idle(self._decidir)

    def _falta(self):
        a, b = self.get()[:2]
        return a > 0 or b < 1

    def _decidir(self):
        self._tarea = None
        falta = self._falta()
        if falta == self._visible:
            return
        ahora = time.monotonic()
        self._cambios = [t for t in self._cambios if ahora - t < 0.5] + [ahora]
        # esconderla cambia el espacio de la tabla: si eso la hace volver una y otra vez, se queda visible
        if falta or len(self._cambios) < 6:
            self._visible = falta
            self.grid() if falta else self.grid_remove()


def tabla(parent, columnas, height=8, stretch_last=True):
    """Treeview con barras de desplazamiento. columnas: [(id, titulo, ancho, anchor)]."""
    marco = ttk.Frame(parent)
    ids = [c[0] for c in columnas]
    tv = ttk.Treeview(marco, columns=ids, show="headings", height=height)
    letra = tkfont.Font(parent, family=FUENTE, size=9, weight="bold")
    for i, (cid, tit, ancho, anc) in enumerate(columnas):
        tit = tit.replace("\n", " · ")
        tv.heading(cid, text=tit, anchor=anc)
        ancho = max(px(ancho), min(letra.measure(tit) + px(14), px(ancho * 1.6)))     # que el título no se corte
        tv.column(cid, width=int(ancho), minwidth=px(20), anchor=anc, stretch=(stretch_last and i == len(columnas) - 1))
    sy = Barra(marco, orient="vertical", command=tv.yview)
    sx = Barra(marco, orient="horizontal", command=tv.xview)
    tv.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
    tv.grid(row=0, column=0, sticky="nsew")
    sy.colocar(row=0, column=1, sticky="ns")
    sx.colocar(row=1, column=0, sticky="ew")
    marco.rowconfigure(0, weight=1)
    marco.columnconfigure(0, weight=1)
    tv.tag_configure("par", background="#F9FAFC")
    tv.tag_configure("total", background="#E9EEF5", foreground=NAVY, font=(FUENTE, 9, "bold"))
    for tag, (bg, fg) in (("rojo", tema.EST_ROJO), ("amarillo", tema.EST_AMBAR), ("verde", tema.EST_VERDE),
                          ("azul", tema.EST_AZUL)):
        tv.tag_configure(tag, background=bg, foreground=fg)
    tv.tag_configure("kit", background="#EEF2F7", foreground=NAVY, font=(FUENTE, 9, "bold"))
    tv.tag_configure("gris", foreground="#7C8794")
    return marco, tv


def llenar(tv, filas, tags=None):
    tv.delete(*tv.get_children())
    for i, f in enumerate(filas):
        t = tags[i] if tags else ""
        if not t:
            t = "par" if i % 2 else ""
        tv.insert("", "end", values=[_txt(v) for v in f], tags=t if isinstance(t, tuple) else ((t,) if t else ()))


def _txt(v):
    if v is None:
        return ""
    if es_num(v):
        return fmt_num(v)
    if hasattr(v, "strftime"):
        return v.strftime("%d-%m-%Y")
    return str(v)


_SIGLAS = {"PM", "TBO", "NP", "CPH", "PDF", "PTO", "L", "H"}


def titulo_normal(txt: str) -> str:
    """«2. COMPRA DEL PERÍODO» -> «2. Compra del período» (conserva siglas, códigos y lo que ya venía en minúsculas)."""
    out, primera = [], True
    for w in str(txt).split(" "):
        letras = "".join(ch for ch in w if ch.isalpha())
        if letras and w == w.upper() and letras not in _SIGLAS and not any(ch.isdigit() for ch in w):
            comillas = w.startswith("«")
            w = w.lower()
            if primera or comillas:
                i = next(k for k, ch in enumerate(w) if ch.isalpha())
                w = w[:i] + w[i].upper() + w[i + 1:]
        if letras:
            primera = False
        out.append(w)
    return " ".join(out)


def ajustar_textos(marco, margen: int):
    """Los textos largos puestos directamente en `marco` se reparten en líneas según el ancho disponible."""
    maximos: dict = {}

    def ajustar(e):
        if e.widget is not marco:
            return
        for w in marco.winfo_children():
            if w.winfo_class() not in ("TLabel", "Label"):
                continue
            if w not in maximos:
                maximos[w] = int(float(str(w.cget("wraplength") or 0)))
            tope = max(px(200), e.width - px(margen))
            if maximos[w] or w.winfo_reqwidth() > tope:
                w.configure(wraplength=str(min(maximos[w] or tope, tope)))
    marco.bind("<Configure>", ajustar, add="+")


class Seccion(ttk.Frame):
    """Tarjeta blanca con ícono y título. Los hijos se ubican con grid o pack como en un marco normal."""

    def __init__(self, parent, titulo, icono="herramientas", **kw):
        super().__init__(parent, style="Card.TFrame", padding=(20, 56, 20, 18), **kw)
        cab = ttk.Frame(self)
        self._img = tema.icono(self, icono, 18, "#6C7C91")
        ttk.Label(cab, image=self._img).pack(side="left", padx=(0, 10))
        self._lbl = ttk.Label(cab, text=titulo_normal(titulo), style="SecTitulo.TLabel")
        self._lbl.pack(side="left")
        cab.place(x=20, y=16, bordermode="outside")
        cab.lift()
        ajustar_textos(self, 40)

    def configure(self, cnf=None, **kw):
        if isinstance(cnf, dict) and "text" in cnf:
            kw["text"] = cnf.pop("text")
        if "text" in kw:
            self._lbl.configure(text=titulo_normal(kw.pop("text")))
            if not kw and not cnf:
                return None
        return super().configure(cnf, **kw)

    config = configure


class Tarjeta(ttk.Frame):
    """Indicador: título pequeño + valor grande; el color del valor indica el estado.

    Las etiquetas piden un ancho fijo (width=1) y se estiran: si pidieran el de su texto, ajustar la letra cambiaría el
    ancho de la tarjeta, que volvería a ajustar la letra sin fin."""

    def __init__(self, parent, titulo, ancho=18):
        super().__init__(parent, style="Kpi.TFrame", padding=(12, 9, 10, 9))
        self.lbl = tk.Label(self, text=titulo, background=SUAVE_FONDO, foreground=SUAVE, font=(FUENTE, 8),
                            width=1, wraplength=ancho * 8, justify="left", anchor="w")
        self.lbl.pack(anchor="w", fill="x")
        self.val = tk.Label(self, text="", background=SUAVE_FONDO, foreground=TEXTO, font=(FUENTE, 13, "bold"),
                            width=1, wraplength=ancho * 9, justify="left", anchor="w")
        self.val.pack(anchor="w", fill="x", pady=(3, 0))
        self._ancho = 0
        self.bind("<Configure>", self._ajustar)

    def _ajustar(self, e=None):
        if e is not None:
            self._ancho = max(px(60), e.width - px(24))
            self.lbl.configure(wraplength=str(self._ancho))
            self.val.configure(wraplength=str(self._ancho))
        if not self._ancho:
            return
        palabras = str(self.val.cget("text")).split() or [""]
        for tam in (13, 12, 11, 10, 9):             # la letra más grande en que ninguna palabra se corta
            f = tkfont.Font(self, family=FUENTE, size=tam, weight="bold")
            if max(f.measure(p) for p in palabras) <= self._ancho or tam == 9:
                self.val.configure(font=(FUENTE, tam, "bold"))
                break

    def set(self, valor, color=None, titulo=None):
        txt = _txt(valor)
        if txt.isupper() and not any(ch.isdigit() for ch in txt):
            txt = txt.capitalize()
        self.val.configure(text=txt, foreground=color or TEXTO)
        if titulo is not None:
            self.lbl.configure(text=titulo)
        self._ajustar()


class Medidor(tk.Canvas):
    """Medidor circular (horas usadas del intervalo de PM), suavizado y con llenado animado."""

    CUADROS = 18

    def __init__(self, parent, tam=190):
        self.tam = px(tam)
        super().__init__(parent, width=self.tam, height=self.tam, background=TARJETA, highlightthickness=0)
        self._frac, self._tarea = 0.0, None

    def _imagen(self, frac, color):
        t, k, g = self.tam, 3, px(13)
        im = Image.new("RGB", (t * k, t * k), TARJETA)
        d = ImageDraw.Draw(im)
        m, c, r = px(10) * k, t * k / 2, t * k / 2 - px(10) * k
        d.arc((m, m, t * k - m, t * k - m), 120, 420, fill=RIEL, width=g * k)
        if frac > 0:
            d.arc((m, m, t * k - m, t * k - m), 120, 120 + 300 * frac, fill=color, width=g * k)

        def punta(grados, col):                     # extremos redondeados
            a, rc = math.radians(grados), r - g * k / 2
            x, y, q = c + rc * math.cos(a), c + rc * math.sin(a), g * k / 2 - 1
            d.ellipse((x - q, y - q, x + q, y + q), fill=col)
        punta(60, color if frac >= 1 else RIEL)
        punta(120, color if frac > 0 else RIEL)
        if frac > 0:
            punta(120 + 300 * frac, color)
        return im.resize((t, t), Image.LANCZOS)

    def dibujar(self, valor, maximo, color, grande, chico, pie=""):
        self.delete("all")
        if self._tarea:
            self.after_cancel(self._tarea)
        t = self.tam
        meta = 0.0 if not maximo else max(0.0, min(1.0, valor / maximo))
        self._foto = ImageTk.PhotoImage(self._imagen(self._frac, color), master=self)
        self.create_image(0, 0, image=self._foto, anchor="nw")
        self.create_text(t / 2, t / 2 - px(9), text=grande.capitalize() if grande.isupper() else grande, fill=color
                         if color != NEUTRO else SUAVE, font=(FUENTE, 22 if len(grande) < 7 else 17, "bold"))
        self.create_text(t / 2, t / 2 + px(20), text=chico, fill=SUAVE, font=(FUENTE, 9), width=str(t - px(66)),
                         justify="center")
        if pie:
            self.create_text(t / 2, t - px(8), text=pie, fill=TEXTO, font=(FUENTE, 9))
        self._animar(self._frac, meta, color, 1)

    def _animar(self, desde, meta, color, i):
        x = 1 - (1 - i / self.CUADROS) ** 3         # parte rápido y termina suave
        self._frac = desde + (meta - desde) * x
        self._foto.paste(self._imagen(self._frac, color))
        self._tarea = self.after(18, lambda: self._animar(desde, meta, color, i + 1)) \
            if i < self.CUADROS and desde != meta else None


class VidaAceites(tk.Canvas):
    """Barras de vida útil de cada aceite: horas acumuladas sobre su frecuencia de cambio."""

    ALTO = 34
    COLOR = {"Cambio vencido": (ROJO, tema.EST_ROJO), "Cambio próximo": (tema.AMBAR, tema.EST_AMBAR),
             "En condiciones": (VERDE, tema.EST_VERDE)}

    def __init__(self, parent):
        super().__init__(parent, background=TARJETA, highlightthickness=0, height=px(200))
        self._filas, self._fotos = [], {}
        self.bind("<Configure>", lambda _e: self._dibujar())

    def dibujar(self, filas):
        self._filas = filas
        self.configure(height=max(px(60), px(len(filas) * self.ALTO + 26)))
        self._dibujar()

    def _pieza(self, w, h, color, frac=None):
        """Barra o etiqueta de puntas redondeadas (con `frac`, relleno parcial sobre el riel)."""
        clave = (w, h, color, None if frac is None else round(frac, 3))
        if clave not in self._fotos:
            k = 4
            im = Image.new("RGB", (w * k, h * k), TARJETA)
            d = ImageDraw.Draw(im)
            d.rounded_rectangle((0, 0, w * k - 1, h * k - 1), h * k / 2, fill=color if frac is None else RIEL)
            if frac:
                d.rounded_rectangle((0, 0, max(h * k, w * k * frac) - 1, h * k - 1), h * k / 2, fill=color)
            self._fotos[clave] = ImageTk.PhotoImage(im.resize((w, h), Image.LANCZOS), master=self)
        return self._fotos[clave]

    def _dibujar(self):
        self.delete("all")
        if len(self._fotos) > 150:
            self._fotos.clear()
        w = max(self.winfo_width(), px(400))
        # columnas según el espacio: nombre · barra · horas · estado
        corto = w < px(520)
        w_est, w_txt = px(112), px(96 if corto else 164)
        x_bar = px(170 if corto else 178)
        w_bar = max(px(40), w - x_bar - w_txt - w_est)
        y = px(6)
        cab = dict(anchor="w", fill=SUAVE, font=(FUENTE, 8))
        self.create_text(px(2), y + px(4), text="Componente", **cab)
        self.create_text(x_bar, y + px(4), text="Horas desde el último cambio / frecuencia", **cab)
        y += px(20)
        alto = px(self.ALTO)
        for a in self._filas:
            self.create_line(0, y, w, y, fill="#EDF0F4")
            cy = y + alto // 2
            self.create_text(px(2), cy, text=a["componente"], anchor="w", fill=TEXTO, font=(FUENTE, 9))
            col, (bg, fg) = self.COLOR.get(a["estado"], (NEUTRO, tema.EST_GRIS))
            hb = px(8)
            if es_num(a["acum"]) and a["frecuencia"]:
                frac = max(0.0, min(1.0, a["acum"] / a["frecuencia"]))
                txt = f"{fmt_num(a['acum'])} / {fmt_num(a['frecuencia'])} h"
                if es_num(a["rest"]) and not corto:
                    txt += f"  ·  restan {fmt_num(a['rest'])}" if a["rest"] > 0 else "  ·  vencido"
            else:
                frac = 0.0
                txt = f"{a['ult']} · cada {fmt_num(a['frecuencia'])} h"
            self.create_image(x_bar, cy - hb // 2, image=self._pieza(w_bar, hb, col, frac), anchor="nw")
            self.create_text(x_bar + w_bar + px(10), cy, text=txt, anchor="w", fill=SUAVE, font=(FUENTE, 8))
            etiqueta = a["estado"] if a["estado"] != "-" else "Sin registro"
            wp, hp = w_est - px(8), px(22)
            xe = w - wp
            self.create_image(xe, cy - hp // 2, image=self._pieza(wp, hp, bg), anchor="nw")
            self.create_text(xe + wp / 2, cy, text=etiqueta, fill=fg, font=(FUENTE, 8, "bold"))
            y += alto


class DialogoTexto(tk.Toplevel):
    """InputBox: mensaje multilínea + campo de texto."""

    def __init__(self, parent, msg, titulo, defecto=""):
        super().__init__(parent)
        self.title(titulo or TITULO)
        self.transient(parent)
        self.resizable(False, False)
        self.resultado = None
        ttk.Label(self, text=msg, justify="left", wraplength=520, padding=12).pack(anchor="w")
        self.var = tk.StringVar(value=defecto)
        e = ttk.Entry(self, textvariable=self.var, width=40)
        e.pack(padx=12, pady=(0, 8), anchor="w")
        b = ttk.Frame(self, padding=(12, 0, 12, 12))
        b.pack(fill="x")
        Boton(b, text="Aceptar", command=self._ok, tipo="Principal").pack(side="right", padx=4)
        Boton(b, text="Cancelar", command=self.destroy).pack(side="right")
        self.bind("<Return>", lambda _e: self._ok())
        self.bind("<Escape>", lambda _e: self.destroy())
        e.focus_set()
        e.select_range(0, "end")
        _centrar(self, parent)
        self.grab_set()
        self.wait_window()

    def _ok(self):
        self.resultado = self.var.get()
        self.destroy()


class DialogoResumen(tk.Toplevel):
    """Turno (obligatorio) y período del resumen de PM."""

    def __init__(self, parent, desde: str, hasta: str):
        super().__init__(parent)
        self.title(f"{TITULO} · Resumen de PM")
        self.transient(parent)
        self.resizable(False, False)
        self.resultado = None
        f = tk.Frame(self, background=TARJETA, padx=22, pady=18)
        f.pack(fill="both")
        self._img = tema.icono(self, "historial", 22, NAVY)
        tk.Label(f, image=self._img, text="  Resumen de PM ejecutadas", compound="left", background=TARJETA,
                 foreground=NAVY, font=(FUENTE, 13, "bold")).grid(row=0, column=0, columnspan=2, sticky="w")
        tk.Label(f, text="¿A qué turno pertenece este resumen?", background=TARJETA, foreground=TEXTO,
                 font=(FUENTE, 10, "bold")).grid(row=1, column=0, columnspan=2, sticky="w", pady=(14, 6))
        self.turno = tk.StringVar(value="")
        bt = tk.Frame(f, background=TARJETA)
        bt.grid(row=2, column=0, columnspan=2, sticky="w")
        self._botones = {}
        for t in ("Turno A", "Turno B"):
            b = tk.Label(bt, text=t, width=12, pady=10, cursor="hand2", font=(FUENTE, 11, "bold"),
                         background=SUAVE_FONDO, foreground=NAVY, highlightthickness=1, highlightbackground=BORDE)
            b.pack(side="left", padx=(0, 10))
            b.bind("<Button-1>", lambda _e, t=t: self._elegir(t))
            self._botones[t] = b
        tk.Label(f, text="Período (dd-mm-aaaa)", background=TARJETA, foreground=TEXTO, font=(FUENTE, 10, "bold")
                 ).grid(row=3, column=0, columnspan=2, sticky="w", pady=(16, 6))
        self.v1, self.v2 = tk.StringVar(value=desde), tk.StringVar(value=hasta)
        for i, (lbl, v) in enumerate((("Desde", self.v1), ("Hasta", self.v2))):
            tk.Label(f, text=lbl, background=TARJETA, foreground=SUAVE).grid(row=4 + i, column=0, sticky="w")
            ttk.Entry(f, textvariable=v, width=14).grid(row=4 + i, column=1, sticky="w", pady=2, padx=(8, 0))
        tk.Label(f, text="Por defecto: los últimos 7 días (semana del turno).", background=TARJETA,
                 foreground=SUAVE, font=(FUENTE, 8)).grid(row=6, column=0, columnspan=2, sticky="w", pady=(4, 0))
        b = tk.Frame(f, background=TARJETA)
        b.grid(row=7, column=0, columnspan=2, sticky="e", pady=(16, 0))
        Boton(b, text="Cancelar", command=self.destroy).pack(side="right")
        Boton(b, text="Generar PDF", command=self._ok, tipo="Principal").pack(side="right", padx=8)
        self.bind("<Escape>", lambda _e: self.destroy())
        _centrar(self, parent)
        self.grab_set()
        self.wait_window()

    def _elegir(self, t):
        self.turno.set(t)
        for k, b in self._botones.items():
            sel = k == t
            b.configure(background=tema.NAVY2 if sel else SUAVE_FONDO, foreground="#FFFFFF" if sel else NAVY,
                        highlightbackground=tema.NAVY2 if sel else BORDE)

    def _ok(self):
        from .util import parse_fecha
        if not self.turno.get():
            messagebox.showwarning(TITULO, "Seleccione el turno (Turno A o Turno B).", parent=self)
            return
        d1, d2 = parse_fecha(self.v1.get()), parse_fecha(self.v2.get())
        if d1 is None or d2 is None:
            messagebox.showwarning(TITULO, "Ingrese fechas válidas con formato dd-mm-aaaa.", parent=self)
            return
        if d2 < d1:
            messagebox.showwarning(TITULO, "La fecha «Hasta» debe ser igual o posterior a «Desde».", parent=self)
            return
        self.resultado = dict(turno=self.turno.get(), desde=d1, hasta=d2)
        self.destroy()


class DialogoEquipos(tk.Toplevel):
    """Elegir los equipos que entran en un reporte."""

    def __init__(self, parent, equipos, titulo="Reporte de horas para la PM"):
        super().__init__(parent)
        self.title(f"{TITULO} · {titulo}")
        self.transient(parent)
        self.resizable(False, False)
        self.resultado = None
        f = tk.Frame(self, background=TARJETA, padx=22, pady=18)
        f.pack(fill="both")
        self._img = tema.icono(self, "camion", 22, NAVY)
        tk.Label(f, image=self._img, text=f"  {titulo}", compound="left", background=TARJETA, foreground=NAVY,
                 font=(FUENTE, 13, "bold")).pack(anchor="w")
        tk.Label(f, text="Marque los equipos que quiere incluir:", background=TARJETA, foreground=TEXTO,
                 font=(FUENTE, 10, "bold")).pack(anchor="w", pady=(14, 6))
        caja = tk.Frame(f, background=TARJETA)
        caja.pack(anchor="w")
        self.vars = {}
        for i, (eq, desc) in enumerate(equipos):
            v = tk.BooleanVar(value=False)
            ttk.Checkbutton(caja, text=f"{eq}   {desc}", variable=v).grid(row=i // 2, column=i % 2, sticky="w",
                                                                          padx=(0, 24), pady=3)
            self.vars[eq] = v
        b0 = tk.Frame(f, background=TARJETA)
        b0.pack(anchor="w", pady=(8, 0))
        Boton(b0, text="Todos", command=lambda: self._todos(True)).pack(side="left")
        Boton(b0, text="Ninguno", command=lambda: self._todos(False)).pack(side="left",
                                                                                                    padx=6)
        b = tk.Frame(f, background=TARJETA)
        b.pack(fill="x", pady=(16, 0))
        Boton(b, text="Cancelar", command=self.destroy).pack(side="right")
        Boton(b, text="Generar PDF", command=self._ok, tipo="Principal").pack(side="right", padx=8)
        self.bind("<Escape>", lambda _e: self.destroy())
        _centrar(self, parent)
        self.grab_set()
        self.wait_window()

    def _todos(self, v):
        for x in self.vars.values():
            x.set(v)

    def _ok(self):
        sel = [eq for eq, v in self.vars.items() if v.get()]
        if not sel:
            messagebox.showwarning(TITULO, "Marque al menos un equipo.", parent=self)
            return
        self.resultado = sel
        self.destroy()


class DialogoVarios(tk.Toplevel):
    """Lista de casillas para elegir uno o varios elementos."""

    def __init__(self, parent, msg, opciones):
        super().__init__(parent)
        self.title(TITULO)
        self.transient(parent)
        self.resultado = None
        ttk.Label(self, text=msg, justify="left", wraplength=480, padding=12).pack(anchor="w")
        self.vars = []
        f = ttk.Frame(self, padding=(16, 0))
        f.pack(fill="both")
        for i, o in enumerate(opciones):
            v = tk.BooleanVar()
            ttk.Checkbutton(f, text=f"{i + 1}. {o}", variable=v).pack(anchor="w", pady=1)
            self.vars.append(v)
        b = ttk.Frame(self, padding=12)
        b.pack(fill="x")
        Boton(b, text="Aceptar", command=self._ok, tipo="Principal").pack(side="right", padx=4)
        Boton(b, text="Cancelar", command=self.destroy).pack(side="right")
        _centrar(self, parent)
        self.grab_set()
        self.wait_window()

    def _ok(self):
        sel = [i for i, v in enumerate(self.vars) if v.get()]
        if not sel:
            messagebox.showwarning(TITULO, "Marque al menos un aceite.", parent=self)
            return
        self.resultado = sel
        self.destroy()


class DialogoFila(tk.Toplevel):
    """Formulario para editar una fila (dict) según una especificación de columnas."""

    def __init__(self, parent, titulo, columnas, fila: dict):
        super().__init__(parent)
        self.title(titulo)
        self.transient(parent)
        self.resultado = None
        self.columnas = columnas
        self.vars = {}
        f = ttk.Frame(self, padding=12)
        f.pack(fill="both", expand=True)
        for i, (k, tit, tipo, ancho) in enumerate(columnas):
            ttk.Label(f, text=tit).grid(row=i, column=0, sticky="w", pady=2, padx=(0, 8))
            v = fila.get(k)
            if tipo == "fecha" and v is not None and hasattr(v, "strftime"):
                v = v.strftime("%d-%m-%Y")
            elif tipo in ("num", "int") and es_num(v):
                v = int(v) if float(v) == int(v) else v
            var = tk.StringVar(value="" if v is None else str(v))
            ttk.Entry(f, textvariable=var, width=max(12, min(ancho // 6, 70))).grid(row=i, column=1, sticky="w", pady=2)
            self.vars[k] = var
        b = ttk.Frame(self, padding=(12, 0, 12, 12))
        b.pack(fill="x")
        Boton(b, text="Aceptar", command=self._ok, tipo="Principal").pack(side="right", padx=4)
        Boton(b, text="Cancelar", command=self.destroy).pack(side="right")
        _centrar(self, parent)
        self.grab_set()
        self.wait_window()

    def _ok(self):
        from .util import parse_fecha
        out = {}
        for k, tit, tipo, _ in self.columnas:
            s = self.vars[k].get().strip()
            if tipo in ("num", "int"):
                if s == "":
                    out[k] = None
                    continue
                n = parse_num(s)
                if n is None:
                    messagebox.showwarning(TITULO, f"«{tit}» debe ser numérico.", parent=self)
                    return
                out[k] = int(n) if tipo == "int" else n
            elif tipo == "fecha":
                if s == "":
                    out[k] = None
                    continue
                d = parse_fecha(s)
                if d is None:
                    messagebox.showwarning(TITULO, f"«{tit}»: use el formato dd-mm-aaaa.", parent=self)
                    return
                out[k] = d
            else:
                out[k] = s
        self.resultado = out
        self.destroy()


class EditorTabla(tk.Toplevel):
    """Editor genérico de una tabla de configuración (lista de dicts)."""

    def __init__(self, parent, titulo, columnas, filas, al_guardar, nota=""):
        super().__init__(parent)
        self.title(f"{TITULO} · {titulo}")
        self.transient(parent)
        self.geometry(f"{px(1100)}x{px(560)}")
        self.columnas = columnas
        self.filas = [dict(f) for f in filas]
        self.al_guardar = al_guardar
        if nota:
            ttk.Label(self, text=nota, wraplength=1000, foreground=SUAVE, padding=(10, 8, 10, 0)).pack(anchor="w")
        marco, self.tv = tabla(self, [(k, t, a, "w") for k, t, _, a in columnas], height=18)
        marco.pack(fill="both", expand=True, padx=10, pady=8)
        self.tv.bind("<Double-1>", lambda _e: self.editar())
        b = ttk.Frame(self, padding=(10, 0, 10, 10))
        b.pack(fill="x")
        for txt, cmd in (("Agregar", self.agregar), ("Editar", self.editar), ("Eliminar", self.eliminar),
                         ("Subir", lambda: self.mover(-1)), ("Bajar", lambda: self.mover(1))):
            Boton(b, text=txt, command=cmd, tipo="Peligro" if txt == "Eliminar" else "Secundario").pack(side="left", padx=2)
        Boton(b, text="Guardar", command=self.guardar, tipo="Principal").pack(side="right", padx=2)
        Boton(b, text="Cancelar", command=self.destroy).pack(side="right", padx=2)
        self.refrescar()
        _centrar(self, parent)
        self.grab_set()

    def refrescar(self, sel=None):
        llenar(self.tv, [[f.get(k) for k, *_ in self.columnas] for f in self.filas])
        hijos = self.tv.get_children()
        if sel is not None and 0 <= sel < len(hijos):
            self.tv.selection_set(hijos[sel])
            self.tv.see(hijos[sel])

    def _sel(self):
        s = self.tv.selection()
        return self.tv.index(s[0]) if s else None

    def agregar(self):
        i = self._sel()
        base = dict(self.filas[i]) if i is not None else {}
        d = DialogoFila(self, "Agregar fila", self.columnas, base)
        if d.resultado is not None:
            pos = len(self.filas) if i is None else i + 1
            self.filas.insert(pos, d.resultado)
            self.refrescar(pos)

    def editar(self):
        i = self._sel()
        if i is None:
            return
        d = DialogoFila(self, "Editar fila", self.columnas, self.filas[i])
        if d.resultado is not None:
            self.filas[i].update(d.resultado)
            self.refrescar(i)

    def eliminar(self):
        i = self._sel()
        if i is not None and messagebox.askyesno(TITULO, "¿Eliminar la fila seleccionada?", parent=self):
            del self.filas[i]
            self.refrescar(min(i, len(self.filas) - 1))

    def mover(self, d):
        i = self._sel()
        if i is None or not 0 <= i + d < len(self.filas):
            return
        self.filas[i], self.filas[i + d] = self.filas[i + d], self.filas[i]
        self.refrescar(i + d)

    def guardar(self):
        self.al_guardar(self.filas)
        self.destroy()


class Desplazable(ttk.Frame):
    """Página con desplazamiento; la rueda del mouse avanza de forma gradual."""

    def __init__(self, parent, ancho_min=1080):
        super().__init__(parent, style="Pagina.TFrame")
        ancho_min = px(ancho_min)
        self.canvas = tk.Canvas(self, highlightthickness=0, background=FONDO, yscrollincrement=1)
        sy = ttk.Scrollbar(self, orient="vertical", command=self._barra, style="Pagina.Vertical.TScrollbar")
        sx = Barra(self, orient="horizontal", command=self.canvas.xview, style="Pagina.Horizontal.TScrollbar")
        self.interior = ttk.Frame(self.canvas, style="Pagina.TFrame", padding=12)
        self.interior.bind("<Configure>", lambda _e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self._win = self.canvas.create_window((0, 0), window=self.interior, anchor="nw")
        self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfigure(
            self._win, width=str(max(e.width, ancho_min))))
        self.canvas.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        sy.grid(row=0, column=1, sticky="ns")
        sx.colocar(row=1, column=0, sticky="ew")
        self.rowconfigure(0, weight=1)
        self.columnconfigure(0, weight=1)
        self._pend, self._tarea = 0.0, None
        self.canvas.bind("<Enter>", lambda _e: self.canvas.bind_all("<MouseWheel>", self._rueda))
        self.canvas.bind("<Leave>", lambda _e: self.canvas.unbind_all("<MouseWheel>"))

    def _barra(self, *a):
        self._pend = 0.0
        self.canvas.yview(*a)

    def _rueda(self, e):
        w = e.widget
        if isinstance(w, ttk.Treeview) and w.yview() != (0.0, 1.0):
            return                                  # la tabla tiene su propio desplazamiento
        muesca = e.delta / 120 if abs(e.delta) >= 120 else e.delta / 12   # el trackpad entrega valores pequeños
        self._pend -= muesca * px(90)
        if self._tarea is None:
            self._deslizar()

    def _deslizar(self):
        self._tarea = None
        paso = self._pend * 0.28
        if abs(self._pend) < 1:
            self._pend = 0.0
            return
        n = int(paso) or (1 if paso > 0 else -1)
        antes = self.canvas.canvasy(0)
        self.canvas.yview_scroll(n, "units")
        self._pend = 0.0 if self.canvas.canvasy(0) == antes else self._pend - n   # tope arriba o abajo
        if self._pend:
            self._tarea = self.after(12, self._deslizar)


def _centrar(win, parent):
    win.update_idletasks()
    try:
        x = parent.winfo_rootx() + (parent.winfo_width() - win.winfo_width()) // 2
        y = parent.winfo_rooty() + (parent.winfo_height() - win.winfo_height()) // 3
        win.geometry(f"+{max(0, x)}+{max(0, y)}")
    except tk.TclError:
        pass
