"""Tema visual «corporativo sobrio»: paleta, estilos ttk con esquinas suavizadas e íconos dibujados con Pillow.

Tk dibuja sin suavizado. Por eso los bordes de botones, campos, tarjetas y barras son imágenes de Pillow, dibujadas a
4 veces su tamaño y reducidas. ttk deja las esquinas fijas y rellena el centro repitiéndolo como baldosas: el centro
debe ser grande (ver `ampliar`), o pintar una tarjeta toma cientos de milisegundos."""
from __future__ import annotations

import math
import sys as _sys
import tkinter as tk
from tkinter import ttk

from PIL import Image, ImageDraw, ImageTk

from .escala import px

# ------------------------------------------------------------------ paleta
FONDO = "#F4F6F9"        # fondo de las páginas
TARJETA = "#FFFFFF"      # tarjetas
SUAVE_FONDO = "#F7F9FB"  # recuadros dentro de una tarjeta
BORDE = "#E0E5EC"
CAMPO_BORDE = "#C5CEDA"
NAVY = "#14233B"         # barra lateral y títulos
NAVY2 = "#22364F"        # ítem activo
NAVY_HOVER = "#1B2D47"
CABECERA = "#F1F4F8"     # encabezado de tablas
CABECERA_TXT = "#44546A"
TEXTO = "#1D2939"
SUAVE = "#5D6978"
ACENTO = "#E07A1F"       # marca del ítem activo e indicadores
PRINCIPAL = "#BF5710"    # botón principal (texto blanco legible)
VERDE = "#2B8552"
ROJO = "#C0392F"
AMBAR = "#C48A0A"
AZUL = "#1F5F9E"
NEUTRO = "#98A3B0"
RIEL = "#E6EAF0"         # fondo de medidores y barras
NARANJA_LOGO = "#F28C28"  # el logo también va en los PDF: su color no cambia
# estados: (fondo, texto)
EST_VERDE = ("#E8F4ED", "#1D6841")
EST_AMBAR = ("#FCF3DC", "#785305")
EST_ROJO = ("#FAE9E7", "#982B23")
EST_AZUL = ("#E6EFF8", "#1D4F82")
EST_GRIS = ("#EDF0F4", "#4C5866")

FUENTE = "Helvetica Neue" if _sys.platform == "darwin" else "Segoe UI"

_cache: dict = {}
_fotos: dict = {}        # imágenes de los estilos (Tk las borra si nadie las guarda)


def _rgb(c: str) -> tuple:
    c = c.lstrip("#")
    return tuple(int(c[i:i + 2], 16) for i in (0, 2, 4))


def mezclar(a: str, b: str, t: float) -> str:
    """Color intermedio entre `a` (t=0) y `b` (t=1)."""
    return "#%02X%02X%02X" % tuple(round(x + (y - x) * t) for x, y in zip(_rgb(a), _rgb(b)))


def redondeado(w: int, h: int, radio: float, relleno: str, borde: str | None = None, detras: str = TARJETA,
               grosor: float = 1) -> Image.Image:
    """Rectángulo de esquinas redondeadas y suavizadas, en píxeles reales, sobre el color `detras`."""
    k = 4
    im = Image.new("RGB", (w * k, h * k), detras)
    d = ImageDraw.Draw(im)
    caja = (0, 0, w * k - 1, h * k - 1)
    if borde:
        d.rounded_rectangle(caja, radio * k, fill=borde)
        g = grosor * k
        d.rounded_rectangle((g, g, w * k - 1 - g, h * k - 1 - g), max(0, radio * k - g), fill=relleno)
    else:
        d.rounded_rectangle(caja, radio * k, fill=relleno)
    return im.resize((w, h), Image.LANCZOS)


def ampliar(im: Image.Image, borde: int, w: int, h: int) -> Image.Image:
    """Agranda el centro de `im` hasta w×h (en píxeles) sin tocar los `borde` píxeles de cada orilla."""
    w0, h0, b = im.width, im.height, borde
    w, h = max(w, w0), max(h, h0)
    xs = ((0, b, 0, b), (b, w0 - b, b, w - b), (w0 - b, w0, w - b, w))
    ys = ((0, b, 0, b), (b, h0 - b, b, h - b), (h0 - b, h0, h - b, h))
    out = Image.new(im.mode, (w, h))
    for x0, x1, dx0, dx1 in xs:
        for y0, y1, dy0, dy1 in ys:
            if x1 > x0 and y1 > y0:
                out.paste(im.crop((x0, y0, x1, y1)).resize((dx1 - dx0, dy1 - dy0), Image.NEAREST), (dx0, dy0))
    return out


def _foto(root, clave, im) -> ImageTk.PhotoImage:
    _fotos[clave] = ImageTk.PhotoImage(im, master=root)
    return _fotos[clave]


# ------------------------------------------------------------------ botones
PASOS = 6                # cuadros del cambio de color al pasar el mouse
RADIO_BOTON = 6
BOTONES = {              # tipo: (fondo, borde, texto, fondo con mouse, borde con mouse, fondo al presionar)
    "Principal": (PRINCIPAL, PRINCIPAL, "#FFFFFF", "#A64A0B", "#A64A0B", "#8C3E08"),
    "Secundario": ("#FFFFFF", CAMPO_BORDE, "#26374F", "#EEF2F7", "#A9B6C6", "#DFE6EE"),
    "Peligro": ("#FFFFFF", "#E3B7B2", ROJO, "#FBEDEB", "#D08A83", "#F5DAD7"),
}


def _img_boton(tipo: str, detras: str, t: float = 0.0) -> Image.Image:
    f, b, _tx, f2, b2, _p = BOTONES[tipo]
    return _boton_ampliado(mezclar(f, f2, t), mezclar(b, b2, t), detras, max(1, px(1)))


def _boton_ampliado(relleno, borde, detras, grosor) -> Image.Image:
    r = px(RADIO_BOTON)
    n = 2 * r + 4
    return ampliar(redondeado(n, n, r, relleno, borde, detras, grosor), r + 1, px(190), px(36))


def _estilos_boton(root, s):
    r = px(RADIO_BOTON)
    n = 2 * r + 4
    for tipo, (f, b, tx, f2, b2, pres) in BOTONES.items():
        for nombre, detras in (("", TARJETA), ("Fondo.", FONDO)):
            est = f"{nombre}{tipo}.TButton"
            el = f"{nombre}{tipo}.borde"
            ims = {k: _foto(root, (el, k), im) for k, im in (
                ("n", _img_boton(tipo, detras)), ("a", _img_boton(tipo, detras, 1)),
                ("p", _boton_ampliado(pres, b2, detras, max(1, px(1)))),
                ("f", _boton_ampliado(f, AZUL, detras, max(2, px(2)))),
                ("d", _boton_ampliado("#EEF1F5", BORDE, detras, max(1, px(1)))))}
            s.element_create(el, "image", ims["n"], ("disabled", ims["d"]), ("pressed", ims["p"]),
                             ("active", ims["a"]), ("focus", ims["f"]), border=r + 1, padding=0, width=n, height=n, sticky="nswe")
            _config_boton(s, est, el, tx, detras)
            # dos ranuras animadas: un botón puede ir apagándose mientras el vecino se enciende
            for i in range(2):
                ela = f"{nombre}{tipo}.anim{i}"
                s.element_create(ela, "image", _foto(root, (ela, "x"), _img_boton(tipo, detras)), border=r + 1,
                                 padding=0, width=n, height=n, sticky="nswe")
                _config_boton(s, f"Anim{i}.{est}", ela, tx, detras)


def _config_boton(s, estilo, elemento, texto, detras):
    s.layout(estilo, [(elemento, {"sticky": "nswe", "children": [("Button.padding", {
        "sticky": "nswe", "children": [("Button.label", {"sticky": "nswe"})]})]})])
    s.configure(estilo, foreground=texto, background=detras, font=(FUENTE, 9, "bold"), anchor="center",
                padding=(px(14), px(8)))
    s.map(estilo, foreground=[("disabled", NEUTRO)], background=[])


# ------------------------------------------------------------------ estilos ttk
def aplicar(root: tk.Tk):
    s = ttk.Style(root)
    try:
        s.theme_use("clam")
    except tk.TclError:
        pass
    _cache.clear()
    _fotos.clear()
    base = (FUENTE, 10)
    root.option_add("*Font", base)
    root.option_add("*TLabel.font", "")          # si no, la letra general taparía la de cada estilo de título
    root.option_add("*Toplevel.background", TARJETA)
    for op, v in (("background", TARJETA), ("foreground", TEXTO), ("selectBackground", NAVY2),
                  ("selectForeground", "#FFFFFF"), ("borderWidth", 0), ("font", base)):
        root.option_add(f"*TCombobox*Listbox.{op}", v)
    root.configure(background=FONDO)
    s.configure(".", font=base, background=TARJETA, foreground=TEXTO, bordercolor=BORDE,
                lightcolor=BORDE, darkcolor=BORDE, troughcolor=RIEL, focuscolor=AZUL)
    for est in ("TFrame", "TLabel", "TLabelframe", "TLabelframe.Label"):
        s.configure(est, background=TARJETA, foreground=TEXTO)
    s.configure("Pagina.TFrame", background=FONDO)
    s.configure("Fondo.TFrame", background=FONDO)
    s.configure("Titulo.TLabel", foreground=NAVY, font=(FUENTE, 12, "bold"))
    s.configure("PagTitulo.TLabel", background=FONDO, foreground=NAVY, font=(FUENTE, 15, "bold"))
    s.configure("PagNota.TLabel", background=FONDO, foreground=SUAVE)
    s.configure("Nota.TLabel", foreground=SUAVE)
    s.configure("SecTitulo.TLabel", foreground=NAVY, font=(FUENTE, 12, "bold"))
    s.configure("Alerta.TLabel", foreground=ROJO, font=(FUENTE, 10, "bold"))
    s.configure("Oculto.TNotebook", background=FONDO, borderwidth=0, tabmargins=0, bordercolor=FONDO,
                lightcolor=FONDO, darkcolor=FONDO)
    s.layout("Oculto.TNotebook", [("Notebook.client", {"sticky": "nswe"})])
    s.layout("Oculto.TNotebook.Tab", [])
    s.configure("TNotebook", background=FONDO, borderwidth=0)

    fino = max(1, px(1))
    # tarjetas y recuadros
    for est, radio, rell, bor, detras, w, h in (("Card.TFrame", 10, TARJETA, BORDE, FONDO, 700, 500),
                                                ("Kpi.TFrame", 8, SUAVE_FONDO, "#EAEEF3", TARJETA, 260, 100)):
        r = px(radio)
        im = redondeado(2 * r + 8, 2 * r + 8, r, rell, bor, detras, fino)
        im = ampliar(im, r + 2, px(w), px(h))
        s.element_create(f"{est}.caja", "image", _foto(root, est, im), border=r + 2, width=1, height=1, sticky="nswe")
        s.layout(est, [(f"{est}.caja", {"sticky": "nswe"})])
        s.configure(est, background=rell)
    _estilos_boton(root, s)

    # campos de texto y listas desplegables
    r = px(6)
    n = 2 * r + 4
    campo = {k: _foto(root, ("campo", k), ampliar(redondeado(n, n, r, f, b, TARJETA, g), r + 1,
                                                      px(260), px(36))) for k, f, b, g in (
        ("n", "#FFFFFF", CAMPO_BORDE, fino), ("f", "#FFFFFF", AZUL, max(2, px(1.6))), ("a", "#FFFFFF", "#9FADBE", fino),
        ("d", "#EEF1F5", BORDE, fino))}
    s.element_create("Campo.field", "image", campo["n"], ("disabled", campo["d"]), ("focus", campo["f"]),
                     ("active", campo["a"]), border=r + 1, padding=max(2, px(2)), width=n, height=n, sticky="nswe")
    s.layout("TEntry", [("Campo.field", {"sticky": "nswe", "children": [("Entry.padding", {
        "sticky": "nswe", "children": [("Entry.textarea", {"sticky": "nswe"})]})]})])
    s.configure("TEntry", padding=(px(7), px(4)), foreground=TEXTO, insertcolor=TEXTO, selectbackground=NAVY2,
                selectforeground="#FFFFFF")
    s.element_create("Flecha.downarrow", "image", _foto(root, "flecha", _flecha(SUAVE)), sticky="")
    s.layout("TCombobox", [("Campo.field", {"sticky": "nswe", "children": [
        ("Flecha.downarrow", {"side": "right", "sticky": ""}),
        ("Combobox.padding", {"expand": "1", "sticky": "nswe",
                              "children": [("Combobox.textarea", {"sticky": "nswe"})]})]})])
    s.configure("TCombobox", padding=(px(7), px(4), px(2), px(4)), foreground=TEXTO, selectbackground="#FFFFFF",
                selectforeground=TEXTO)
    # casillas
    for est, detras in (("TCheckbutton", TARJETA), ("Fondo.TCheckbutton", FONDO)):
        ind = f"{est}.indicador"
        s.element_create(ind, "image", _foto(root, (ind, 0), _casilla(False, detras)),
                         ("selected", _foto(root, (ind, 1), _casilla(True, detras))),
                         ("active", _foto(root, (ind, 2), _casilla(False, detras, True))), sticky="w")
        s.layout(est, [("Checkbutton.padding", {"sticky": "nswe", "children": [
            (ind, {"side": "left", "sticky": ""}), ("Checkbutton.label", {"side": "left", "sticky": "nswe"})]})])
        s.configure(est, background=detras, foreground=TEXTO, padding=(0, px(2)))
        s.map(est, background=[])

    # tablas
    s.layout("Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
    s.configure("Treeview", rowheight=px(30), background=TARJETA, fieldbackground=TARJETA, borderwidth=0,
                font=(FUENTE, 9), foreground=TEXTO)
    s.map("Treeview", background=[("selected", "#DCE6F2")], foreground=[("selected", NAVY)])
    alto = px(8)
    cel = Image.new("RGB", (alto, alto), CABECERA)
    ImageDraw.Draw(cel).rectangle((0, alto - fino, alto, alto), fill="#CDD5DF")
    s.element_create("Cab.celda", "image", _foto(root, "cab", ampliar(cel, fino + 1, px(300), px(40))), border=(0, 0, 0, fino + 1), width=alto,
                     height=alto, sticky="nswe")
    s.layout("Treeview.Heading", [("Cab.celda", {"sticky": "nswe"}), ("Treeheading.padding", {
        "sticky": "nswe", "children": [("Treeheading.image", {"side": "right", "sticky": ""}),
                                       ("Treeheading.text", {"sticky": "we"})]})])
    s.configure("Treeview.Heading", background=CABECERA, foreground=CABECERA_TXT, font=(FUENTE, 9, "bold"),
                relief="flat", padding=(px(5), px(8)))
    s.map("Treeview.Heading", background=[], foreground=[])

    # barras de desplazamiento: delgadas, redondeadas y sin flechas
    a = px(10)
    for pref, detras in (("", TARJETA), ("Pagina.", FONDO)):
        riel = _foto(root, (pref, "riel"), Image.new("RGB", (px(300), px(300)), detras))
        for ori in ("Vertical", "Horizontal"):
            v = ori == "Vertical"
            ims = [_foto(root, (pref, ori, i), _pulgar_largo(a, c, detras, v)) for i, c in enumerate(
                ("#C3CCD7", "#9AA7B7", "#7C8A9C"))]
            s.element_create(f"{pref}{ori}.trough", "image", riel, border=0, width=a, height=a, sticky="nswe")
            s.element_create(f"{pref}{ori}.thumb", "image", ims[0], ("pressed", ims[2]), ("active", ims[1]),
                             border=(0, a // 2) if v else (a // 2, 0), width=a if v else 3 * a,
                             height=3 * a if v else a, sticky="nswe")
            s.layout(f"{pref}{ori}.TScrollbar", [(f"{pref}{ori}.trough", {"sticky": "ns" if v else "we", "children": [
                (f"{pref}{ori}.thumb", {"expand": "1", "sticky": "nswe"})]})])
            s.configure(f"{pref}{ori}.TScrollbar", background=detras)
    s.configure("Horizontal.TProgressbar", background=PRINCIPAL, troughcolor=RIEL, bordercolor=RIEL,
                lightcolor=PRINCIPAL, darkcolor=PRINCIPAL, thickness=px(8))


def _flecha(color) -> Image.Image:
    k, w, h = 4, px(22), px(12)
    im = Image.new("RGB", (w * k, h * k), "#FFFFFF")
    cx, cy, r = w * k * 0.42, h * k / 2, px(4) * k
    ImageDraw.Draw(im).line([(cx - r, cy - r / 2), (cx, cy + r / 2), (cx + r, cy - r / 2)], fill=color,
                            width=int(px(1.6) * k) or k, joint="curve")
    return im.resize((w, h), Image.LANCZOS)


def _casilla(marcada: bool, detras: str, sobre: bool = False) -> Image.Image:
    n, k = px(17), 4
    im = redondeado(n * k, n * k, px(4) * k, NAVY2 if marcada else "#FFFFFF",
                    NAVY2 if marcada else ("#8494A8" if sobre else "#AEBAC8"), detras, max(1, px(1.3)) * k)
    if marcada:
        u = n * k / 17
        ImageDraw.Draw(im).line([(4.5 * u, 8.8 * u), (7.4 * u, 11.7 * u), (12.6 * u, 5.8 * u)], fill="#FFFFFF",
                                width=int(1.9 * u), joint="curve")
    im = im.resize((n, n), Image.LANCZOS)
    con_aire = Image.new("RGB", (n + px(8), n), detras)      # separación con el texto
    con_aire.paste(im, (0, 0))
    return con_aire


def _pulgar(a: int, color: str, detras: str, vertical: bool) -> Image.Image:
    k, largo, m = 4, 2 * a + 4, px(2)
    im = Image.new("RGB", (a * k, largo * k), detras)
    ImageDraw.Draw(im).rounded_rectangle((m * k, 0, (a - m) * k - 1, largo * k - 1), (a - 2 * m) * k / 2, fill=color)
    im = im.resize((a, largo), Image.LANCZOS)
    return im if vertical else im.transpose(Image.ROTATE_90)


def _pulgar_largo(a, color, detras, vertical) -> Image.Image:
    im, n = _pulgar(a, color, detras, True), px(400)
    out = Image.new("RGB", (a, n), detras)
    m = im.height // 2
    out.paste(im.crop((0, 0, a, m)), (0, 0))
    out.paste(im.crop((0, m, a, m + 1)).resize((a, n - 2 * m)), (0, m))
    out.paste(im.crop((0, im.height - m, a, im.height)), (0, n - m))
    return out if vertical else out.transpose(Image.ROTATE_90)


# ------------------------------------------------------------------ íconos
def _base(n=256):
    img = Image.new("RGBA", (n, n), (0, 0, 0, 0))
    return img, ImageDraw.Draw(img)


def _engranaje(d, cx, cy, r_ext, r_int, r_hueco, dientes, color):
    pts = []
    for i in range(dientes * 4):
        a = 2 * math.pi * i / (dientes * 4)
        r = r_ext if (i % 4) in (1, 2) else r_int
        pts.append((cx + r * math.cos(a), cy + r * math.sin(a)))
    d.polygon(pts, fill=color)
    d.ellipse((cx - r_int + 4, cy - r_int + 4, cx + r_int - 4, cy + r_int - 4), fill=color)
    d.ellipse((cx - r_hueco, cy - r_hueco, cx + r_hueco, cy + r_hueco), fill=(0, 0, 0, 0))


def _llave(d, color, x0=40, y0=216, x1=176, y1=80, ancho=34):
    d.line((x0, y0, x1, y1), fill=color, width=ancho)
    d.ellipse((x0 - ancho / 2, y0 - ancho / 2, x0 + ancho / 2, y0 + ancho / 2), fill=color)
    d.ellipse((x1 - 46, y1 - 46, x1 + 46, y1 + 46), fill=color)
    dx, dy = (x1 - x0), (y1 - y0)
    n = math.hypot(dx, dy)
    ux, uy = dx / n, dy / n
    bx, by = x1 + ux * 34, y1 + uy * 34
    d.ellipse((bx - 26, by - 26, bx + 26, by + 26), fill=(0, 0, 0, 0))
    d.polygon([(x1 + ux * 10 - uy * 14, y1 + uy * 10 + ux * 14), (x1 + ux * 10 + uy * 14, y1 + uy * 10 - ux * 14),
               (bx + uy * 14, by - ux * 14), (bx - uy * 14, by + ux * 14)], fill=(0, 0, 0, 0))


def dibujar(nombre: str, color="#FFFFFF") -> Image.Image:
    img, d = _base()
    c = color
    T = (0, 0, 0, 0)
    if nombre == "config":
        _engranaje(d, 128, 128, 112, 86, 36, 9, c)
    elif nombre == "herramientas":
        _llave(d, c)
    elif nombre == "logo":
        d.ellipse((0, 0, 255, 255), fill=NARANJA_LOGO)
        _engranaje(d, 128, 128, 92, 70, 28, 9, "#FFFFFF")
        d.ellipse((100, 100, 156, 156), fill=NARANJA_LOGO)
        d.ellipse((114, 114, 142, 142), fill="#FFFFFF")
    elif nombre == "aceite":
        d.polygon([(128, 18), (58, 132), (198, 132)], fill=c)
        d.ellipse((56, 92, 200, 236), fill=c)
        d.ellipse((92, 150, 120, 200), fill=T)
    elif nombre == "litros":
        d.rounded_rectangle((56, 30, 200, 226), radius=26, fill=c)
        for y in (88, 168):
            d.rectangle((56, y - 6, 200, y + 6), fill=T)
        d.rectangle((150, 30, 172, 46), fill=T)
    elif nombre == "calendario":
        d.rounded_rectangle((28, 46, 228, 228), radius=24, outline=c, width=20)
        d.rectangle((28, 46, 228, 104), fill=c)
        for x in (80, 176):
            d.rounded_rectangle((x - 10, 20, x + 10, 74), radius=8, fill=c)
        for i in range(3):
            for j in range(2):
                x, y = 74 + i * 54, 140 + j * 46
                d.rectangle((x - 12, y - 12, x + 12, y + 12), fill=c)
    elif nombre == "kit":
        d.rounded_rectangle((34, 92, 222, 226), radius=14, fill=c)
        d.rounded_rectangle((22, 56, 234, 108), radius=12, fill=c)
        d.rectangle((22, 98, 234, 110), fill=T)
        d.rectangle((114, 56, 142, 226), fill=T)
        d.rectangle((96, 30, 160, 44), fill=c)
        d.rectangle((96, 30, 108, 60), fill=c)
        d.rectangle((148, 30, 160, 60), fill=c)
    elif nombre == "proyeccion":
        d.line((36, 28, 36, 222, 228, 222), fill=c, width=20, joint="curve")
        d.line((70, 186, 118, 128, 156, 156, 214, 70), fill=c, width=22, joint="curve")
        d.polygon([(226, 52), (178, 62), (216, 100)], fill=c)
    elif nombre == "historial":
        d.rounded_rectangle((44, 42, 212, 236), radius=20, outline=c, width=20)
        d.rounded_rectangle((88, 20, 168, 66), radius=12, fill=c)
        for y in (104, 146, 188):
            d.ellipse((76, y - 9, 94, y + 9), fill=c)
            d.line((112, y, 182, y), fill=c, width=16)
    elif nombre == "reloj":
        d.ellipse((24, 24, 232, 232), outline=c, width=22)
        d.line((128, 128, 128, 66), fill=c, width=20)
        d.line((128, 128, 174, 156), fill=c, width=20)
        d.ellipse((114, 114, 142, 142), fill=c)
    elif nombre == "panel":
        d.arc((22, 40, 234, 252), 180, 360, fill=c, width=30)
        for a in (200, 240, 300, 340):
            r = math.radians(a)
            d.line((128 + 70 * math.cos(r), 146 + 70 * math.sin(r), 128 + 86 * math.cos(r), 146 + 86 * math.sin(r)),
                   fill=c, width=12)
        d.line((128, 146, 186, 82), fill=c, width=18)
        d.ellipse((104, 122, 152, 170), fill=c)
        d.rounded_rectangle((60, 196, 196, 226), radius=10, fill=c)
    elif nombre == "ayuda":
        d.ellipse((20, 20, 236, 236), fill=c)
        d.ellipse((112, 62, 144, 94), fill=T)
        d.rounded_rectangle((112, 112, 144, 196), radius=10, fill=T)
    elif nombre == "lupa":
        d.ellipse((30, 30, 170, 170), outline=c, width=24)
        d.line((150, 150, 226, 226), fill=c, width=34)
        d.ellipse((208, 208, 240, 240), fill=c)
        _engranaje(d, 100, 100, 44, 34, 14, 8, c)
    elif nombre == "carta":
        d.rounded_rectangle((40, 36, 216, 236), radius=20, outline=c, width=18)
        d.rounded_rectangle((90, 16, 166, 62), radius=12, fill=c)
        d.polygon([(128, 86), (88, 150), (168, 150)], fill=c)
        d.ellipse((86, 118, 170, 202), fill=c)
        d.ellipse((108, 150, 124, 178), fill=T)
    elif nombre == "nube":
        d.ellipse((30, 92, 130, 192), fill=c)
        d.ellipse((84, 52, 196, 164), fill=c)
        d.ellipse((150, 100, 236, 186), fill=c)
        d.rectangle((70, 140, 196, 192), fill=c)
        d.polygon([(128, 92), (88, 140), (114, 140), (114, 176), (142, 176), (142, 140), (168, 140)], fill=T)
    elif nombre == "camion":
        d.rounded_rectangle((20, 70, 160, 180), radius=10, fill=c)
        d.polygon([(166, 100), (210, 100), (236, 140), (236, 180), (166, 180)], fill=c)
        for x in (66, 196):
            d.ellipse((x - 30, 162, x + 30, 222), fill=c)
            d.ellipse((x - 12, 180, x + 12, 204), fill=T)
    else:
        d.ellipse((60, 60, 196, 196), fill=c)
    return img


def icono(root, nombre: str, tam: int = 18, color="#FFFFFF") -> ImageTk.PhotoImage:
    """Ícono de `tam` unidades de diseño, generado al tamaño exacto de la pantalla."""
    tam = px(tam)
    clave = (nombre, tam, color)
    if clave not in _cache:
        img = dibujar(nombre, color).resize((tam, tam), Image.LANCZOS)
        _cache[clave] = ImageTk.PhotoImage(img, master=root)
    return _cache[clave]


def guardar_ico(ruta: str):
    img = dibujar("logo")
    img.save(ruta, sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
