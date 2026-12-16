"""Ventana principal: reemplaza las hojas y los botones del libro Excel."""
from __future__ import annotations

import datetime as dt
import os
import subprocess
import sys
import tkinter as tk
from collections import Counter
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import openpyxl

from . import TITULO, __version__, actualizar, carta, exportar, reporte_horas, resumen_pdf, tbo, tema
from . import tbo_analisis as ta
from .acciones import Acciones
from .db import PARAMS_DEF, Repositorio
from .importar import extraer_hoja, importar_libro
from .motor import PRECIOS_DEFECTO, Motor
from .util import es_num, fmt_fecha, fmt_fechahora, fmt_num, fmt_pct, fmt_tipo, parse_num
from .widgets import (AZUL, NARANJA, ROJO, VERDE, Desplazable, DialogoFila, DialogoTexto, DialogoVarios,
                      EditorTabla, DialogoEquipos, DialogoResumen, FranjaSeguridad, Medidor, Seccion, Tarjeta, VidaAceites, llenar, tabla)

NOMBRE_DB = "PlanificacionPM_datos.db"
ES_WINDOWS = sys.platform.startswith("win")
ES_MUESTRA = sys.platform == "darwin" or os.environ.get("PLANPM_DEMO") == "1"   # versión de muestra (Mac)


def _pesos(x) -> str:
    return f"${fmt_num(x)}" if es_num(x) else ""


def carpeta_datos() -> Path:
    """Carpeta de datos del programa.
    - Si junto al ejecutable ya existe una base de datos, se usa esa (modo portátil, p. ej. en una carpeta compartida).
    - Si no, Documentos\\PlanificacionPM (el .exe puede estar en el escritorio o en cualquier carpeta)."""
    junto = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path.cwd()
    if (junto / NOMBRE_DB).exists():
        return junto
    docs = Path.home() / "Documents"
    if not docs.exists():
        docs = Path.home()
    destino = docs / "PlanificacionPM"
    try:
        destino.mkdir(parents=True, exist_ok=True)
        return destino
    except OSError:
        alt = Path(os.environ.get("APPDATA") or Path.home()) / "PlanificacionPM"
        alt.mkdir(parents=True, exist_ok=True)
        return alt


def crear_acceso_directo() -> str:
    """Crea «Planificación PM» en el escritorio de Windows apuntando a este ejecutable."""
    if not sys.platform.startswith("win"):
        raise OSError("El acceso directo solo se crea en Windows.")
    exe = sys.executable if getattr(sys, "frozen", False) else sys.executable.replace("python.exe", "pythonw.exe")
    args = "" if getattr(sys, "frozen", False) else f'"{Path(sys.argv[0]).resolve()}"'
    ps = ("$d=[Environment]::GetFolderPath('Desktop');"
          "$s=(New-Object -ComObject WScript.Shell).CreateShortcut((Join-Path $d 'Planificación PM.lnk'));"
          f"$s.TargetPath='{exe}';$s.Arguments='{args}';"
          f"$s.WorkingDirectory='{Path(exe).parent}';$s.IconLocation='{exe},0';$s.Save();"
          "Write-Output (Join-Path $d 'Planificación PM.lnk')")
    r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps],
                       capture_output=True, text=True, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    if r.returncode != 0:
        raise OSError(r.stderr.strip() or "PowerShell no pudo crear el acceso directo.")
    return r.stdout.strip()


def abrir_archivo(ruta: str):
    try:
        if sys.platform.startswith("win"):
            os.startfile(ruta)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", ruta])
        else:
            subprocess.Popen(["xdg-open", ruta])
    except Exception as ex:  # pragma: no cover
        messagebox.showwarning(TITULO, f"No fue posible abrir el archivo:\n{ex}")


class UITk:
    """Implementación de la interfaz de diálogos (MsgBox / InputBox de VBA)."""

    def __init__(self, root):
        self.root = root

    def info(self, msg):
        messagebox.showinfo(TITULO, msg, parent=self.root)

    def aviso(self, msg):
        messagebox.showwarning(TITULO, msg, parent=self.root)

    def error(self, msg):
        messagebox.showerror(TITULO, msg, parent=self.root)

    def si_no(self, msg, defecto_no=False, icono="question"):
        return messagebox.askyesno(TITULO, msg, parent=self.root, icon=icono,
                                   default=messagebox.NO if defecto_no else messagebox.YES)

    def si_no_cancelar(self, msg):
        return messagebox.askyesnocancel(TITULO, msg, parent=self.root)

    def pedir(self, msg, titulo="", defecto=""):
        return DialogoTexto(self.root, msg, f"{TITULO} - {titulo}" if titulo else TITULO, defecto).resultado

    def elegir_varios(self, msg, opciones):
        return DialogoVarios(self.root, msg, opciones).resultado


class App(tk.Tk):
    def __init__(self, ruta_db: Path | None = None, hoy: dt.date | None = None, carga: bool = True):
        super().__init__()
        self.withdraw()
        self.title(f"{TITULO} · Mantención preventiva de equipos de perforación (v{__version__})"
                   + ("  ·  versión de muestra" if ES_MUESTRA else ""))
        self.geometry("1440x880")
        self.minsize(1000, 640)
        self._estilos()
        self.splash = None
        if carga:
            try:
                from .splash import PantallaCarga
                self.splash = PantallaCarga(self)
                self.splash.esperar(1.2)
            except Exception:
                self.splash = None
        self.ruta_db = ruta_db or carpeta_datos() / NOMBRE_DB
        self.repo = Repositorio(self.ruta_db)
        self.ui = UITk(self)
        self._demo_nueva = False
        if self.repo.vacia() and ES_MUESTRA:
            self._estado_carga("Creando datos de ejemplo")
            from .demo import crear_demo
            crear_demo(self.repo)
            self._demo_nueva = True
        elif self.repo.vacia():
            self._cerrar_carga(0)
            if not self._primer_inicio():
                self.after(10, self.destroy)
                return
        self._estado_carga("Calculando proyecciones")
        self.m = Motor(self.repo, hoy=hoy)
        self.acc = Acciones(self.m, self.ui)
        self.var_eq = tk.StringVar(value=self.repo.get_config("equipo_sel") or (self.m.lista_equipos() or [""])[0])
        self._estado_carga("Preparando panel")
        self._construir()
        self.refrescar()
        self._cerrar_carga(3.0)
        self.deiconify()
        self.lift()
        self.after(300, self._al_abrir)

    # ------------------------------------------------------------ pantalla de carga
    def _estado_carga(self, txt):
        if self.splash:
            self.splash.set_estado(txt)

    def _latido(self):
        if self.splash:
            self.splash.paso()

    def _cerrar_carga(self, minimo: float):
        """Cierra la pantalla de carga cuando lleva al menos `minimo` segundos visible."""
        if not self.splash:
            return
        falta = minimo - self.splash.transcurrido()
        if falta > 0:
            self.splash.set_estado("Listo")
            self.splash.esperar(falta)
        self.splash.cerrar()
        self.splash = None

    # ------------------------------------------------------------------ estilo
    def _estilos(self):
        tema.aplicar(self)
        try:
            self._logo = tema.icono(self, "logo", 64)
            self.iconphoto(True, self._logo)
        except tk.TclError:
            pass

    def _boton(self, parent, texto, cmd, color="Azul", **kw):
        return ttk.Button(parent, text=texto, command=cmd, style=f"{color}.TButton", **kw)

    ICONOS_SECCION = (("PERÍODO", "calendario"), ("PLAZO", "calendario"), ("SEMANA", "calendario"),
                      ("COMPRA", "litros"), ("ACEITES DEL", "litros"), ("MODELO DE FLOTA", "litros"),
                      ("AÑO", "proyeccion"), ("POR EQUIPO", "camion"), ("KITS", "kit"), ("REPUESTOS", "herramientas"),
                      ("Parámetros", "config"), ("Tablas", "config"), ("Datos", "historial"))

    def _seccion(self, parent, titulo, icono=None):
        if icono is None:
            icono = next((ic for clave, ic in self.ICONOS_SECCION if clave in titulo), "herramientas")
        return Seccion(parent, titulo, icono)

    # ------------------------------------------------------------ primer inicio
    def _primer_inicio(self) -> bool:
        messagebox.showinfo(
            TITULO, "Bienvenido.\n\nLa base de datos está vacía. Seleccione uno de estos archivos:\n\n"
                    "• El libro Excel original (Planificacion_PM .xlsm), para importar Historial, aceites, lecturas, "
                    "programación, configuración, kits y formatos de solicitud de análisis.\n"
                    "• Un respaldo del programa (.db), para recuperar todos los datos tal como estaban.\n\n"
                    f"Los datos se guardarán en:\n{self.ruta_db}")
        ruta = filedialog.askopenfilename(title="Libro Excel o respaldo a importar", filetypes=self.TIPOS_IMPORTAR)
        if not ruta:
            messagebox.showwarning(TITULO, "No se importó ningún archivo. El programa se cerrará.")
            return False
        try:
            r = self._importar_archivo(ruta)
        except Exception as ex:
            messagebox.showerror(TITULO, f"No fue posible importar el archivo.\nDetalle: {ex}")
            self.repo.vaciar_todo()
            self.repo.cx.commit()
            return False
        messagebox.showinfo(TITULO, f"Importación terminada:\n- {r.get('historial', 0)} PM del Historial\n"
                                    f"- {r.get('aceites', 0)} registros de aceite\n"
                                    f"- {r.get('plantillas', 0)} formatos de solicitud de análisis")
        self._ofrecer_acceso_directo()
        return True

    TIPOS_IMPORTAR = [("Excel o respaldo (.xlsm, .xlsx, .db)", "*.xlsm *.xlsx *.db"),
                      ("Libro de Excel", "*.xlsm *.xlsx"), ("Respaldo de Planificación PM", "*.db")]

    def _importar_archivo(self, ruta) -> dict:
        """Importa un libro Excel o restaura un respaldo .db, según la extensión."""
        if str(ruta).lower().endswith(".db"):
            return self.repo.restaurar_desde(ruta)
        return importar_libro(ruta, self.repo)

    def _ofrecer_acceso_directo(self):
        if sys.platform.startswith("win") and messagebox.askyesno(
                TITULO, "¿Desea crear un acceso directo «Planificación PM» en el escritorio para abrir el programa?"):
            self._acceso_directo(silencioso=True)

    def _acceso_directo(self, silencioso=False):
        try:
            ruta = crear_acceso_directo()
        except Exception as ex:
            messagebox.showwarning(TITULO, f"No fue posible crear el acceso directo.\nDetalle: {ex}")
            return
        messagebox.showinfo(TITULO, f"Acceso directo creado:\n{ruta}")

    def _al_abrir(self):
        """Auto_Open: solicita el horómetro de hoy del equipo seleccionado."""
        self.acc.actualizar_horometro(self.var_eq.get(), al_abrir=True)
        self.refrescar()
        if ES_WINDOWS:
            self._revisar_version_en_segundo_plano()
        if self._demo_nueva:
            self.ui.info("Versión de muestra con datos de ejemplo ficticios (flota D10 · D11 · D14 · D15 · D16).\n\n"
                         "Puede recorrer todas las pantallas, registrar PM y exportar reportes. Para usar datos "
                         "reales, importe un .xlsm o un respaldo .db desde Configuración > Datos.")

    # ------------------------------------------------------------ actualizaciones
    def _revisar_version_en_segundo_plano(self):
        """Al abrir: consulta en segundo plano si hay una versión nueva y la anuncia en la barra lateral."""
        import threading

        def tarea():
            try:
                info = actualizar.ultima_version(timeout=6)
            except Exception:
                return
            if info and actualizar.es_mas_nueva(info["version"]):
                self.after(0, lambda: self._anunciar_version(info))
        threading.Thread(target=tarea, daemon=True).start()

    def _anunciar_version(self, info):
        try:
            self.lbl_nueva.configure(text=f"⬆  Nueva versión {info['version']} disponible.\nClic para actualizar.")
            self.lbl_nueva.pack(side="bottom", fill="x", padx=12, pady=(0, 4))
        except tk.TclError:
            pass

    def _buscar_actualizacion(self):
        try:
            self.config(cursor="watch")
            self.update_idletasks()
            info = actualizar.ultima_version()
        except Exception as ex:
            self.ui.aviso("No fue posible consultar las actualizaciones (revise la conexión a internet).\n"
                          f"Detalle: {ex}\n\nTambién puede descargar la última versión desde:\n{actualizar.PAGINA}")
            return
        finally:
            self.config(cursor="")
        if not info or not actualizar.es_mas_nueva(info["version"]):
            self.ui.info(f"Ya tiene la última versión (v{__version__}).")
            return
        exe = actualizar.ejecutable_actual()
        if exe is None:
            self.ui.info(f"Hay una versión nueva ({info['version']}), pero el programa no se está ejecutando como "
                         f".exe. Descárguela desde:\n{actualizar.PAGINA}")
            return
        notas = info["notas"].strip()
        notas = ("\n\nNovedades:\n" + notas[:700]) if notas else ""
        if not messagebox.askyesno(TITULO, f"Hay una nueva versión disponible: {info['version']} "
                                           f"(instalada: v{__version__}).{notas}\n\n¿Desea descargarla e instalarla "
                                           "ahora? El programa se cerrará y se abrirá solo con la versión nueva. "
                                           "Sus datos se conservan (antes se hará un respaldo).", parent=self):
            return
        nuevo = exe.with_name("PlanificacionPM_nuevo.exe")
        dlg = tk.Toplevel(self)
        dlg.title(TITULO)
        dlg.transient(self)
        dlg.resizable(False, False)
        tk.Label(dlg, text=f"Descargando la versión {info['version']}…", background=tema.TARJETA,
                 font=(tema.FUENTE, 10, "bold"), padx=20, pady=12).pack(fill="x")
        barra = ttk.Progressbar(dlg, length=360, mode="determinate", maximum=100)
        barra.pack(padx=20, pady=(0, 18))
        dlg.grab_set()
        estado = {"pct": 0.0, "fin": False, "error": None}

        def progreso(hecho, total):
            estado["pct"] = hecho * 100 / total if total else 0

        def tarea():
            try:
                actualizar.descargar(info["url"], nuevo, progreso)
            except Exception as ex:
                estado["error"] = ex
            estado["fin"] = True

        import threading
        threading.Thread(target=tarea, daemon=True).start()

        def vigilar():
            barra["value"] = estado["pct"]
            if not estado["fin"]:
                self.after(150, vigilar)
                return
            dlg.destroy()
            if estado["error"]:
                self.ui.error(f"No fue posible descargar la actualización.\nDetalle: {estado['error']}\n\n"
                              f"Puede descargarla manualmente desde:\n{actualizar.PAGINA}")
                return
            try:
                self.repo.cx.commit()
                resp = self.ruta_db.with_name(f"{self.ruta_db.stem}_antes_de_actualizar_v{__version__}.db")
                destino = __import__("sqlite3").connect(str(resp))
                with destino:
                    self.repo.cx.backup(destino)
                destino.close()
                actualizar.instalar_y_reiniciar(nuevo, exe)
            except Exception as ex:
                self.ui.error(f"No fue posible instalar la actualización.\nDetalle: {ex}")
                return
            self.repo.cerrar()
            self.destroy()
            os._exit(0)
        vigilar()

    # ---------------------------------------------------------------- armado
    PAGINAS = (("Panel", "panel", "Panel del equipo"), ("Historial", "historial", "Historial de PM"),
               ("Aceites", "aceite", "Cambios de aceite"), ("Proyección", "proyeccion", "Proyección de PM"),
               ("Proyección aceites", "litros", "Compra de aceites"), ("Aceites por semanas", "calendario", "Aceites por semanas"),
               ("Kits a solicitar", "kit", "Kits a solicitar"), ("Kits PM", "herramientas", "Kits PM"),
               ("Carta de lubricación", "carta", "Carta de lubricación"), ("Asociados TBO", "lupa", "Asociados TBO"),
               ("Actualizar datos TBO", "nube", "Actualizar datos TBO"),
               ("Lecturas y programación", "reloj", "Lecturas y programación"),
               ("Configuración", "config", "Configuración"), ("Instrucciones", "ayuda", "Ayuda"))
    DESPLAZABLES = ("Panel", "Proyección aceites", "Aceites por semanas", "Kits a solicitar", "Configuración",
                    "Asociados TBO", "Carta de lubricación", "Actualizar datos TBO")

    def _construir(self):
        # ---- barra lateral
        lat = tk.Frame(self, background=tema.NAVY, width=226)
        lat.pack(side="left", fill="y")
        lat.pack_propagate(False)
        marca = tk.Frame(lat, background=tema.NAVY)
        marca.pack(fill="x", padx=16, pady=(18, 6))
        self._logo_lat = tema.icono(self, "logo", 44)
        tk.Label(marca, image=self._logo_lat, background=tema.NAVY).pack(side="left")
        tk.Label(marca, text="Mantención\nPreventiva", justify="left", background=tema.NAVY, foreground="#FFFFFF",
                 font=(tema.FUENTE, 13, "bold")).pack(side="left", padx=10)
        tk.Label(lat, text="EQUIPOS DE PERFORACIÓN", background=tema.NAVY, foreground=tema.ACENTO,
                 font=(tema.FUENTE, 8, "bold")).pack(anchor="w", padx=18, pady=(0, 6))
        FranjaSeguridad(lat, 6).pack(fill="x", pady=(4, 12))
        self._items = {}
        for nombre, ic, etiqueta in self.PAGINAS:
            self._items[nombre] = self._item_lateral(lat, nombre, ic, etiqueta)
        tk.Label(lat, text=f"v{__version__}  ·  " + ("versión de muestra" if ES_MUESTRA else "datos locales"),
                 background=tema.NAVY, foreground="#7F8DA3",
                 font=(tema.FUENTE, 8)).pack(side="bottom", anchor="w", padx=18, pady=12)
        self.lbl_nueva = tk.Label(lat, text="", background=tema.ACENTO, foreground="#FFFFFF", cursor="hand2",
                                  font=(tema.FUENTE, 9, "bold"), padx=10, pady=8, justify="left", wraplength=190)
        self.lbl_nueva.bind("<Button-1>", lambda _e: self._buscar_actualizacion())

        # ---- zona principal
        cuerpo = ttk.Frame(self, style="Pagina.TFrame")
        cuerpo.pack(side="left", fill="both", expand=True)
        cab = tk.Frame(cuerpo, background=tema.TARJETA)
        cab.pack(fill="x")
        izq = tk.Frame(cab, background=tema.TARJETA)
        izq.pack(side="left", padx=18, pady=10)
        self.lbl_pagina = tk.Label(izq, text="", background=tema.TARJETA, foreground=tema.NAVY,
                                   font=(tema.FUENTE, 16, "bold"))
        self.lbl_pagina.pack(anchor="w")
        tk.Label(izq, text="Planificación de mantención preventiva · equipos de perforación", background=tema.TARJETA,
                 foreground=tema.SUAVE, font=(tema.FUENTE, 9)).pack(anchor="w")
        der = tk.Frame(cab, background=tema.TARJETA)
        der.pack(side="right", padx=18, pady=10)
        caja = tk.Frame(der, background="#F1F4F8", padx=10, pady=4)
        caja.pack(side="left", padx=(0, 10))
        self._ic_camion = tema.icono(self, "camion", 22, tema.NAVY)
        tk.Label(caja, image=self._ic_camion, background="#F1F4F8").pack(side="left", padx=(0, 6))
        tk.Label(caja, text="EQUIPO", background="#F1F4F8", foreground=tema.SUAVE, font=(tema.FUENTE, 8, "bold")
                 ).pack(side="left", padx=(0, 6))
        self.cb_eq = ttk.Combobox(caja, textvariable=self.var_eq, values=self.m.lista_equipos(), width=6,
                                  state="readonly", font=(tema.FUENTE, 14, "bold"))
        self.cb_eq.pack(side="left")
        self.cb_eq.bind("<<ComboboxSelected>>", lambda _e: self._cambio_equipo())
        info = tk.Frame(der, background=tema.TARJETA)
        info.pack(side="left", padx=(4, 14))
        self.lbl_modelo = tk.Label(info, text="", background=tema.TARJETA, foreground=tema.NAVY,
                                   font=(tema.FUENTE, 10, "bold"))
        self.lbl_modelo.pack(anchor="w")
        self.lbl_horo = tk.Label(info, text="", background=tema.TARJETA, foreground=tema.SUAVE, font=(tema.FUENTE, 9))
        self.lbl_horo.pack(anchor="w")
        self._boton(der, "⟳  Actualizar horómetro", self._actualizar_horo, "Naranja").pack(side="left")
        FranjaSeguridad(cuerpo, 7).pack(fill="x")
        self.lbl_alerta = tk.Label(cuerpo, text="", background="#FDECEC", foreground="#A12A2A",
                                   font=(tema.FUENTE, 10, "bold"), anchor="w", padx=18, pady=6)

        self.nb = ttk.Notebook(cuerpo, style="Oculto.TNotebook")
        self.nb.pack(fill="both", expand=True)
        self.tabs = {}
        fns = {"Panel": self._tab_panel, "Historial": self._tab_historial, "Aceites": self._tab_aceites,
               "Proyección": self._tab_proyeccion, "Proyección aceites": self._tab_proy_aceites,
               "Aceites por semanas": self._tab_semanas, "Kits a solicitar": self._tab_kits_sol,
               "Kits PM": self._tab_kits_pm, "Lecturas y programación": self._tab_lecturas,
               "Configuración": self._tab_config, "Instrucciones": self._tab_instrucciones,
               "Asociados TBO": self._tab_tbo, "Carta de lubricación": self._tab_carta,
               "Actualizar datos TBO": self._tab_tbo_carga}
        for nombre, _ic, _et in self.PAGINAS:
            self._latido()
            f = ttk.Frame(self.nb, style="Pagina.TFrame")
            self.nb.add(f, text=nombre)
            self.tabs[nombre] = f
            if nombre in self.DESPLAZABLES:
                fns[nombre](f)
            else:
                tarjeta = ttk.Frame(f, style="Card.TFrame", padding=16)
                tarjeta.pack(fill="both", expand=True, padx=12, pady=12)
                fns[nombre](tarjeta)
        self.nb.bind("<<NotebookTabChanged>>", lambda _e: self._marcar_lateral())
        self._marcar_lateral()

    def _item_lateral(self, lat, nombre, ic, etiqueta):
        fila = tk.Frame(lat, background=tema.NAVY, cursor="hand2")
        fila.pack(fill="x")
        franja = tk.Frame(fila, width=4, background=tema.NAVY)
        franja.pack(side="left", fill="y")
        img_n = tema.icono(self, ic, 18, "#9FB0C6")
        img_a = tema.icono(self, ic, 18, tema.ACENTO)
        li = tk.Label(fila, image=img_n, background=tema.NAVY)
        li.pack(side="left", padx=(14, 10), pady=9)
        lt = tk.Label(fila, text=etiqueta, background=tema.NAVY, foreground="#C5D0DE", font=(tema.FUENTE, 10),
                      anchor="w")
        lt.pack(side="left", fill="x", expand=True)
        item = dict(fila=fila, franja=franja, li=li, lt=lt, img_n=img_n, img_a=img_a, etiqueta=etiqueta)

        def ir(_e=None):
            self.nb.select(self.tabs[nombre])

        def sobre(on):
            if self.nb.select() != str(self.tabs[nombre]):
                bg = tema.NAVY_HOVER if on else tema.NAVY
                for w in (fila, li, lt):
                    w.configure(background=bg)
        for w in (fila, li, lt):
            w.bind("<Button-1>", ir)
            w.bind("<Enter>", lambda _e: sobre(True))
            w.bind("<Leave>", lambda _e: sobre(False))
        return item

    def _marcar_lateral(self):
        actual = self.nb.select()
        for nombre, it in self._items.items():
            activo = actual == str(self.tabs[nombre])
            bg = tema.NAVY2 if activo else tema.NAVY
            for w in (it["fila"], it["li"], it["lt"]):
                w.configure(background=bg)
            it["franja"].configure(background=tema.ACENTO if activo else tema.NAVY)
            it["li"].configure(image=it["img_a"] if activo else it["img_n"])
            it["lt"].configure(foreground="#FFFFFF" if activo else "#C5D0DE",
                               font=(tema.FUENTE, 10, "bold" if activo else "normal"))
            if activo:
                self.lbl_pagina.configure(text=it["etiqueta"])

    # ---------------------------------------------------------------- PANEL
    def _tab_panel(self, tab):
        d = Desplazable(tab)
        d.pack(fill="both", expand=True)
        p = d.interior
        # PM ACTUAL
        s1 = self._seccion(p, "PM ACTUAL", "herramientas")
        s1.grid(row=0, column=0, sticky="nsew", padx=4, pady=4)
        self.t = {}
        self.medidor = Medidor(s1, 176)
        self.medidor.grid(row=0, column=0, rowspan=3, padx=(0, 10), sticky="n")
        for i, (k, tit) in enumerate((("pm", "PM actual (pendiente)"), ("est_prog", "Estado de programación"),
                                      ("obj", "Horómetro objetivo"), ("venc", "Vencimiento proyectado"),
                                      ("fprog", "Fecha programada"), ("cumpl", "Cumplimiento última PM"),
                                      ("fsug", "Fecha sugerida para programar"))):
            t = Tarjeta(s1, tit, 15)
            t.grid(row=i // 3, column=1 + i % 3, sticky="nsew", padx=3, pady=3)
            self.t[k] = t
        for c in range(1, 4):
            s1.columnconfigure(c, weight=1, uniform="pm")
        self.lbl_detalle = ttk.Label(s1, text="", wraplength=560, style="Nota.TLabel")
        self.lbl_detalle.grid(row=3, column=0, columnspan=4, sticky="w", pady=(6, 6))
        fp = ttk.Frame(s1)
        fp.grid(row=4, column=0, columnspan=4, sticky="w")
        ttk.Label(fp, text="Asignar fecha programada (dd-mm-aaaa):").pack(side="left")
        self.var_fprog = tk.StringVar()
        ttk.Entry(fp, textvariable=self.var_fprog, width=12).pack(side="left", padx=6)
        self._boton(fp, "Programar PM", self._programar).pack(side="left")
        self.lbl_nota_prog = ttk.Label(s1, text="", style="Nota.TLabel", wraplength=430)
        self.lbl_nota_prog.grid(row=5, column=0, columnspan=4, sticky="w", pady=(4, 0))
        self._boton(s1, "Reporte horas a PM (PDF)", self._reporte_horas, "Naranja").grid(
            row=6, column=0, columnspan=4, sticky="w", pady=(8, 0))

        # ESTADO DE MANTENCIÓN
        s2 = self._seccion(p, "ESTADO DE MANTENCIÓN", "panel")
        s2.grid(row=0, column=1, sticky="nsew", padx=4, pady=4)
        for i, (k, tit) in enumerate((("ult", "Última PM ejecutada"), ("ult_horo", "Horómetro última PM"),
                                      ("ult_fecha", "Fecha última PM"), ("prom", "Promedio real (h/día)"),
                                      ("acum", "Horas acumuladas"), ("rest", "Horas para la PM actual"),
                                      ("estado", "Estado de la PM actual"), ("post", "Próxima PM (posterior)"),
                                      ("post_horo", "Horómetro próxima PM"), ("post_fecha", "Fecha estimada"),
                                      ("semana", "Semana actual"))):
            t = Tarjeta(s2, tit, 16)
            t.grid(row=i // 3, column=i % 3, sticky="nsew", padx=3, pady=3)
            self.t[k] = t
        for c in range(3):
            s2.columnconfigure(c, weight=1, uniform="em")

        # CONTROL DE ACEITES
        s3 = self._seccion(p, "CONTROL DE ACEITES", "aceite")
        s3.grid(row=1, column=1, sticky="nsew", padx=4, pady=4)
        self.s3 = s3
        self.vida = VidaAceites(s3)
        self.vida.pack(fill="both", expand=True)
        b = ttk.Frame(s3)
        b.pack(fill="x", pady=(6, 0))
        self._boton(b, "Cambio de aceite", self._cambio_aceite, "Naranja").pack(side="left")
        self._boton(b, "Actualizar solicitud de aceites", self._solicitud, "Verde").pack(side="left", padx=6)

        # AVANCE DE HORÓMETRO PROYECTADO
        s4 = self._seccion(p, "AVANCE DE HORÓMETRO PROYECTADO", "proyeccion")
        s4.grid(row=2, column=0, columnspan=2, sticky="nsew", padx=4, pady=4)
        self.s4 = s4
        m, self.tv_av = tabla(s4, [("a", "Avance", 190, "w"), ("d", "Diario (h/día)", 90, "center"),
                                   ("s", "Semanal (h)", 90, "center"), ("m", "Mensual (h)", 90, "center"),
                                   ("h", "Horómetro estimado hoy", 150, "center"), ("p", "Horómetro a fecha", 190, "center"),
                                   ("o", "Objetivo PM (h)", 120, "center"), ("dif", "Diferencia vs objetivo (h)", 160, "center")],
                              height=2, stretch_last=False)
        m.pack(fill="x")

        # DATOS DE LA PM A DAR POR EJECUTADA
        s5 = self._seccion(p, "DATOS DE LA PM A DAR POR EJECUTADA", "historial")
        s5.grid(row=1, column=0, sticky="nsew", padx=4, pady=4)
        self.var_tipo = tk.StringVar()
        self.var_fecha = tk.StringVar()
        self.var_horo = tk.StringVar()
        self.var_obs = tk.StringVar()
        ttk.Label(s5, text="Tipo de PM").grid(row=0, column=0, sticky="w")
        self.cb_tipo = ttk.Combobox(s5, textvariable=self.var_tipo, width=10, state="readonly")
        self.cb_tipo.grid(row=0, column=1, sticky="w", pady=2)
        self.lbl_tipo_sug = ttk.Label(s5, text="", style="Nota.TLabel")
        self.lbl_tipo_sug.grid(row=0, column=2, sticky="w", padx=8)
        ttk.Label(s5, text="Fecha de ejecución").grid(row=1, column=0, sticky="w")
        ttk.Entry(s5, textvariable=self.var_fecha, width=12).grid(row=1, column=1, sticky="w", pady=2)
        self.lbl_horas_desde = ttk.Label(s5, text="", style="Nota.TLabel")
        self.lbl_horas_desde.grid(row=1, column=2, sticky="w", padx=8)
        ttk.Label(s5, text="Horómetro de ejecución (h)").grid(row=2, column=0, sticky="w")
        e = ttk.Entry(s5, textvariable=self.var_horo, width=12)
        e.grid(row=2, column=1, sticky="w", pady=2)
        self.var_horo.trace_add("write", lambda *_: self._horas_desde())
        self.lbl_prog_form = ttk.Label(s5, text="", style="Nota.TLabel")
        self.lbl_prog_form.grid(row=2, column=2, sticky="w", padx=8)
        ttk.Label(s5, text="Observación (opcional)").grid(row=3, column=0, sticky="w")
        ttk.Entry(s5, textvariable=self.var_obs, width=36).grid(row=3, column=1, columnspan=2, sticky="w", pady=2)
        b = ttk.Frame(s5)
        b.grid(row=4, column=0, columnspan=3, sticky="w", pady=(8, 0))
        self._boton(b, "Dar ejecutada", self._dar_ejecutada, "Verde").pack(side="left")
        self._boton(b, "Limpiar formulario", self._restaurar_form, "Gris").pack(side="left", padx=6)
        self._boton(b, "Eliminar última PM", self._eliminar, "Rojo").pack(side="left")
        ttk.Label(s5, text="Valores propuestos automáticamente: modifíquelos solo si la PM real difiere. «Dar "
                           "ejecutada» registra la PM y confirma aceite por aceite. «Eliminar última PM» deshace el "
                           "último registro del equipo.", style="Nota.TLabel", wraplength=480
                  ).grid(row=5, column=0, columnspan=3, sticky="w", pady=(8, 0))

        # ÚLTIMAS PM
        s6 = self._seccion(p, "ÚLTIMAS PM REGISTRADAS DEL EQUIPO", "reloj")
        s6.grid(row=3, column=0, sticky="nsew", padx=4, pady=4)
        m, self.tv_ult = tabla(s6, [("t", "Tipo PM", 70, "center"), ("f", "Fecha ejecución", 100, "center"),
                                    ("h", "Horómetro", 80, "center"), ("i", "Horas intervalo", 95, "center"),
                                    ("p", "Programada", 90, "center")], height=6)
        m.pack(fill="both", expand=True)
        self._boton(s6, "Resumen de PM (PDF)", self._resumen_pm, "Naranja").pack(anchor="w", pady=(8, 0))

        # KIT + PROYECCIÓN 6 MESES
        s7 = self._seccion(p, "KIT DE MANTENIMIENTO", "kit")
        s7.grid(row=3, column=1, rowspan=2, sticky="nsew", padx=4, pady=4)
        self.s7 = s7
        self.lbl_kit = ttk.Label(s7, text="", font=(tema.FUENTE, 9, "bold"), foreground=AZUL, wraplength=640,
                                 justify="left")
        self.lbl_kit.pack(anchor="w")
        m, self.tv_kit = tabla(s7, [("n", "N° de parte", 130, "w"), ("c", "Cantidad", 70, "center"),
                                    ("u", "Ubicación", 90, "center"), ("k", "Comentario", 300, "w")], height=14)
        m.pack(fill="both", expand=True)

        s8 = self._seccion(p, "PROYECCIÓN 6 MESES (resumen · detalle en la pestaña Proyección)", "calendario")
        s8.grid(row=4, column=0, sticky="nsew", padx=4, pady=4)
        self.s8 = s8
        m, self.tv_6m = tabla(s8, [("m", "Mes", 120, "w"), ("a", "PM 250", 70, "center"), ("b", "PM 500", 70, "center"),
                                   ("c", "PM 1000", 70, "center"), ("d", "PM cierre", 80, "center"),
                                   ("t", "Total", 60, "center")], height=7, stretch_last=False)
        m.pack(fill="x")
        for c in range(2):
            p.columnconfigure(c, weight=1, uniform="panel")
        for w in p.grid_slaves():
            w.grid_configure(padx=6, pady=6)

    def _restaurar_form(self):
        e = self.m.estado(self.eq)
        self.cb_tipo.configure(values=[str(t) for t in self.m.tipos_validos(e["modelo"])])
        self.var_tipo.set(fmt_tipo(e["sugerido"]))
        self.var_fecha.set(fmt_fecha(self.m.hoy))
        self.var_horo.set(fmt_tipo(e["horo_in"]) if e["horo_in"] is not None else "")
        self.var_obs.set("")
        self._horas_desde()

    def _horas_desde(self):
        try:
            e = self.m.estado(self.eq)
        except Exception:
            return
        h = parse_num(self.var_horo.get())
        txt = f"Horas desde últ. PM: {fmt_num(h - e['ult_horo'])}" if (e["n"] > 0 and h is not None) else \
            "Horas desde últ. PM: -"
        self.lbl_horas_desde.configure(text=txt)

    def _refrescar_panel(self):
        m, eq = self.m, self.eq
        e = m.estado(eq)
        hay = e["n"] > 0
        lect = e["con_lectura"]
        self.lbl_modelo.configure(text=f"Modelo {e['modelo']}  ·  Faena {e['faena']}")
        self.lbl_horo.configure(text=f"Horómetro hoy: {fmt_num(e['horo_in']) if lect else '-'} h  ·  "
                                     f"lectura {fmt_fecha(e['fecha_lect']) or '-'}")
        if e["alerta"]:
            self.lbl_alerta.configure(text=f"⚠  {e['alerta']}")
            self.lbl_alerta.pack(fill="x", before=self.nb)
        else:
            self.lbl_alerta.pack_forget()
        col_g = {"Vencida": ROJO, "Próxima": "#E0A100", "En plazo": VERDE}.get(e["estado"], "#9AA6B2")
        intervalo = float(m.p["intervalo"])
        if hay:
            grande = f"{fmt_num(e['rest'])} h" if e["rest"] > 0 else "VENCIDA"
            chico = f"para la PM {fmt_tipo(e['sugerido'])}" if e["rest"] > 0 else \
                f"excedida en {fmt_num(-e['rest'])} h"
            pie = f"{fmt_num(max(0, e['acum']))} de {fmt_num(intervalo)} h usadas"
        else:
            grande, chico, pie = "–", "sin historial", ""
        self.medidor.dibujar(max(0.0, e["acum"]) if hay else 0, intervalo, col_g, grande, chico, pie)
        col_prog = {"PROGRAMADA": VERDE, "PROGRAMADA CON RIESGO": NARANJA, "PROGRAMACIÓN VENCIDA": ROJO,
                    "NO PROGRAMADA": ROJO}.get(e["estado_prog"], AZUL)
        self.t["pm"].set(f"PM {fmt_tipo(e['sugerido'])}" if hay else "-")
        self.t["est_prog"].set(e["estado_prog"], col_prog)
        self.t["obj"].set(e["proyectado"] if hay else "-")
        self.t["venc"].set(e["fecha_proy"] if hay and lect else "-")
        self.t["fprog"].set(e["fprog"] or "Sin programar")
        self.t["cumpl"].set(e["cumplimiento"])
        self.t["fsug"].set(e["fecha_sug"] if hay and lect else "-",
                           titulo="Fecha sugerida para programar" if not hay else
                           f"Fecha sugerida ({e['margen_dias']} {'día' if e['margen_dias'] == 1 else 'días'} antes)")
        self.lbl_detalle.configure(text=e["detalle_prog"])
        self.lbl_nota_prog.configure(text="Fecha vacía + «Programar PM» = anular la programación vigente.  ·  "
                                          f"Margen de seguridad: {fmt_pct(m.p['margen_prog'])} de los días restantes.")
        col_est = {"Vencida": ROJO, "Próxima": NARANJA, "En plazo": VERDE}.get(e["estado"], AZUL)
        self.t["ult"].set(f"PM {fmt_tipo(e['ult_tipo'])}" if hay else "Sin registros")
        self.t["ult_horo"].set(e["ult_horo"] if hay else "-")
        self.t["ult_fecha"].set(e["ult_fecha"] if hay else "-")
        self.t["prom"].set(fmt_num(e["promedio"], 1),
                           titulo=f"Promedio real últimas {fmt_tipo(m.p['pm_prom'])} PM (h/día)" if e["base"]
                           else "Promedio por defecto (h/día)")
        self.t["acum"].set(e["acum"] if hay else "-")
        self.t["rest"].set(e["rest"] if hay else "-", ROJO if hay and e["rest"] <= 0 else None)
        self.t["estado"].set(e["estado"], col_est)
        self.t["post"].set(f"PM {fmt_tipo(e['posterior'])}" if hay else "-")
        self.t["post_horo"].set(e["horo_post"] if hay else "-")
        self.t["post_fecha"].set(e["fecha_post"] if hay and lect else "-")
        self.t["semana"].set(f"S{m.hoy.isocalendar()[1]:02d}")
        # Aceites
        self.s3.configure(text=f"CONTROL DE ACEITES · MODELO {e['modelo']} (horas desde el último cambio)")
        self.vida.dibujar(m.control_aceites(eq))
        # Avance
        self.s4.configure(text=f"AVANCE DE HORÓMETRO PROYECTADO · EQUIPO {eq}   (cálculos con avance real + "
                               f"{fmt_pct(m.p['avance_extra'])})")
        ok = hay and lect
        ref = "(programada)" if (e["fprog"] and e["fprog"] >= m.hoy) else "(sugerida)"
        self.tv_av.heading("p", text=f"Horómetro al {e['fecha_av_pm']:%d-%m} {ref}")
        self.tv_av.heading("o", text=f"Objetivo PM {fmt_tipo(e['sugerido'])} (h)")
        llenar(self.tv_av, [
            ["Real (promedio últimas PM)", fmt_num(e["promedio"], 2), fmt_num(e["av_sem"], 1), fmt_num(e["av_mes"], 1),
             e["horo_est_hoy_real"] if ok else "-", e["horo_av_pm_real"] if ok else "-",
             e["proyectado"] if hay else "-", e["horo_av_pm_real"] - e["proyectado"] if ok else "-"],
            [f"Con +{fmt_pct(m.p['avance_extra'])} (usado en cálculos)", fmt_num(e["promedio_proy"], 2),
             fmt_num(e["promedio_proy"] * 7, 1), fmt_num(e["promedio_proy"] * 30, 1),
             e["horo_est_hoy"] if ok else "-", e["horo_av_pm"] if ok else "-", "",
             e["horo_av_pm"] - e["proyectado"] if ok else "-"]],
            ["rojo" if ok and e["horo_av_pm_real"] > e["proyectado"] else "",
             "rojo" if ok and e["horo_av_pm"] > e["proyectado"] else ""])
        # Formulario
        self._restaurar_form()
        self.lbl_tipo_sug.configure(text=f"Tipo sugerido: PM {fmt_tipo(e['sugerido'])}")
        self.lbl_prog_form.configure(text=f"Programación: {fmt_fecha(e['fprog']) if e['fprog'] else 'No programada'}")
        # Últimas PM
        filas = []
        for f in list(reversed(m.hist_eq.get(eq, [])))[:6]:
            filas.append([f"PM {fmt_tipo(f['tipo'])}", f["fecha"], f["horo"], f["horas"], f["fprog"] or "No"])
        llenar(self.tv_ult, filas)
        # Kit
        kits = m.kits_de(e["modelo"], e["sugerido"])
        self.s7.configure(text=f"KIT DE MANTENIMIENTO · PM {fmt_tipo(e['sugerido'])} · {e['modelo']}"
                               + (f"  ({len(kits)} kits)" if len(kits) > 1 else ""))
        filas, tags, txt = [], [], []
        for k in kits:
            txt.append(f"Kit {k['kit']}  ·  Ubicación {k['ubic_kit']}  ·  Equipos {k['equipos_txt']}")
            if len(kits) > 1:
                filas.append([f"KIT {k['kit']}", "", k["ubic_kit"], f"Equipos {k['equipos_limpio']}"])
                tags.append("total")
            for ln in k["lineas"]:
                sub = ln["tipo_linea"] == "SUB"
                filas.append([ln["np"], "" if sub else ln["cant"], "" if sub else ln["ubic"], ln["com"]])
                tags.append("kit" if sub else "")
        self.lbl_kit.configure(text="\n".join(txt) if txt else "Sin kit definido")
        llenar(self.tv_kit, filas, tags)
        # 6 meses
        r6 = m.resumen_meses(eq, 6)
        self.tv_6m.heading("d", text=f"PM {r6['tipos'][-1]}")
        filas = [[f["mes"].strftime("%m-%Y"), *f["cuenta"], f["total"]] for f in r6["filas"]]
        filas.append(["Total período", *r6["total"], sum(r6["total"])])
        llenar(self.tv_6m, filas, [""] * 6 + ["total"])

    # --------------------------------------------------------- acciones Panel
    @property
    def eq(self):
        return self.var_eq.get()

    def _cambio_equipo(self):
        self.repo.set_config("equipo_sel", self.eq)
        self.refrescar()

    def _actualizar_horo(self):
        if self.acc.actualizar_horometro(self.eq):
            self.refrescar()

    def _dar_ejecutada(self):
        if self.acc.dar_ejecutada(self.eq, self.var_tipo.get(), self.var_fecha.get(), self.var_horo.get(),
                                  self.var_obs.get()):
            self.refrescar()
        else:
            self.refrescar(solo_calculo=True)

    def _programar(self):
        if self.acc.programar_pm(self.eq, self.var_fprog.get()):
            self.var_fprog.set("")
            self.refrescar()

    def _eliminar(self):
        if self.acc.eliminar_ultima_pm(self.eq):
            self.refrescar()

    def _cambio_aceite(self):
        if self.acc.cambio_aceite_individual(self.eq):
            self.refrescar()

    def _guardar_como(self, nombre, titulo):
        ruta = filedialog.asksaveasfilename(parent=self, title=titulo, initialfile=nombre,
                                            initialdir=str(self.ruta_db.parent), defaultextension=".xlsx",
                                            filetypes=[("Libro de Excel", "*.xlsx")])
        if not ruta:
            return None
        if not ruta.lower().endswith(".xlsx"):
            ruta += ".xlsx"
        return ruta

    def _tras_exportar(self, msg, ruta):
        if messagebox.askyesno(TITULO, f"{msg}\n\n¿Desea abrir el archivo exportado?", parent=self):
            abrir_archivo(ruta)

    def _error_export(self, ex):
        messagebox.showerror(TITULO, f"No fue posible exportar.\nDetalle: {ex}\n\n"
                                     "Si el archivo de destino está abierto, ciérrelo y vuelva a intentarlo.", parent=self)

    def _solicitud(self):
        """«Actualizar solicitud de aceites»: considera los cambios de aceite posteriores a la última PM."""
        eq = self.eq
        if not self.acc.equipo_valido(eq):
            return
        self.acc.recargar()
        try:
            ult, post = exportar.cambios_posteriores(self.m, eq)
        except ValueError as ex:
            self.ui.aviso(str(ex))
            return
        sufijo = "actualizada" if post else f"PM{fmt_tipo(ult['tipo'])}"
        ruta = self._guardar_como(f"Solicitud_analisis_lubricante_{eq}_{sufijo}_{self.m.hoy:%d-%m-%Y}.xlsx",
                                  "Exportar solicitud de análisis de lubricante")
        if not ruta:
            return
        try:
            r = exportar.exportar_solicitud(self.m, eq, ruta)
        except Exception as ex:
            self._error_export(ex)
            return
        base = f"PM {fmt_tipo(r['tipo'])} del {fmt_fecha(r['fecha'])} ({fmt_num(r['horo'])} h)"
        if r["actualizada"]:
            txt = (f"Solicitud actualizada con los cambios de aceite posteriores a la última PM.\n\n"
                   f"Equipo {eq} · última {base}\n"
                   f"Aceites con SI (cambiados después de la PM): {r['n_si']} de {r['n_filas']}\n- "
                   + "\n- ".join(r["detalle"])
                   + (f"\n\nLos aceites con NO muestran sus horas acumuladas al horómetro de hoy "
                      f"({fmt_num(r['horo_hoy'])} h)." if es_num(r["horo_hoy"]) else ""))
        else:
            txt = (f"No hay cambios de aceite posteriores a la última PM: la solicitud corresponde a esa PM.\n\n"
                   f"Equipo {eq} · {base}\nAceites cambiados (SI): {r['n_si']} de {r['n_filas']}.")
        self._tras_exportar(f"Solicitud de análisis exportada:\n{ruta}\n\n{txt}", ruta)

    def _resumen_pm(self):
        hoy = self.m.hoy
        d = DialogoResumen(self, fmt_fecha(hoy - dt.timedelta(days=6)), fmt_fecha(hoy))
        if not d.resultado:
            return
        t, d1, d2 = d.resultado["turno"], d.resultado["desde"], d.resultado["hasta"]
        nombre = f"Resumen_PM_{t.replace(' ', '')}_{d1:%d-%m-%Y}_al_{d2:%d-%m-%Y}.pdf"
        ruta = filedialog.asksaveasfilename(parent=self, title="Guardar resumen de PM", initialfile=nombre,
                                            initialdir=str(self.ruta_db.parent), defaultextension=".pdf",
                                            filetypes=[("Documento PDF", "*.pdf")])
        if not ruta:
            return
        if not ruta.lower().endswith(".pdf"):
            ruta += ".pdf"
        try:
            r = resumen_pdf.exportar_resumen_pdf(self.m, d1, d2, t, ruta, self.acc.usuario())
        except Exception as ex:
            self._error_export(ex)
            return
        k = r["kpi"]
        self._tras_exportar(f"Resumen de PM ({t}) exportado:\n{ruta}\n\nPeríodo {fmt_fecha(d1)} al {fmt_fecha(d2)}: "
                            f"{k['n_pm']} PM en {len(k['equipos'])} equipo(s) · {k['aceites']} aceites cambiados · "
                            f"{k['ac_pend']} pendientes.", ruta)

    # -------------------------------------------------------------- HISTORIAL
    COLS_HIST = [("id", "ID", 50, "center"), ("equipo", "Equipo", 60, "center"), ("modelo", "Modelo", 70, "center"),
                 ("faena", "Faena", 55, "center"), ("tipo", "Tipo PM", 65, "center"),
                 ("fecha", "Fecha ejecución", 100, "center"), ("horo", "Horómetro", 80, "center"),
                 ("horas", "Horas desde PM anterior", 140, "center"), ("fprog", "Fecha programada", 105, "center"),
                 ("obs", "Observación", 260, "w"), ("reg_el", "Registrado el", 120, "center"),
                 ("reg_por", "Registrado por", 160, "w"), ("pos", "Pos. ciclo", 70, "center")]

    def _barra_filtro(self, parent, var, al_cambiar):
        f = ttk.Frame(parent)
        ttk.Label(f, text="Equipo:").pack(side="left")
        cb = ttk.Combobox(f, textvariable=var, width=8, state="readonly")
        cb.pack(side="left", padx=4)
        cb.bind("<<ComboboxSelected>>", lambda _e: al_cambiar())
        return f, cb

    def _tab_historial(self, tab):
        ttk.Label(tab, text="HISTORIAL DE MANTENCIONES PREVENTIVAS EJECUTADAS", style="Titulo.TLabel").pack(anchor="w")
        ttk.Label(tab, text="Registros generados con «Dar ejecutada» y eliminables con «Eliminar última PM» del Panel. "
                            "Doble clic para editar una fila (las posiciones de ciclo se recalculan solas).",
                  style="Nota.TLabel").pack(anchor="w")
        barra = ttk.Frame(tab)
        barra.pack(fill="x", pady=6)
        self.var_fh = tk.StringVar(value="Todos")
        f, self.cb_fh = self._barra_filtro(barra, self.var_fh, self._refrescar_historial)
        f.pack(side="left")
        self._boton(barra, "Editar fila", self._editar_hist).pack(side="left", padx=6)
        self._boton(barra, "Reparar claves", lambda: (self.acc.reparar_claves(), self.refrescar()), "Gris"
                    ).pack(side="left")
        self._boton(barra, "Corregir fechas futuras", lambda: (self.acc.corregir_fechas_futuras(), self.refrescar()),
                    "Gris").pack(side="left", padx=6)
        self._boton(barra, "Exportar tabla a Excel", self._exportar_hist, "Verde").pack(side="left")
        self._boton(barra, "Resumen de PM (PDF)", self._resumen_pm, "Naranja").pack(side="left", padx=6)
        self.lbl_nh = ttk.Label(barra, text="", style="Nota.TLabel")
        self.lbl_nh.pack(side="right")
        m, self.tv_h = tabla(tab, self.COLS_HIST, height=25)
        m.pack(fill="both", expand=True)
        self.tv_h.bind("<Double-1>", lambda _e: self._editar_hist())

    def _filas_hist(self):
        fil = self.var_fh.get()
        return [f for f in self.m.hist if fil in ("", "Todos") or f["equipo"] == fil]

    def _refrescar_historial(self):
        filas = self._filas_hist()
        self._hist_vista = filas
        datos = []
        for f in filas:
            datos.append([str(f["id"]), f["equipo"], f["modelo"], f["faena"], fmt_tipo(f["tipo"]), f["fecha"], f["horo"],
                          f["horas"], f["fprog"], f["obs"], fmt_fechahora(f["reg_el"]), f["reg_por"],
                          f["pos"] if f["pos"] is not None else ""])
        llenar(self.tv_h, datos)
        if self.tv_h.get_children():
            self.tv_h.see(self.tv_h.get_children()[-1])
        self.lbl_nh.configure(text=f"{len(filas)} registro(s)")

    def _editar_hist(self):
        s = self.tv_h.selection()
        if not s:
            self.ui.aviso("Seleccione una fila del Historial.")
            return
        f = self._hist_vista[self.tv_h.index(s[0])]
        cols = [("tipo", "Tipo PM", "num", 80), ("fecha", "Fecha ejecución (dd-mm-aaaa)", "fecha", 100),
                ("horo", "Horómetro", "num", 80), ("horas", "Horas desde PM anterior", "num", 80),
                ("fprog", "Fecha programada (dd-mm-aaaa)", "fecha", 100), ("obs", "Observación", "txt", 400)]
        d = DialogoFila(self, f"Editar PM ID {f['id']} · {f['equipo']}", cols, f)
        if d.resultado is None:
            return
        with self.repo.transaccion():
            self.repo.actualizar_historial(f["seq"], d.resultado)
        self.m.recargar()
        self.acc.reparar_claves(silencioso=True)
        self.refrescar()

    def _exportar_tabla(self, nombre, titulo, cols, filas):
        ruta = self._guardar_como(nombre, titulo)
        if not ruta:
            return
        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = titulo[:31]
            for j, c in enumerate(cols):
                ws.cell(1, 1 + j, c[1])
            for i, f in enumerate(filas):
                for j, v in enumerate(f):
                    cel = ws.cell(2 + i, 1 + j, v)
                    if isinstance(v, dt.datetime):
                        cel.number_format = "dd-mm-yyyy hh:mm"
                    elif isinstance(v, dt.date):
                        cel.number_format = "dd-mm-yyyy"
            exportar.formato_tabla(ws, 1, 1, len(filas) + 1, len(cols), 0)
            for j, c in enumerate(cols):
                ws.column_dimensions[openpyxl.utils.get_column_letter(1 + j)].width = max(10, c[2] // 7)
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            wb.save(ruta)
        except Exception as ex:
            self._error_export(ex)
            return
        self._tras_exportar(f"Tabla exportada:\n{ruta}", ruta)

    def _exportar_hist(self):
        self._exportar_tabla("Historial_PM.xlsx", "Historial", self.COLS_HIST,
                             [[f[c[0]] for c in self.COLS_HIST] for f in self._filas_hist()])

    # ---------------------------------------------------------------- ACEITES
    COLS_AC = [("id_pm", "ID PM", 55, "center"), ("equipo", "Equipo", 60, "center"),
               ("comp", "Componente", 220, "w"), ("horo", "Horómetro cambio", 110, "center"),
               ("origen", "Origen", 120, "center"), ("reg_el", "Registrado el", 120, "center"),
               ("horas_ac", "Horas acumuladas al cambio", 170, "center")]

    def _tab_aceites(self, tab):
        ttk.Label(tab, text="REGISTRO DE CAMBIOS DE ACEITE", style="Titulo.TLabel").pack(anchor="w")
        ttk.Label(tab, text="Se registra con «Dar ejecutada» o «Cambio de aceite» y se borra con «Eliminar última PM». "
                            "«No cambiado» = correspondía pero aún no se ha cambiado.", style="Nota.TLabel").pack(anchor="w")
        barra = ttk.Frame(tab)
        barra.pack(fill="x", pady=6)
        self.var_fa = tk.StringVar(value="Todos")
        f, self.cb_fa = self._barra_filtro(barra, self.var_fa, self._refrescar_aceites)
        f.pack(side="left")
        self._boton(barra, "Editar fila", self._editar_ac).pack(side="left", padx=6)
        self._boton(barra, "Recalcular horas acumuladas",
                    lambda: (self.acc.recalcular_horas_aceites(), self.refrescar()), "Gris").pack(side="left")
        self._boton(barra, "Exportar tabla a Excel", self._exportar_ac, "Verde").pack(side="left", padx=6)
        self.lbl_na = ttk.Label(barra, text="", style="Nota.TLabel")
        self.lbl_na.pack(side="right")
        m, self.tv_a = tabla(tab, self.COLS_AC, height=25)
        m.pack(fill="both", expand=True)
        self.tv_a.bind("<Double-1>", lambda _e: self._editar_ac())

    def _filas_ac(self):
        fil = self.var_fa.get()
        return [a for a in self.m.ac if fil in ("", "Todos") or a["equipo"] == fil]

    def _refrescar_aceites(self):
        filas = self._filas_ac()
        self._ac_vista = filas
        llenar(self.tv_a, [[str(a["id_pm"]), a["equipo"], a["comp"], a["horo"], a["origen"], fmt_fechahora(a["reg_el"]),
                            a["horas_ac"]] for a in filas])
        if self.tv_a.get_children():
            self.tv_a.see(self.tv_a.get_children()[-1])
        self.lbl_na.configure(text=f"{len(filas)} registro(s)")

    def _editar_ac(self):
        s = self.tv_a.selection()
        if not s:
            self.ui.aviso("Seleccione una fila de la tabla de aceites.")
            return
        a = self._ac_vista[self.tv_a.index(s[0])]
        d = DialogoFila(self, f"Editar cambio de aceite · {a['equipo']}",
                        [("comp", "Componente", "txt", 300), ("horo", "Horómetro cambio", "num", 80),
                         ("origen", "Origen (En PM / Fuera de PM / No cambiado / Cambio individual)", "txt", 200)], a)
        if d.resultado is None:
            return
        with self.repo.transaccion():
            self.repo.actualizar_aceite(a["seq"], d.resultado)
        self.m.recargar()
        if messagebox.askyesno(TITULO, "¿Recalcular las horas acumuladas de todos los cambios de aceite?", parent=self):
            self.acc.recalcular_horas_aceites(silencioso=True)
        self.refrescar()

    def _exportar_ac(self):
        self._exportar_tabla("Cambios_aceite.xlsx", "Aceites", self.COLS_AC,
                             [[a[c[0]] for c in self.COLS_AC] for a in self._filas_ac()])

    # ------------------------------------------------------------- PROYECCIÓN
    def _tab_proyeccion(self, tab):
        self.lbl_proy_tit = ttk.Label(tab, text="", style="Titulo.TLabel")
        self.lbl_proy_tit.pack(anchor="w")
        ttk.Label(tab, text="Parte de la PM actual (fecha programada o proyectada) y suma el intervalo por PM al ritmo "
                            "del avance proyectado, siguiendo el ciclo del modelo.", style="Nota.TLabel").pack(anchor="w")
        m, self.tv_pm = tabla(tab, [("m", "Mes", 90, "w"), ("a", "PM 250", 70, "center"), ("b", "PM 500", 70, "center"),
                                    ("c", "PM 1000", 70, "center"), ("d", "PM cierre", 80, "center"),
                                    ("t", "Total", 60, "center"), ("x", "Detalle (fecha estimada)", 600, "w")], height=8)
        m.pack(fill="x", pady=6)
        ttk.Label(tab, text="PM proyectadas", style="Seccion.TLabelframe.Label").pack(anchor="w")
        m, self.tv_pl = tabla(tab, [("k", "N°", 50, "center"), ("t", "Tipo PM", 80, "center"),
                                    ("h", "Horómetro objetivo", 130, "center"), ("f", "Fecha estimada", 120, "center"),
                                    ("s", "Semana", 80, "center"), ("x", "", 100, "w")], height=20)
        m.pack(fill="both", expand=True)

    def _refrescar_proyeccion(self):
        eq = self.eq
        self.lbl_proy_tit.configure(text=f"PROYECCIÓN DE PM A 6 MESES · EQUIPO {eq}")
        r = self.m.resumen_meses(eq, 6)
        self.tv_pm.heading("d", text=f"PM {r['tipos'][-1]}")
        filas = [[f["mes"].strftime("%m-%Y"), *f["cuenta"], f["total"], f["detalle"]] for f in r["filas"]]
        e = self.m.estado(eq)
        filas.append(["Total período", *r["total"], sum(r["total"]),
                      f"Primera PM: PM {fmt_tipo(e['sugerido'])}" if e["n"] else "-"])
        llenar(self.tv_pm, filas, [""] * 6 + ["total"])
        llenar(self.tv_pl, [[x["k"], f"PM {fmt_tipo(x['tipo'])}", x["horo"], x["fecha"],
                             f"S{x['fecha'].isocalendar()[1]:02d}", ""] for x in r["proyeccion"]])

    # ------------------------------------------------------ PROYECCIÓN ACEITES
    def _tab_proy_aceites(self, tab):
        d = Desplazable(tab)
        d.pack(fill="both", expand=True)
        p = d.interior
        s1 = self._seccion(p, "1. PERÍODO A PROYECTAR")
        s1.pack(fill="x", pady=6, padx=6)
        self.var_desde = tk.StringVar()
        self.var_hasta = tk.StringVar()
        ttk.Label(s1, text="Desde (dd-mm-aaaa)").grid(row=0, column=0, sticky="w")
        ttk.Entry(s1, textvariable=self.var_desde, width=12).grid(row=0, column=1, padx=4)
        ttk.Label(s1, text="Hasta (dd-mm-aaaa)").grid(row=1, column=0, sticky="w")
        ttk.Entry(s1, textvariable=self.var_hasta, width=12).grid(row=1, column=1, padx=4)
        self._boton(s1, "Definir período", self._definir_periodo).grid(row=0, column=2, rowspan=2, padx=6)
        self._boton(s1, "Exportar", self._exportar_compra, "Verde").grid(row=0, column=3, rowspan=2, padx=6)
        self._boton(s1, "Aceites por semanas", lambda: self.nb.select(self.tabs["Aceites por semanas"]), "Naranja"
                    ).grid(row=0, column=4, rowspan=2, padx=6)
        self._boton(s1, "Kits a solicitar", lambda: self.nb.select(self.tabs["Kits a solicitar"]), "Morado"
                    ).grid(row=0, column=5, rowspan=2, padx=6)
        self.lbl_per = ttk.Label(s1, text="", style="Nota.TLabel", justify="left")
        self.lbl_per.grid(row=0, column=6, rowspan=2, padx=12, sticky="w")
        ttk.Label(s1, text="«Desde» a partir del 01-01-2023 y «Hasta» como máximo hoy + 60 meses. El tramo anterior a "
                           "hoy suma las PM ejecutadas del Historial; desde hoy, las PM proyectadas.",
                  style="Nota.TLabel").grid(row=2, column=0, columnspan=7, sticky="w", pady=(6, 0))
        self.s_pa2 = self._seccion(p, "2. COMPRA DEL PERÍODO")
        self.s_pa2.pack(fill="x", pady=6, padx=6)
        self.pa2_marco = ttk.Frame(self.s_pa2)
        self.pa2_marco.pack(fill="x")
        self.s_pa3 = self._seccion(p, "3. RESUMEN POR AÑO DEL PERÍODO (litros sin margen; mes a mes en el Excel exportado)")
        self.s_pa3.pack(fill="x", pady=6, padx=6)
        self.pa3_marco = ttk.Frame(self.s_pa3)
        self.pa3_marco.pack(fill="x")
        s4 = self._seccion(p, "4. PM DEL PERÍODO POR EQUIPO")
        s4.pack(fill="x", pady=6, padx=6)
        m, self.tv_pa4 = tabla(s4, [("r", "Referencia", 200, "w"), *[(f"e{i}", "", 110, "center") for i in range(8)]],
                               height=7, stretch_last=False)
        m.pack(fill="x")
        self.s_pa5 = self._seccion(p, "5. CONSUMO POR MODELO DE FLOTA (informativo)")
        self.s_pa5.pack(fill="x", pady=6, padx=6)
        self.pa5_marco = ttk.Frame(self.s_pa5)
        self.pa5_marco.pack(fill="x")

    def _periodo_actual(self):
        per = self.repo.get_config("periodos", {})
        f = lambda s: dt.date.fromisoformat(s) if s else None  # noqa: E731
        return f(per.get("desde")), f(per.get("hasta")), f(per.get("sem_ini")), per.get("sem_n") or 4

    def _ant_actual(self):
        per = self.repo.get_config("periodos", {})
        f = lambda s: dt.date.fromisoformat(s) if s else None  # noqa: E731
        return f(per.get("ant_desde")), f(per.get("ant_hasta"))

    def _reemplazar_tabla(self, marco, columnas, filas, tags=None, height=None):
        for w in marco.winfo_children():
            w.destroy()
        m, tv = tabla(marco, columnas, height=height or len(filas), stretch_last=False)
        m.pack(fill="x")
        llenar(tv, filas, tags)
        return tv

    def _refrescar_proy_aceites(self):
        d1, d2, _, _ = self._periodo_actual()
        per = self.m.periodo(d1, d2)
        self._per = per
        self.var_desde.set(fmt_fecha(per["ini"]))
        self.var_hasta.set(fmt_fecha(per["fin"]))
        self.lbl_per.configure(text=f"Período: {fmt_fecha(per['ini'])} al {fmt_fecha(per['fin'])} "
                                    f"({fmt_num(per['dias'])} días)\n{self.m.texto_tramos(per['ini'], per['fin'])}")
        m = self.m
        self.s_pa2.configure(text=f"2. COMPRA DEL PERÍODO {fmt_fecha(per['ini'])} AL {fmt_fecha(per['fin'])} · "
                                  "FLOTA COMPLETA (litros)")
        eqs = per["equipos"]
        cols = [("p", "N° parte", 68, "w"), ("n", "Lubricante", 200, "w"), *[(f"q{i}", e, 52, "center")
                                                                            for i, e in enumerate(eqs)],
                ("ej", "Ejecutado (L)", 88, "center"), ("pr", "Proyectado (L)", 92, "center"),
                ("t", "Total (L)", 70, "center"), ("mg", f"Margen {fmt_pct(m.p['margen'])}", 82, "center"),
                ("cm", "Con margen (L)", 98, "center"), ("ta", f"Tarros ({fmt_tipo(m.p['tarro'])} L)", 88, "center"),
                ("so", "Sobrante (L)", 82, "center"), ("pu", "Precio unitario", 100, "center"),
                ("vt", "Total $", 110, "center")]
        filas = [[f["parte"], f["nombre"], *f["por_eq"], f["ejec"], f["proy"], f["total"], f["margen"], f["con_margen"],
                  f["tarros"], f["sobrante"], _pesos(f["precio"]), _pesos(f["valor"])] for f in per["filas"]]
        tot = ["TOTAL", ""] + [sum(r[i] for r in filas) for i in range(2, len(cols) - 2)] + ["", _pesos(per["total_valor"])]
        npm = ["", "N° de PM", *per["n_pm"], per["n_ej_total"], per["n_pr_total"], per["n_ej_total"] + per["n_pr_total"],
               "", "", "", "", "", ""]
        self._reemplazar_tabla(self.pa2_marco, cols, filas + [tot, npm], [""] * len(filas) + ["total", "total"])
        partes = per["partes"]
        cols = [("a", "Año", 70, "w"), ("e", "PM ejecutadas", 100, "center"), ("p", "PM proyectadas", 105, "center"),
                *[(f"l{i}", pt, 85, "center") for i, pt in enumerate(partes)], ("t", "Total litros", 100, "center")]
        filas = [[str(a["ano"]), a["n_ej"], a["n_pr"], *[a["litros"][pt] for pt in partes], a["total"]] for a in per["anos"]]
        filas.append(["TOTAL"] + [sum(r[i] for r in filas) for i in range(1, len(cols))])
        self._reemplazar_tabla(self.pa3_marco, cols, filas, [""] * (len(filas) - 1) + ["total"])
        tv = self.tv_pa4
        for i in range(8):
            tv.heading(f"e{i}", text=eqs[i] if i < len(eqs) else "")
        pe = per["por_equipo"]
        rel = lambda f: [f(x) for x in pe] + [""] * (8 - len(pe))  # noqa: E731
        llenar(tv, [["Modelo", *rel(lambda x: x["modelo"])],
                    ["Horómetro de hoy", *rel(lambda x: fmt_num(x["horo_hoy"]))],
                    ["PM actual", *rel(lambda x: f"PM {fmt_tipo(x['pm_actual'])}")],
                    ["PM ejecutadas en el período", *rel(lambda x: x["n_ej"])],
                    ["PM proyectadas en el período", *rel(lambda x: x["n_pr"])],
                    ["Consumo diario (L/día)", *rel(lambda x: x["tasa"])],
                    ["Proyección cubre hasta", *rel(lambda x: fmt_fecha(x["cubre"]) or "-")]])
        self.s_pa5.configure(text=f"5. CONSUMO POR MODELO DE FLOTA · {fmt_fecha(per['ini'])} AL {fmt_fecha(per['fin'])}"
                                  f" · CON MARGEN {fmt_pct(m.p['margen'])} (informativo)")
        pm = per["por_modelo"]
        cols = [("p", "N° parte", 70, "w"), ("n", "Lubricante", 220, "w")]
        for i, x in enumerate(pm):
            eqtxt = " + ".join(x["equipos"])
            cols += [(f"l{i}", f"{x['modelo']} ({eqtxt})\nLitros período", 150, "center"),
                     (f"c{i}", "Con margen", 90, "center"), (f"t{i}", "Tarros", 70, "center")]
        cols += [("tc", "Total con margen", 120, "center"), ("tt", "Tarros flota", 90, "center")]
        filas = []
        for f in per["filas"]:
            pt = f["parte"]
            fila = [pt, f["nombre"]]
            for x in pm:
                fila += [x["litros"][pt], x["con_margen"][pt], x["tarros"][pt]]
            fila += [sum(x["con_margen"][pt] for x in pm), sum(x["tarros"][pt] for x in pm)]
            filas.append(fila)
        filas.append(["TOTAL", ""] + [sum(r[i] for r in filas) for i in range(2, len(cols))])
        filas.append(["", "N° de PM en el período"] + sum(([x["n_pm"], "", ""] for x in pm), []) + ["", ""])
        self._reemplazar_tabla(self.pa5_marco, cols, filas, [""] * (len(filas) - 2) + ["total", "total"])

    def _definir_periodo(self):
        if self.acc.definir_periodo(self.var_desde.get(), self.var_hasta.get()):
            self.refrescar()

    def _exportar_compra(self):
        d1, d2, _, _ = self._periodo_actual()
        if not d1 or not d2:
            self.ui.aviso("Primero defina el período con «Definir período».")
            return
        msg = self.acc.validar_desde(d1) or self.acc.validar_periodo(d1, d2)
        if msg:
            self.ui.aviso(f"{msg}\n\nCorrija el período con «Definir período».")
            return
        ruta = self._guardar_como(f"Compra_aceites_{d1:%d-%m-%Y}_al_{d2:%d-%m-%Y}.xlsx", "Exportar compra de aceites")
        if not ruta:
            return
        try:
            r = exportar.exportar_compra(self.m, d1, d2, ruta, self.acc.usuario(), self.ruta_db.name)
        except Exception as ex:
            self._error_export(ex)
            return
        per = r["per"]
        msg = (f"Compra exportada:\n{ruta}\n\nPeríodo {fmt_fecha(d1)} al {fmt_fecha(d2)}: "
               f"{fmt_num(per['total_con_margen'])} L con margen · {per['total_tarros']} tarros · {r['n_pm']} PM.")
        if r["aviso"]:
            msg += f"\n\n{r['aviso']}"
        self._tras_exportar(msg, ruta)

    # ---------------------------------------------------- ACEITES POR SEMANAS
    def _tab_semanas(self, tab):
        d = Desplazable(tab)
        d.pack(fill="both", expand=True)
        p = d.interior
        s1 = self._seccion(p, "1. PLAZO EN SEMANAS")
        s1.pack(fill="x", pady=6, padx=6)
        self.var_sini = tk.StringVar()
        self.var_sn = tk.StringVar()
        self.var_ant1 = tk.StringVar()
        self.var_ant2 = tk.StringVar()
        cajas = ttk.Frame(s1)
        cajas.grid(row=0, column=0, rowspan=2, sticky="w")
        for col, (tit, campos) in enumerate((
                ("① Proyección anterior (opcional)", (("Desde", self.var_ant1, 12), ("Hasta", self.var_ant2, 12))),
                ("② Proyección actual", (("Fecha de inicio", self.var_sini, 12),)),
                ("③ Semanas a proyectar", (("N° de semanas (1 a 52)", self.var_sn, 6),)))):
            c = tk.Frame(cajas, background="#F4F7FA", highlightthickness=1, highlightbackground=tema.BORDE,
                         padx=12, pady=8)
            c.grid(row=0, column=col, sticky="nsw", padx=(0, 10))
            tk.Label(c, text=tit, background="#F4F7FA", foreground=tema.NAVY, font=(tema.FUENTE, 9, "bold")
                     ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 6))
            for i, (lbl, var, ancho) in enumerate(campos, start=1):
                tk.Label(c, text=lbl, background="#F4F7FA", foreground=tema.SUAVE).grid(row=i, column=0, sticky="w")
                ttk.Entry(c, textvariable=var, width=ancho).grid(row=i, column=1, sticky="w", padx=(8, 0), pady=2)
        b = ttk.Frame(s1)
        b.grid(row=0, column=1, rowspan=2, sticky="w", padx=6)
        self._boton(b, "Calcular", self._calcular_semanas).pack(side="left", padx=4)
        self._boton(b, "Exportar", self._exportar_semanas, "Verde").pack(side="left", padx=4)
        self._boton(b, "Kits a solicitar", lambda: self.nb.select(self.tabs["Kits a solicitar"]), "Morado"
                    ).pack(side="left", padx=4)
        self.lbl_sem = ttk.Label(s1, text="", style="Nota.TLabel")
        self.lbl_sem.grid(row=2, column=0, columnspan=2, sticky="w", pady=(8, 0))
        ttk.Label(s1, text="Fechas dd-mm-aaaa, desde el 01-01-2023. Hasta hoy se cuentan las PM ejecutadas (Historial); "
                           "desde hoy, las proyectadas. Cada semana son 7 días desde la fecha de inicio. La proyección "
                           "anterior se usa para descontar lo ya pedido (sección 4); déjela vacía si no hubo.",
                  style="Nota.TLabel", wraplength=1150).grid(row=3, column=0, columnspan=2, sticky="w", pady=(4, 0))
        si = self._seccion(p, "INVENTARIO Y PEDIDOS (opcional) · se descuentan de lo que hay que pedir", "litros")
        si.pack(fill="x", pady=6, padx=6)
        ttk.Label(si, text="Escriba lo que tiene en bodega (litros), lo solicitado que aún no llega (tarros) y lo que "
                           "viene en tránsito a faena (tarros). Si deja todo vacío, se usa la proyección anterior (①). "
                           "Presione «Calcular» para aplicar.", style="Nota.TLabel", wraplength=1150
                  ).grid(row=0, column=0, columnspan=6, sticky="w", pady=(0, 6))
        for j, h in enumerate(("N° parte", "Lubricante", "Stock en bodega (L)", "Solicitado pendiente (tarros)",
                               "En tránsito a faena (tarros)")):
            tk.Label(si, text=h, background=tema.NAVY2, foreground="#FFFFFF", font=(tema.FUENTE, 9, "bold"),
                     padx=8, pady=5, anchor="w").grid(row=1, column=j, sticky="ew")
        self.vars_inv = {}
        for i, pt in enumerate(self.m.partes(), start=2):
            bg = "#F5F8FB" if i % 2 else tema.TARJETA
            tk.Label(si, text=pt, background=bg, padx=8, anchor="w").grid(row=i, column=0, sticky="nsew")
            tk.Label(si, text=self.m.nombre_parte(pt), background=bg, padx=8, anchor="w").grid(row=i, column=1,
                                                                                               sticky="nsew")
            vs = []
            for j in range(3):
                v = tk.StringVar()
                c = tk.Frame(si, background=bg, padx=8, pady=2)
                c.grid(row=i, column=2 + j, sticky="nsew")
                ttk.Entry(c, textvariable=v, width=12, justify="center").pack(anchor="w")
                vs.append(v)
            self.vars_inv[pt] = vs
        bi = ttk.Frame(si)
        bi.grid(row=2 + len(self.vars_inv), column=0, columnspan=5, sticky="w", pady=(8, 0))
        self._boton(bi, "Calcular", self._calcular_semanas).pack(side="left")
        self._boton(bi, "Exportar pedido", self._exportar_pedido, "Verde").pack(side="left", padx=(6, 0))
        self._boton(bi, "Limpiar inventario", self._limpiar_inventario, "Gris").pack(side="left", padx=6)
        self.lbl_inv = ttk.Label(bi, text="", style="Nota.TLabel")
        self.lbl_inv.pack(side="left", padx=10)
        self.s_sw2 = self._seccion(p, "2. ACEITES DEL PLAZO")
        self.s_sw2.pack(fill="x", pady=6, padx=6)
        self.sw2_marco = ttk.Frame(self.s_sw2)
        self.sw2_marco.pack(fill="x")
        s3 = self._seccion(p, "3. SEMANA A SEMANA (litros sin margen · PM de cada equipo en la semana; «(ejec.)» = "
                              "registrada en el Historial)")
        s3.pack(fill="x", pady=6, padx=6)
        self.sw3_marco = ttk.Frame(s3)
        self.sw3_marco.pack(fill="x")
        self.s_sw4 = self._seccion(p, "4. NECESIDAD NETA · lo que hay que pedir", "litros")
        self.s_sw4.pack(fill="x", pady=6, padx=6)
        self.lbl_sw4 = ttk.Label(self.s_sw4, text="", style="Nota.TLabel", wraplength=1150, justify="left")
        self.lbl_sw4.pack(anchor="w", pady=(0, 6))
        self.sw4_marco = ttk.Frame(self.s_sw4)
        self.sw4_marco.pack(fill="x")
        self.s_sw5 = self._seccion(p, "5. CONSUMO DEL PLAZO Y CÁLCULO DEL PEDIDO · por qué se pide esto", "litros")
        self.s_sw5.pack(fill="x", pady=6, padx=6)
        self.sw5_marco = ttk.Frame(self.s_sw5)
        self.sw5_marco.pack(fill="x")
        self.lbl_sw5 = ttk.Label(self.s_sw5, text="", style="Nota.TLabel", wraplength=1080, justify="left")
        self.lbl_sw5.pack(anchor="w", pady=(8, 0))

    def _refrescar_semanas(self):
        _, _, ini, n = self._periodo_actual()
        s = self.m.semanas(ini, n)
        self._sem = s
        self.var_sini.set(fmt_fecha(s["ini"]))
        self.var_sn.set(str(s["n"]))
        self.lbl_sem.configure(text=f"Plazo: {fmt_fecha(s['ini'])} al {fmt_fecha(s['fin'])} ({s['n']} semana(s), "
                                    f"{s['dias']} días)")
        m = self.m
        eqs = s["equipos"]
        self.s_sw2.configure(text=f"2. ACEITES DEL PLAZO {fmt_fecha(s['ini'])} AL {fmt_fecha(s['fin'])} "
                                  "(PM ejecutadas hasta hoy + proyectadas)")
        cols = [("p", "N° parte", 68, "w"), ("n", "Lubricante", 205, "w"),
                *[(f"q{i}", e, 55, "center") for i, e in enumerate(eqs)], ("t", "Total (L)", 75, "center"),
                ("mg", f"Margen {fmt_pct(m.p['margen'])}", 85, "center"), ("cm", "Con margen (L)", 100, "center"),
                ("ta", f"Tarros ({fmt_tipo(m.p['tarro'])} L)", 90, "center"), ("so", "Sobrante (L)", 85, "center"),
                ("pu", "Precio unitario", 100, "center"), ("vt", "Total $", 110, "center")]
        filas = [[f["parte"], f["nombre"], *f["por_eq"], f["total"], f["margen"], f["con_margen"], f["tarros"],
                  f["sobrante"], _pesos(f["precio"]), _pesos(f["valor"])] for f in s["filas"]]
        tot = ["TOTAL", ""] + [sum(r[i] for r in filas) for i in range(2, len(cols) - 2)] + ["", _pesos(s["total_valor"])]
        npm = ["", "N° de PM", *s["n_pm"], s["n_pm_total"], "", "", "", "", "", ""]
        self._reemplazar_tabla(self.sw2_marco, cols, filas + [tot, npm], [""] * len(filas) + ["total", "total"])
        partes = s["partes"]
        cols = [("s", "Semana", 60, "center"), ("p", "Período", 150, "w"), ("i", "Sem. ISO", 70, "center"),
                *[(f"e{i}", e, 160, "w") for i, e in enumerate(eqs)], ("n", "N° PM", 60, "center"),
                *[(f"l{i}", pt, 75, "center") for i, pt in enumerate(partes)], ("t", "Total (L)", 85, "center")]
        filas = [["TOTAL", "", "", *[f"{v} PM" for v in s["n_pm"]],
                  sum(w["n_pm"] for w in s["semanas"]),
                  *[sum(w["litros"][pt] for w in s["semanas"]) for pt in partes], sum(w["total"] for w in s["semanas"])]]
        for w in s["semanas"]:
            filas.append([w["sem"], w["periodo"], w["iso"], *w["celdas"], w["n_pm"], *[w["litros"][pt] for pt in partes],
                          w["total"]])
        self._reemplazar_tabla(self.sw3_marco, cols, filas, ["total"] + [""] * len(s["semanas"]),
                               height=min(len(filas), 30))
        self._refrescar_neta(s)

    def _refrescar_neta(self, s):
        a1, a2 = self._ant_actual()
        self.var_ant1.set(fmt_fecha(a1))
        self.var_ant2.set(fmt_fecha(a2))
        for pt, vs in self.vars_inv.items():
            inv = self.m.inventario.get(pt, {})
            for v, k in zip(vs, ("stock", "solicitado", "transito")):
                v.set(fmt_tipo(inv[k]).replace(".", ",") if es_num(inv.get(k)) else "")
        activo = self.m.inventario_activo()
        self.lbl_inv.configure(text="Inventario en uso para calcular lo que hay que pedir." if activo else
                               "Sin inventario: se usa la proyección anterior (si la hay).")
        nn = self.m.necesidad_neta(s, a1, a2)
        self._refrescar_calculo_pedido(s, nn)
        tarro = fmt_tipo(self.m.p["tarro"])
        if nn.get("modo") == "inventario":
            self.lbl_sw4.configure(text=f"Descontando inventario: disponible = stock (L) + (solicitado + en tránsito) × "
                                        f"{tarro} L. Necesidad = consumo del plazo + margen. Falta comprar = necesidad "
                                        f"− disponible (0 si alcanza). Tarros a pedir = falta comprar / {tarro} L, "
                                        f"redondeado hacia arriba. Se ahorran {nn['total_ahorro']} tarro(s) respecto "
                                        "del cálculo sin descontar.")
            cols = [("p", "N° parte", 66, "w"), ("n", "Lubricante", 170, "w"),
                    ("cp", "Consumo plazo (L)", 118, "center"), ("mg", f"+ Margen {fmt_pct(self.m.p['margen'])}", 98,
                                                                       "center"),
                    ("ne", "Necesidad (L)", 92, "center"), ("tb", "Tarros brutos", 90, "center"),
                    ("st", "Stock (L)", 72, "center"), ("so", "Solicitado (tarros)", 115, "center"),
                    ("tr", "En tránsito (tarros)", 118, "center"), ("di", "Disponible (L)", 95, "center"),
                    ("nn", "Falta comprar (L)", 115, "center"), ("tp", "Tarros a pedir", 98, "center"),
                    ("pu", "Precio unitario", 100, "center"), ("vt", "Total $", 110, "center")]
            filas, tags = [], []
            for f in nn["filas"]:
                filas.append([f["parte"], f["nombre"], f["consumo_plazo"], f["margen"], f["necesidad"], f["tarros_brutos"], f["stock"], f["solicitado"],
                              f["transito"], f["disponible"], f["neta"], f["tarros"], _pesos(f["precio"]),
                              _pesos(f["valor"])])
                tags.append("verde" if f["ahorro"] > 0 else "")
            tot = ["TOTAL", ""] + [sum(r[i] for r in filas) for i in range(2, 12)] + ["", _pesos(nn["total_valor"])]
            self._reemplazar_tabla(self.sw4_marco, cols, filas + [tot], tags + ["total"])
            return
        if nn["hay"]:
            txt = (f"Proyección anterior {fmt_fecha(a1)} al {fmt_fecha(a2)} · proyección actual {fmt_fecha(s['ini'])} al "
                   f"{fmt_fecha(s['fin'])} ({nn['solape']} día(s) en común). Saldo = tarros pedidos antes × {tarro} L − "
                   f"consumo entre el {fmt_fecha(a1)} y el {fmt_fecha(nn['fin_cons'])}. Falta comprar = (consumo del "
                   f"plazo + margen) − saldo; tarros a pedir = falta comprar / {tarro} L. Se ahorran {nn['total_ahorro']} tarro(s) respecto del cálculo sin "
                   "descontar.")
        else:
            txt = ("Sin proyección anterior: lo que falta comprar es la necesidad del plazo (consumo + margen). "
                   "Escriba las fechas en «① Proyección anterior» y presione «Calcular» para descontar lo ya pedido.")
        self.lbl_sw4.configure(text=txt)
        cols = [("p", "N° parte", 68, "w"), ("n", "Lubricante", 180, "w"),
                ("cp", "Consumo plazo (L)", 118, "center"), ("mg", f"+ Margen {fmt_pct(self.m.p['margen'])}", 98, "center"),
                ("ne", "Necesidad (L)", 95, "center"), ("tb", "Tarros brutos", 92, "center"),
                ("ta", "Tarros pedidos antes", 130, "center"), ("co", "Consumo desde entonces (L)", 170, "center"),
                ("sa", "Saldo (L)", 80, "center"), ("nn", "Falta comprar (L)", 115, "center"),
                ("tp", "Tarros a pedir", 98, "center"), ("pu", "Precio unitario", 100, "center"),
                ("vt", "Total $", 110, "center")]
        filas, tags = [], []
        for f in nn["filas"]:
            filas.append([f["parte"], f["nombre"], f["consumo_plazo"], f["margen"], f["necesidad"], f["tarros_brutos"],
                          f["tarros_ant"], f["consumo"],
                          f["saldo"], f["neta"], f["tarros"], _pesos(f["precio"]), _pesos(f["valor"])])
            tags.append("verde" if f["ahorro"] > 0 else "")
        filas.append(["TOTAL", "", sum(f["consumo_plazo"] for f in nn["filas"]), sum(f["margen"] for f in nn["filas"]),
                      sum(f["necesidad"] for f in nn["filas"]),
                      sum(f["tarros_brutos"] for f in nn["filas"]), sum(f["tarros_ant"] for f in nn["filas"]),
                      sum(f["consumo"] for f in nn["filas"]), sum(f["saldo"] for f in nn["filas"]),
                      sum(f["neta"] for f in nn["filas"]), nn["total_tarros"], "", _pesos(nn["total_valor"])])
        self._reemplazar_tabla(self.sw4_marco, cols, filas, tags + ["total"])

    def _refrescar_calculo_pedido(self, s, nn):
        c = self.m.calculo_pedido(s, nn)
        inv = c["modo"] == "inventario"
        t = fmt_tipo(c["tarro"])
        self.s_sw5.configure(text=f"5. CONSUMO DEL PLAZO Y CÁLCULO DEL PEDIDO · {fmt_fecha(s['ini'])} al "
                                  f"{fmt_fecha(s['fin'])} · por qué se pide esto")
        cols = [("p", "N° parte", 62, "w"), ("n", "Lubricante", 118, "w"),
                ("c", "Consumo plazo (L)", 128, "center"), ("m", f"+ Margen {fmt_pct(c['margen'])}", 102, "center"),
                ("ne", "= Necesidad", 88, "center")]
        if inv:
            cols += [("st", "Stock hoy", 78, "center"), ("ca", "En camino", 78, "center")]
        cols += [("di", "− Disponible" if inv else "− Saldo ant.", 92, "center"),
                 ("q", "Queda/falta", 98, "center"), ("f", "= Falta (L)", 82, "center"),
                 ("ta", f"Tarros ({t} L)", 104, "center"), ("v", "Total $", 105, "center")]
        filas, tags = [], []
        for f in c["filas"]:
            q = f["queda"]
            filas.append([f["parte"], f["nombre"], f["consumo"], f["margen"], f["necesidad"]]
                         + ([f["stock"], f["camino"]] if inv else [])
                         + [f["disponible"], (f"Queda {fmt_num(q)}" if q >= 0 else f"Falta {fmt_num(-q)}"), f["falta"],
                            f["tarros"], _pesos(f["valor"])])
            tags.append("verde" if q >= 0 else "rojo")
        tt = c["total"]
        q = tt["queda"]
        filas.append(["TOTAL", "", tt["consumo"], tt["margen"], tt["necesidad"]]
                     + ([tt["stock"], tt["camino"]] if inv else [])
                     + [tt["disponible"], (f"Queda {fmt_num(q)}" if q >= 0 else f"Falta {fmt_num(-q)}"), tt["falta"],
                        tt["tarros"], _pesos(tt["valor"])])
        self._reemplazar_tabla(self.sw5_marco, cols, filas, tags + ["total"])
        self.lbl_sw5.configure(text=c["nota"])

    def _calcular_semanas(self):
        if not self.acc.guardar_inventario({pt: tuple(v.get() for v in vs) for pt, vs in self.vars_inv.items()}):
            return
        if self.acc.definir_semanas(self.var_sini.get(), self.var_sn.get(), self.var_ant1.get(), self.var_ant2.get()):
            self.refrescar()

    def _limpiar_inventario(self):
        if not messagebox.askyesno(TITULO, "¿Borrar el stock, lo solicitado y lo en tránsito de todos los aceites?",
                                   parent=self):
            return
        self.repo.set_config("inventario", {})
        self.refrescar()

    def _exportar_pedido(self):
        if not self.acc.guardar_inventario({pt: tuple(v.get() for v in vs) for pt, vs in self.vars_inv.items()}):
            return
        _, _, ini, n = self._periodo_actual()
        if not ini:
            self.ui.aviso("Primero defina el plazo con «Calcular».")
            return
        self.refrescar()
        ruta = self._guardar_como(f"Pedido_aceites_{ini:%d-%m-%Y}_{n}_semanas.xlsx", "Exportar pedido de aceites")
        if not ruta:
            return
        try:
            r = exportar.exportar_pedido(self.m, ini, n, ruta, self.acc.usuario())
        except Exception as ex:
            self._error_export(ex)
            return
        nn, s = r["nn"], r["sem"]
        self._tras_exportar(f"Pedido de aceites exportado:\n{ruta}\n\nPlazo {fmt_fecha(s['ini'])} al "
                            f"{fmt_fecha(s['fin'])}: {nn['total_tarros']} tarros a pedir · "
                            f"${fmt_num(nn['total_valor'])}.", ruta)

    def _exportar_semanas(self):
        _, _, ini, n = self._periodo_actual()
        if not ini:
            self.ui.aviso("Primero defina el plazo con «Calcular».")
            return
        ruta = self._guardar_como(f"Aceites_{n}_semanas_desde_{ini:%d-%m-%Y}.xlsx", "Exportar aceites por semanas")
        if not ruta:
            return
        try:
            r = exportar.exportar_semanas(self.m, ini, n, ruta, self.acc.usuario(), self.ruta_db.name)
        except Exception as ex:
            self._error_export(ex)
            return
        s = r["sem"]
        msg = (f"Aceites por semanas exportado:\n{ruta}\n\nPlazo {fmt_fecha(s['ini'])} al {fmt_fecha(s['fin'])}: "
               f"{fmt_num(s['total_con_margen'])} L con margen · {s['total_tarros']} tarros · {r['n_pm']} PM.")
        if r["aviso"]:
            msg += f"\n\n{r['aviso']}"
        self._tras_exportar(msg, ruta)

    # -------------------------------------------------------- KITS A SOLICITAR
    def _tab_kits_sol(self, tab):
        d = Desplazable(tab)
        d.pack(fill="both", expand=True)
        p = d.interior
        self.lbl_ks = ttk.Label(p, text="", style="PagNota.TLabel", justify="left")
        self.lbl_ks.pack(anchor="w", padx=6)
        b = ttk.Frame(p, style="Pagina.TFrame")
        b.pack(anchor="w", pady=4)
        self._boton(b, "Proyección aceites", lambda: self.nb.select(self.tabs["Proyección aceites"]), "Naranja"
                    ).pack(side="left")
        self._boton(b, "Aceites por semanas", lambda: self.nb.select(self.tabs["Aceites por semanas"]), "Naranja"
                    ).pack(side="left", padx=6)
        s1 = self._seccion(p, "1. PM POR EQUIPO (período por fechas: solo proyectadas · plazo en semanas: ejecutadas + "
                              "proyectadas)")
        s1.pack(fill="x", pady=6, padx=6)
        self.ks1_marco = ttk.Frame(s1)
        self.ks1_marco.pack(fill="x")
        s2 = self._seccion(p, "2. KITS A SOLICITAR (1 kit por PM)")
        s2.pack(fill="x", pady=6, padx=6)
        self.ks2_marco = ttk.Frame(s2)
        self.ks2_marco.pack(fill="x")
        s3 = self._seccion(p, "3. REPUESTOS SUELTOS (adicionales, pedir por separado y tomar de bodega)")
        s3.pack(fill="x", pady=6, padx=6)
        self.ks3_marco = ttk.Frame(s3)
        self.ks3_marco.pack(fill="x")

    def _refrescar_kits_sol(self):
        per, sem, m = self._per, self._sem, self.m
        ks = m.kits_solicitar(per, sem)
        self.lbl_ks.configure(text=f"Período por fechas: {fmt_fecha(per['ini'])} al {fmt_fecha(per['fin'])}   ·   "
                                   f"Plazo en semanas: {fmt_fecha(sem['ini'])} al {fmt_fecha(sem['fin'])} "
                                   f"({sem['n']} semana(s)).\nUn kit por PM según modelo y tipo. Repuestos sueltos = "
                                   "cantidad por PM de «Kits PM» × N° de PM.")
        filas = []
        for eq in m.lista_equipos():
            mod = m.modelo_de(eq)
            tipos = [250, 500, 1000, 2000 if mod == "DR412i" else 1500]
            a = [sum(1 for x in m.proyeccion(eq) if x["tipo"] == t and per["ini"] <= x["fecha"] <= per["fin"])
                 for t in tipos]
            b = [sum(1 for x in sem["proyectadas"] if x["equipo"] == eq and x["tipo"] == t)
                 + sum(1 for f in m.ejecutadas_en(sem["ini"], sem["fin_ej"], eq) if f["tipo"] == t) for t in tipos]
            filas.append([eq, mod, *a, sum(a), *b, sum(b)])
        filas.append(["TOTAL", ""] + [sum(r[i] for r in filas) for i in range(2, 12)])
        cols = [("e", "Equipo", 60, "center"), ("m", "Modelo", 70, "center")]
        for pre in ("Fechas", "Semanas"):
            cols += [(f"{pre}a", f"{pre}: PM 250", 100, "center"), (f"{pre}b", "PM 500", 70, "center"),
                     (f"{pre}c", "PM 1000", 70, "center"), (f"{pre}d", "PM 1500/2000", 95, "center"),
                     (f"{pre}t", "Total", 60, "center")]
        self._reemplazar_tabla(self.ks1_marco, cols, filas, [""] * (len(filas) - 1) + ["total"])
        filas = [[k["kit"], k["etiqueta"], k["equipos"], k["ubic"], k["n_per"], k["n_sem"]] for k in ks["kits"]]
        filas.append(["TOTAL KITS", "", "", "", sum(k["n_per"] for k in ks["kits"]), sum(k["n_sem"] for k in ks["kits"])])
        self._reemplazar_tabla(self.ks2_marco, [("k", "N° de kit", 110, "w"), ("m", "Modelo · PM", 130, "w"),
                                                ("e", "Equipos", 130, "w"), ("u", "Ubicación del kit", 120, "center"),
                                                ("p", "Período por fechas", 130, "center"),
                                                ("s", "Plazo en semanas", 130, "center")],
                               filas, [""] * (len(filas) - 1) + ["total"])
        filas = [[r["np"], r["ubic"], r["origen"], r["n_per"], r["n_sem"]] for r in ks["repuestos"]]
        filas.append(["TOTAL UNIDADES", "", "", sum(r["n_per"] for r in ks["repuestos"]),
                      sum(r["n_sem"] for r in ks["repuestos"])])
        self._reemplazar_tabla(self.ks3_marco, [("n", "N° de parte", 110, "w"), ("u", "Ubicación", 100, "center"),
                                                ("o", "Origen (PM · tipo de repuesto · cantidad por PM)", 560, "w"),
                                                ("p", "Período por fechas", 130, "center"),
                                                ("s", "Plazo en semanas", 130, "center")],
                               filas, [""] * (len(filas) - 1) + ["total"], height=min(len(filas), 32))

    # ------------------------------------------------------------- KITS PM
    COLS_KITS = [("modelo", "Modelo", "txt", 70), ("tipo", "Tipo PM", "num", 60), ("cuadro", "Cuadro", "int", 55),
                 ("kit", "N° kit", "txt", 100), ("ubic_kit", "Ubicación kit", "txt", 90),
                 ("equipos", "Equipos", "txt", 150), ("linea", "Línea", "int", 50),
                 ("tipo_linea", "Tipo línea (SUB/KIT/ADIC)", "txt", 90), ("np", "N° de parte", "txt", 130),
                 ("cant", "Cantidad", "num", 65), ("ubic", "Ubicación", "txt", 80), ("com", "Comentario", "txt", 260)]

    def _tab_kits_pm(self, tab):
        ttk.Label(tab, text="KITS DE MANTENIMIENTO POR MODELO Y TIPO DE PM", style="Titulo.TLabel").pack(anchor="w")
        ttk.Label(tab, text="Fuente del cuadro «Kit de mantenimiento» del Panel y de «Kits a solicitar». Tipo línea: SUB = "
                            "subtítulo (línea 1 = contenido del kit), KIT = repuesto del kit, ADIC = repuesto suelto.",
                  style="Nota.TLabel").pack(anchor="w")
        b = ttk.Frame(tab)
        b.pack(fill="x", pady=6)
        self._boton(b, "Exportar listado", self._exportar_listado, "Verde").pack(side="left")
        self._boton(b, "Editar kits", lambda: self._editar_config("kits", "Kits PM", self.COLS_KITS)).pack(
            side="left", padx=6)
        self._boton(b, "Editar descripciones de repuestos",
                    lambda: self._editar_config("descripciones", "Descripciones repuestos",
                                                [("np", "N° de parte", "txt", 130),
                                                 ("descripcion", "Descripción", "txt", 400)])).pack(side="left")
        m, self.tv_kp = tabla(tab, [(k, t, a, "w") for k, t, _, a in self.COLS_KITS], height=26)
        m.pack(fill="both", expand=True)

    def _refrescar_kits_pm(self):
        llenar(self.tv_kp, [[k.get(c[0]) if c[0] not in ("tipo", "cuadro", "linea") else fmt_tipo(k.get(c[0]))
                             for c in self.COLS_KITS] for k in self.m.kits],
               ["kit" if k["tipo_linea"] == "SUB" else "" for k in self.m.kits])

    def _exportar_listado(self):
        ruta = self._guardar_como("Listado_repuestos_Kits_PM.xlsx", "Exportar listado de repuestos")
        if not ruta:
            return
        try:
            r = exportar.exportar_listado(self.m, ruta, self.ruta_db.name)
        except Exception as ex:
            self._error_export(ex)
            return
        self._tras_exportar(f"Listado exportado ({r['n_kits']} kits y {r['n_rep']} repuestos sin duplicados):\n{ruta}",
                            ruta)

    # ---------------------------------------------------- LECTURAS / PROGRAM.
    # ------------------------------------------------------------ ASOCIADOS TBO
    def _tab_tbo(self, tab):
        d = Desplazable(tab, ancho_min=640)   # se adapta a ventanas angostas (las tablas tienen su propia barra)
        d.pack(fill="both", expand=True)
        p = d.interior
        self.tbo_sel = list(self.repo.get_config("tbo_sel", []) or [])
        s1 = self._seccion(p, f"1. ELEGIR TBO (máximo {tbo.MAX_SELECCION})", "lupa")
        s1.pack(fill="x", pady=6, padx=6)
        # Fila 1: buscador y lista de TBO a todo el ancho (con los botones a la derecha).
        izq = ttk.Frame(s1)
        izq.grid(row=0, column=0, sticky="nsew")
        fb = ttk.Frame(izq)
        fb.pack(fill="x", pady=(0, 6))
        ttk.Label(fb, text="Buscar (N° de parte o descripción):").pack(side="left")
        self.var_tbo_buscar = tk.StringVar()
        e = ttk.Entry(fb, textvariable=self.var_tbo_buscar, width=32)
        e.pack(side="left", padx=6)
        self.var_tbo_buscar.trace_add("write", lambda *_: self._tbo_lista())
        self.var_tbo_cph = tk.BooleanVar(value=False)
        ttk.Checkbutton(fb, text="Ver solo CPH", variable=self.var_tbo_cph,
                        command=self._tbo_lista).pack(side="left", padx=(12, 0))
        ff = ttk.Frame(izq)
        ff.pack(fill="x", pady=(0, 6))
        ttk.Label(ff, text="Estado:").pack(side="left")
        self.var_tbo_est = tk.StringVar(value="Todos")
        cb = ttk.Combobox(ff, textvariable=self.var_tbo_est, values=tbo.FILTROS_ESTADO, state="readonly", width=18)
        cb.pack(side="left", padx=(6, 16))
        cb.bind("<<ComboboxSelected>>", lambda _e: self._tbo_lista())
        ttk.Label(ff, text="Procedimiento:").pack(side="left")
        self.var_tbo_proc = tk.StringVar(value="Todos")
        cb = ttk.Combobox(ff, textvariable=self.var_tbo_proc, values=tbo.FILTROS_PROC, state="readonly", width=20)
        cb.pack(side="left", padx=(6, 16))
        cb.bind("<<ComboboxSelected>>", lambda _e: self._tbo_lista())
        ttk.Label(ff, text="Stock:").pack(side="left")
        self.var_tbo_stock = tk.StringVar(value="Todos")
        cb = ttk.Combobox(ff, textvariable=self.var_tbo_stock, values=tbo.FILTROS_STOCK, state="readonly", width=16)
        cb.pack(side="left", padx=(6, 16))
        cb.bind("<<ComboboxSelected>>", lambda _e: self._tbo_lista())
        self._boton(ff, "Quitar filtros", self._tbo_sin_filtros, "Gris").pack(side="left")
        self.lbl_tbo_total = ttk.Label(izq, text="", font=(tema.FUENTE, 10, "bold"), foreground=tema.NAVY)
        self.lbl_tbo_total.pack(anchor="e", pady=(0, 4))
        m, self.tv_tbo = tabla(izq, [("np", "N° de parte TBO", 120, "w"), ("d", "Descripción", 300, "w"),
                                     ("c", "CPH", 50, "center"), ("a", "Alta", 45, "center"), ("m", "Media", 50, "center"),
                                     ("s", "Stock bodega", 150, "w"), ("e", "Estado", 220, "w"),
                                     ("p", "Procedimiento", 180, "w")], height=11)
        self._tbo_columnas(self.tv_tbo, "d")
        for tag, bg in (("p_con", "#DFF3E6"), ("p_por", "#FFF1CC"), ("p_sin", "#FADBD8")):
            self.tv_tbo.tag_configure(tag, background=bg)
        m.pack(fill="both", expand=True)
        self.tv_tbo.bind("<Double-1>", lambda _e: self._tbo_agregar())
        med = ttk.Frame(s1)
        med.grid(row=0, column=1, padx=(12, 0), sticky="n", pady=(62, 0))
        self._boton(med, "Agregar  ↓", self._tbo_agregar).pack(fill="x", pady=3)
        self._boton(med, "Quitar  ↑", self._tbo_quitar, "Gris").pack(fill="x", pady=3)
        self._boton(med, "Limpiar", self._tbo_limpiar, "Gris").pack(fill="x", pady=3)
        # Fila 2: TBO elegidos a la izquierda y opciones / exportación a la derecha.
        abajo = ttk.Frame(s1)
        abajo.grid(row=1, column=0, columnspan=2, sticky="nsew", pady=(12, 0))
        der = ttk.Frame(abajo)
        der.grid(row=0, column=0, sticky="nsew")
        self.lbl_tbo_n = ttk.Label(der, text="", font=(tema.FUENTE, 10, "bold"), foreground=tema.NAVY)
        self.lbl_tbo_n.pack(anchor="w", pady=(0, 6))
        m, self.tv_tbo_sel = tabla(der, [("np", "N° de parte TBO", 130, "w"), ("d", "Descripción", 300, "w")],
                                   height=tbo.MAX_SELECCION)
        self._tbo_columnas(self.tv_tbo_sel, "d")
        m.pack(fill="x")
        self.tv_tbo_sel.bind("<Double-1>", lambda _e: self._tbo_quitar())
        opc = ttk.Frame(abajo)
        opc.grid(row=0, column=1, sticky="nw", padx=(16, 0), pady=(28, 0))
        self.var_tbo_baja = tk.BooleanVar(value=bool(self.repo.get_config("tbo_baja", False)))
        ttk.Checkbutton(opc, text="Incluir coincidencia Baja", variable=self.var_tbo_baja,
                        command=self._tbo_cambio).pack(anchor="w", pady=(0, 6))
        self._boton(opc, "Exportar Excel", lambda: self._tbo_exportar("excel"), "Verde").pack(fill="x", pady=2)
        self._boton(opc, "Exportar PDF", lambda: self._tbo_exportar("pdf"), "Naranja").pack(fill="x", pady=2)
        self._boton(opc, "Actualizar datos TBO…", lambda: self.nb.select(self.tabs["Actualizar datos TBO"]),
                    "Gris").pack(fill="x", pady=2)
        self.lbl_tbo_origen = ttk.Label(abajo, text="", style="Nota.TLabel", wraplength=700, justify="left")
        self.lbl_tbo_origen.grid(row=1, column=0, columnspan=2, sticky="w", pady=(8, 0))
        abajo.columnconfigure(0, weight=1)
        s1.columnconfigure(0, weight=1)
        self.s_tbo2 = self._seccion(p, "2. REPUESTOS ASOCIADOS POR TBO", "kit")
        self.s_tbo2.pack(fill="x", pady=6, padx=6)
        self.tbo2_marco = ttk.Frame(self.s_tbo2)
        self.tbo2_marco.pack(fill="x")
        self.s_tbo3 = self._seccion(p, "3. CONSOLIDADO SIN DUPLICADOS", "historial")
        self.s_tbo3.pack(fill="x", pady=6, padx=6)
        ttk.Label(self.s_tbo3, text="Lista única para pedir: si un mismo repuesto aparece en varios de los TBO "
                  "elegidos, se muestra una sola vez, con la suma de sus cantidades, la mejor coincidencia y en "
                  "qué TBO se usa.", style="Nota.TLabel", wraplength=900, justify="left").pack(anchor="w",
                                                                                             pady=(0, 6))
        self.tbo3_marco = ttk.Frame(self.s_tbo3)
        self.tbo3_marco.pack(fill="x")

    @staticmethod
    def _tbo_columnas(tv, flexible):
        """Solo la columna `flexible` se estira o se encoge; las demás mantienen su ancho."""
        for c in tv["columns"]:
            tv.column(c, stretch=(c == flexible), minwidth=40 if c != flexible else 120)

    def _tbo_datos(self):
        if getattr(self, "_tbo_cache", None) is None:
            self._tbo_cache = tbo.cargar(self.repo)
            self._tbo_cuenta = {}
            for a in self._tbo_cache["asociados"]:
                c = self._tbo_cuenta.setdefault(a["np_tbo"], {"Alta": 0, "Media": 0, "Baja": 0})
                c[a["relacion"]] = c.get(a["relacion"], 0) + 1
        return self._tbo_cache

    def _tbo_lista(self):
        datos = self._tbo_datos()
        self._tbo_visibles = tbo.buscar(datos, self.var_tbo_buscar.get(), bool(self.var_tbo_cph.get()),
                                        self.var_tbo_est.get(), self.var_tbo_proc.get(), self.var_tbo_stock.get())
        filas, tags = [], []
        marca = {"Con procedimiento": "p_con", "Por confirmar": "p_por", "Sin procedimiento": "p_sin"}
        for i, t in enumerate(self._tbo_visibles):
            c = self._tbo_cuenta.get(t["np"], {})
            filas.append([t["np"], t["desc"], "CPH" if t.get("cph") else "", str(c.get("Alta", 0)),
                          str(c.get("Media", 0)), ta.texto_stock(t.get("stock")), tbo.texto_estado(t),
                          t.get("proc", "")])
            tg = []
            if marca.get(t.get("proc")):
                tg.append(marca[t["proc"]])
            elif t.get("proc", "").count(":"):
                tg.append("p_por")
            if not c.get("Alta") and not c.get("Media"):
                tg.append("gris")
            elif not tg and i % 2:
                tg.append("par")
            tags.append(tuple(tg))
        llenar(self.tv_tbo, filas, tags)
        total = len(datos["tbos"])
        con = sum(1 for t in datos["tbos"]
                  if self._tbo_cuenta.get(t["np"], {}).get("Alta", 0) + self._tbo_cuenta.get(t["np"], {}).get("Media", 0))
        n_cph = sum(1 for t in datos["tbos"] if t.get("cph"))
        self.lbl_tbo_total.configure(text=f"TBO en el listado: {total}  ·  {n_cph} CPH  ·  {con} con Alta/Media  ·  "
                                          f"{total - con} sin asociados"
                                          + (f"  ·  mostrando {len(filas)}" if len(filas) != total else ""))

    def _tbo_sin_filtros(self):
        self.var_tbo_est.set("Todos")
        self.var_tbo_proc.set("Todos")
        self.var_tbo_stock.set("Todos")
        self.var_tbo_cph.set(False)
        self.var_tbo_buscar.set("")
        self._tbo_lista()

    def _tbo_agregar(self):
        s = self.tv_tbo.selection()
        if not s:
            self.ui.aviso("Seleccione un TBO de la lista (o haga doble clic sobre él).")
            return
        nuevos = [self._tbo_visibles[self.tv_tbo.index(i)]["np"] for i in s]
        for np_ in nuevos:
            if np_ in self.tbo_sel:
                continue
            if len(self.tbo_sel) >= tbo.MAX_SELECCION:
                self.ui.aviso(f"Puede elegir como máximo {tbo.MAX_SELECCION} TBO. Quite uno para agregar otro.")
                break
            self.tbo_sel.append(np_)
        self._tbo_cambio()

    def _tbo_quitar(self):
        s = self.tv_tbo_sel.selection()
        if not s:
            self.ui.aviso("Seleccione en «TBO elegidos» el TBO que quiere quitar.")
            return
        quitar = {self.tbo_sel[self.tv_tbo_sel.index(i)] for i in s}
        self.tbo_sel = [x for x in self.tbo_sel if x not in quitar]
        self._tbo_cambio()

    def _tbo_limpiar(self):
        self.tbo_sel = []
        self._tbo_cambio()

    def _tbo_cambio(self):
        self.repo.set_config("tbo_sel", self.tbo_sel)
        self.repo.set_config("tbo_baja", bool(self.var_tbo_baja.get()))
        self._refrescar_tbo()

    def _refrescar_tbo(self):
        datos = self._tbo_datos()
        self._tbo_lista()
        validos = {t["np"] for t in datos["tbos"]}
        self.tbo_sel = [x for x in self.tbo_sel if x in validos][:tbo.MAX_SELECCION]
        por_np = {t["np"]: t for t in datos["tbos"]}
        llenar(self.tv_tbo_sel, [[x, por_np[x]["desc"]] for x in self.tbo_sel])
        self.lbl_tbo_n.configure(text=f"TBO elegidos: {len(self.tbo_sel)} de {tbo.MAX_SELECCION}")
        org = {"incluido": "Análisis incluido en el programa (99 TBO). Para ver todos los TBO de la proyección y sus "
                           "procedimientos, cargue los archivos en «Actualizar datos TBO»",
               "calculado": f"Calculado con sus archivos ({datos.get('fuente', '')}) el "
                            f"{fmt_fechahora(datos.get('calculado'))}"}.get(datos.get("origen"),
                                                                           f"Datos importados · «{datos.get('fuente', '')}»")
        if not datos.get("con_proc"):
            org += ". Procedimientos: cargue «NP vencidos» en «Actualizar datos TBO»"
        self.lbl_tbo_origen.configure(text=org + ". Doble clic en un repuesto para ver la observación completa.")
        r = tbo.consultar(datos, self.tbo_sel, bool(self.var_tbo_baja.get()))
        self._tbo_res = r
        for w in self.tbo2_marco.winfo_children():
            w.destroy()
        if not self.tbo_sel:
            ttk.Label(self.tbo2_marco, text="Elija uno o más TBO (hasta 5) en la sección 1.", style="Nota.TLabel"
                      ).pack(anchor="w")
        tags_rel = {"Alta": "verde", "Media": "amarillo", "Baja": "gris"}
        cols = [("np", "NP asociado", 110, "w"), ("d", "Descripción", 220, "w"), ("t", "Tipo de repuesto", 130, "w"),
                ("c", "Cant. típica", 80, "center"), ("j", "Veces juntos", 105, "center"),
                ("p", "% coincidencia", 100, "center"), ("r", "Relación", 75, "center")]
        if r.get("con_stock"):
            cols += [("s", "Stock", 120, "center"), ("u", "Ubicación", 90, "center")]
        cols += [("o", "Observación", 520, "w")]
        for b in r["bloques"]:
            rs = b["resumen"]
            cab = tk.Frame(self.tbo2_marco, background=tema.NAVY, padx=10, pady=6)
            cab.pack(fill="x", pady=(10, 0))
            tk.Label(cab, text=f"{b['np']}  ·  {b['desc']}", background=tema.NAVY, foreground="#FFFFFF",
                     font=(tema.FUENTE, 11, "bold")).pack(side="left")
            if b.get("cph"):
                tk.Label(cab, text=" CPH ", background=tema.ACENTO, foreground="#FFFFFF",
                         font=(tema.FUENTE, 9, "bold")).pack(side="left", padx=(10, 0))
            if b.get("categoria"):
                tk.Label(cab, text=b["categoria"], background=tema.NAVY, foreground="#F6C343",
                         font=(tema.FUENTE, 9)).pack(side="left", padx=(8, 0))
            info = (f"Equipos: {rs['equipos'] or '-'}   ·   Cambios registrados: {fmt_num(rs['cambios'])}"
                    + (f"   ·   {fmt_fecha(rs['primero'])} a {fmt_fecha(rs['ultimo'])}" if rs["primero"] else "")
                    + f"   ·   Alta {b['n_alta']} · Media {b['n_media']}" + (f" · Baja {b['n_baja']}"
                                                                           if r["incluir_baja"] else ""))
            tk.Label(cab, text=info, background=tema.NAVY, foreground="#C5D0DE", font=(tema.FUENTE, 9)
                     ).pack(side="right")
            if r.get("con_stock"):
                st = b.get("stock")
                hay = bool(st and st["total"] > 0)
                tk.Label(self.tbo2_marco, text="  Stock en bodega del TBO: " + (ta.texto_stock(st) or "-")
                         + (f"   ·   unidad {st['unidad']}" if st and st.get("unidad") else "")
                         + (f"   ·   {st['condicion']}" if st and st.get("condicion") not in ("", "VIGENTE") else ""),
                         background="#DFF3E6" if hay else "#FADBD8", foreground="#1D6B3D" if hay else "#8E1B1B",
                         font=(tema.FUENTE, 10, "bold"), anchor="w", pady=4).pack(fill="x")
            self._tbo_ficha(self.tbo2_marco, b)
            if not b["filas"]:
                if b.get("cambios_tbo") == 0 or (not rs["cambios"] and datos.get("origen") == "calculado"):
                    txt = ("Este TBO no tiene cambios en el registro de consumos, así que no hay coincidencias que "
                           "calcular.")
                else:
                    txt = ("Este TBO no tiene repuestos asociados con relación Alta o Media"
                           + ("" if r["incluir_baja"] else " (marque «Incluir coincidencia Baja» para ver el resto)")
                           + ".")
                ttk.Label(self.tbo2_marco, text=txt, style="Nota.TLabel").pack(anchor="w", pady=4)
                continue
            filas = [[f["np"], f["desc"], f["tipo"], f["cantidad"], f"{fmt_num(f['juntos'])} de {fmt_num(f['cambios'])}",
                      f"{fmt_num((f['pct'] or 0) * 100)}%", f["relacion"]]
                     + ([ta.texto_stock(f.get("stock"), ubic=False), (f.get("stock") or {}).get("ubic", "")]
                        if r.get("con_stock") else []) + [f["obs"]] for f in b["filas"]]
            marco = ttk.Frame(self.tbo2_marco)
            marco.pack(fill="x")
            tv = self._reemplazar_tabla(marco, cols, filas, [tags_rel.get(f["relacion"], "") for f in b["filas"]],
                                        height=min(len(filas), 12))
            tv.bind("<Double-1>", lambda _e, tv=tv, fl=b["filas"]: self._tbo_obs(tv, fl))
        self.s_tbo3.configure(text=f"3. CONSOLIDADO SIN DUPLICADOS · {len(r['consolidado'])} repuestos "
                                   f"(Alta {r['total_alta']} · Media {r['total_media']}"
                                   + (f" · Baja {r['total_baja']}" if r["incluir_baja"] else "") + ")")
        cols = [("np", "NP asociado", 110, "w"), ("d", "Descripción", 260, "w"), ("t", "Tipo de repuesto", 140, "w"),
                ("c", "Cantidad total", 100, "center")]
        if r.get("con_stock"):
            cols += [("s", "Stock", 120, "center"), ("b", "Ubicación", 90, "center"), ("f", "Faltante", 80, "center")]
        cols += [("r", "Mejor relación", 105, "center"), ("p", "% máx. coincidencia", 135, "center"),
                 ("u", "Se usa en (TBO)", 330, "w")]
        filas = [[c["np"], c["desc"], c["tipo"], c["cantidad"]]
                 + ([ta.texto_stock(c.get("stock"), ubic=False), (c.get("stock") or {}).get("ubic", ""),
                     ("⚠ " + fmt_num(c["faltante"])) if c.get("faltante") else ("0" if c.get("stock") else "-")]
                    if r.get("con_stock") else [])
                 + [c["relacion"], f"{fmt_num(c['pct_max'] * 100)}%", ", ".join(c["tbos"])] for c in r["consolidado"]]
        if filas:
            self._reemplazar_tabla(self.tbo3_marco, cols, filas, [tags_rel.get(c["relacion"], "")
                                                                  for c in r["consolidado"]], height=min(len(filas), 20))
        else:
            for w in self.tbo3_marco.winfo_children():
                w.destroy()
            ttk.Label(self.tbo3_marco, text="Sin repuestos para mostrar.", style="Nota.TLabel").pack(anchor="w")

    def _tbo_obs(self, tv, filas):
        s = tv.selection()
        if s:
            f = filas[tv.index(s[0])]
            self.ui.info(f"{f['np']} · {f['desc']}\nRelación {f['relacion']} con el TBO {f['np_tbo']}\n\n{f['obs']}")

    COLOR_PROC = {"Con procedimiento": ("#DFF3E6", "#1D6B3D"), "Por confirmar": ("#FFF1CC", "#7A5200"),
                  "Sin procedimiento": ("#FADBD8", "#8E1B1B")}

    def _tbo_ficha(self, parent, b):
        """Ficha de procedimiento del TBO (una por flota y situación)."""
        if not b.get("con_proc"):
            return
        caja = tk.Frame(parent, background="#FFFFFF", highlightthickness=1, highlightbackground="#D8E0E9")
        caja.pack(fill="x", pady=(0, 4))
        if not b["fichas"]:
            tk.Label(caja, text="Procedimiento: — este TBO no figura en «NP vencidos y próximos» (no está vencido ni "
                                "próximo, o no se revisó).", background="#FFFFFF", foreground="#6B7785",
                     font=(tema.FUENTE, 9), padx=10, pady=6, anchor="w").pack(fill="x")
            return
        for f in b["fichas"]:
            bg, fg = self.COLOR_PROC.get(f["situacion"], ("#ECEFF3", "#333333"))
            fila = tk.Frame(caja, background="#FFFFFF")
            fila.pack(fill="x", padx=8, pady=4)
            tk.Label(fila, text=f"  {f['situacion'].upper()}  ", background=bg, foreground=fg,
                     font=(tema.FUENTE, 9, "bold")).grid(row=0, column=0, sticky="nw", padx=(0, 10))
            tk.Label(fila, text=f"Flota {f.get('flota', '-')}" + (f" · {f['estado']}" if f.get("estado") else "")
                     + (f" · {fmt_num(f['horas'])} h restantes" if es_num(f.get("horas")) else ""),
                     background="#FFFFFF", foreground=tema.NAVY, font=(tema.FUENTE, 9, "bold")
                     ).grid(row=1, column=0, sticky="nw", padx=(0, 10), pady=(4, 0))
            det = tk.Frame(fila, background="#FFFFFF")
            det.grid(row=0, column=1, rowspan=2, sticky="nw")
            for k, (et, v) in enumerate(ta.lineas_ficha(f)):
                tk.Label(det, text=et + ":", background="#FFFFFF", foreground="#6B7785", font=(tema.FUENTE, 9, "bold"),
                         anchor="nw").grid(row=k, column=0, sticky="nw")
                tk.Label(det, text=v, background="#FFFFFF", foreground="#1F2A37", font=(tema.FUENTE, 9),
                         anchor="nw", justify="left", wraplength=820).grid(row=k, column=1, sticky="nw", padx=(6, 0))
            fila.columnconfigure(1, weight=1)

    def _tbo_exportar(self, formato):
        if not self.tbo_sel:
            self.ui.aviso("Elija al menos un TBO para exportar.")
            return
        r = self._tbo_res
        ext = "pdf" if formato == "pdf" else "xlsx"
        nombre = f"Asociados_TBO_{'_'.join(self.tbo_sel)}_{self.m.hoy:%d-%m-%Y}.{ext}"
        if formato == "pdf":
            ruta = filedialog.asksaveasfilename(parent=self, title="Exportar asociados TBO a PDF", initialfile=nombre,
                                                initialdir=str(self.ruta_db.parent), defaultextension=".pdf",
                                                filetypes=[("Documento PDF", "*.pdf")])
            if ruta and not ruta.lower().endswith(".pdf"):
                ruta += ".pdf"
        else:
            ruta = self._guardar_como(nombre, "Exportar asociados TBO a Excel")
        if not ruta:
            return
        try:
            if formato == "pdf":
                from .reporte_tbo import exportar_tbo_pdf
                exportar_tbo_pdf(r, ruta, self.acc.usuario(), self._tbo_datos().get("fuente", ""))
            else:
                exportar.exportar_tbo_excel(r, ruta, self.acc.usuario())
        except Exception as ex:
            self._error_export(ex)
            return
        self._tras_exportar(f"Asociados TBO exportados ({len(r['bloques'])} TBO, {len(r['consolidado'])} repuestos "
                            f"sin duplicados):\n{ruta}", ruta)

    # ------------------------------------------------------------ carta de lubricación
    def _tab_carta(self, tab):
        d = Desplazable(tab, ancho_min=900)
        d.pack(fill="both", expand=True)
        p = d.interior
        self._carta_cache = None
        self._carta_eq = None
        s1 = self._seccion(p, "1. ELEGIR MODELO Y TIPO DE PM", "carta")
        s1.pack(fill="x", pady=6, padx=6)
        f = ttk.Frame(s1)
        f.pack(fill="x")
        ttk.Label(f, text="Modelo:").pack(side="left")
        self.var_carta_mod = tk.StringVar()
        self.cb_carta_mod = ttk.Combobox(f, textvariable=self.var_carta_mod, state="readonly", width=12,
                                         font=(tema.FUENTE, 11, "bold"))
        self.cb_carta_mod.pack(side="left", padx=(6, 18))
        self.cb_carta_mod.bind("<<ComboboxSelected>>", lambda _e: self._carta_modelo_cambio())
        ttk.Label(f, text="Tipo de PM:").pack(side="left")
        self.var_carta_pm = tk.StringVar()
        self.cb_carta_pm = ttk.Combobox(f, textvariable=self.var_carta_pm, state="readonly", width=10,
                                        font=(tema.FUENTE, 11, "bold"))
        self.cb_carta_pm.pack(side="left", padx=(6, 18))
        self.cb_carta_pm.bind("<<ComboboxSelected>>", lambda _e: self._carta_mostrar())
        self._boton(f, "Usar equipo seleccionado", self._carta_desde_equipo, "Gris").pack(side="left")
        b = ttk.Frame(s1)
        b.pack(anchor="w", pady=(10, 0))
        self._boton(b, "Exportar PDF", self._carta_exportar, "Naranja").pack(side="left")
        self._boton(b, "Importar carta actualizada", self._carta_importar, "Gris").pack(side="left", padx=6)
        self.lbl_carta_eq = ttk.Label(s1, text="", font=(tema.FUENTE, 10, "bold"), foreground=tema.NAVY)
        self.lbl_carta_eq.pack(anchor="w", pady=(10, 0))
        self.lbl_carta_origen = ttk.Label(s1, text="", style="Nota.TLabel", wraplength=900, justify="left")
        self.lbl_carta_origen.pack(anchor="w", pady=(4, 0))
        self.s_carta2 = self._seccion(p, "2. ACEITES A CAMBIAR EN LA PM", "aceite")
        self.s_carta2.pack(fill="x", pady=6, padx=6)
        self.carta2_marco = ttk.Frame(self.s_carta2)
        self.carta2_marco.pack(fill="x")
        self.s_carta3 = self._seccion(p, "3. CARTA COMPLETA", "carta")
        self.s_carta3.pack(fill="x", pady=6, padx=6)
        self.carta3_marco = tk.Frame(self.s_carta3, background=tema.TARJETA)
        self.carta3_marco.pack(fill="x")
        ttk.Label(self.s_carta3, text="X = se cambia el aceite en esa PM · DIÁLISIS = se dializa, no se cambia · "
                  "columna naranja = PM elegida.", style="Nota.TLabel").pack(anchor="w", pady=(8, 0))

    def _carta_datos(self):
        if self._carta_cache is None:
            self._carta_cache = carta.cargar(self.repo)
        return self._carta_cache

    def _carta_modelo_actual(self):
        return carta.modelo(self._carta_datos(), self.var_carta_mod.get())

    def _carta_desde_equipo(self):
        datos = self._carta_datos()
        eq = self.eq
        self._carta_eq = eq
        if not eq or eq not in self.m.lista_equipos():
            self.lbl_carta_eq.configure(text="")
            return
        mod = carta.modelo(datos, self.m.modelo_de(eq))
        if mod is None:
            self.lbl_carta_eq.configure(text=f"El modelo {self.m.modelo_de(eq)} del equipo {eq} no está en la carta.")
            return
        sug = self.m.estado(eq).get("sugerido")
        tipo = carta.tipo_sugerido(mod, sug)
        self.var_carta_mod.set(mod["modelo"])
        self.cb_carta_pm.configure(values=[f"PM {t}" for t in mod["tipos"]])
        self.var_carta_pm.set(f"PM {tipo}")
        self._carta_mostrar()

    def _carta_modelo_cambio(self):
        mod = self._carta_modelo_actual()
        if mod is None:
            return
        self.cb_carta_pm.configure(values=[f"PM {t}" for t in mod["tipos"]])
        actual = parse_num(self.var_carta_pm.get().replace("PM", ""))
        self.var_carta_pm.set(f"PM {carta.tipo_sugerido(mod, actual)}")
        self._carta_mostrar()

    def _refrescar_carta(self):
        datos = self._carta_datos()
        self.cb_carta_mod.configure(values=[m["modelo"] for m in datos["modelos"]])
        org = ("Carta incluida en el programa" if datos.get("origen") == "incluido" else "Carta importada por usted")
        self.lbl_carta_origen.configure(text=f"{org} · archivo «{datos.get('fuente', '')}» · "
                                             + ", ".join(f"{m['modelo']} ({len(m['filas'])} sistemas)"
                                                         for m in datos["modelos"]))
        if self._carta_eq != self.eq or self._carta_modelo_actual() is None:
            self._carta_desde_equipo()
        if self._carta_modelo_actual() is None and datos["modelos"]:
            self.var_carta_mod.set(datos["modelos"][0]["modelo"])
            self._carta_modelo_cambio()
            return
        self._carta_mostrar()

    def _carta_tipo(self, mod):
        t = parse_num(self.var_carta_pm.get().replace("PM", ""))
        return carta.tipo_sugerido(mod, t)

    def _carta_mostrar(self):
        mod = self._carta_modelo_actual()
        for w in list(self.carta2_marco.winfo_children()) + list(self.carta3_marco.winfo_children()):
            w.destroy()
        if mod is None:
            return
        tipo = self._carta_tipo(mod)
        r = carta.para_pm(mod, tipo)
        self.s_carta2.configure(text=f"2. ACEITES A CAMBIAR EN LA PM {tipo} · {mod['modelo']} · "
                                     f"{len(r['cambios'])} sistemas · {fmt_num(r['total_litros'])} L")
        self.s_carta3.configure(text=f"3. CARTA COMPLETA {mod['modelo']} · {mod['titulo']}")
        # ---- lista de la PM y total por lubricante
        izq, der = ttk.Frame(self.carta2_marco), ttk.Frame(self.carta2_marco)
        izq.pack(fill="x")
        der.pack(anchor="w", pady=(12, 0))
        filas = [[f["sistema"], f["lubricante"], f["parte"], f"{fmt_num(f['cantidad'])} L"] for f in r["cambios"]]
        tags = ["verde"] * len(filas)
        filas += [[f["sistema"], f["lubricante"], f["parte"], "Diálisis (no se cambia)"] for f in r["dialisis"]]
        tags += ["azul"] * len(r["dialisis"])
        filas += [[f["sistema"], f["lubricante"], f["parte"], f["marcas"].get(str(tipo), "")] for f in r["notas"]]
        tags += ["amarillo"] * len(r["notas"])
        m, tv = tabla(izq, [("s", "Sistema", 215, "w"), ("l", "Lubricante", 205, "w"), ("p", "N° de parte", 90, "center"),
                            ("c", "Cantidad", 150, "center")], height=max(1, len(filas)))
        self._tbo_columnas(tv, "l")
        tv.tag_configure("azul", background="#DCEAF7", foreground="#1F4E79")
        m.pack(fill="x")
        llenar(tv, filas, tags)
        filas_t = [[x["lubricante"], x["parte"], str(x["sistemas"]), f"{fmt_num(x['litros'])} L"] for x in r["totales"]]
        filas_t.append(["TOTAL", "", str(len(r["cambios"])), f"{fmt_num(r['total_litros'])} L"])
        ttk.Label(der, text="Total por lubricante", font=(tema.FUENTE, 10, "bold"), foreground=tema.NAVY
                  ).pack(anchor="w", pady=(0, 4))
        m, tv = tabla(der, [("l", "Lubricante", 195, "w"), ("p", "N° de parte", 85, "center"),
                            ("n", "Sistemas", 65, "center"), ("t", "Litros", 80, "center")], height=len(filas_t))
        m.pack(fill="x")
        llenar(tv, filas_t, [""] * (len(filas_t) - 1) + ["total"])
        # ---- carta completa (cuadrícula con colores por celda)
        g = self.carta3_marco
        enc = ["Sistema", "Lubricante", "Cantidad", "N° de parte"] + [f"PM {t}" for t in mod["tipos"]]
        anchos = [24, 24, 8, 10] + [9] * len(mod["tipos"])
        for j, (txt, an) in enumerate(zip(enc, anchos)):
            sel = j >= 4 and mod["tipos"][j - 4] == tipo
            tk.Label(g, text=txt, width=an, background=tema.ACENTO if sel else tema.NAVY2, foreground="#FFFFFF",
                     font=(tema.FUENTE, 10, "bold"), padx=6, pady=7, anchor="w" if j < 2 else "center"
                     ).grid(row=0, column=j, sticky="nsew", padx=(0, 1), pady=(0, 1))
        for i, f in enumerate(mod["filas"], start=1):
            fondo = "#FFFFFF" if i % 2 else "#F5F8FB"
            celdas = [(f["sistema"], fondo, tema.NAVY, "bold"), (f["lubricante"], f["color"] or fondo, "#1F2A37", ""),
                      (f"{fmt_num(f['cantidad'])} L" if f["cantidad"] is not None else "-", fondo, "#1F2A37", ""),
                      (f["parte"], fondo, "#1F2A37", "")]
            for t in mod["tipos"]:
                v = f["marcas"].get(str(t), "")
                k = carta.tipo_marca(v)
                if k == "cambio":
                    c = ("X", "#DFF3E6", tema.VERDE, "bold")
                elif k == "dialisis":
                    c = ("DIÁLISIS", "#DCEAF7", "#1F6FB2", "bold")
                else:
                    c = (v, "#FDEBD8" if t == tipo else fondo, "#7A5200", "")
                if t == tipo and k:
                    c = (c[0], {"cambio": "#BFE8CC", "dialisis": "#C3DBF2"}.get(k, "#FFE3C2"), c[2], "bold")
                celdas.append(c)
            for j, ((txt, bg, fg, peso), an) in enumerate(zip(celdas, anchos)):
                tk.Label(g, text=txt, width=an, background=bg, foreground=fg, padx=6, pady=5,
                         font=(tema.FUENTE, 10, peso) if peso else (tema.FUENTE, 10),
                         anchor="w" if j < 2 else "center").grid(row=i, column=j, sticky="nsew", padx=(0, 1),
                                                                  pady=(0, 1))
        g.configure(background="#D8E0E9")
        for j in range(len(enc)):
            g.columnconfigure(j, weight=3 if j < 2 else 1)
        self._carta_texto_equipo(mod, tipo)

    def _carta_texto_equipo(self, mod, tipo):
        eq = self.eq
        if not eq or eq not in self.m.lista_equipos():
            self.lbl_carta_eq.configure(text="")
            return
        mod_eq = carta.modelo(self._carta_datos(), self.m.modelo_de(eq))
        sug = self.m.estado(eq).get("sugerido")
        txt = f"Equipo {eq} · modelo {self.m.modelo_de(eq)} · PM actual sugerida: PM {fmt_tipo(sug)}"
        if mod_eq is None:
            txt += " · este modelo no está en la carta"
        elif mod_eq is not mod or carta.tipo_sugerido(mod_eq, sug) != tipo:
            txt += f"  —  está viendo {mod['modelo']} · PM {tipo} («Usar equipo seleccionado» vuelve al equipo)"
        elif not (es_num(sug) and int(float(sug)) == tipo):
            txt += f" (se muestra PM {tipo})"
        self.lbl_carta_eq.configure(text=txt)

    def _carta_exportar(self):
        mod = self._carta_modelo_actual()
        if mod is None:
            self.ui.aviso("Elija un modelo de la carta.")
            return
        tipo = self._carta_tipo(mod)
        nombre = f"Carta_lubricacion_{mod['modelo']}_PM{tipo}_{self.m.hoy:%d-%m-%Y}.pdf"
        ruta = filedialog.asksaveasfilename(parent=self, title="Exportar carta de lubricación a PDF",
                                            initialfile=nombre, initialdir=str(self.ruta_db.parent),
                                            defaultextension=".pdf", filetypes=[("Documento PDF", "*.pdf")])
        if not ruta:
            return
        if not ruta.lower().endswith(".pdf"):
            ruta += ".pdf"
        try:
            from .reporte_carta import exportar_carta_pdf
            r = exportar_carta_pdf(mod, tipo, ruta, self.acc.usuario(), self._carta_datos().get("fuente", ""))
        except Exception as ex:
            self._error_export(ex)
            return
        self._tras_exportar(f"Carta de lubricación exportada ({mod['modelo']} · PM {tipo}: {len(r['cambios'])} "
                            f"aceites a cambiar, {fmt_num(r['total_litros'])} L):\n{ruta}", ruta)

    def _carta_importar(self):
        ruta = filedialog.askopenfilename(parent=self, title="Excel con la carta de lubricación",
                                          filetypes=[("Libro de Excel", "*.xlsx *.xlsm")])
        if not ruta:
            return
        try:
            d = carta.leer_excel(ruta)
        except Exception as ex:
            self.ui.error(f"No fue posible leer la carta.\nDetalle: {ex}")
            return
        self.repo.set_config("carta_datos", d)
        self._carta_cache = None
        self._carta_eq = None
        self._refrescar_carta()
        self.ui.info("Carta de lubricación importada: " + ", ".join(
            f"{m['modelo']} ({len(m['filas'])} sistemas, PM {' / '.join(str(t) for t in m['tipos'])})"
            for m in d["modelos"]) + ".")

    # ------------------------------------------------------------ actualizar datos TBO
    ARCHIVOS_TBO = (
        ("registro", "tbo_fuente_registro", "Registro total de consumos",
         "Libro «Registro_total_de_consumos» (.xlsm o .xlsx). Se leen la hoja «Registro» (FECHA, N/P, DESCRIPCION, "
         "CANTIDAD, EQUIPO) y la hoja «CPH» (N° de parte original y supersedido).", ta.leer_registro),
        ("proy", "tbo_fuente_proy", "Proyección TBO",
         "Libro «Proyeccion_TBO_Overhaul_Flota». Se lee la hoja «Proyección»: todos los N° de parte TBO por equipo, "
         "con su categoría (CPH / POC), estado y N° supersedido.", ta.leer_proyeccion),
        ("proc", "tbo_fuente_proc", "NP vencidos y próximos con procedimientos",
         "Libro «NP_vencidos_y_proximos_con_procedimientos». Se leen las hojas «Con procedimiento», «Por confirmar» "
         "y «Sin procedimiento».", ta.leer_procedimientos),
        ("stock", "tbo_fuente_stock", "Consulta de stock de bodega",
         "Libro «CONSULTA_STOCK_BODEGA». Se lee la hoja «CONSULTA» (N/P, descripción, ubicación, unidad, stock actual, "
         "condición y N/P equivalentes). Vuelva a cargarlo cada vez que tenga una consulta nueva.", ta.leer_stock),
    )

    def _tab_tbo_carga(self, tab):
        d = Desplazable(tab, ancho_min=700)
        d.pack(fill="both", expand=True)
        p = d.interior
        s1 = self._seccion(p, "1. ARCHIVOS DE LOS TBO", "nube")
        s1.pack(fill="x", pady=6, padx=6)
        ttk.Label(s1, text="Cargue los archivos. Con el Registro y la Proyección se recalculan solos los "
                           "repuestos asociados de todos los TBO; con «NP vencidos» se agrega el estado del "
                           "procedimiento y con la «Consulta de stock», las cantidades en bodega. Los datos quedan "
                           "guardados solo en este computador.",
                  style="Nota.TLabel", wraplength=900, justify="left").pack(anchor="w", pady=(0, 8))
        self._tbo_lbl_arch = {}
        for i, (clave, _cfg, titulo, ayuda, _fn) in enumerate(self.ARCHIVOS_TBO, start=1):
            caja = tk.Frame(s1, background="#FFFFFF", highlightthickness=1, highlightbackground="#D8E0E9",
                            padx=12, pady=10)
            caja.pack(fill="x", pady=4)
            izq = tk.Frame(caja, background="#FFFFFF")
            izq.pack(side="left", fill="x", expand=True)
            tk.Label(izq, text=f"{i}. {titulo}", background="#FFFFFF", foreground=tema.NAVY,
                     font=(tema.FUENTE, 11, "bold"), anchor="w").pack(anchor="w")
            tk.Label(izq, text=ayuda, background="#FFFFFF", foreground="#6B7785", font=(tema.FUENTE, 9),
                     anchor="w", justify="left", wraplength=760).pack(anchor="w", pady=(2, 4))
            lbl = tk.Label(izq, text="", background="#FFFFFF", font=(tema.FUENTE, 9, "bold"), anchor="w",
                           justify="left", wraplength=760)
            lbl.pack(anchor="w")
            self._tbo_lbl_arch[clave] = lbl
            self._boton(caja, "Cargar archivo…", lambda c=clave: self._tbo_cargar_archivo(c), "Naranja"
                        ).pack(side="right", padx=(12, 0))
        s2 = self._seccion(p, "2. RESULTADO EN «ASOCIADOS TBO»", "lupa")
        s2.pack(fill="x", pady=6, padx=6)
        self.lbl_tbo_res = ttk.Label(s2, text="", font=(tema.FUENTE, 10), foreground=tema.NAVY, wraplength=900,
                                     justify="left")
        self.lbl_tbo_res.pack(anchor="w")
        b = ttk.Frame(s2)
        b.pack(anchor="w", pady=(10, 0))
        self._boton(b, "Recalcular coincidencias", self._tbo_recalcular).pack(side="left")
        self._boton(b, "Ir a «Asociados TBO»", lambda: self.nb.select(self.tabs["Asociados TBO"]), "Gris"
                    ).pack(side="left", padx=6)
        ttk.Label(s2, text="Regla: un repuesto coincide con un cambio del TBO si se consumió el mismo día y en el mismo "
                           "equipo. Alta = 2 o más veces, en al menos el 50 % de los cambios y 3 veces sobre lo "
                           "esperable por azar; Media = 2 o más, 25 % y 2 veces; el resto, Baja. CPH = categoría "
                           "«CPH» en la Proyección o N° de parte en la hoja «CPH» del Registro.",
                  style="Nota.TLabel", wraplength=900, justify="left").pack(anchor="w", pady=(10, 0))

    def _tbo_cargar_archivo(self, clave):
        _c, cfg, titulo, _a, fn = next(x for x in self.ARCHIVOS_TBO if x[0] == clave)
        ruta = filedialog.askopenfilename(parent=self, title=f"Cargar «{titulo}»",
                                          filetypes=[("Libro de Excel", "*.xlsx *.xlsm")])
        if not ruta:
            return
        self.configure(cursor="watch")
        self.update_idletasks()
        try:
            d = fn(ruta)
        except Exception as ex:
            self.configure(cursor="")
            self.ui.error(f"No fue posible leer «{titulo}».\nDetalle: {ex}")
            return
        d["cargado"] = dt.datetime.now().replace(microsecond=0).isoformat(sep=" ")
        self.repo.set_config(cfg, d)
        msg = f"«{titulo}» cargado ({d['fuente']}, {len(d['filas'])} filas)."
        if clave in ("registro", "proy"):
            n = self._tbo_recalcular(silencioso=True)
            if n:
                msg += f"\n\nCoincidencias recalculadas: {n}."
            else:
                otro = "Proyección TBO" if clave == "registro" else "Registro total de consumos"
                msg += f"\n\nFalta cargar «{otro}» para recalcular las coincidencias."
        else:
            self._tbo_cache = None
            self._refrescar_tbo()
        self.configure(cursor="")
        self._refrescar_tbo_carga()
        self.ui.info(msg)

    def _tbo_recalcular(self, silencioso=False):
        reg, proy = self.repo.get_config("tbo_fuente_registro"), self.repo.get_config("tbo_fuente_proy")
        if not reg or not proy:
            if not silencioso:
                self.ui.aviso("Cargue primero «Registro total de consumos» y «Proyección TBO».")
            return ""
        d = ta.analizar(reg, proy)
        self.repo.set_config("tbo_datos", d)
        self._tbo_cache = None
        self._refrescar_tbo()
        self._refrescar_tbo_carga()
        c = Counter(a["relacion"] for a in d["asociados"])
        res = (f"{len(d['tbos'])} TBO · {sum(1 for t in d['tbos'] if t['cph'])} CPH · Alta {c['Alta']} · "
               f"Media {c['Media']} · Baja {c['Baja']}")
        if not silencioso:
            self.ui.info(f"Coincidencias recalculadas: {res}.")
        return res

    def _refrescar_tbo_carga(self):
        for clave, cfg, _t, _a, _f in self.ARCHIVOS_TBO:
            d = self.repo.get_config(cfg)
            lbl = self._tbo_lbl_arch[clave]
            if d:
                extra = {"registro": lambda: f"{len(d['filas'])} consumos · {len(d.get('cph', []))} filas CPH",
                         "proy": lambda: f"{len(d['filas'])} filas · {len({f['np'] for f in d['filas']})} N° de parte "
                                         f"TBO distintos",
                         "proc": lambda: " · ".join(f"{s}: {sum(1 for f in d['filas'] if f['situacion'] == s)}"
                                                    for s in ta.ESTADOS_PROC),
                         "stock": lambda: f"{len(d['filas'])} N° de parte · {sum(1 for f in d['filas'] if f['stock'] > 0)} "
                                          f"con stock"}[clave]()
                cuando = f" el {fmt_fechahora(d['cargado'])}" if d.get("cargado") else ""
                lbl.configure(text=f"✔ Cargado: «{d['fuente']}»{cuando} · {extra}",
                              foreground=tema.VERDE)
            else:
                lbl.configure(text="✖ Sin cargar", foreground="#A12A2A")
        datos = self._tbo_datos()
        c = Counter(a["relacion"] for a in datos["asociados"])
        con_c = sum(1 for t in datos["tbos"] if t.get("cambios", 1))
        if datos.get("origen") == "calculado":
            txt = (f"Análisis calculado el {fmt_fechahora(datos.get('calculado'))} con «{datos.get('fuente', '')}»"
                   + (f" (consumos del {fmt_fecha(datos['periodo'][0])} al {fmt_fecha(datos['periodo'][1])})"
                      if datos.get("periodo") else "")
                   + f".\n{len(datos['tbos'])} TBO ({sum(1 for t in datos['tbos'] if t.get('cph'))} CPH), "
                     f"{con_c} con cambios en el registro · repuestos asociados: Alta {c['Alta']} · "
                     f"Media {c['Media']} · Baja {c['Baja']}.")
        else:
            txt = (f"Se está usando el análisis incluido en el programa ({len(datos['tbos'])} TBO). Cargue el Registro "
                   "y la Proyección para ver todos los TBO.")
        if datos.get("con_stock"):
            st = [t.get("stock") for t in datos["tbos"]]
            txt += (f"\nStock de bodega: {sum(1 for s in st if s and s['total'] > 0)} TBO con stock · "
                    f"{sum(1 for s in st if s and s['conocido'] and s['total'] <= 0)} sin stock · "
                    f"{sum(1 for s in st if s and not s['conocido'])} no están en bodega.")
        if datos.get("con_proc"):
            n = Counter(t["proc"] for t in datos["tbos"])
            txt += ("\nProcedimientos: " + " · ".join(f"{s} {n.get(s, 0)}" for s in ta.ESTADOS_PROC)
                    + f" · sin registro {n.get('—', 0)}.")
        self.lbl_tbo_res.configure(text=txt)

    def _reporte_horas(self):
        eqs = [(eq, f"{self.m.modelo_de(eq)}  ·  PM {fmt_tipo(self.m.estado(eq)['sugerido'])}"
                    + (f" programada {fmt_fecha(self.m.estado(eq)['fprog'])}" if self.m.estado(eq)["fprog"]
                       else " sin programar")) for eq in self.m.lista_equipos()]
        d = DialogoEquipos(self, eqs, "Reporte de horas para la PM")
        if not d.resultado:
            return
        ruta = filedialog.asksaveasfilename(parent=self, title="Guardar reporte de horas para la PM",
                                            initialfile=f"Horas_para_PM_{'_'.join(d.resultado)}_{self.m.hoy:%d-%m-%Y}.pdf",
                                            initialdir=str(self.ruta_db.parent), defaultextension=".pdf",
                                            filetypes=[("Documento PDF", "*.pdf")])
        if not ruta:
            return
        if not ruta.lower().endswith(".pdf"):
            ruta += ".pdf"
        try:
            filas = reporte_horas.exportar_horas_pdf(self.m, d.resultado, ruta, self.acc.usuario())
        except Exception as ex:
            self._error_export(ex)
            return
        det = "\n".join(f"{f['equipo']}: faltan {fmt_num(f['faltan'])} h para la PM {fmt_tipo(f['pm'])}"
                        for f in filas if f["hay"])
        self._tras_exportar(f"Reporte de horas para la PM exportado:\n{ruta}\n\n{det}", ruta)

    def _tab_lecturas(self, tab):
        b = ttk.Frame(tab)
        b.pack(anchor="e")
        self._boton(b, "Reporte horas a PM (PDF)", self._reporte_horas, "Naranja").pack()
        ttk.Label(tab, text="LECTURAS DE HORÓMETRO", style="Titulo.TLabel").pack(anchor="w")
        ttk.Label(tab, text="Se actualizan al abrir el programa y con «Actualizar horómetro».", style="Nota.TLabel"
                  ).pack(anchor="w")
        m, self.tv_lec = tabla(tab, [("e", "Equipo", 80, "center"), ("h", "Horómetro (h)", 110, "center"),
                                     ("f", "Fecha lectura", 110, "center"), ("p", "Registrado por", 200, "w")], height=7)
        m.pack(fill="x", pady=6)
        ttk.Label(tab, text="PROGRAMACIÓN", style="Titulo.TLabel").pack(anchor="w", pady=(12, 0))
        ttk.Label(tab, text="Se actualiza con «Programar PM» y se limpia al registrar la PM ejecutada.",
                  style="Nota.TLabel").pack(anchor="w")
        m, self.tv_prog = tabla(tab, [("e", "Equipo", 80, "center"), ("t", "PM programada", 110, "center"),
                                      ("h", "Horómetro objetivo", 130, "center"), ("f", "Fecha programada", 120, "center"),
                                      ("a", "Actualizado el", 140, "center")], height=7)
        m.pack(fill="x", pady=6)

    def _refrescar_lecturas(self):
        m = self.m
        llenar(self.tv_lec, [[eq, (m.lecturas.get(eq) or {}).get("horo"), (m.lecturas.get(eq) or {}).get("fecha"),
                              (m.lecturas.get(eq) or {}).get("por")] for eq in m.lista_equipos()])
        llenar(self.tv_prog, [[eq, fmt_tipo(p.get("tipo")) if es_num(p.get("tipo")) else "", p.get("horo_obj"),
                               p.get("fecha"), fmt_fechahora(p.get("actualizado"))]
                              for eq in m.lista_equipos() for p in [m.prog.get(eq) or {}]])

    # ---------------------------------------------------------- CONFIGURACIÓN
    def _tab_config(self, tab):
        d = Desplazable(tab)
        d.pack(fill="both", expand=True)
        p = d.interior
        ttk.Label(p, text="Parámetros y tablas del plan de mantención", style="PagNota.TLabel").grid(
            row=0, column=0, columnspan=2, sticky="w", padx=6)
        s1 = self._seccion(p, "Parámetros")
        s1.grid(row=1, column=0, sticky="nw", padx=4, pady=4)
        self.vars_param = {}
        for i, (k, tit, _) in enumerate(PARAMS_DEF):
            ttk.Label(s1, text=tit).grid(row=i, column=0, sticky="w", pady=1)
            v = tk.StringVar()
            ttk.Entry(s1, textvariable=v, width=10).grid(row=i, column=1, sticky="w", padx=6)
            self.vars_param[k] = v
        i = len(PARAMS_DEF)
        ttk.Label(s1, text="Usuario que registra (vacío = usuario de Windows)").grid(row=i, column=0, sticky="w", pady=1)
        v = tk.StringVar()
        ttk.Entry(s1, textvariable=v, width=24).grid(row=i, column=1, sticky="w", padx=6)
        self.vars_param["usuario"] = v
        ttk.Label(s1, text="Porcentajes como decimal (0,15 = 15 %).", style="Nota.TLabel").grid(
            row=i + 1, column=0, columnspan=2, sticky="w", pady=(4, 0))
        self._boton(s1, "Guardar parámetros", self._guardar_params, "Verde").grid(row=i + 2, column=0, sticky="w",
                                                                                 pady=(8, 0))
        s2 = self._seccion(p, "Tablas de configuración")
        s2.grid(row=1, column=1, sticky="nw", padx=4, pady=4)
        tablas = [
            ("equipos", "Equipos", [("equipo", "Equipo", "txt", 80), ("modelo", "Modelo", "txt", 90),
                                    ("faena", "Faena", "txt", 80)], ""),
            ("ciclos", "Ciclo de PM mayores por modelo",
             [("modelo", "Modelo", "txt", 90), ("pos1", "Pos. 1", "num", 60), ("pos2", "Pos. 2", "num", 60),
              ("pos3", "Pos. 3", "num", 60), ("pos4", "Pos. 4", "num", 60), ("largo", "N° posiciones", "int", 90),
              ("cierres", "Tipos que cierran ciclo (separados por coma)", "txt", 220)],
             "Entre cada PM mayor del ciclo se ejecuta una PM 250."),
            ("tipos", "Tipos de PM válidos por modelo",
             [("modelo", "Modelo", "txt", 90), ("tipos", "Tipos (separados por coma)", "txt", 250)], ""),
            ("aceites_cfg", "Aceites por modelo",
             [("modelo", "Modelo", "txt", 80), ("componente", "Componente", "txt", 220),
              ("frecuencia", "Frecuencia (h)", "num", 90), ("texto", "Texto «Frecuencia de cambio»", "txt", 220)],
             "Un aceite se reinicia en toda PM de tipo mayor o igual a su frecuencia."),
            ("consumo", "Consumo de lubricantes por PM",
             [("modelo", "Modelo", "txt", 70), ("sistema", "Sistema", "txt", 200), ("lubricante", "Lubricante", "txt", 180),
              ("parte", "N° parte", "txt", 70), ("litros", "Litros", "num", 60)]
             + [(str(t), str(t), "num", 50) for t in self.m.consumo_tipos],
             "Marque 1 en los tipos de PM que consumen el lubricante; 0 o vacío = no consume."),
            ("precios", "Precios de lubricantes (por tarro)",
             [("parte", "N° parte", "txt", 80), ("lubricante", "Lubricante", "txt", 240),
              ("precio", "Valor referencial por tarro ($)", "num", 160)],
             "Precio unitario por tarro. Total = precio unitario × N° de tarros."),
            ("diario", "Consumo diario por equipo",
             [("equipo", "Equipo", "txt", 70), ("parte", "N° parte", "txt", 80), ("lubricante", "Lubricante", "txt", 200),
              ("litros_dia", "Litros por día", "num", 90)],
             "Se multiplica por los días calendario del período (incluye días sin operación)."),
        ]
        for i, (clave, tit, cols, nota) in enumerate(tablas):
            self._boton(s2, tit, lambda c=clave, t=tit, cs=cols, n=nota: self._editar_config(c, t, cs, n)
                        ).grid(row=i, column=0, sticky="ew", pady=2)
        s3 = self._seccion(p, "Datos")
        s3.grid(row=2, column=0, columnspan=2, sticky="nw", padx=4, pady=4)
        ttk.Label(s3, text=f"Base de datos: {self.ruta_db}", style="Nota.TLabel").grid(row=0, column=0, columnspan=4,
                                                                                    sticky="w")
        self._boton(s3, "Respaldar base de datos", self._respaldar, "Verde").grid(row=1, column=0, pady=6, sticky="w")
        if ES_WINDOWS:
            self._boton(s3, "Crear acceso directo en el escritorio", self._acceso_directo).grid(
                row=2, column=0, pady=6, sticky="w")
        if ES_MUESTRA:
            self._boton(s3, "Restaurar datos de ejemplo", self._restaurar_demo, "Gris").grid(
                row=2, column=0, pady=6, sticky="w")
        self._boton(s3, "Importar formatos de solicitud desde Excel", self._importar_formatos).grid(
            row=1, column=1, padx=6, sticky="w")
        self._boton(s3, "Importar datos desde Excel (.xlsm)", lambda: self._reimportar("excel"), "Rojo").grid(
            row=1, column=2, sticky="w")
        self._boton(s3, "Restaurar respaldo (.db)", lambda: self._reimportar("db"), "Rojo").grid(
            row=2, column=2, pady=6, sticky="w")
        if ES_WINDOWS:
            self._boton(s3, "Buscar actualizaciones", self._buscar_actualizacion, "Naranja").grid(
                row=2, column=1, padx=6, pady=6, sticky="w")
        ttk.Label(s3, text=f"Versión instalada: v{__version__}"
                  + ("  ·  versión de muestra con datos ficticios (la versión real funciona en Windows)"
                     if ES_MUESTRA else ""), style="Nota.TLabel").grid(
            row=3, column=0, columnspan=4, sticky="w", pady=(4, 0))

    def _refrescar_config(self):
        p = self.m.p
        for k, v in self.vars_param.items():
            x = p.get(k, "")
            self.vars_param[k].set(fmt_tipo(x).replace(".", ",") if es_num(x) else (x or ""))

    def _guardar_params(self):
        nuevo = dict(self.m.p)
        for k, tit, _ in PARAMS_DEF:
            n = parse_num(self.vars_param[k].get())
            if n is None:
                self.ui.aviso(f"«{tit}» debe ser numérico.")
                return
            nuevo[k] = n
        if nuevo["intervalo"] <= 0 or nuevo["horas_dia"] <= 0 or nuevo["tarro"] <= 0:
            self.ui.aviso("El intervalo, las horas/día y los litros por tarro deben ser mayores que cero.")
            return
        nuevo["usuario"] = self.vars_param["usuario"].get().strip()
        self.repo.set_config("params", nuevo)
        self.refrescar()
        self.ui.info("Parámetros guardados.")

    def _editar_config(self, clave, titulo, cols, nota=""):
        def guardar(filas):
            for f in filas:
                for k, _, tipo, _ in cols:
                    if tipo in ("num", "int") and f.get(k) in ("", None) and clave in ("consumo",):
                        f[k] = 0.0
                if clave == "kits":
                    f["tipo_linea"] = str(f.get("tipo_linea") or "").upper()
            self.repo.set_config(clave, filas)
            self.m.recargar()
            if clave in ("ciclos", "equipos"):
                self.acc.reparar_claves(silencioso=True)
            self.refrescar()
        defecto = PRECIOS_DEFECTO if clave == "precios" else []
        EditorTabla(self, titulo, cols, self.repo.get_config(clave, defecto), guardar, nota)

    def _respaldar(self):
        ruta = filedialog.asksaveasfilename(parent=self, title="Respaldar base de datos",
                                            initialfile=f"PlanificacionPM_respaldo_{dt.datetime.now():%Y-%m-%d_%H%M}.db",
                                            defaultextension=".db", filetypes=[("Base de datos", "*.db")])
        if not ruta:
            return
        self.repo.cx.commit()
        destino = __import__("sqlite3").connect(ruta)
        with destino:
            self.repo.cx.backup(destino)
        destino.close()
        self.ui.info(f"Respaldo guardado en:\n{ruta}")

    def _importar_formatos(self):
        ruta = filedialog.askopenfilename(parent=self, title="Libro con las hojas «Formato <modelo>»",
                                          filetypes=[("Libro de Excel", "*.xlsm *.xlsx")])
        if not ruta:
            return
        try:
            nombres = openpyxl.load_workbook(ruta, read_only=True).sheetnames
            n = 0
            with self.repo.transaccion():
                for hoja in nombres:
                    if hoja.startswith("Formato "):
                        self.repo.set_plantilla(hoja[len("Formato "):].strip(), extraer_hoja(Path(ruta), hoja))
                        n += 1
        except Exception as ex:
            self.ui.error(f"No fue posible importar los formatos.\nDetalle: {ex}")
            return
        self.ui.info(f"{n} formato(s) importado(s)." if n else "El libro no tiene hojas «Formato <modelo>».")

    def _reimportar(self, tipo="excel"):
        origen = ("el respaldo del programa (.db) que elija" if tipo == "db"
                  else "el libro Excel (.xlsm / .xlsx) que elija")
        if not messagebox.askyesno(TITULO, "Se reemplazarán TODOS los datos (Historial, aceites, lecturas, "
                                           f"programación y configuración) por los de {origen}.\n\n"
                                           "Antes se creará un respaldo automático de los datos actuales. ¿Continuar?",
                                   icon="warning", default=messagebox.NO, parent=self):
            return
        if tipo == "db":
            ruta = filedialog.askopenfilename(parent=self, title="Respaldo (.db) a restaurar",
                                              filetypes=[("Respaldo de Planificación PM", "*.db")])
        else:
            ruta = filedialog.askopenfilename(parent=self, title="Libro Excel a importar",
                                              filetypes=[("Libro de Excel", "*.xlsm *.xlsx")])
        if not ruta:
            return
        self.repo.cx.commit()
        resp = self.ruta_db.with_name(f"{self.ruta_db.stem}_antes_de_importar_{dt.datetime.now():%Y%m%d_%H%M%S}.db")
        destino = __import__("sqlite3").connect(str(resp))
        with destino:
            self.repo.cx.backup(destino)
        destino.close()
        try:
            r = self._importar_archivo(ruta)
        except Exception as ex:
            self.ui.error(f"No fue posible importar el archivo (los datos no cambiaron).\nDetalle: {ex}")
            return
        self.m.recargar()
        self.cb_eq.configure(values=self.m.lista_equipos())
        sel = self.repo.get_config("equipo_sel")
        if sel in self.m.lista_equipos():
            self.var_eq.set(sel)
        self.refrescar()
        tipo = "Respaldo restaurado" if str(ruta).lower().endswith(".db") else "Importación terminada"
        self.ui.info(f"{tipo}: {r.get('historial', 0)} PM y {r.get('aceites', 0)} registros de aceite.\n"
                     f"Respaldo previo de los datos reemplazados:\n{resp}")

    # ------------------------------------------------------------ INSTRUCCIONES
    def _restaurar_demo(self):
        if not messagebox.askyesno(TITULO, "Se reemplazarán los datos actuales por la flota de ejemplo ficticia. "
                                           "Antes se creará un respaldo automático. ¿Continuar?", icon="warning",
                                   default=messagebox.NO, parent=self):
            return
        self.repo.cx.commit()
        resp = self.ruta_db.with_name(f"{self.ruta_db.stem}_antes_de_demo_{dt.datetime.now():%Y%m%d_%H%M%S}.db")
        destino = __import__("sqlite3").connect(str(resp))
        with destino:
            self.repo.cx.backup(destino)
        destino.close()
        from .demo import crear_demo
        crear_demo(self.repo)
        self.m.recargar()
        self.cb_eq.configure(values=self.m.lista_equipos())
        self.var_eq.set(self.m.lista_equipos()[0])
        self.refrescar()
        self.ui.info(f"Datos de ejemplo restaurados.\nRespaldo previo: {resp}")

    def _tab_instrucciones(self, tab):
        from .instrucciones import TEXTO
        t = tk.Text(tab, wrap="word", font=(tema.FUENTE, 10), padx=12, pady=12, borderwidth=0)
        sy = ttk.Scrollbar(tab, orient="vertical", command=t.yview)
        t.configure(yscrollcommand=sy.set)
        sy.pack(side="right", fill="y")
        t.pack(fill="both", expand=True)
        t.tag_configure("h", font=(tema.FUENTE, 11, "bold"), foreground=AZUL, spacing1=10)
        if ES_MUESTRA:
            t.insert("end", "Versión de muestra para Mac\n", ("h",))
            t.insert("end", "Esta versión trae una flota de ejemplo con datos ficticios para mostrar el programa. "
                            "La versión real funciona en Windows. La actualización automática y el acceso directo "
                            "del escritorio están disponibles solo en Windows.\n\n")
        for linea in TEXTO.strip().splitlines():
            t.insert("end", linea.lstrip("#").strip() + "\n", ("h",) if linea.startswith("#") else ())
        t.configure(state="disabled")

    # ---------------------------------------------------------------- refresco
    def refrescar(self, solo_calculo=False):
        self.m.recargar()
        eqs = self.m.lista_equipos()
        if self.eq not in eqs and eqs:
            self.var_eq.set(eqs[0])
        if solo_calculo:
            return
        for cb in (self.cb_fh, self.cb_fa):
            cb.configure(values=["Todos", *eqs])
        for nombre, fn in (("Panel", self._refrescar_panel), ("Historial", self._refrescar_historial),
                           ("Aceites", self._refrescar_aceites), ("Proyección", self._refrescar_proyeccion),
                           ("Proyección aceites", self._refrescar_proy_aceites),
                           ("Aceites por semanas", self._refrescar_semanas), ("Kits a solicitar", self._refrescar_kits_sol),
                           ("Kits PM", self._refrescar_kits_pm), ("Lecturas", self._refrescar_lecturas),
                           ("Configuración", self._refrescar_config), ("Asociados TBO", self._refrescar_tbo),
                           ("Carta de lubricación", self._refrescar_carta),
                           ("Actualizar datos TBO", self._refrescar_tbo_carga)):
            self._latido()
            try:
                fn()
            except Exception as ex:  # una sección con datos incoherentes no debe bloquear el resto
                messagebox.showerror(TITULO, f"Error al calcular «{nombre}».\nDetalle: {ex}", parent=self)


def main():
    App().mainloop()
