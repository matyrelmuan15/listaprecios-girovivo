#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
interfaz.py
===========
Interfaz de escritorio (Tkinter, sin dependencias extra) para el proyecto
"Lista de Precios Giro Vivo". Pensada para uso propio, sin necesidad de
escribir comandos en PowerShell.

Cómo funciona
-------------
Esta ventana NO reimplementa la lógica de negocio: arma el comando correcto
y corre `actualizar_precios.py` / `asignar_dolar.py` como un proceso hijo
(igual que si los tipearas en la terminal), y muestra la salida en vivo en
un cuadro de texto. Así toda la lógica (fórmulas, matching de códigos,
backups, RegistroCambios, revisión por IA) sigue viviendo en un solo lugar:
los scripts. Si mañana cambiás algo ahí, la interfaz no necesita tocarse.

Estructura (para seguir afinando en Claude Code)
-------------------------------------------------
- InterfazGiroVivo: clase principal, controla la ventana y la navegación
  entre pantallas (Inicio / Actualizar precios / Asignar dólar).
- Cada pantalla es un método "construir_pantalla_*" que arma un ttk.Frame.
- ejecutar_comando_async(): corre un comando en un hilo aparte y va
  volcando cada línea de salida al cuadro de texto, sin congelar la
  ventana. Usa una cola (queue.Queue) porque Tkinter no es thread-safe:
  el hilo de fondo solo escribe en la cola, y el bucle principal
  (root.after) es el único que toca los widgets.
- listar_proveedores() y listar_marcas() se importan directamente de los
  scripts existentes (son funciones puras, no ejecutan nada raro al
  importarlas).
- Sincronización con GitHub (sincronizar_git.py): baja cambios al abrir,
  antes de cada vista previa y antes de cada confirmación; sube los
  cambios después de cada ejecución real terminada bien. Corre con el
  mismo patrón hilo + cola (_sync_async) y nunca impide usar el programa.
  El botón "Sincronizar ahora" muestra antes los archivos que va a subir
  (DialogoSubida) y no sube nada si el usuario cancela; la subida automática
  posterior a una ejecución real no pide esa confirmación.

Requisitos: Python 3.8+ con Tkinter (viene incluido en la instalación
estándar de Python para Windows).
"""

import datetime
import json
import os
import queue
import re
import subprocess
import sys
import threading
import tkinter as tk
import webbrowser
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

SCRIPT_DIR = Path(__file__).resolve().parent
# Raíz del proyecto calculada desde este archivo: funciona igual en cualquier
# PC y en cualquier carpeta donde esté el proyecto (sin rutas absolutas).
RAIZ_PROYECTO = SCRIPT_DIR.parent
PYTHON = sys.executable

# Enlaces fijos de este proyecto (ajustar acá si cambian de lugar).
URL_PROYECTO_CLAUDE = "https://claude.ai/cowork/project/019ffbd7-3313-756a-8ea9-a08cb158e185"
ARCHIVO_EXCEL_PRINCIPAL = RAIZ_PROYECTO / "archivo" / "Lista de Precios Giro Vivo 2026.xlsx"
NOMBRE_HOJA_ENTRADA = "Hoja1"

# La carpeta de proveedores vive en Google Drive y su ruta cambia de una PC a
# otra: se autodetecta o se pide una sola vez y queda en config_local.json
# (no se versiona; ver resolver_carpeta_proveedores_guardada()).
NOMBRE_CARPETA_PROVEEDORES = "Proveedores GV"
LETRAS_UNIDAD_DRIVE = "GHIJKLMNOPQRSTUVWXYZ"

ICONO_PATH = SCRIPT_DIR / "icono.ico"
CONFIG_PATH = SCRIPT_DIR / "config_interfaz.json"
CONFIG_LOCAL_PATH = SCRIPT_DIR / "config_local.json"

sys.path.insert(0, str(SCRIPT_DIR))
from actualizar_precios import (  # noqa: E402
    MARCADOR_RESUMEN_JSON_FIN, MARCADOR_RESUMEN_JSON_INICIO, listar_proveedores,
)
from dolar import parse_dolar, validar_dolar  # noqa: E402
from asignar_dolar import ARCHIVO_PATH as ARCHIVO_DOLAR, listar_marcas  # noqa: E402
from ia_revision import MARCADOR_ITEMS_JSON_FIN, MARCADOR_ITEMS_JSON_INICIO  # noqa: E402
from actualizar_precio_individual import (  # noqa: E402
    MARCADOR_INDIVIDUAL_JSON_FIN, MARCADOR_INDIVIDUAL_JSON_INICIO,
)
from sincronizar_git import (  # noqa: E402
    ResultadoSync, armar_texto_subida, bajar_cambios, describir_estado,
    describir_estado_detalle, listar_pendientes_subida, mensaje_commit, subir_cambios,
)

# Columnas del panel de ítems marcados: (clave, encabezado, ancho, anclaje, tipo).
# 'numero' ordena y se exporta como número; 'texto', como texto.
COLUMNAS_ITEMS_MARCADOS = (
    ("hoja", "Hoja", 110, "w", "texto"),
    ("fila", "Fila", 55, "e", "numero"),
    ("codigo", "Código", 90, "w", "texto"),
    ("producto", "Producto", 230, "w", "texto"),
    ("anterior", "Anterior", 90, "e", "numero"),
    ("nuevo", "Nuevo", 90, "e", "numero"),
    ("variacion", "Variación %", 95, "e", "numero"),
    ("motivo", "Motivo", 330, "w", "texto"),
)

PATRON_ITEMS_JSON = re.compile(
    re.escape(MARCADOR_ITEMS_JSON_INICIO) + r"(.*)" + re.escape(MARCADOR_ITEMS_JSON_FIN)
)
PATRON_RESUMEN_JSON = re.compile(
    re.escape(MARCADOR_RESUMEN_JSON_INICIO) + r"(.*)" + re.escape(MARCADOR_RESUMEN_JSON_FIN)
)
PATRON_INDIVIDUAL_JSON = re.compile(
    re.escape(MARCADOR_INDIVIDUAL_JSON_INICIO) + r"(.*)" + re.escape(MARCADOR_INDIVIDUAL_JSON_FIN)
)


# ---------------------------------------------------------------------------
# Configuración local (recordar la última selección del usuario)
# ---------------------------------------------------------------------------
def cargar_config():
    """Lee scripts/config_interfaz.json. Si no existe o está corrompido,
    devuelve un diccionario vacío sin romper la app."""
    try:
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            datos = json.load(f)
        return datos if isinstance(datos, dict) else {}
    except (FileNotFoundError, json.JSONDecodeError, OSError, UnicodeDecodeError):
        return {}


def guardar_config(datos):
    """Guarda la config local. Si falla (por ejemplo sin permisos de
    escritura), no interrumpe el flujo de la interfaz."""
    try:
        with open(CONFIG_PATH, "w", encoding="utf-8") as f:
            json.dump(datos, f, ensure_ascii=False, indent=2)
    except OSError:
        pass


# ---------------------------------------------------------------------------
# Configuración propia de cada PC (rutas que cambian de una PC a otra)
# ---------------------------------------------------------------------------
def cargar_config_local(ruta=CONFIG_LOCAL_PATH):
    """Lee scripts/config_local.json (ignorado por git: cada PC tiene el suyo).
    Si no existe, está corrupto o no es un objeto JSON, devuelve {}."""
    try:
        with open(ruta, "r", encoding="utf-8") as f:
            datos = json.load(f)
        return datos if isinstance(datos, dict) else {}
    except (FileNotFoundError, json.JSONDecodeError, OSError, UnicodeDecodeError):
        return {}


def guardar_config_local(datos, ruta=CONFIG_LOCAL_PATH):
    """Guarda la config de esta PC. Devuelve True si pudo, False si no
    (por ejemplo sin permisos de escritura); nunca lanza excepción."""
    try:
        with open(ruta, "w", encoding="utf-8") as f:
            json.dump(datos, f, ensure_ascii=False, indent=2)
        return True
    except OSError:
        return False


def candidatos_carpeta_proveedores(perfil=None, letras=LETRAS_UNIDAD_DRIVE, es_carpeta=os.path.isdir):
    """Carpetas 'Proveedores GV' que existen en lugares típicos de Google Drive:
    el perfil del usuario actual y las unidades G: a Z: (Drive para escritorio).
    Cubre 'Mi unidad' y 'My Drive' (Drive en inglés). Sin duplicados y en
    orden de probabilidad. `perfil` y `es_carpeta` son inyectables para probar."""
    if perfil is None:
        perfil = Path(os.environ.get("USERPROFILE") or Path.home())
    bases = []
    perfil = Path(perfil)
    for nombre in ("Mi unidad", "My Drive"):
        bases.append(perfil / nombre)
        bases.append(perfil / "Google Drive" / nombre)
    bases.append(perfil / "Google Drive")
    for letra in letras:
        raiz = Path(f"{letra}:\\")
        bases.extend([raiz / "Mi unidad", raiz / "My Drive", raiz])

    vistos, encontrados = set(), []
    for base in bases:
        candidata = base / NOMBRE_CARPETA_PROVEEDORES
        clave = os.path.normcase(str(candidata))
        if clave in vistos:
            continue
        vistos.add(clave)
        try:
            if es_carpeta(str(candidata)):
                encontrados.append(candidata)
        except OSError:
            continue
    return encontrados


def resolver_carpeta_proveedores_guardada(config_local, es_carpeta=os.path.isdir):
    """Mira la ruta guardada en la config de esta PC. Devuelve (ruta, estado):
    'ok' (existe), 'inexistente' (estaba guardada pero ya no está) o
    'sin_guardar' (no hay nada válido guardado). La ruta es None salvo en 'ok'
    y 'inexistente' (en este caso es la que ya no existe, para avisarla)."""
    guardada = config_local.get("carpeta_proveedores") if isinstance(config_local, dict) else None
    if not isinstance(guardada, str) or not guardada.strip():
        return None, "sin_guardar"
    try:
        existe = es_carpeta(guardada)
    except OSError:
        existe = False
    return guardada, ("ok" if existe else "inexistente")


# ---------------------------------------------------------------------------
# Paleta (inspirada en la identidad de marca: negro + verde lima)
# ---------------------------------------------------------------------------
COLOR_FONDO = "#121212"
COLOR_TARJETA = "#1E1E1E"
COLOR_TARJETA_HOVER = "#262626"
COLOR_ACENTO = "#B0FF2A"
COLOR_ACENTO_TEXTO = "#121212"
COLOR_TEXTO = "#F2F2F2"
COLOR_TEXTO_SECUNDARIO = "#A8A8A8"
COLOR_BORDE = "#333333"
COLOR_ALERTA = "#FFB020"
COLOR_ERROR = "#FF5C5C"
FUENTE_BASE = ("Segoe UI", 10)
FUENTE_TITULO = ("Segoe UI", 16, "bold")
FUENTE_SUBTITULO = ("Segoe UI", 10)
FUENTE_BOTON_GRANDE = ("Segoe UI", 11, "bold")
FUENTE_MONO = ("Consolas", 9)


class DialogoSubida(tk.Toplevel):
    """Cuadro modal (estilo oscuro) que muestra qué va a subir 'Sincronizar
    ahora' y pide confirmación. El botón por defecto es Cancelar: tiene el
    foco inicial, y Escape o cerrar la ventana también cancelan. El texto
    viene armado de sincronizar_git.armar_texto_subida() (TextoSubida).
    Uso: DialogoSubida.preguntar(root, texto) -> True si el usuario tocó Subir."""

    def __init__(self, padre, texto):
        super().__init__(padre)
        self.confirmado = False
        self.title("Subir cambios a GitHub")
        self.configure(bg=COLOR_FONDO)
        self.resizable(False, False)
        self.transient(padre)
        if ICONO_PATH.exists():
            try:
                self.iconbitmap(str(ICONO_PATH))
            except tk.TclError:
                pass

        marco = tk.Frame(self, bg=COLOR_FONDO, padx=22, pady=18)
        marco.pack(fill="both", expand=True)
        ancho = 560

        tk.Label(
            marco, text=texto.encabezado, bg=COLOR_FONDO, fg=COLOR_TEXTO,
            font=FUENTE_BOTON_GRANDE, anchor="w", justify="left", wraplength=ancho,
        ).pack(fill="x", pady=(0, 10))

        lista = tk.Frame(marco, bg=COLOR_TARJETA, padx=12, pady=10)
        lista.pack(fill="x")
        for etiqueta, ruta in texto.archivos:
            fila = tk.Frame(lista, bg=COLOR_TARJETA)
            fila.pack(fill="x", pady=1)
            tk.Label(
                fila, text=etiqueta, width=11, anchor="w", bg=COLOR_TARJETA,
                fg=COLOR_ERROR if etiqueta == "Borrado" else COLOR_ACENTO, font=FUENTE_BASE,
            ).pack(side="left", anchor="n")
            tk.Label(
                fila, text=ruta, anchor="w", justify="left", wraplength=ancho - 120,
                bg=COLOR_TARJETA, fg=COLOR_TEXTO, font=FUENTE_BASE,
            ).pack(side="left", fill="x", expand=True)
        if texto.resto:
            tk.Label(
                lista, text=texto.resto, anchor="w", bg=COLOR_TARJETA,
                fg=COLOR_TEXTO_SECUNDARIO, font=FUENTE_BASE,
            ).pack(fill="x", pady=(4, 0))

        def aviso(contenido, color, fuente=FUENTE_BASE):
            if contenido:
                tk.Label(
                    marco, text=contenido, bg=COLOR_FONDO, fg=color, font=fuente,
                    anchor="w", justify="left", wraplength=ancho,
                ).pack(fill="x", pady=(12, 0))

        aviso(texto.aviso_excel, COLOR_ALERTA, ("Segoe UI", 10, "bold"))
        aviso(texto.nota_commits, COLOR_TEXTO_SECUNDARIO)
        aviso(texto.aviso_abierto, COLOR_ERROR)
        aviso(texto.pie, COLOR_TEXTO_SECUNDARIO)

        botones = tk.Frame(marco, bg=COLOR_FONDO)
        botones.pack(fill="x", pady=(16, 0))
        self.btn_cancelar = ttk.Button(
            botones, text="Cancelar", style="Acento.TButton", command=self._cancelar
        )
        self.btn_cancelar.pack(side="right")
        self.btn_subir = ttk.Button(
            botones, text=texto.texto_boton, style="Normal.TButton", command=self._subir
        )
        self.btn_subir.pack(side="right", padx=(0, 10))
        # Enter sobre el botón con foco lo acciona (por defecto, Cancelar).
        for boton in (self.btn_cancelar, self.btn_subir):
            boton.bind("<Return>", lambda e, b=boton: b.invoke())
        self.bind("<Escape>", lambda e: self._cancelar())
        self.protocol("WM_DELETE_WINDOW", self._cancelar)

        self.update_idletasks()
        x = padre.winfo_rootx() + max(0, (padre.winfo_width() - self.winfo_reqwidth()) // 2)
        y = padre.winfo_rooty() + max(0, (padre.winfo_height() - self.winfo_reqheight()) // 3)
        self.geometry(f"+{x}+{y}")
        self.btn_cancelar.focus_set()

    def _subir(self):
        self.confirmado = True
        self.destroy()

    def _cancelar(self):
        self.confirmado = False
        self.destroy()

    @classmethod
    def preguntar(cls, padre, texto):
        dialogo = cls(padre, texto)
        try:
            dialogo.wait_visibility()
            dialogo.grab_set()
        except tk.TclError:
            pass  # sin grab sigue siendo transient; el resultado por defecto es Cancelar
        dialogo.wait_window(dialogo)
        return dialogo.confirmado


class DialogoElegirFila(tk.Toplevel):
    """Cuadro modal para 'Actualizar un solo producto' cuando el código está
    en más de una fila. Muestra hoja, fila, producto, marca y precio actual.
    Uso: DialogoElegirFila.preguntar(root, codigo, coincidencias) -> 'Hoja:fila'
    de la fila elegida, o None si se canceló."""

    def __init__(self, padre, codigo, coincidencias):
        super().__init__(padre)
        self.elegida = None
        self._claves = {}
        self.title("Elegí qué fila actualizar")
        self.configure(bg=COLOR_FONDO)
        self.transient(padre)
        if ICONO_PATH.exists():
            try:
                self.iconbitmap(str(ICONO_PATH))
            except tk.TclError:
                pass

        marco = tk.Frame(self, bg=COLOR_FONDO, padx=22, pady=18)
        marco.pack(fill="both", expand=True)
        tk.Label(
            marco, text=f"Este código está en {len(coincidencias)} filas: elegí cuál actualizar.",
            bg=COLOR_FONDO, fg=COLOR_TEXTO, font=FUENTE_BOTON_GRANDE, anchor="w",
        ).pack(fill="x")
        tk.Label(
            marco, text=f"Código: {codigo}", bg=COLOR_FONDO, fg=COLOR_TEXTO_SECUNDARIO,
            font=FUENTE_BASE, anchor="w",
        ).pack(fill="x", pady=(0, 10))

        columnas = (("hoja", "Hoja", 130), ("fila", "Fila", 50), ("producto", "Producto", 280),
                    ("marca", "Marca", 100), ("precio", "Precio actual", 100))
        self.tabla = ttk.Treeview(
            marco, columns=[c[0] for c in columnas], show="headings",
            height=min(max(len(coincidencias), 3), 10), selectmode="browse",
        )
        for clave, titulo, ancho in columnas:
            self.tabla.heading(clave, text=titulo)
            self.tabla.column(clave, width=ancho, anchor="e" if clave in ("fila", "precio") else "w")
        for c in coincidencias:
            iid = self.tabla.insert("", "end", values=(
                c.get("hoja"), c.get("fila"), c.get("producto") or "", c.get("marca") or "",
                c.get("precio_actual") if c.get("precio_actual") is not None else "",
            ))
            self._claves[iid] = f"{c.get('hoja')}:{c.get('fila')}"
        self.tabla.pack(fill="both", expand=True)
        self.tabla.bind("<Double-1>", lambda e: self._elegir())

        botones = tk.Frame(marco, bg=COLOR_FONDO)
        botones.pack(fill="x", pady=(14, 0))
        self.btn_cancelar = ttk.Button(botones, text="Cancelar", style="Normal.TButton",
                                       command=self._cancelar)
        self.btn_cancelar.pack(side="right")
        self.btn_elegir = ttk.Button(botones, text="Elegir esta fila", style="Acento.TButton",
                                     command=self._elegir)
        self.btn_elegir.pack(side="right", padx=(0, 10))
        self.bind("<Escape>", lambda e: self._cancelar())
        self.protocol("WM_DELETE_WINDOW", self._cancelar)

        self.update_idletasks()
        x = padre.winfo_rootx() + max(0, (padre.winfo_width() - self.winfo_reqwidth()) // 2)
        y = padre.winfo_rooty() + max(0, (padre.winfo_height() - self.winfo_reqheight()) // 3)
        self.geometry(f"+{x}+{y}")
        self.tabla.focus_set()

    def _elegir(self):
        seleccion = self.tabla.selection()
        if not seleccion:
            messagebox.showinfo("Elegí una fila", "Seleccioná la fila que querés actualizar.",
                                parent=self)
            return
        self.elegida = self._claves[seleccion[0]]
        self.destroy()

    def _cancelar(self):
        self.elegida = None
        self.destroy()

    @classmethod
    def preguntar(cls, padre, codigo, coincidencias):
        dialogo = cls(padre, codigo, coincidencias)
        try:
            dialogo.wait_visibility()
            dialogo.grab_set()
        except tk.TclError:
            pass
        dialogo.wait_window(dialogo)
        return dialogo.elegida


class InterfazGiroVivo:
    def __init__(self, root):
        self.root = root
        self.root.title("Lista de precios — Giro Vivo")
        self.root.geometry("900x640")
        self.root.minsize(820, 560)
        self.root.configure(bg=COLOR_FONDO)

        if ICONO_PATH.exists():
            try:
                self.root.iconbitmap(str(ICONO_PATH))
            except tk.TclError:
                pass

        self.config_interfaz = cargar_config()

        self._configurar_estilos()

        # Contenedor donde se intercambian las pantallas
        self.contenedor = tk.Frame(self.root, bg=COLOR_FONDO)
        self.contenedor.pack(fill="both", expand=True)

        self.pantalla_actual = None
        self.proceso_en_curso = False
        # Identificador de la última carga de marcas de "Actualizar fecha":
        # una carga cuyo id ya no coincide pertenece a una pantalla anterior.
        self.af_carga_id = 0

        # Estado de la sincronización con GitHub. La pantalla de inicio se
        # destruye en cada navegación, así que el texto de la línea de
        # estado se guarda acá y se redibuja al volver.
        self.sync_en_curso = False
        self.sync_desactivado = False
        self.estado_sync = ("Sincronizando con GitHub…", COLOR_TEXTO_SECUNDARIO)
        # Línea secundaria (hora de la consulta y verificación del Excel),
        # aparte para que ocupe poco lugar en el encabezado.
        self.estado_sync_detalle = ""
        self.lbl_estado_sync = None
        self.lbl_estado_sync_detalle = None
        self.btn_sync_ahora = None
        self.botones_tarjetas = []

        self.mostrar_inicio()
        self._sync_async(bajar_cambios, lambda resultado: None)

    # ------------------------------------------------------------------
    # Estilos ttk
    # ------------------------------------------------------------------
    def _configurar_estilos(self):
        estilo = ttk.Style()
        estilo.theme_use("clam")

        estilo.configure("TFrame", background=COLOR_FONDO)
        estilo.configure("Tarjeta.TFrame", background=COLOR_TARJETA)
        # Recuadros con título (p. ej. "Actualizar un solo producto"): sin esto
        # el tema "clam" los dibuja en gris claro sobre la pantalla oscura.
        estilo.configure(
            "Tarjeta.TLabelframe", background=COLOR_FONDO, bordercolor=COLOR_BORDE,
            lightcolor=COLOR_BORDE, darkcolor=COLOR_BORDE, relief="solid", borderwidth=1,
        )
        estilo.configure(
            "Tarjeta.TLabelframe.Label", background=COLOR_FONDO, foreground=COLOR_TEXTO,
            font=("Segoe UI", 10, "bold"),
        )

        # Tabla del panel de ítems marcados (Actualizar precios).
        estilo.configure(
            "Atipicos.Treeview", background="#0A0A0A", fieldbackground="#0A0A0A",
            foreground=COLOR_TEXTO, bordercolor=COLOR_BORDE, rowheight=24, font=FUENTE_BASE,
        )
        estilo.map(
            "Atipicos.Treeview",
            background=[("selected", COLOR_ACENTO)], foreground=[("selected", COLOR_ACENTO_TEXTO)],
        )
        estilo.configure(
            "Atipicos.Treeview.Heading", background=COLOR_TARJETA, foreground=COLOR_TEXTO,
            font=("Segoe UI", 10, "bold"), relief="flat", padding=(6, 4),
        )
        estilo.map("Atipicos.Treeview.Heading", background=[("active", COLOR_TARJETA_HOVER)])

        estilo.configure(
            "TLabel", background=COLOR_FONDO, foreground=COLOR_TEXTO, font=FUENTE_BASE
        )
        estilo.configure(
            "Titulo.TLabel", background=COLOR_FONDO, foreground=COLOR_TEXTO, font=FUENTE_TITULO
        )
        estilo.configure(
            "Subtitulo.TLabel",
            background=COLOR_FONDO,
            foreground=COLOR_TEXTO_SECUNDARIO,
            font=FUENTE_SUBTITULO,
        )
        estilo.configure(
            "Tarjeta.TLabel", background=COLOR_TARJETA, foreground=COLOR_TEXTO, font=FUENTE_BASE
        )
        estilo.configure(
            "TarjetaSecundario.TLabel",
            background=COLOR_TARJETA,
            foreground=COLOR_TEXTO_SECUNDARIO,
            font=FUENTE_BASE,
        )

        estilo.configure(
            "Acento.TButton",
            background=COLOR_ACENTO,
            foreground=COLOR_ACENTO_TEXTO,
            font=FUENTE_BOTON_GRANDE,
            borderwidth=0,
            focuscolor=COLOR_ACENTO,
            padding=10,
        )
        estilo.map("Acento.TButton", background=[("active", "#9EE626"), ("disabled", "#5A6B33")])

        estilo.configure(
            "Normal.TButton",
            background=COLOR_TARJETA,
            foreground=COLOR_TEXTO,
            font=FUENTE_BASE,
            borderwidth=1,
            padding=8,
        )
        estilo.map("Normal.TButton", background=[("active", COLOR_TARJETA_HOVER)])

        estilo.configure(
            "TCombobox",
            fieldbackground=COLOR_TARJETA,
            background=COLOR_TARJETA,
            foreground=COLOR_TEXTO,
            arrowcolor=COLOR_TEXTO,
        )
        # El tema "clam" ignora fieldbackground/foreground en estado "readonly"
        # y usa sus propios colores por default, casi invisibles sobre COLOR_FONDO.
        # Hay que fijarlos explícitamente para ese estado (cerrado y con el
        # desplegable abierto).
        estilo.map(
            "TCombobox",
            fieldbackground=[("readonly", COLOR_TARJETA)],
            foreground=[("readonly", COLOR_TEXTO)],
            selectbackground=[("readonly", COLOR_TARJETA)],
            selectforeground=[("readonly", COLOR_TEXTO)],
        )
        self.root.option_add("*TCombobox*Listbox.background", COLOR_TARJETA)
        self.root.option_add("*TCombobox*Listbox.foreground", COLOR_TEXTO)
        self.root.option_add("*TCombobox*Listbox.selectBackground", COLOR_ACENTO)
        self.root.option_add("*TCombobox*Listbox.selectForeground", COLOR_ACENTO_TEXTO)
        estilo.configure("TEntry", fieldbackground=COLOR_TARJETA, foreground=COLOR_TEXTO)
        estilo.configure(
            "TRadiobutton", background=COLOR_FONDO, foreground=COLOR_TEXTO, font=FUENTE_BASE
        )
        estilo.map("TRadiobutton", background=[("active", COLOR_FONDO)])
        estilo.configure(
            "TCheckbutton", background=COLOR_FONDO, foreground=COLOR_TEXTO, font=FUENTE_BASE
        )
        estilo.map("TCheckbutton", background=[("active", COLOR_FONDO)])

    # ------------------------------------------------------------------
    # Navegación entre pantallas
    # ------------------------------------------------------------------
    def _cambiar_pantalla(self, constructor):
        if self.pantalla_actual is not None:
            self.pantalla_actual.destroy()
        self.pantalla_actual = constructor(self.contenedor)
        self.pantalla_actual.pack(fill="both", expand=True)

    def mostrar_inicio(self):
        self._cambiar_pantalla(self._construir_pantalla_inicio)

    # ------------------------------------------------------------------
    # Pantalla: inicio
    # ------------------------------------------------------------------
    def _construir_pantalla_inicio(self, padre):
        marco = ttk.Frame(padre, padding=24)

        ttk.Label(marco, text="Lista de precios Giro Vivo", style="Titulo.TLabel").pack(
            anchor="w"
        )
        ttk.Label(marco, text="Elegí qué querés hacer", style="Subtitulo.TLabel").pack(
            anchor="w", pady=(2, 6)
        )

        # Encabezado fijo: estado de sincronización (con el botón a la derecha)
        # y enlaces. Siempre visible; solo el área de tarjetas se desplaza.
        texto_sync, color_sync = self.estado_sync
        fila_estado = ttk.Frame(marco)
        fila_estado.pack(fill="x", pady=(0, 8))
        self.btn_sync_ahora = ttk.Button(
            fila_estado, text="Sincronizar ahora", style="Normal.TButton",
            command=self._sync_manual,
        )
        self.btn_sync_ahora.pack(side="right", padx=(12, 0))
        columna_estado = tk.Frame(fila_estado, bg=COLOR_FONDO)
        columna_estado.pack(side="left", fill="x", expand=True)
        self.lbl_estado_sync = tk.Label(
            columna_estado, text=texto_sync, bg=COLOR_FONDO, fg=color_sync,
            font=FUENTE_SUBTITULO, anchor="w", justify="left", wraplength=620,
        )
        self.lbl_estado_sync.pack(fill="x")
        self.lbl_estado_sync_detalle = tk.Label(
            columna_estado, text=self.estado_sync_detalle, bg=COLOR_FONDO,
            fg=COLOR_TEXTO_SECUNDARIO, font=("Segoe UI", 9), anchor="w", justify="left",
            wraplength=620,
        )
        self.lbl_estado_sync_detalle.pack(fill="x")
        # El ajuste de línea sigue al ancho real de la ventana (con 620 fijo,
        # las líneas largas se partían de más y el encabezado crecía).
        for etiqueta in (self.lbl_estado_sync, self.lbl_estado_sync_detalle):
            etiqueta.bind(
                "<Configure>",
                lambda e, w=etiqueta: w.configure(wraplength=max(200, e.width - 8)),
            )

        fila_enlaces = ttk.Frame(marco)
        fila_enlaces.pack(fill="x", pady=(0, 14))
        self._enlace(
            fila_enlaces, "Ver proyecto en Claude", self._abrir_proyecto_claude
        ).pack(side="left")
        self._enlace(
            fila_enlaces, "Abrir carpeta de proveedores", self._abrir_carpeta_proveedores
        ).pack(side="left", padx=(24, 0))
        self._enlace(
            fila_enlaces, "Abrir Excel (Hoja1)", self._abrir_excel_hoja1
        ).pack(side="left", padx=(24, 0))

        self.botones_tarjetas = []
        fila_tarjetas = self._crear_zona_desplazable(marco)
        fila_tarjetas.columnconfigure(0, weight=1)
        fila_tarjetas.columnconfigure(1, weight=1)

        self._tarjeta_opcion(
            fila_tarjetas,
            fila=0,
            columna=0,
            titulo="Actualizar precios",
            descripcion="Pegás la lista de un proveedor y se actualizan los precios en el Excel.",
            accion=self.mostrar_actualizar_precios,
        )
        self._tarjeta_opcion(
            fila_tarjetas,
            fila=0,
            columna=1,
            titulo="Asignar dólar",
            descripcion="Cambia solo el dólar de referencia (y la fecha). No recalcula precios.",
            accion=self.mostrar_asignar_dolar,
        )
        self._tarjeta_opcion(
            fila_tarjetas,
            fila=1,
            columna=0,
            titulo="Actualizar fecha",
            descripcion="Deja constancia de revisión: actualiza solo la fecha de una o varias marcas, sin tocar precios.",
            accion=self.mostrar_actualizar_fecha,
        )
        self._tarjeta_opcion(
            fila_tarjetas,
            fila=1,
            columna=1,
            titulo="Exportar datos",
            descripcion="Genera el archivo .xls con código y precio de cada producto, listo para subir al sistema.",
            accion=self.mostrar_exportar_datos,
        )
        self._tarjeta_opcion(
            fila_tarjetas,
            fila=2,
            columna=0,
            titulo="Actualizar precio por dólar",
            descripcion="Recalcula el precio con IVA según el nuevo dólar y actualiza el dólar de referencia.",
            accion=self.mostrar_actualizar_precio_dolar,
        )

        self._refrescar_controles_inicio()
        return marco

    def _crear_zona_desplazable(self, marco):
        """Área vertical desplazable dentro de `marco`; devuelve el frame
        interior donde van las tarjetas. La barra y la rueda del mouse solo
        actúan si el contenido no entra en la ventana."""
        zona = tk.Frame(marco, bg=COLOR_FONDO)
        zona.pack(fill="both", expand=True)
        zona.rowconfigure(0, weight=1)
        zona.columnconfigure(0, weight=1)
        canvas = tk.Canvas(zona, bg=COLOR_FONDO, highlightthickness=0, yscrollincrement=20)
        barra = ttk.Scrollbar(zona, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=barra.set)
        canvas.grid(row=0, column=0, sticky="nsew")
        barra.grid(row=0, column=1, sticky="ns")

        interior = ttk.Frame(canvas)
        ventana = canvas.create_window((0, 0), window=interior, anchor="nw")

        def ajustar(_evento=None):
            canvas.configure(scrollregion=canvas.bbox("all"))
            if interior.winfo_reqheight() > canvas.winfo_height():
                barra.grid()
            else:
                barra.grid_remove()
                canvas.yview_moveto(0)

        def ajustar_ancho(evento):
            canvas.itemconfigure(ventana, width=evento.width)
            ajustar()

        def rueda(evento):
            if self._existe(canvas) and interior.winfo_reqheight() > canvas.winfo_height():
                canvas.yview_scroll(int(-evento.delta / 120) * 2, "units")

        interior.bind("<Configure>", ajustar)
        canvas.bind("<Configure>", ajustar_ancho)
        canvas.bind_all("<MouseWheel>", rueda)
        marco.bind("<Destroy>", lambda e: self.root.unbind_all("<MouseWheel>") if e.widget is marco else None)
        return interior

    def _enlace(self, padre, texto, accion):
        etiqueta = tk.Label(
            padre, text=texto, bg=COLOR_FONDO, fg=COLOR_ACENTO, font=("Segoe UI", 9, "underline"),
            cursor="hand2",
        )
        etiqueta.bind("<Button-1>", lambda e: accion())
        return etiqueta

    def _abrir_proyecto_claude(self):
        webbrowser.open(URL_PROYECTO_CLAUDE)

    def _recordar_carpeta_proveedores(self, ruta):
        """Guarda la carpeta en la config de esta PC (config_local.json)."""
        datos = cargar_config_local()
        datos["carpeta_proveedores"] = str(ruta)
        if not guardar_config_local(datos):
            messagebox.showwarning(
                "No se pudo recordar la carpeta",
                "Abro la carpeta igual, pero no pude guardar la elección en esta PC. "
                "La próxima vez te la voy a volver a pedir.",
            )

    def _obtener_carpeta_proveedores(self):
        """Devuelve la carpeta de proveedores de ESTA PC, o None si el usuario
        no la eligió. Orden: ruta guardada -> autodetección -> selector."""
        ruta, estado = resolver_carpeta_proveedores_guardada(cargar_config_local())
        if estado == "ok":
            return ruta

        if estado == "inexistente":
            messagebox.showwarning(
                "No encuentro la carpeta de proveedores",
                f"La carpeta que tenía guardada ya no está en esta PC:\n{ruta}\n\n"
                "Revisá que Google Drive esté abierto. Si la moviste o le cambiaste el "
                "nombre, indicame dónde quedó.",
            )

        candidatos = candidatos_carpeta_proveedores()
        if len(candidatos) == 1:
            self._recordar_carpeta_proveedores(candidatos[0])
            return str(candidatos[0])
        for candidata in candidatos:
            if messagebox.askyesno(
                "Carpeta de proveedores",
                f"Encontré esta carpeta en la PC:\n{candidata}\n\n¿Es la de proveedores?",
            ):
                self._recordar_carpeta_proveedores(candidata)
                return str(candidata)

        if estado != "inexistente":
            messagebox.showinfo(
                "Carpeta de proveedores",
                "Todavía no sé dónde está la carpeta de proveedores en esta PC "
                f"(\"{NOMBRE_CARPETA_PROVEEDORES}\", dentro de Google Drive).\n\n"
                "Elegila ahora. Es solo esta vez: el programa se acuerda.",
            )
        inicial = candidatos[0].parent if candidatos else Path.home()
        elegida = filedialog.askdirectory(
            parent=self.root,
            title="Elegí la carpeta de proveedores",
            initialdir=str(inicial),
            mustexist=True,
        )
        if not elegida:  # canceló: no se guarda nada y no es un error
            return None
        elegida = os.path.normpath(elegida)
        if not os.path.isdir(elegida):
            messagebox.showerror("Carpeta no válida", f"No pude acceder a:\n{elegida}")
            return None
        self._recordar_carpeta_proveedores(elegida)
        return elegida

    def _abrir_carpeta_proveedores(self):
        ruta = self._obtener_carpeta_proveedores()
        if not ruta:
            return
        try:
            os.startfile(ruta)  # noqa: S606 — abre el Explorador de Windows
        except Exception as e:
            messagebox.showerror(
                "No se pudo abrir la carpeta",
                f"No se pudo abrir:\n{ruta}\n\nDetalle: {e}",
            )

    def _abrir_excel_hoja1(self):
        """Abre el libro de precios activando puntualmente 'Hoja1', usando
        automatización COM de Excel (pywin32). Import diferido: si pywin32
        no está instalado, no rompe la app entera, solo este enlace."""
        if not ARCHIVO_EXCEL_PRINCIPAL.exists():
            messagebox.showerror(
                "No se encontró el archivo",
                "No encuentro la lista de precios en la carpeta del programa:\n"
                f"{ARCHIVO_EXCEL_PRINCIPAL.relative_to(RAIZ_PROYECTO)}\n\n"
                "Revisá que el archivo no se haya movido ni renombrado.",
            )
            return

        try:
            import win32com.client
            import pywintypes
        except ImportError:
            if messagebox.askyesno(
                "Falta un componente opcional",
                "Para abrir el Excel directamente en la pestaña 'Hoja1' hace falta instalar "
                "la librería 'pywin32' (podés hacerlo con: pip install pywin32).\n\n"
                "¿Querés que abra el archivo igual, sin garantizar que quede en esa pestaña?",
            ):
                try:
                    os.startfile(ARCHIVO_EXCEL_PRINCIPAL)  # noqa: S606
                except Exception as e:
                    messagebox.showerror("No se pudo abrir el archivo", str(e))
            return

        ruta_absoluta = os.path.abspath(ARCHIVO_EXCEL_PRINCIPAL)
        try:
            try:
                excel_app = win32com.client.GetObject(Class="Excel.Application")
            except pywintypes.com_error:
                excel_app = win32com.client.Dispatch("Excel.Application")

            libro = None
            for wb in excel_app.Workbooks:
                try:
                    if os.path.normcase(wb.FullName) == os.path.normcase(ruta_absoluta):
                        libro = wb
                        break
                except Exception:
                    continue
            if libro is None:
                libro = excel_app.Workbooks.Open(ruta_absoluta)

            excel_app.Visible = True

            try:
                libro.Sheets(NOMBRE_HOJA_ENTRADA).Activate()
            except pywintypes.com_error:
                messagebox.showwarning(
                    "No se encontró la pestaña",
                    f"El libro se abrió, pero no se encontró la pestaña '{NOMBRE_HOJA_ENTRADA}' "
                    "(puede haber sido borrada o renombrada).",
                )

            try:
                excel_app.Activate()
            except Exception:
                pass
        except Exception as e:
            messagebox.showerror("No se pudo abrir el Excel", str(e))

    def _tarjeta_opcion(self, padre, columna, titulo, descripcion, accion, fila=0):
        tarjeta = tk.Frame(padre, bg=COLOR_TARJETA, padx=18, pady=18)
        padx = (0, 8) if columna == 0 else (8, 0)
        pady = (0, 8) if fila == 0 else (8, 0)
        tarjeta.grid(row=fila, column=columna, sticky="nsew", padx=padx, pady=pady)

        tk.Label(
            tarjeta, text=titulo, bg=COLOR_TARJETA, fg=COLOR_TEXTO,
            font=("Segoe UI", 13, "bold"),
        ).pack(anchor="w")
        tk.Label(
            tarjeta, text=descripcion, bg=COLOR_TARJETA, fg=COLOR_TEXTO_SECUNDARIO,
            font=FUENTE_BASE, wraplength=320, justify="left",
        ).pack(anchor="w", pady=(6, 14))

        boton = ttk.Button(tarjeta, text="Elegir", style="Acento.TButton", command=accion)
        boton.pack(anchor="w")
        self.botones_tarjetas.append(boton)

    # ------------------------------------------------------------------
    # Pantalla: actualizar precios
    # ------------------------------------------------------------------
    def mostrar_actualizar_precios(self):
        self._cambiar_pantalla(self._construir_pantalla_actualizar_precios)

    def _construir_pantalla_actualizar_precios(self, padre):
        marco = ttk.Frame(padre, padding=20)

        self._encabezado_pantalla(marco, "Actualizar precios")

        # Controles y resultados (dry-run) a la izquierda; panel de ítems
        # marcados a la derecha, a toda la altura. El borde entre ambos se
        # arrastra con el mouse.
        self._ampliar_ventana(1180, 680)
        divisor = ttk.PanedWindow(marco, orient="horizontal")
        divisor.pack(fill="both", expand=True)
        lado_izquierdo = ttk.Frame(divisor)
        lado_derecho = ttk.Frame(divisor)
        divisor.add(lado_izquierdo, weight=1)
        divisor.add(lado_derecho, weight=1)

        fila_proveedor = ttk.Frame(lado_izquierdo)
        fila_proveedor.pack(fill="x", pady=(4, 12))
        ttk.Label(fila_proveedor, text="Proveedor:").pack(side="left", padx=(0, 8))

        proveedores = listar_proveedores()
        proveedor_guardado = self.config_interfaz.get("proveedor")
        if proveedor_guardado not in proveedores:
            proveedor_guardado = proveedores[0] if proveedores else ""
        self.var_proveedor = tk.StringVar(value=proveedor_guardado)
        combo = ttk.Combobox(
            fila_proveedor, textvariable=self.var_proveedor, values=proveedores,
            state="readonly", width=30,
        )
        combo.pack(side="left")
        if not proveedores:
            ttk.Label(
                lado_izquierdo,
                text="No se encontró ningún proveedor con NOTAS.md en la carpeta 'proveedores/'.",
                foreground=COLOR_ERROR,
            ).pack(anchor="w", pady=(0, 8))

        # Dólar opcional. No se guarda en la configuración: cambia seguido y
        # arrancar vacío evita asignar por error un valor viejo.
        fila_dolar = ttk.Frame(lado_izquierdo)
        fila_dolar.pack(fill="x", pady=(0, 4))
        ttk.Label(fila_dolar, text="Valor dólar (opcional):").pack(side="left", padx=(0, 8))
        self.var_dolar_ap = tk.StringVar()
        ttk.Entry(fila_dolar, textvariable=self.var_dolar_ap, width=14).pack(side="left")
        ttk.Label(
            lado_izquierdo,
            text=("Si lo completás (ej. 1515 o 1515,50), se asigna a DolarReferencia "
                  "de los productos actualizados. Dejalo vacío para no tocar el dólar."),
            style="Subtitulo.TLabel", wraplength=440, justify="left",
        ).pack(anchor="w", pady=(0, 12))

        # Firma (proveedor + dólar) del último dry-run que terminó bien.
        # "Confirmar y aplicar" solo se habilita si la firma actual coincide.
        self.ap_dryrun_firma = None
        self.var_proveedor.trace_add("write", self._ap_al_cambiar_parametro)
        self.var_dolar_ap.trace_add("write", self._ap_al_cambiar_parametro)

        fila_botones = ttk.Frame(lado_izquierdo)
        fila_botones.pack(fill="x", pady=(0, 10))
        self.btn_ap_preview = ttk.Button(
            fila_botones, text="Vista previa (dry-run)", style="Normal.TButton",
            command=self._ap_correr_preview,
        )
        self.btn_ap_preview.pack(side="left", padx=(0, 8))
        self.btn_ap_confirmar = ttk.Button(
            fila_botones, text="Confirmar y aplicar", style="Acento.TButton",
            command=lambda: self._ap_correr_confirmar("unico"), state="disabled",
        )
        self.btn_ap_confirmar.pack(side="left")

        # Con ítems marcados en la vista previa, el botón único se reemplaza
        # por estos dos (ver _ap_actualizar_botones). La fila queda siempre en
        # su lugar; solo se muestran u ocultan los botones de adentro.
        self.fila_ap_aplicar = ttk.Frame(lado_izquierdo)
        self.fila_ap_aplicar.pack(fill="x")
        self.btn_ap_todo = ttk.Button(
            self.fila_ap_aplicar, text="Aplicar todo", style="Acento.TButton",
            command=lambda: self._ap_correr_confirmar("todo"), state="disabled",
        )
        self.btn_ap_sin_atipicos = ttk.Button(
            self.fila_ap_aplicar, text="Aplicar solo sin atípicos", style="Normal.TButton",
            command=lambda: self._ap_correr_confirmar("sin_atipicos"), state="disabled",
        )
        # Datos de la última vista previa válida: lista de marcados del panel
        # y cantidad de productos. None = no hay vista previa válida.
        self.ap_preview = None

        self._construir_recuadro_individual(lado_izquierdo)

        self.texto_ap = self._crear_area_salida(lado_izquierdo)
        self.tabla_ap = self._crear_panel_items_marcados(lado_derecho)
        marco.after(60, lambda: self._ubicar_divisor(divisor))

        return marco

    def _ampliar_ventana(self, ancho_min, alto_min):
        """Agranda la ventana (sin achicarla nunca) para que entren los dos
        lados de la pantalla, sin pasarse del tamaño del monitor."""
        self.root.update_idletasks()
        ancho = max(self.root.winfo_width(), ancho_min)
        alto = max(self.root.winfo_height(), alto_min)
        ancho = min(ancho, self.root.winfo_screenwidth() - 40)
        alto = min(alto, self.root.winfo_screenheight() - 80)
        if ancho != self.root.winfo_width() or alto != self.root.winfo_height():
            self.root.geometry(f"{ancho}x{alto}")

    def _ubicar_divisor(self, divisor, proporcion=0.42):
        """Posición inicial del borde arrastrable (42 % para controles y
        resultados, el resto para la tabla de ítems marcados)."""
        if not self._existe(divisor):
            return
        divisor.update_idletasks()
        ancho = divisor.winfo_width()
        if ancho > 1:
            divisor.sashpos(0, int(ancho * proporcion))

    def _ap_al_cambiar_parametro(self, *_):
        """Cualquier cambio de proveedor o dólar invalida el dry-run previo
        (y con él los números de los botones de aplicación)."""
        self.ap_dryrun_firma = None
        self.ap_preview = None
        if not (self.proceso_en_curso or self.sync_en_curso):
            self._ap_actualizar_botones()

    def _ap_restaurar_botones(self):
        self.btn_ap_preview.configure(state="normal")
        self._ap_actualizar_botones()

    def _ap_preview_vigente(self):
        return self.ap_dryrun_firma is not None and self.ap_dryrun_firma == self._ap_firma_actual()

    def _ap_actualizar_botones(self, habilitar=True):
        """Sin ítems marcados (o sin vista previa válida): botón único
        'Confirmar y aplicar', como siempre. Con N marcados y M normales:
        'Aplicar todo (incluye N atípicos)' y 'Aplicar solo sin atípicos (M)'.
        Solo se habilitan con una vista previa válida para el proveedor y
        dólar actuales."""
        if not self._existe(self.btn_ap_confirmar):
            return
        listo = habilitar and self._ap_preview_vigente()
        previa = self.ap_preview if listo else None
        if previa and previa["marcados"]:
            n = len(previa["marcados"])
            m = previa["productos"] - n
            self.btn_ap_confirmar.pack_forget()
            self.btn_ap_todo.configure(
                text=f"Aplicar todo (incluye {n} atípico{'s' if n != 1 else ''})", state="normal",
            )
            self.btn_ap_sin_atipicos.configure(
                text=f"Aplicar solo sin atípicos ({m})", state="normal" if m > 0 else "disabled",
            )
            self.btn_ap_todo.pack(side="left", padx=(0, 8), pady=(0, 10))
            self.btn_ap_sin_atipicos.pack(side="left", pady=(0, 10))
        else:
            self.btn_ap_todo.pack_forget()
            self.btn_ap_sin_atipicos.pack_forget()
            self.btn_ap_confirmar.pack(side="left")
            self.btn_ap_confirmar.configure(state="normal" if listo else "disabled")
        self._ind_actualizar_botones()

    def _ap_firma_actual(self):
        return (self.var_proveedor.get().strip(), self.var_dolar_ap.get().strip())

    def _ap_dolar_validado(self, variable=None):
        """Devuelve (ok, dolar). dolar es None si el campo está vacío, o el
        valor normalizado con punto decimal. Si es inválido muestra el error.
        Sin argumento lee el dólar de la actualización masiva; el recuadro de
        un solo producto pasa el suyo."""
        texto = (variable or self.var_dolar_ap).get().strip()
        if not texto:
            return True, None
        try:
            return True, str(parse_dolar(texto))
        except ValueError as e:
            mensaje = str(e)
            messagebox.showerror("Valor de dólar inválido", mensaje[:1].upper() + mensaje[1:])
            return False, None

    def _ap_armar_comando(self, proveedor, dolar, execute):
        cmd = [PYTHON, str(SCRIPT_DIR / "actualizar_precios.py"), proveedor]
        if dolar is not None:
            cmd += ["--dolar", dolar]
        if execute:
            cmd += ["--execute"]
        return cmd

    def _ap_botones(self):
        # Incluye los del recuadro de un solo producto: mientras corre algo,
        # todo queda bloqueado.
        return [self.btn_ap_preview, self.btn_ap_confirmar, self.btn_ap_todo,
                self.btn_ap_sin_atipicos, self.btn_ind_preview, self.btn_ind_confirmar]

    def _ap_correr_preview(self):
        proveedor = self.var_proveedor.get().strip()
        if not proveedor:
            messagebox.showerror("Falta el proveedor", "Elegí un proveedor antes de continuar.")
            return
        ok, dolar = self._ap_dolar_validado()
        if not ok:
            return
        self.config_interfaz["proveedor"] = proveedor
        guardar_config(self.config_interfaz)
        firma = self._ap_firma_actual()
        self.ap_dryrun_firma = None
        self.ap_preview = None
        self._ap_actualizar_botones()
        cmd = self._ap_armar_comando(proveedor, dolar, execute=False)
        botones = self._ap_botones()

        def lanzar():
            self.tabla_ap["proveedor_corrida"] = proveedor
            self._ejecutar_comando_async(
                cmd, self.texto_ap, botones, tabla=self.tabla_ap, limpiar_salida=False,
                on_finish=lambda codigo: self._ap_al_terminar_preview(codigo, firma),
            )

        self._bajar_antes_de_preview(self.texto_ap, botones, lanzar)

    def _ap_al_terminar_preview(self, codigo, firma):
        # _finalizar_proceso() rehabilita los botones a ciegas; si el dry-run
        # falló o se cambió el proveedor/dólar mientras corría, no vale.
        # La lista de marcados que se guarda es la misma que quedó en el panel.
        panel = self.tabla_ap
        resumen = panel.get("resumen") or {}
        valido = (
            codigo == 0 and firma == self._ap_firma_actual() and panel.get("recibido")
            and isinstance(resumen.get("productos"), int)
        )
        if valido:
            marcados = [
                {"hoja": it.get("hoja"), "fila": it.get("fila"), "codigo": it.get("codigo")}
                for it in panel["items"]
            ]
            # Sin hoja + fila + código completos no se puede omitir con
            # seguridad: la vista previa no sirve para aplicar.
            if any(m["hoja"] is None or m["fila"] is None or m["codigo"] is None for m in marcados):
                valido = False
        self.ap_dryrun_firma = firma if valido else None
        self.ap_preview = {
            "marcados": marcados, "productos": resumen["productos"],
        } if valido else None
        self._ap_actualizar_botones()

    def _ap_correr_confirmar(self, modo):
        """modo: 'unico' (sin marcados, como siempre), 'todo' (incluye los
        atípicos) o 'sin_atipicos' (omite los ítems marcados del panel)."""
        proveedor = self.var_proveedor.get().strip()
        if not proveedor:
            return
        if not self._ap_preview_vigente() or self.ap_preview is None:
            messagebox.showerror(
                "Falta la vista previa",
                "Corré primero la vista previa con este mismo proveedor y valor de dólar.",
            )
            self._ap_actualizar_botones()
            return
        ok, dolar = self._ap_dolar_validado()
        if not ok:
            return
        firma = self._ap_firma_actual()
        previa = self.ap_preview
        botones = self._ap_botones()
        n = len(previa["marcados"])
        total = previa["productos"]
        if modo == "sin_atipicos" and total - n <= 0:
            return

        def invalidar():
            self.ap_dryrun_firma = None
            self.ap_preview = None

        def aplicar():
            # Si se tocó el proveedor o el dólar mientras se sincronizaba,
            # la vista previa ya no corresponde.
            if self._ap_firma_actual() != firma or self.ap_preview is not previa:
                invalidar()
                self._ap_restaurar_botones()
                return
            texto_dolar = f" y asignar dólar {dolar} a DolarReferencia" if dolar is not None else ""
            if modo == "unico":
                pregunta = (
                    f"Esto va a modificar el archivo real para el proveedor '{proveedor}'"
                    f"{texto_dolar} (con backup previo). ¿Confirmás?"
                )
            elif modo == "todo":
                texto_dolar_t = (f"\nEl dólar {dolar} se asigna a DolarReferencia de esos "
                                 f"{total} productos." if dolar is not None else "")
                pregunta = (
                    f"Proveedor '{proveedor}'.\n\n"
                    f"Se van a actualizar {total} productos, incluidos los {n} atípicos."
                    f"{texto_dolar_t}\n\n"
                    "Antes de modificar el archivo real se crea un backup.\n\n¿Confirmás?"
                )
            else:
                texto_dolar_m = (f"\nEl dólar {dolar} se asigna solo a esos {total - n} productos."
                                 if dolar is not None else "")
                pregunta = (
                    f"Proveedor '{proveedor}'.\n\n"
                    f"Se van a actualizar {total - n} productos.\n"
                    f"Se omiten {n} atípicos: no reciben ningún cambio (ni precio, ni fecha, "
                    f"ni dólar).{texto_dolar_m}\n\n"
                    "Antes de modificar el archivo real se crea un backup.\n\n¿Confirmás?"
                )
            if not messagebox.askyesno("Confirmar cambios reales", pregunta):
                self._ap_restaurar_botones()
                return

            ruta_omitir = None
            if modo == "sin_atipicos":
                try:
                    ruta_omitir = self._ap_guardar_lista_omitir(previa["marcados"])
                except OSError as e:
                    messagebox.showerror("No se pudo preparar la lista de atípicos", str(e))
                    self._ap_restaurar_botones()
                    return

            self.config_interfaz["proveedor"] = proveedor
            guardar_config(self.config_interfaz)
            cmd = self._ap_armar_comando(proveedor, dolar, execute=True)
            if ruta_omitir is not None:
                cmd += ["--omitir-atipicos", str(ruta_omitir)]
            detalle = f"proveedor {proveedor}" + (f", dólar {dolar}" if dolar is not None else "")
            if modo == "sin_atipicos":
                detalle += f", sin atípicos ({n} omitidos)"
            self.tabla_ap["proveedor_corrida"] = proveedor

            def al_terminar(codigo):
                if ruta_omitir is not None:
                    try:
                        ruta_omitir.unlink()
                    except OSError:
                        pass
                texto_listo = "Cambios aplicados correctamente."
                if modo == "sin_atipicos" and codigo == 0:
                    resumen = self.tabla_ap.get("resumen") or {}
                    omitidos = resumen.get("omitidos", n)
                    actualizados = resumen.get("actualizados", total - n)
                    texto_listo += (
                        f"\n\nSe actualizaron {actualizados} productos. "
                        f"Quedaron {omitidos} atípicos sin actualizar; siguen en el panel "
                        "para revisarlos o exportarlos."
                    )
                    if self._existe(self.tabla_ap["estado"]):
                        self.tabla_ap["estado"].configure(
                            text=f"{omitidos} atípicos omitidos: quedaron sin actualizar."
                        )
                self._al_terminar_ejecucion(
                    codigo, self.texto_ap, botones, self._ap_restaurar_botones,
                    "actualizar precios", detalle, texto_listo=texto_listo,
                )

            # conservar_tabla: la lista de la vista previa sigue visible
            # mientras se aplica, y se reemplaza por la de la corrida real
            # (que incluye también los omitidos).
            self._ejecutar_comando_async(
                cmd, self.texto_ap, botones, tabla=self.tabla_ap, limpiar_salida=False,
                conservar_tabla=True, on_finish=al_terminar,
            )

        self._bajar_antes_de_confirmar(
            self.texto_ap, botones, self._ap_restaurar_botones, invalidar, aplicar
        )

    @staticmethod
    def _ap_guardar_lista_omitir(marcados):
        """Escribe la lista de marcados (hoja, fila, código) en un JSON
        temporal para --omitir-atipicos. Se borra al terminar la corrida."""
        import tempfile
        descriptor, ruta = tempfile.mkstemp(prefix="omitir_atipicos_", suffix=".json")
        with os.fdopen(descriptor, "w", encoding="utf-8") as f:
            json.dump(marcados, f, ensure_ascii=False)
        return Path(ruta)

    # ------------------------------------------------------------------
    # Recuadro "Actualizar un solo producto" (dentro de Actualizar precios)
    # ------------------------------------------------------------------
    def _construir_recuadro_individual(self, padre):
        """Recuadro propio, con variables propias SIN los traces de la
        actualización masiva: usarlo no invalida su vista previa. Solo lee
        el proveedor elegido arriba (var_proveedor)."""
        recuadro = ttk.LabelFrame(
            padre, text="Actualizar un solo producto", style="Tarjeta.TLabelframe",
            padding=(12, 8),
        )
        recuadro.pack(fill="x", pady=(2, 8))

        self.var_ind_codigo = tk.StringVar()
        self.var_ind_precio = tk.StringVar()
        self.var_ind_dolar = tk.StringVar()
        campos = ttk.Frame(recuadro)
        campos.pack(fill="x")
        for columna, (texto, variable, ancho) in enumerate((
            ("Código de factura:", self.var_ind_codigo, 18),
            ("Precio de lista:", self.var_ind_precio, 14),
            ("Dólar (opcional):", self.var_ind_dolar, 14),
        )):
            ttk.Label(campos, text=texto, style="Subtitulo.TLabel").grid(
                row=0, column=columna, sticky="w", padx=(0, 12), pady=(0, 2)
            )
            entrada = ttk.Entry(campos, textvariable=variable, width=ancho)
            entrada.grid(row=1, column=columna, sticky="w", padx=(0, 12))
            entrada.bind("<Return>", lambda _e: self._ind_enter())

        fila = ttk.Frame(recuadro)
        fila.pack(fill="x", pady=(12, 0))
        self.btn_ind_preview = ttk.Button(
            fila, text="Vista previa", style="Normal.TButton",
            command=self._ind_correr_preview,
        )
        self.btn_ind_preview.pack(side="left", padx=(0, 8))
        self.btn_ind_confirmar = ttk.Button(
            fila, text="Confirmar y aplicar", style="Acento.TButton",
            command=self._ind_correr_confirmar, state="disabled",
        )
        self.btn_ind_confirmar.pack(side="left")
        # Resumen de la última vista previa válida (vacío si no la hay).
        self.lbl_ind_resumen = ttk.Label(recuadro, text="", style="Subtitulo.TLabel")
        self.lbl_ind_resumen.pack(anchor="w", pady=(8, 0))
        ayuda = ttk.Label(
            recuadro,
            text=("Se busca por código de factura y usa la fórmula del proveedor elegido. "
                  "Cargá el precio de lista como lo pegarías en Hoja1."),
            style="Subtitulo.TLabel", wraplength=400, justify="left",
        )
        ayuda.pack(anchor="w", fill="x", pady=(6, 0))
        recuadro.bind(
            "<Configure>", lambda e: ayuda.configure(wraplength=max(200, e.width - 30))
        )

        # Datos de la última vista previa individual válida y fila elegida
        # (cuando el código está en varias). None = no hay vista previa válida.
        self.ind_preview = None
        self.ind_elegir = None
        self.ind_json = None
        self.var_proveedor.trace_add("write", self._ind_al_cambiar_parametro)
        self.var_ind_precio.trace_add("write", self._ind_al_cambiar_parametro)
        self.var_ind_dolar.trace_add("write", self._ind_al_cambiar_parametro)
        self.var_ind_codigo.trace_add("write", self._ind_al_cambiar_codigo)

    def _ind_enter(self):
        """Enter en un campo = Vista previa (si no hay nada corriendo)."""
        if self.proceso_en_curso or self.sync_en_curso:
            return
        self._ind_correr_preview()

    def _ind_mostrar_resumen(self, datos=None):
        """Línea de resumen bajo los botones; sin datos, la vacía."""
        if not self._existe(getattr(self, "lbl_ind_resumen", None)):
            return
        if not datos:
            self.lbl_ind_resumen.configure(text="", foreground=COLOR_TEXTO_SECUNDARIO)
            return
        pct = datos.get("variacion_pct")
        texto_pct = f" ({pct:+.1f} %)" if isinstance(pct, (int, float)) else ""
        aviso = "  ·  variación atípica: revisala" if datos.get("atipico") else ""
        self.lbl_ind_resumen.configure(
            text=f"{datos.get('precio_anterior')} → {datos.get('precio_nuevo')}{texto_pct}{aviso}",
            foreground=COLOR_ALERTA if datos.get("atipico") else COLOR_TEXTO,
        )

    def _ind_al_cambiar_parametro(self, *_):
        self.ind_preview = None
        self._ind_mostrar_resumen()
        if not (self.proceso_en_curso or self.sync_en_curso):
            self._ind_actualizar_botones()

    def _ind_al_cambiar_codigo(self, *_):
        self.ind_elegir = None  # otra búsqueda: la fila elegida ya no vale
        self._ind_al_cambiar_parametro()

    def _ind_firma_actual(self):
        return (self.var_proveedor.get().strip(), self.var_ind_codigo.get().strip(),
                self.var_ind_precio.get().strip(), self.var_ind_dolar.get().strip(),
                self.ind_elegir)

    def _ind_vigente(self):
        return (self.ind_preview is not None
                and self.ind_preview["firma"] == self._ind_firma_actual())

    def _ind_actualizar_botones(self):
        """'Confirmar y aplicar' solo con una vista previa individual válida
        para los datos actuales. Se llama también desde la masiva, que
        rehabilita todos los botones a ciegas al terminar."""
        if not self._existe(getattr(self, "btn_ind_confirmar", None)):
            return
        self.btn_ind_preview.configure(state="normal")
        self.btn_ind_confirmar.configure(state="normal" if self._ind_vigente() else "disabled")

    def _ind_armar_comando(self, proveedor, codigo, precio, dolar, elegir, execute,
                           confirmar_marca=False):
        # Forma --opcion=valor: un precio o código que empiece con "-" no se
        # confunde con otra opción.
        cmd = [PYTHON, str(SCRIPT_DIR / "actualizar_precio_individual.py"), proveedor,
               f"--codigo={codigo}", f"--precio={precio}"]
        if dolar is not None:
            cmd.append(f"--dolar={dolar}")
        if elegir:
            cmd.append(f"--elegir={elegir}")
        if confirmar_marca:
            cmd.append("--confirmar-marca")
        if execute:
            cmd.append("--execute")
        return cmd

    def _ind_correr_preview(self):
        proveedor = self.var_proveedor.get().strip()
        codigo = self.var_ind_codigo.get().strip()
        precio = self.var_ind_precio.get().strip()
        if not proveedor:
            messagebox.showerror("Falta el proveedor", "Elegí un proveedor antes de continuar.")
            return
        if not codigo:
            messagebox.showerror("Falta el código", "Ingresá el código de factura del producto.")
            return
        if not precio:
            messagebox.showerror("Falta el precio", "Ingresá el precio de lista del proveedor.")
            return
        ok, _ = self._ap_dolar_validado(self.var_ind_dolar)
        if not ok:
            return
        self.ind_elegir = None  # búsqueda nueva: si hay varias filas, se vuelve a pedir
        self.ind_preview = None
        self._ind_actualizar_botones()
        botones = self._ap_botones()

        def lanzar():
            self._ind_lanzar_preview(botones, limpiar=False)

        self._bajar_antes_de_preview(self.texto_ap, botones, lanzar)

    def _ind_lanzar_preview(self, botones, limpiar):
        proveedor = self.var_proveedor.get().strip()
        ok, dolar = self._ap_dolar_validado(self.var_ind_dolar)
        if not ok:
            self._ap_restaurar_botones()
            return
        firma = self._ind_firma_actual()
        cmd = self._ind_armar_comando(
            proveedor, firma[1], firma[2], dolar, self.ind_elegir, execute=False,
        )
        self.ind_json = None
        self._ejecutar_comando_async(
            cmd, self.texto_ap, botones, limpiar_salida=limpiar,
            on_finish=lambda codigo: self._ind_al_terminar_preview(codigo, firma, botones),
        )

    def _ind_al_terminar_preview(self, codigo, firma, botones):
        # _finalizar_proceso() rehabilita los botones a ciegas: se corrige acá.
        datos = self.ind_json
        vigente = firma == self._ind_firma_actual()
        estado = datos.get("estado") if isinstance(datos, dict) else None
        if codigo == 0 and vigente and estado == "listo":
            self.ind_preview = {"firma": firma, "datos": datos}
            self._ind_mostrar_resumen(datos)
        elif codigo == 0 and vigente and estado == "varias":
            elegida = DialogoElegirFila.preguntar(
                self.root, datos.get("codigo", firma[1]), datos.get("coincidencias") or [],
            )
            if elegida and firma == self._ind_firma_actual():
                self.ind_elegir = elegida
                self.texto_ap.insert(tk.END, f"\nFila elegida: {elegida}\n\n")
                self._ind_lanzar_preview(botones, limpiar=False)
                return
            self.texto_ap.insert(tk.END, "\nNo se eligió ninguna fila: no se actualizó nada.\n",
                                 "alerta")
        self._ap_restaurar_botones()

    def _ind_correr_confirmar(self):
        if not self._ind_vigente():
            messagebox.showerror(
                "Falta la vista previa",
                "Corré primero la vista previa con este mismo código, precio, dólar y proveedor.",
            )
            self._ind_actualizar_botones()
            return
        ok, dolar = self._ap_dolar_validado(self.var_ind_dolar)
        if not ok:
            return
        previa = self.ind_preview
        d = previa["datos"]
        proveedor, codigo = previa["firma"][0], previa["firma"][1]
        botones = self._ap_botones()

        def invalidar():
            self.ind_preview = None

        def aplicar():
            if self.ind_preview is not previa or not self._ind_vigente():
                invalidar()
                self._ap_restaurar_botones()
                return
            anterior, nuevo, pct = d.get("precio_anterior"), d.get("precio_nuevo"), d.get("variacion_pct")
            texto_pct = f" ({pct:+.1f} %)" if isinstance(pct, (int, float)) else ""
            pregunta = (
                f"Producto: {d.get('producto')}\n"
                f"Hoja {d.get('hoja')}, fila {d.get('fila')} (marca {d.get('marca')}).\n\n"
                f"Precio: {anterior} → {nuevo}{texto_pct}\n"
            )
            if dolar is not None:
                pregunta += f"Se asigna el dólar {dolar} a DolarReferencia.\n"
            if d.get("atipico"):
                pregunta += "\nAVISO: la variación es atípica. Revisá que el precio sea el correcto.\n"
            pregunta += ("\nSe modifica el archivo real (con backup previo) y queda marcado "
                         "como actualización manual.\n\n¿Confirmás?")
            if not messagebox.askyesno("Confirmar cambio de un producto", pregunta):
                self._ap_restaurar_botones()
                return
            confirmar_marca = False
            if d.get("marca_fuera"):
                if not messagebox.askyesno(
                    "Marca fuera del proveedor",
                    f"La marca de esta fila ({d.get('marca')}) no figura en el proveedor "
                    f"elegido ({proveedor}): ¿querés continuar igual?",
                ):
                    self._ap_restaurar_botones()
                    return
                confirmar_marca = True

            # Se aplica siempre sobre la fila vista en la vista previa.
            elegir = f"{d.get('hoja')}:{d.get('fila')}"
            cmd = self._ind_armar_comando(
                proveedor, codigo, previa["firma"][2], dolar, elegir, execute=True,
                confirmar_marca=confirmar_marca,
            )
            detalle = f"proveedor {proveedor}, código {codigo}, un solo producto"

            def al_terminar(codigo_salida):
                invalidar()  # el archivo cambió: hace falta otra vista previa
                self._al_terminar_ejecucion(
                    codigo_salida, self.texto_ap, botones, self._ap_restaurar_botones,
                    "actualizar precio individual", detalle,
                    texto_listo="Precio actualizado correctamente.",
                )

            self._ejecutar_comando_async(
                cmd, self.texto_ap, botones, limpiar_salida=False, on_finish=al_terminar,
            )

        self._bajar_antes_de_confirmar(
            self.texto_ap, botones, self._ap_restaurar_botones, invalidar, aplicar
        )

    # ------------------------------------------------------------------
    # Pantalla: asignar dólar
    # ------------------------------------------------------------------
    def mostrar_asignar_dolar(self):
        self._cambiar_pantalla(
            lambda padre: self._construir_pantalla_asignar_dolar(padre, recalcular=False)
        )

    def mostrar_actualizar_precio_dolar(self):
        self._cambiar_pantalla(
            lambda padre: self._construir_pantalla_asignar_dolar(padre, recalcular=True)
        )

    def _construir_pantalla_asignar_dolar(self, padre, recalcular=False):
        """Pantalla compartida por 'Asignar dólar' (Tipo 2, no recalcula
        precios) y 'Actualizar precio por dólar' (Tipo 4, recalcula
        PrecioConIVA). Solo cambian el script, el título y la configuración
        guardada; los campos son los mismos."""
        marco = ttk.Frame(padre, padding=20)

        if recalcular:
            self.ad_script = "actualizar_precio_dolar.py"
            self.ad_config_clave = "actualizar_precio_dolar"
            titulo = "Actualizar precio por dólar"
            aclaracion = ("Recalcula PrecioConIVA: precio actual ÷ DolarReferencia actual × "
                          "nuevo dólar, y escribe el nuevo dólar en DolarReferencia.")
        else:
            self.ad_script = "asignar_dolar.py"
            self.ad_config_clave = "asignar_dolar"
            titulo = "Asignar dólar"
            aclaracion = ("Solo escribe el nuevo valor en DolarReferencia (y la fecha). "
                          "PrecioConIVA no se modifica.")

        self._encabezado_pantalla(marco, titulo)
        ttk.Label(marco, text=aclaracion, style="Subtitulo.TLabel").pack(
            anchor="w", pady=(0, 6)
        )

        config_ad = self.config_interfaz.get(self.ad_config_clave, {})
        modo_guardado = config_ad.get("modo")
        if modo_guardado not in ("marca", "fecha", "marca_fecha"):
            modo_guardado = "marca"

        # Firma (modo + marcas + fechas + precio) del último dry-run que
        # terminó bien. "Confirmar y aplicar" solo se habilita si la firma
        # actual coincide con esta; cualquier cambio de parámetro la anula.
        self.ad_dryrun_firma = None
        self.ad_marcas_cargando = False
        self.ad_marcas_guardadas = set(config_ad.get("marcas", []))

        # --- Tipo de actualización ---
        self.var_modo = tk.StringVar(value=modo_guardado)
        fila_modo = ttk.Frame(marco)
        fila_modo.pack(fill="x", pady=(4, 12))
        ttk.Label(fila_modo, text="Tipo de actualización:").pack(side="left", padx=(0, 8))
        for valor, texto in (
            ("marca", "Por marca"), ("fecha", "Por fecha"), ("marca_fecha", "Marca y fecha"),
        ):
            ttk.Radiobutton(
                fila_modo, text=texto, value=valor, variable=self.var_modo,
                command=self._ad_al_cambiar_modo,
            ).pack(side="left", padx=(0, 10))

        # --- Zona de parámetros -------------------------------------------
        # Contenedor único, empaquetado UNA sola vez y siempre antes de los
        # botones. Adentro se usa grid: ocultar con grid_remove() conserva la
        # fila asignada, así que volver a mostrar un campo lo devuelve a su
        # lugar. Con pack() no pasaba eso: cada re-empaquetado mandaba el
        # campo al final de la lista de hermanos, o sea debajo del cuadro de
        # salida y de la tabla de revisión.
        self.marco_params = ttk.Frame(marco)
        self.marco_params.pack(fill="x")
        self.marco_params.columnconfigure(0, weight=1)

        # Fila 0: nuevo valor de dólar (visible en los tres modos)
        marco_precio = ttk.Frame(self.marco_params)
        marco_precio.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        ttk.Label(marco_precio, text="Nuevo valor de dólar:").pack(side="left", padx=(0, 8))
        self.var_precio = tk.StringVar(value=config_ad.get("precio_actualizado", ""))
        ttk.Entry(marco_precio, textvariable=self.var_precio, width=14).pack(side="left")

        # Fila 1: fecha a registrar en FechaActualizacion (visible en los tres
        # modos). Arranca siempre en HOY; no se guarda en la configuración.
        hoy_reg = datetime.date.today()
        marco_fecha_reg = ttk.Frame(self.marco_params)
        marco_fecha_reg.grid(row=1, column=0, sticky="ew", pady=(0, 10))
        ttk.Label(marco_fecha_reg, text="Fecha a registrar:").pack(side="left", padx=(0, 8))
        self.var_reg_dia = tk.StringVar(value=f"{hoy_reg.day:02d}")
        self.var_reg_mes = tk.StringVar(value=f"{hoy_reg.month:02d}")
        self.var_reg_anio = tk.StringVar(value=str(hoy_reg.year))
        self.combos_fecha_reg = self._ad_combos_fecha(
            marco_fecha_reg, self.var_reg_dia, self.var_reg_mes, self.var_reg_anio
        )
        self.var_no_tocar_fecha = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            marco_fecha_reg, text="No modificar la fecha de actualización",
            variable=self.var_no_tocar_fecha, command=self._ad_al_cambiar_no_tocar_fecha,
        ).pack(side="left", padx=(24, 0))

        # Fila 2: marcas
        self.marco_marcas = ttk.Frame(self.marco_params)
        self.marco_marcas.grid(row=2, column=0, sticky="ew", pady=(0, 10))

        fila_marcas_header = ttk.Frame(self.marco_marcas)
        fila_marcas_header.pack(fill="x", pady=(0, 4))
        ttk.Label(fila_marcas_header, text="Marca(s) (podés elegir varias):").pack(side="left")
        self.btn_ad_actualizar_marcas = ttk.Button(
            fila_marcas_header, text="Actualizar lista", style="Normal.TButton",
            command=self._ad_cargar_marcas,
        )
        self.btn_ad_actualizar_marcas.pack(side="right")

        self.lbl_ad_estado_marcas = tk.Label(
            self.marco_marcas, text="Cargando marcas…", bg=COLOR_FONDO,
            fg=COLOR_TEXTO_SECUNDARIO, font=FUENTE_SUBTITULO, anchor="w",
            justify="left", wraplength=820,
        )
        self.lbl_ad_estado_marcas.pack(anchor="w", fill="x", pady=(0, 4))

        contenedor_marcas = tk.Frame(self.marco_marcas, bg=COLOR_BORDE)
        contenedor_marcas.pack(fill="x")
        self.lista_marcas = tk.Listbox(
            contenedor_marcas, selectmode=tk.MULTIPLE, height=5, bg=COLOR_TARJETA,
            fg=COLOR_TEXTO, selectbackground=COLOR_ACENTO, selectforeground=COLOR_ACENTO_TEXTO,
            highlightthickness=0, borderwidth=0, exportselection=False,
        )
        scroll_marcas = ttk.Scrollbar(contenedor_marcas, command=self.lista_marcas.yview)
        self.lista_marcas.configure(yscrollcommand=scroll_marcas.set)
        self.lista_marcas.pack(side="left", fill="both", expand=True, padx=1, pady=1)
        scroll_marcas.pack(side="right", fill="y")
        self.lista_marcas.bind("<<ListboxSelect>>", self._ad_al_cambiar_parametro)

        # Fila 3: rango de fechas (dos tercias de Combobox día/mes/año)
        # Default: desde el 1 del mes de ayer, hasta AYER. No hasta hoy:
        # por defecto el script sella FechaActualizacion con la fecha
        # de hoy, así que un rango que incluya hoy vuelve a capturar en la
        # corrida siguiente las mismas filas que acaba de actualizar.
        hoy = datetime.date.today()
        ayer = hoy - datetime.timedelta(days=1)
        desde_default = ayer.replace(day=1)

        self.marco_fechas = ttk.Frame(self.marco_params)
        self.marco_fechas.grid(row=3, column=0, sticky="ew", pady=(0, 10))

        self.var_desde_dia = tk.StringVar(
            value=config_ad.get("desde_dia") or f"{desde_default.day:02d}")
        self.var_desde_mes = tk.StringVar(
            value=config_ad.get("desde_mes") or f"{desde_default.month:02d}")
        self.var_desde_anio = tk.StringVar(
            value=config_ad.get("desde_anio") or str(desde_default.year))
        self.var_hasta_dia = tk.StringVar(
            value=config_ad.get("hasta_dia") or f"{ayer.day:02d}")
        self.var_hasta_mes = tk.StringVar(
            value=config_ad.get("hasta_mes") or f"{ayer.month:02d}")
        self.var_hasta_anio = tk.StringVar(
            value=config_ad.get("hasta_anio") or str(ayer.year))

        ttk.Label(self.marco_fechas, text="Fecha desde:").pack(side="left", padx=(0, 8))
        self._ad_combos_fecha(
            self.marco_fechas, self.var_desde_dia, self.var_desde_mes, self.var_desde_anio
        )
        ttk.Label(self.marco_fechas, text="Fecha hasta:").pack(side="left", padx=(24, 8))
        self._ad_combos_fecha(
            self.marco_fechas, self.var_hasta_dia, self.var_hasta_mes, self.var_hasta_anio
        )

        # --- Resumen del filtro + errores de validación ---
        self.lbl_ad_resumen = tk.Label(
            marco, text="", bg=COLOR_FONDO, fg=COLOR_TEXTO_SECUNDARIO,
            font=FUENTE_SUBTITULO, anchor="w", justify="left", wraplength=820,
        )
        self.lbl_ad_resumen.pack(fill="x", anchor="w", pady=(2, 0))

        self.lbl_ad_error = tk.Label(
            marco, text="", bg=COLOR_FONDO, fg=COLOR_ERROR,
            font=FUENTE_SUBTITULO, anchor="w", justify="left", wraplength=820,
        )
        self.lbl_ad_error.pack(fill="x", anchor="w", pady=(2, 6))

        # --- Botones (siempre después de todos los parámetros) ---
        fila_botones = ttk.Frame(marco)
        fila_botones.pack(fill="x", pady=(0, 10))
        self.btn_ad_preview = ttk.Button(
            fila_botones, text="Vista previa (dry-run)", style="Normal.TButton",
            command=self._ad_correr_preview, state="disabled",
        )
        self.btn_ad_preview.pack(side="left", padx=(0, 8))
        self.btn_ad_confirmar = ttk.Button(
            fila_botones, text="Confirmar y aplicar", style="Acento.TButton",
            command=self._ad_correr_confirmar, state="disabled",
        )
        self.btn_ad_confirmar.pack(side="left")

        # --- Salida y tabla: siempre al final ---
        self.texto_ad = self._crear_area_salida(marco)
        self.tabla_ad = self._crear_tabla_items_marcados(marco)

        # Los trace se enganchan recién acá, con todos los widgets ya creados:
        # el callback toca los botones y el rótulo de resumen.
        for var in (
            self.var_precio,
            self.var_desde_dia, self.var_desde_mes, self.var_desde_anio,
            self.var_hasta_dia, self.var_hasta_mes, self.var_hasta_anio,
            self.var_reg_dia, self.var_reg_mes, self.var_reg_anio,
        ):
            var.trace_add("write", self._ad_al_cambiar_parametro)

        self._ad_actualizar_visibilidad()
        self._ad_cargar_marcas()
        return marco

    def _ad_combos_fecha(self, padre, var_dia, var_mes, var_anio):
        """Tres Combobox readonly día / mes / año, con el mismo criterio que
        la pantalla de Tipo 3. Se empaquetan con side='left' sobre 'padre'."""
        hoy = datetime.date.today()
        dias = [f"{d:02d}" for d in range(1, 32)]
        meses = [f"{m:02d}" for m in range(1, 13)]
        anios = [str(a) for a in range(hoy.year - 1, hoy.year + 6)]

        combos = []
        for var, valores, ancho in ((var_dia, dias, 3), (var_mes, meses, 3), (var_anio, anios, 5)):
            if combos:
                ttk.Label(padre, text="/").pack(side="left", padx=2)
            combo = ttk.Combobox(
                padre, textvariable=var, values=valores, state="readonly",
                width=ancho, justify="center",
            )
            combo.pack(side="left")
            combos.append(combo)
        return tuple(combos)

    # -- Carga de marcas disponibles --
    def _ad_cargar_marcas(self):
        """Relee las marcas del Excel. Distingue tres desenlaces en el rótulo
        de estado: marcas encontradas, archivo legible pero sin marcas, y
        error de lectura (el caso típico: el libro abierto en Excel)."""
        seleccionadas = set(self._ad_marcas_seleccionadas())
        if seleccionadas:
            self.ad_marcas_guardadas = seleccionadas

        self.ad_marcas_cargando = True
        self.ad_dryrun_firma = None
        self.lista_marcas.delete(0, tk.END)
        self.lbl_ad_estado_marcas.configure(text="Cargando marcas…", fg=COLOR_TEXTO_SECUNDARIO)
        self.btn_ad_actualizar_marcas.configure(state="disabled")
        self.root.update_idletasks()

        marcas = []
        try:
            marcas = listar_marcas(ARCHIVO_DOLAR)
        except Exception as e:
            self.lbl_ad_estado_marcas.configure(
                text=(
                    f"No se pudo leer el Excel ({type(e).__name__}): {e}\n"
                    "Si lo tenés abierto en Excel, cerralo y tocá «Actualizar lista»."
                ),
                fg=COLOR_ERROR,
            )
        else:
            if marcas:
                self.lbl_ad_estado_marcas.configure(
                    text=f"{len(marcas)} marca(s) disponibles.", fg=COLOR_TEXTO_SECUNDARIO
                )
            else:
                self.lbl_ad_estado_marcas.configure(
                    text=(
                        "El Excel se leyó bien, pero no se encontró ninguna marca "
                        "en la columna 'Marca' de ninguna hoja."
                    ),
                    fg=COLOR_ALERTA,
                )

        for i, m in enumerate(marcas):
            self.lista_marcas.insert(tk.END, m)
            if m in self.ad_marcas_guardadas:
                self.lista_marcas.selection_set(i)

        self.ad_marcas_cargando = False
        self.btn_ad_actualizar_marcas.configure(state="normal")
        self._ad_al_cambiar_parametro()

    # -- Estado de la pantalla --
    def _ad_marcas_seleccionadas(self):
        return [self.lista_marcas.get(i) for i in self.lista_marcas.curselection()]

    def _ad_al_cambiar_no_tocar_fecha(self):
        """Con la casilla tildada, los combos de 'Fecha a registrar' quedan
        deshabilitados: el script no va a escribir FechaActualizacion."""
        estado = "disabled" if self.var_no_tocar_fecha.get() else "readonly"
        for combo in self.combos_fecha_reg:
            combo.configure(state=estado)
        self._ad_al_cambiar_parametro()

    def _ad_fecha_texto(self, cual):
        """'desde', 'hasta' o 'reg' -> 'dd/mm/aaaa', tal como lo espera el script."""
        return "{}/{}/{}".format(
            getattr(self, f"var_{cual}_dia").get(),
            getattr(self, f"var_{cual}_mes").get(),
            getattr(self, f"var_{cual}_anio").get(),
        )

    def _ad_fecha_valida(self, cual):
        """Devuelve date, o None si la combinación no existe (31/02, por
        ejemplo: los Combobox permiten armarla)."""
        try:
            return datetime.datetime.strptime(self._ad_fecha_texto(cual), "%d/%m/%Y").date()
        except ValueError:
            return None

    def _ad_actualizar_visibilidad(self):
        modo = self.var_modo.get()
        if modo in ("marca", "marca_fecha"):
            self.marco_marcas.grid()
        else:
            self.marco_marcas.grid_remove()
        if modo in ("fecha", "marca_fecha"):
            self.marco_fechas.grid()
        else:
            self.marco_fechas.grid_remove()

    def _ad_al_cambiar_modo(self):
        self._ad_actualizar_visibilidad()
        self._ad_al_cambiar_parametro()

    def _ad_al_cambiar_parametro(self, *_):
        """Punto único de refresco: invalida el dry-run previo, reescribe el
        resumen y recalcula el estado de los botones. Lo llaman los trace_add
        de las StringVar, el <<ListboxSelect>> de las marcas y los radios."""
        self.ad_dryrun_firma = None
        self._ad_actualizar_resumen()
        self._ad_actualizar_estado_botones()

    def _ad_firma_actual(self):
        modo = self.var_modo.get()
        marcas = tuple(self._ad_marcas_seleccionadas()) if modo in ("marca", "marca_fecha") else ()
        fechas = (
            (self._ad_fecha_texto("desde"), self._ad_fecha_texto("hasta"))
            if modo in ("fecha", "marca_fecha") else ()
        )
        fecha_reg = None if self.var_no_tocar_fecha.get() else self._ad_fecha_texto("reg")
        return (modo, marcas, fechas, self.var_precio.get().strip().replace(",", "."), fecha_reg)

    def _ad_validar(self):
        """Devuelve (ok, mensaje). El mensaje va al rótulo rojo de la pantalla."""
        modo = self.var_modo.get()

        _, error = validar_dolar(self.var_precio.get())
        if error is not None:
            return False, error

        if modo in ("marca", "marca_fecha") and not self._ad_marcas_seleccionadas():
            return False, "Elegí al menos una marca de la lista."

        if modo in ("fecha", "marca_fecha"):
            desde = self._ad_fecha_valida("desde")
            hasta = self._ad_fecha_valida("hasta")
            if desde is None:
                return False, "La 'fecha desde' no existe (revisá el día para ese mes y año)."
            if hasta is None:
                return False, "La 'fecha hasta' no existe (revisá el día para ese mes y año)."
            if desde > hasta:
                return False, "La 'fecha desde' tiene que ser anterior o igual a la 'fecha hasta'."

        if not self.var_no_tocar_fecha.get() and self._ad_fecha_valida("reg") is None:
            return False, "La 'fecha a registrar' no existe (revisá el día para ese mes y año)."

        return True, ""

    def _ad_actualizar_resumen(self):
        modo = self.var_modo.get()
        partes = []
        if modo in ("fecha", "marca_fecha"):
            partes.append(
                f"Filtro: {self._ad_fecha_texto('desde')} a {self._ad_fecha_texto('hasta')}"
            )
        if modo in ("marca", "marca_fecha"):
            marcas = self._ad_marcas_seleccionadas()
            if not marcas:
                detalle = "ninguna seleccionada"
            elif len(marcas) <= 8:
                detalle = ", ".join(marcas)
            else:
                detalle = ", ".join(marcas[:8]) + f" (+{len(marcas) - 8} más)"
            partes.append(f"Marcas: {detalle}")
        if self.var_no_tocar_fecha.get():
            partes.append("Fecha de actualización: sin cambios")
        else:
            partes.append(f"Fecha a registrar: {self._ad_fecha_texto('reg')}")
        self.lbl_ad_resumen.configure(text=" — ".join(partes))

    def _ad_actualizar_estado_botones(self):
        ok, _ = self._ad_validar()
        ocupado = self.proceso_en_curso or self.sync_en_curso or self.ad_marcas_cargando
        self.btn_ad_preview.configure(state="normal" if ok and not ocupado else "disabled")
        listo = (
            ok and not ocupado
            and self.ad_dryrun_firma is not None
            and self.ad_dryrun_firma == self._ad_firma_actual()
        )
        self.btn_ad_confirmar.configure(state="normal" if listo else "disabled")

    # -- Armado y ejecución del comando --
    def _ad_armar_comando(self, confirmar):
        ok, mensaje = self._ad_validar()
        if not ok:
            self.lbl_ad_error.configure(text=mensaje)
            return None
        self.lbl_ad_error.configure(text="")

        modo = self.var_modo.get()
        precio_texto = self.var_precio.get().strip().replace(",", ".")
        cmd = [PYTHON, str(SCRIPT_DIR / self.ad_script), "--modo", modo]

        marcas = []
        if modo in ("marca", "marca_fecha"):
            marcas = self._ad_marcas_seleccionadas()
            cmd += ["--marca", ",".join(marcas)]

        if modo in ("fecha", "marca_fecha"):
            cmd += [
                "--fecha-desde", self._ad_fecha_texto("desde"),
                "--fecha-hasta", self._ad_fecha_texto("hasta"),
            ]

        cmd += ["--precio-actualizado", precio_texto]

        if self.var_no_tocar_fecha.get():
            cmd += ["--no-tocar-fecha"]
        else:
            cmd += ["--fecha-registro", self._ad_fecha_texto("reg")]

        if confirmar:
            cmd += ["--confirmar"]

        self.config_interfaz[self.ad_config_clave] = {
            "modo": modo,
            "marcas": marcas,
            "precio_actualizado": precio_texto,
            "desde_dia": self.var_desde_dia.get(),
            "desde_mes": self.var_desde_mes.get(),
            "desde_anio": self.var_desde_anio.get(),
            "hasta_dia": self.var_hasta_dia.get(),
            "hasta_mes": self.var_hasta_mes.get(),
            "hasta_anio": self.var_hasta_anio.get(),
        }
        guardar_config(self.config_interfaz)

        return cmd

    def _ad_botones_bloqueables(self):
        return [self.btn_ad_preview, self.btn_ad_confirmar, self.btn_ad_actualizar_marcas]

    def _ad_restaurar_botones(self):
        self.btn_ad_actualizar_marcas.configure(state="normal")
        self._ad_actualizar_estado_botones()

    def _ad_detalle_commit(self):
        """Detalle para el mensaje del commit automático: modo, marcas o
        rango y valor del dólar."""
        modo = self.var_modo.get()
        partes = []
        if modo in ("marca", "marca_fecha"):
            partes.append("marcas " + self._resumir_lista(self._ad_marcas_seleccionadas()))
        if modo in ("fecha", "marca_fecha"):
            partes.append(f"rango {self._ad_fecha_texto('desde')} a {self._ad_fecha_texto('hasta')}")
        partes.append(f"dólar {self.var_precio.get().strip().replace(',', '.')}")
        return ", ".join(partes)

    def _ad_correr_preview(self):
        cmd = self._ad_armar_comando(confirmar=False)
        if cmd is None:
            return
        firma = self._ad_firma_actual()
        self.ad_dryrun_firma = None
        self._bajar_antes_de_preview(
            self.texto_ad, self._ad_botones_bloqueables(),
            lambda: self._ejecutar_comando_async(
                cmd, self.texto_ad, self._ad_botones_bloqueables(),
                tabla=self.tabla_ad, limpiar_salida=False,
                on_finish=lambda codigo: self._ad_al_terminar_preview(codigo, firma),
            ),
        )

    def _ad_al_terminar_preview(self, codigo, firma):
        # _finalizar_proceso() rehabilita todos los botones a ciegas; esto
        # corre después y deja el estado real. Se compara contra la firma
        # capturada al lanzar: si tocaste algún parámetro mientras corría,
        # el dry-run ya no vale.
        self.ad_dryrun_firma = firma if codigo == 0 else None
        self._ad_actualizar_estado_botones()

    def _ad_correr_confirmar(self):
        if self.ad_dryrun_firma != self._ad_firma_actual():
            self.lbl_ad_error.configure(
                text="Corré primero la vista previa con estos mismos parámetros."
            )
            self._ad_actualizar_estado_botones()
            return
        cmd = self._ad_armar_comando(confirmar=True)
        if cmd is None:
            return
        firma = self._ad_firma_actual()
        detalle = self._ad_detalle_commit()
        operacion = (
            "actualizar precio por dólar" if self.ad_script == "actualizar_precio_dolar.py"
            else "asignar dólar"
        )

        def invalidar():
            self.ad_dryrun_firma = None

        def aplicar():
            if self._ad_firma_actual() != firma:
                self.ad_dryrun_firma = None
                self._ad_restaurar_botones()
                return
            if not messagebox.askyesno(
                "Confirmar cambios reales",
                "Esto va a modificar el archivo real (con backup previo). ¿Confirmás?",
            ):
                self._ad_restaurar_botones()
                return
            self._ejecutar_comando_async(
                cmd, self.texto_ad, self._ad_botones_bloqueables(),
                tabla=self.tabla_ad, limpiar_salida=False,
                on_finish=lambda codigo: self._ad_al_terminar_confirmar(
                    codigo, operacion, detalle
                ),
            )

        self._bajar_antes_de_confirmar(
            self.texto_ad, self._ad_botones_bloqueables(), self._ad_restaurar_botones,
            invalidar, aplicar,
        )

    def _ad_al_terminar_confirmar(self, codigo, operacion, detalle):
        # Tras aplicar, el dry-run deja de ser válido: las filas ya cambiaron.
        self.ad_dryrun_firma = None
        self._al_terminar_ejecucion(
            codigo, self.texto_ad, self._ad_botones_bloqueables(), self._ad_restaurar_botones,
            operacion, detalle,
        )

    # ------------------------------------------------------------------
    # Pantalla: actualizar fecha (Tipo 3)
    # ------------------------------------------------------------------
    def mostrar_actualizar_fecha(self):
        self._cambiar_pantalla(self._construir_pantalla_actualizar_fecha)

    def _construir_pantalla_actualizar_fecha(self, padre):
        marco = ttk.Frame(padre, padding=20)

        self._encabezado_pantalla(marco, "Actualizar fecha")
        ttk.Label(
            marco,
            text="Deja constancia de que se revisó una marca este mes, sin tocar precios.",
            style="Subtitulo.TLabel",
        ).pack(anchor="w", pady=(0, 14))

        config_af = self.config_interfaz.get("actualizar_fecha", {})
        self.af_dryrun_ok = False
        self.af_marcas_cargando = False
        self.af_marcas_guardadas = set(config_af.get("marcas", []))

        # --- Marca(s): lista de selección múltiple, cargada por subprocess ---
        fila_marcas_header = ttk.Frame(marco)
        fila_marcas_header.pack(fill="x", pady=(0, 4))
        ttk.Label(fila_marcas_header, text="Marca(s) (podés elegir varias):").pack(side="left")
        self.btn_af_actualizar_marcas = ttk.Button(
            fila_marcas_header, text="Actualizar lista", style="Normal.TButton",
            command=self._af_cargar_marcas_async,
        )
        self.btn_af_actualizar_marcas.pack(side="right")

        self.lbl_af_estado_marcas = tk.Label(
            marco, text="Cargando marcas…", bg=COLOR_FONDO, fg=COLOR_TEXTO_SECUNDARIO,
            font=FUENTE_SUBTITULO, anchor="w",
        )
        self.lbl_af_estado_marcas.pack(anchor="w", pady=(0, 4))

        contenedor_marcas = tk.Frame(marco, bg=COLOR_BORDE)
        contenedor_marcas.pack(fill="x", pady=(0, 12))
        self.lista_af_marcas = tk.Listbox(
            contenedor_marcas, selectmode="extended", height=7, bg=COLOR_TARJETA,
            fg=COLOR_TEXTO, selectbackground=COLOR_ACENTO, selectforeground=COLOR_ACENTO_TEXTO,
            highlightthickness=0, borderwidth=0, exportselection=False,
        )
        scroll_af_marcas = ttk.Scrollbar(contenedor_marcas, command=self.lista_af_marcas.yview)
        self.lista_af_marcas.configure(yscrollcommand=scroll_af_marcas.set)
        self.lista_af_marcas.pack(side="left", fill="both", expand=True, padx=1, pady=1)
        scroll_af_marcas.pack(side="right", fill="y")
        self.lista_af_marcas.bind("<<ListboxSelect>>", self._af_on_seleccion_marcas)

        # --- Modo de fecha: radios + selector día/mes/año a la derecha ---
        modo_af_guardado = config_af.get("modo")
        if modo_af_guardado not in ("hoy", "especifica"):
            modo_af_guardado = "hoy"
        self.var_af_modo = tk.StringVar(value=modo_af_guardado)

        hoy = datetime.date.today()
        dias = [f"{d:02d}" for d in range(1, 32)]
        meses = [f"{m:02d}" for m in range(1, 13)]
        anios = [str(a) for a in range(hoy.year - 1, hoy.year + 6)]

        self.var_af_dia = tk.StringVar(value=config_af.get("fecha_dia") or f"{hoy.day:02d}")
        self.var_af_mes = tk.StringVar(value=config_af.get("fecha_mes") or f"{hoy.month:02d}")
        self.var_af_anio = tk.StringVar(value=config_af.get("fecha_anio") or str(hoy.year))

        fila_modo_af = ttk.Frame(marco)
        fila_modo_af.pack(fill="x", pady=(0, 12))
        ttk.Radiobutton(
            fila_modo_af, text="Fecha de hoy", value="hoy", variable=self.var_af_modo,
            command=self._af_actualizar_visibilidad,
        ).pack(side="left", padx=(0, 16))
        ttk.Radiobutton(
            fila_modo_af, text="Fecha específica:", value="especifica", variable=self.var_af_modo,
            command=self._af_actualizar_visibilidad,
        ).pack(side="left", padx=(0, 8))

        self.combo_af_dia = ttk.Combobox(
            fila_modo_af, textvariable=self.var_af_dia, values=dias, state="disabled",
            width=3, justify="center",
        )
        self.combo_af_dia.pack(side="left")
        ttk.Label(fila_modo_af, text="/").pack(side="left", padx=2)
        self.combo_af_mes = ttk.Combobox(
            fila_modo_af, textvariable=self.var_af_mes, values=meses, state="disabled",
            width=3, justify="center",
        )
        self.combo_af_mes.pack(side="left")
        ttk.Label(fila_modo_af, text="/").pack(side="left", padx=2)
        self.combo_af_anio = ttk.Combobox(
            fila_modo_af, textvariable=self.var_af_anio, values=anios, state="disabled",
            width=5, justify="center",
        )
        self.combo_af_anio.pack(side="left")

        fila_botones = ttk.Frame(marco)
        fila_botones.pack(fill="x", pady=(2, 10))
        self.btn_af_preview = ttk.Button(
            fila_botones, text="Vista previa (dry-run)", style="Normal.TButton",
            command=self._af_correr_preview, state="disabled",
        )
        self.btn_af_preview.pack(side="left", padx=(0, 8))
        self.btn_af_confirmar = ttk.Button(
            fila_botones, text="Confirmar y aplicar", style="Acento.TButton",
            command=self._af_correr_confirmar, state="disabled",
        )
        self.btn_af_confirmar.pack(side="left")

        self.texto_af = self._crear_area_salida(marco)

        self._af_actualizar_visibilidad()
        self._af_cargar_marcas_async()
        return marco

    def _af_actualizar_visibilidad(self):
        estado = "readonly" if self.var_af_modo.get() == "especifica" else "disabled"
        self.combo_af_dia.configure(state=estado)
        self.combo_af_mes.configure(state=estado)
        self.combo_af_anio.configure(state=estado)

    # -- Carga de marcas disponibles (subprocess: actualizar_fecha.py --listar-marcas) --
    def _af_cargar_marcas_async(self):
        if self.af_marcas_cargando:
            return
        self.af_marcas_cargando = True
        self.af_dryrun_ok = False
        self.af_carga_id += 1
        id_carga = self.af_carga_id
        lista = self.lista_af_marcas
        seleccionadas_actuales = {
            self.lista_af_marcas.get(i) for i in self.lista_af_marcas.curselection()
        }
        if seleccionadas_actuales:
            self.af_marcas_guardadas = seleccionadas_actuales
        self.btn_af_actualizar_marcas.configure(state="disabled")
        self.lista_af_marcas.delete(0, tk.END)
        self.lbl_af_estado_marcas.configure(text="Cargando marcas…", fg=COLOR_TEXTO_SECUNDARIO)
        self._af_actualizar_estado_botones()

        cola = queue.Queue()
        cmd = [PYTHON, str(SCRIPT_DIR / "actualizar_fecha.py"), "--listar-marcas"]

        def trabajo():
            try:
                env = os.environ.copy()
                env["PYTHONUTF8"] = "1"
                env["PYTHONIOENCODING"] = "utf-8"
                resultado = subprocess.run(
                    cmd, cwd=str(SCRIPT_DIR), capture_output=True, text=True,
                    encoding="utf-8", errors="replace", env=env,
                )
                cola.put(("fin", resultado.returncode, resultado.stdout, resultado.stderr))
            except Exception as e:
                cola.put(("excepcion", str(e)))

        threading.Thread(target=trabajo, daemon=True).start()

        def sondear():
            # Se salió de la pantalla o ya hay una carga más nueva: se descarta
            # el resultado sin tocar widgets ni af_marcas_cargando (que ahora
            # pertenece a la carga nueva o se reinicia al volver a entrar).
            if id_carga != self.af_carga_id or not self._existe(lista):
                return
            try:
                item = cola.get_nowait()
            except queue.Empty:
                self.root.after(80, sondear)
                return
            self.af_marcas_cargando = False
            self.btn_af_actualizar_marcas.configure(state="normal")
            if item[0] == "excepcion":
                self._af_mostrar_error_marcas(item[1])
            else:
                _, codigo, stdout, stderr = item
                if codigo != 0:
                    mensaje = stderr.strip() or stdout.strip() or f"El script terminó con código {codigo}."
                    self._af_mostrar_error_marcas(mensaje)
                else:
                    marcas = [linea.strip() for linea in stdout.splitlines() if linea.strip()]
                    self._af_llenar_lista_marcas(marcas)

        sondear()

    def _af_llenar_lista_marcas(self, marcas):
        if not self._existe(self.lista_af_marcas):
            return
        self.lista_af_marcas.delete(0, tk.END)
        for i, m in enumerate(marcas):
            self.lista_af_marcas.insert(tk.END, m)
            if m in self.af_marcas_guardadas:
                self.lista_af_marcas.selection_set(i)
        if marcas:
            self.lbl_af_estado_marcas.configure(
                text=f"{len(marcas)} marca(s) disponibles.", fg=COLOR_TEXTO_SECUNDARIO
            )
        else:
            self.lbl_af_estado_marcas.configure(
                text="No se encontraron marcas en el archivo.", fg=COLOR_ALERTA
            )
        self._af_actualizar_estado_botones()

    def _af_mostrar_error_marcas(self, mensaje):
        if not self._existe(self.lista_af_marcas):
            return
        self.lista_af_marcas.delete(0, tk.END)
        self.lbl_af_estado_marcas.configure(
            text="No se pudo cargar la lista de marcas (ver detalle abajo).", fg=COLOR_ERROR
        )
        self.texto_af.insert(tk.END, f"\nERROR al listar marcas: {mensaje}\n", "error")
        self.texto_af.see(tk.END)
        self._af_actualizar_estado_botones()

    def _af_on_seleccion_marcas(self, event=None):
        self.af_dryrun_ok = False
        self._af_actualizar_estado_botones()

    def _af_actualizar_estado_botones(self):
        if not self._existe(self.lista_af_marcas):
            return  # la pantalla se destruyó (p. ej. un callback que llega tarde)
        hay_seleccion = bool(self.lista_af_marcas.curselection())
        ocupado = self.proceso_en_curso or self.sync_en_curso or self.af_marcas_cargando
        self.btn_af_preview.configure(state="normal" if hay_seleccion and not ocupado else "disabled")
        self.btn_af_confirmar.configure(
            state="normal" if hay_seleccion and self.af_dryrun_ok and not ocupado else "disabled"
        )

    # -- Armado y ejecución del comando --
    def _af_armar_comando(self, confirmar):
        marcas = [self.lista_af_marcas.get(i) for i in self.lista_af_marcas.curselection()]
        if not marcas:
            messagebox.showerror(
                "Falta la marca", "Elegí al menos una marca de la lista."
            )
            return None

        modo = self.var_af_modo.get()
        cmd = [PYTHON, str(SCRIPT_DIR / "actualizar_fecha.py"), "--marca", ",".join(marcas)]

        dia, mes, anio = self.var_af_dia.get(), self.var_af_mes.get(), self.var_af_anio.get()
        if modo == "hoy":
            cmd += ["--hoy"]
        else:
            fecha_texto = f"{dia}/{mes}/{anio}"
            if not self._af_fecha_valida(fecha_texto):
                messagebox.showerror(
                    "Fecha inválida",
                    "Elegí una fecha real (el día no existe en ese mes/año).",
                )
                return None
            cmd += ["--fecha", fecha_texto]

        if confirmar:
            cmd += ["--execute"]

        self.config_interfaz["actualizar_fecha"] = {
            "marcas": marcas, "modo": modo,
            "fecha_dia": dia, "fecha_mes": mes, "fecha_anio": anio,
        }
        guardar_config(self.config_interfaz)

        return cmd

    @staticmethod
    def _af_fecha_valida(texto):
        if not re.match(r"^\d{2}/\d{2}/\d{4}$", texto):
            return False
        try:
            datetime.datetime.strptime(texto, "%d/%m/%Y")
            return True
        except ValueError:
            return False

    def _af_botones_bloqueables(self):
        return [self.btn_af_preview, self.btn_af_confirmar, self.btn_af_actualizar_marcas]

    def _af_restaurar_botones(self):
        self.btn_af_actualizar_marcas.configure(state="normal")
        self._af_actualizar_estado_botones()

    def _af_correr_preview(self):
        cmd = self._af_armar_comando(confirmar=False)
        if cmd is None:
            return
        self.af_dryrun_ok = False
        self._bajar_antes_de_preview(
            self.texto_af, self._af_botones_bloqueables(),
            lambda: self._ejecutar_comando_async(
                cmd, self.texto_af, self._af_botones_bloqueables(), limpiar_salida=False,
                on_finish=self._af_al_terminar_preview,
            ),
        )

    def _af_al_terminar_preview(self, codigo):
        self.af_dryrun_ok = (codigo == 0)
        self._af_actualizar_estado_botones()

    def _af_correr_confirmar(self):
        cmd = self._af_armar_comando(confirmar=True)
        if cmd is None:
            return
        marcas = [self.lista_af_marcas.get(i) for i in self.lista_af_marcas.curselection()]
        fecha = (
            "fecha de hoy" if self.var_af_modo.get() == "hoy"
            else f"fecha {self.var_af_dia.get()}/{self.var_af_mes.get()}/{self.var_af_anio.get()}"
        )
        detalle = f"marcas {self._resumir_lista(marcas)}, {fecha}"

        def invalidar():
            self.af_dryrun_ok = False

        def aplicar():
            # Si se cambió la selección de marcas mientras se sincronizaba,
            # la vista previa ya no corresponde.
            if not self.af_dryrun_ok:
                self._af_restaurar_botones()
                return
            if not messagebox.askyesno(
                "Confirmar cambios reales",
                "Esto va a modificar el archivo real (con backup previo). ¿Confirmás?",
            ):
                self._af_restaurar_botones()
                return
            self._ejecutar_comando_async(
                cmd, self.texto_af, self._af_botones_bloqueables(), limpiar_salida=False,
                on_finish=lambda codigo: self._af_al_terminar_confirmar(codigo, detalle),
            )

        self._bajar_antes_de_confirmar(
            self.texto_af, self._af_botones_bloqueables(), self._af_restaurar_botones,
            invalidar, aplicar,
        )

    def _af_al_terminar_confirmar(self, codigo, detalle):
        self.af_dryrun_ok = False
        self._al_terminar_ejecucion(
            codigo, self.texto_af, self._af_botones_bloqueables(), self._af_restaurar_botones,
            "actualizar fecha", detalle,
        )

    # ------------------------------------------------------------------
    # Pantalla: exportar datos (Tipo 4)
    # ------------------------------------------------------------------
    def mostrar_exportar_datos(self):
        self._cambiar_pantalla(self._construir_pantalla_exportar_datos)

    def _construir_pantalla_exportar_datos(self, padre):
        marco = ttk.Frame(padre, padding=20)

        self._encabezado_pantalla(marco, "Exportar datos")

        ttk.Label(
            marco,
            text=(
                "Genera el archivo .xls con el código y el precio de cada producto, "
                "en el formato que pide el sistema externo."
            ),
            style="Subtitulo.TLabel",
        ).pack(anchor="w", pady=(0, 2))
        ttk.Label(
            marco,
            text=(
                "Se exportan CodigoDux -> CODIGO y PrecioConIVA -> IMPORTE de todas las "
                "hojas de marca/categoría. Esta operación es de solo lectura: no modifica "
                "el libro principal."
            ),
            style="Subtitulo.TLabel",
            wraplength=760,
            justify="left",
        ).pack(anchor="w", pady=(0, 12))

        fila_botones = ttk.Frame(marco)
        fila_botones.pack(fill="x", pady=(0, 10))
        self.btn_ex_preview = ttk.Button(
            fila_botones, text="Vista previa (dry-run)", style="Normal.TButton",
            command=self._ex_correr_preview,
        )
        self.btn_ex_preview.pack(side="left", padx=(0, 8))
        self.btn_ex_confirmar = ttk.Button(
            fila_botones, text="Generar archivo", style="Acento.TButton",
            command=self._ex_correr_confirmar, state="disabled",
        )
        self.btn_ex_confirmar.pack(side="left", padx=(0, 8))
        self._enlace(
            fila_botones, "Abrir carpeta de exportación", self._abrir_carpeta_exportacion
        ).pack(side="left", padx=(12, 0))

        self.texto_ex = self._crear_area_salida(marco)
        self.ex_dryrun_ok = False
        return marco

    def _abrir_carpeta_exportacion(self):
        carpeta = SCRIPT_DIR.parent / "exportacion"
        if not carpeta.exists():
            messagebox.showinfo(
                "Todavía no existe",
                "La carpeta de exportación se crea la primera vez que generás el archivo.",
            )
            return
        try:
            os.startfile(str(carpeta))  # noqa: S606 — abre el Explorador de Windows
        except Exception as e:
            messagebox.showerror("No se pudo abrir la carpeta", str(e))

    def _ex_botones(self):
        return [self.btn_ex_preview, self.btn_ex_confirmar]

    def _ex_restaurar_botones(self):
        self.btn_ex_preview.configure(state="normal")
        self.btn_ex_confirmar.configure(state="normal" if self.ex_dryrun_ok else "disabled")

    def _ex_correr_preview(self):
        self.ex_dryrun_ok = False
        self.btn_ex_confirmar.configure(state="disabled")
        cmd = [PYTHON, str(SCRIPT_DIR / "exportar_datos.py")]
        self._bajar_antes_de_preview(
            self.texto_ex, self._ex_botones(),
            lambda: self._ejecutar_comando_async(
                cmd, self.texto_ex, self._ex_botones(), limpiar_salida=False,
                on_finish=self._ex_al_terminar_preview,
            ),
        )

    def _ex_al_terminar_preview(self, codigo):
        self.ex_dryrun_ok = codigo == 0
        self._ex_restaurar_botones()

    def _ex_correr_confirmar(self):
        def invalidar():
            self.ex_dryrun_ok = False

        def aplicar():
            if not messagebox.askyesno(
                "Confirmar exportación",
                "Esto va a reemplazar el archivo de exportación anterior "
                "(se guarda una copia en exportacion/backups). ¿Confirmás?",
            ):
                self._ex_restaurar_botones()
                return
            cmd = [PYTHON, str(SCRIPT_DIR / "exportar_datos.py"), "--execute"]
            self._ejecutar_comando_async(
                cmd, self.texto_ex, self._ex_botones(), limpiar_salida=False,
                on_finish=self._ex_al_terminar_confirmar,
            )

        self._bajar_antes_de_confirmar(
            self.texto_ex, self._ex_botones(), self._ex_restaurar_botones, invalidar, aplicar
        )

    def _ex_al_terminar_confirmar(self, codigo):
        self.ex_dryrun_ok = False
        self._al_terminar_ejecucion(
            codigo, self.texto_ex, self._ex_botones(), self._ex_restaurar_botones,
            "exportar datos", "archivo .xls",
            texto_listo="Archivo de exportación generado correctamente.",
        )

    # ------------------------------------------------------------------
    # Utilidades comunes de UI
    # ------------------------------------------------------------------
    def _encabezado_pantalla(self, marco, titulo):
        fila = ttk.Frame(marco)
        fila.pack(fill="x", pady=(0, 14))
        ttk.Button(fila, text="< Volver", style="Normal.TButton", command=self.mostrar_inicio).pack(
            side="left"
        )
        ttk.Label(fila, text=titulo, style="Titulo.TLabel").pack(side="left", padx=(14, 0))

    def _crear_area_salida(self, marco):
        contenedor = tk.Frame(marco, bg=COLOR_BORDE)
        contenedor.pack(fill="both", expand=True, pady=(4, 0))
        texto = tk.Text(
            contenedor, bg="#0A0A0A", fg=COLOR_TEXTO, insertbackground=COLOR_TEXTO,
            font=FUENTE_MONO, wrap="word", relief="flat", padx=10, pady=8,
        )
        scroll = ttk.Scrollbar(contenedor, command=texto.yview)
        texto.configure(yscrollcommand=scroll.set)
        texto.pack(side="left", fill="both", expand=True, padx=1, pady=1)
        scroll.pack(side="right", fill="y")

        texto.tag_configure("alerta", foreground=COLOR_ALERTA)
        texto.tag_configure("error", foreground=COLOR_ERROR)
        return texto

    def _crear_tabla_items_marcados(self, marco):
        """Tabla (ttk.Treeview) con los ítems marcados por la revisión
        automática de una corrida (variación de precio grande o valor
        inválido). Se llena a partir del bloque JSON que emiten
        actualizar_precios.py / asignar_dolar.py al final de cada corrida."""
        contenedor = ttk.Frame(marco)
        contenedor.pack(fill="x", pady=(10, 0))

        ttk.Label(contenedor, text="Ítems marcados para revisión:", style="Subtitulo.TLabel").pack(
            anchor="w", pady=(0, 4)
        )

        marco_tabla = ttk.Frame(contenedor)
        marco_tabla.pack(fill="x")

        columnas = ("hoja", "codigo", "producto", "anterior", "nuevo", "motivo")
        encabezados = {
            "hoja": "Hoja", "codigo": "Código", "producto": "Producto",
            "anterior": "Anterior", "nuevo": "Nuevo", "motivo": "Motivo",
        }
        anchos = {"hoja": 90, "codigo": 70, "producto": 150, "anterior": 70, "nuevo": 70, "motivo": 220}

        tabla = ttk.Treeview(marco_tabla, columns=columnas, show="headings", height=6)
        for col in columnas:
            tabla.heading(col, text=encabezados[col])
            tabla.column(col, width=anchos[col], anchor="w")
        scroll_tabla = ttk.Scrollbar(marco_tabla, orient="vertical", command=tabla.yview)
        tabla.configure(yscrollcommand=scroll_tabla.set)

        etiqueta_estado = ttk.Label(contenedor, text="Todavía no hay resultados.", style="Subtitulo.TLabel")

        return {
            "marco_tabla": marco_tabla,
            "tabla": tabla,
            "scroll": scroll_tabla,
            "estado": etiqueta_estado,
        }

    def _reiniciar_tabla_items(self, widgets, conservar=False):
        """Limpia la tabla y muestra un estado de 'esperando resultado' al
        arrancar una corrida nueva, para no dejar la tabla de la corrida
        anterior a la vista mientras corre la nueva."""
        if widgets.get("es_panel"):
            self._panel_reiniciar(widgets, conservar)
            return
        widgets["tabla"].delete(*widgets["tabla"].get_children())
        widgets["marco_tabla"].pack_forget()
        widgets["estado"].configure(text="Corriendo… esperando el resultado de esta corrida.")
        widgets["estado"].pack(anchor="w")

    def _llenar_tabla_items(self, widgets, items):
        """Vuelca la lista de ítems marcados (dicts con hoja/codigo/producto/
        valor_anterior/valor_nuevo/motivo) recibida en el bloque JSON de la
        corrida. Lista vacía -> mensaje 'Sin observaciones', nunca una tabla
        vacía."""
        if widgets.get("es_panel"):
            self._panel_llenar(widgets, items)
            return
        widgets["tabla"].delete(*widgets["tabla"].get_children())
        widgets["estado"].pack_forget()
        widgets["marco_tabla"].pack_forget()

        if not items:
            widgets["estado"].configure(text="Sin observaciones.")
            widgets["estado"].pack(anchor="w")
            return

        for it in items:
            widgets["tabla"].insert("", tk.END, values=(
                it.get("hoja", ""),
                it.get("codigo", ""),
                it.get("producto") or "",
                it.get("valor_anterior", ""),
                it.get("valor_nuevo", ""),
                it.get("motivo", ""),
            ))
        widgets["marco_tabla"].pack(fill="x")
        widgets["tabla"].pack(side="left", fill="both", expand=True)
        widgets["scroll"].pack(side="right", fill="y")

    # ------------------------------------------------------------------
    # Panel lateral de ítems marcados (pantalla Actualizar precios)
    # ------------------------------------------------------------------
    def _crear_panel_items_marcados(self, padre):
        """Panel a todo el alto con contador, botón 'Exportar a Excel' y la
        tabla de ítems marcados (scroll vertical y horizontal, orden por
        columna). Devuelve el diccionario de widgets/estado que usan
        _reiniciar_tabla_items() y _llenar_tabla_items()."""
        padre.columnconfigure(0, weight=1)
        padre.rowconfigure(2, weight=1)

        cabecera = ttk.Frame(padre)
        cabecera.grid(row=0, column=0, sticky="ew", padx=(8, 0), pady=(4, 0))
        etiqueta_contador = ttk.Label(
            cabecera, text="0 ítems marcados", font=("Segoe UI", 11, "bold")
        )
        etiqueta_contador.pack(side="left")
        boton_exportar = ttk.Button(
            cabecera, text="Exportar a Excel", style="Normal.TButton", state="disabled",
        )
        boton_exportar.pack(side="right")

        etiqueta_estado = ttk.Label(
            padre, text="Todavía no hay resultados.", style="Subtitulo.TLabel"
        )
        etiqueta_estado.grid(row=1, column=0, sticky="w", padx=(8, 0), pady=(0, 4))

        marco_tabla = ttk.Frame(padre)
        marco_tabla.grid(row=2, column=0, sticky="nsew", padx=(8, 0))
        marco_tabla.columnconfigure(0, weight=1)
        marco_tabla.rowconfigure(0, weight=1)
        tabla = ttk.Treeview(
            marco_tabla, columns=[c[0] for c in COLUMNAS_ITEMS_MARCADOS], show="headings",
            style="Atipicos.Treeview", selectmode="browse",
        )
        scroll_v = ttk.Scrollbar(marco_tabla, orient="vertical", command=tabla.yview)
        scroll_h = ttk.Scrollbar(marco_tabla, orient="horizontal", command=tabla.xview)
        tabla.configure(yscrollcommand=scroll_v.set, xscrollcommand=scroll_h.set)
        tabla.grid(row=0, column=0, sticky="nsew")
        scroll_v.grid(row=0, column=1, sticky="ns")
        scroll_h.grid(row=1, column=0, sticky="ew")

        panel = {
            "es_panel": True,
            "tabla": tabla,
            "contador": etiqueta_contador,
            "estado": etiqueta_estado,
            "exportar": boton_exportar,
            "items": [],
            "orden": (None, False),  # (clave de columna, descendente)
            "proveedor_corrida": "",
            "recibido": False,  # ¿llegó la lista de la corrida en curso?
            "resumen": None,  # productos / actualizados / omitidos de la corrida
        }
        for clave, titulo, ancho, anclaje, _tipo in COLUMNAS_ITEMS_MARCADOS:
            tabla.heading(clave, text=titulo, command=lambda c=clave: self._panel_ordenar(panel, c))
            tabla.column(clave, width=ancho, minwidth=50, anchor=anclaje, stretch=False)
        boton_exportar.configure(command=lambda: self._panel_exportar(panel))
        return panel

    @staticmethod
    def _a_numero(valor):
        """float si el valor es numérico (o texto numérico); si no, None."""
        if isinstance(valor, bool):
            return None
        if isinstance(valor, (int, float)):
            return float(valor)
        try:
            return float(str(valor).strip().replace(",", "."))
        except (TypeError, ValueError):
            return None

    def _valor_columna_item(self, clave, item):
        """Valor crudo (para ordenar y exportar) de una columna del panel."""
        origen = {
            "hoja": "hoja", "fila": "fila", "codigo": "codigo", "producto": "producto",
            "anterior": "valor_anterior", "nuevo": "valor_nuevo",
            "variacion": "variacion_pct", "motivo": "motivo",
        }[clave]
        valor = item.get(origen)
        tipo = next(c[4] for c in COLUMNAS_ITEMS_MARCADOS if c[0] == clave)
        if tipo == "numero":
            numero = self._a_numero(valor)
            if numero is not None:
                return numero
            return None if valor in (None, "") else str(valor)
        return "" if valor is None else str(valor)

    def _texto_celda_item(self, clave, item):
        valor = self._valor_columna_item(clave, item)
        if valor is None:
            return ""
        if clave == "fila":
            return str(int(valor)) if isinstance(valor, float) else str(valor)
        if clave in ("anterior", "nuevo") and isinstance(valor, float):
            return f"{valor:.2f}"
        if clave == "variacion" and isinstance(valor, float):
            return f"{valor:+.1f} %"
        return str(valor)

    def _panel_items_ordenados(self, panel):
        """Índices de panel['items'] en el orden en que se muestran. Los
        numéricos ordenan como número; los vacíos o no numéricos van siempre
        al final."""
        indices = list(range(len(panel["items"])))
        clave, descendente = panel["orden"]
        if clave is None:
            return indices
        tipo = next(c[4] for c in COLUMNAS_ITEMS_MARCADOS if c[0] == clave)
        valores = {i: self._valor_columna_item(clave, panel["items"][i]) for i in indices}
        if tipo == "numero":
            con_valor = [i for i in indices if isinstance(valores[i], float)]
            sin_valor = [i for i in indices if not isinstance(valores[i], float)]
            con_valor.sort(key=lambda i: valores[i], reverse=descendente)
        else:
            con_valor = sorted(indices, key=lambda i: valores[i].casefold(), reverse=descendente)
            sin_valor = []
        return con_valor + sin_valor

    def _panel_dibujar(self, panel):
        tabla = panel["tabla"]
        tabla.delete(*tabla.get_children())
        for i in self._panel_items_ordenados(panel):
            tabla.insert("", tk.END, iid=str(i), values=tuple(
                self._texto_celda_item(c[0], panel["items"][i]) for c in COLUMNAS_ITEMS_MARCADOS
            ))
        clave_orden, descendente = panel["orden"]
        for clave, titulo, *_ in COLUMNAS_ITEMS_MARCADOS:
            flecha = (" ▼" if descendente else " ▲") if clave == clave_orden else ""
            tabla.heading(clave, text=titulo + flecha)

    def _panel_ordenar(self, panel, clave):
        actual, descendente = panel["orden"]
        panel["orden"] = (clave, not descendente if actual == clave else False)
        self._panel_dibujar(panel)

    def _panel_actualizar_contador(self, panel):
        n = len(panel["items"])
        panel["contador"].configure(text=f"{n} ítem marcado" if n == 1 else f"{n} ítems marcados")
        panel["exportar"].configure(state="normal" if n else "disabled")

    def _panel_reiniciar(self, panel, conservar):
        """Al arrancar una corrida. Con conservar=True (Confirmar y aplicar)
        la lista de la vista previa sigue visible hasta que llegue la nueva."""
        if not self._existe(panel["tabla"]):
            return
        panel["recibido"] = False
        panel["resumen"] = None
        if conservar and panel["items"]:
            panel["estado"].configure(
                text="Aplicando… se muestra la lista de la vista previa hasta tener la nueva."
            )
            return
        panel["items"] = []
        self._panel_dibujar(panel)
        self._panel_actualizar_contador(panel)
        panel["estado"].configure(text="Corriendo… esperando el resultado de esta corrida.")

    def _panel_llenar(self, panel, items):
        if not self._existe(panel["tabla"]):
            return
        panel["recibido"] = True
        panel["items"] = [dict(it) for it in items if isinstance(it, dict)]
        self._panel_dibujar(panel)
        self._panel_actualizar_contador(panel)
        panel["estado"].configure(
            text="Hacé clic en un encabezado para ordenar." if panel["items"]
            else "Sin observaciones."
        )

    def _panel_fin_corrida(self, panel):
        """Si la corrida terminó sin emitir su lista (por ejemplo, abortó
        antes), la lista que había queda a la vista y se aclara."""
        if not self._existe(panel["tabla"]) or panel["recibido"]:
            return
        panel["estado"].configure(
            text="La corrida terminó sin devolver una lista nueva."
            + (" Se conserva la anterior." if panel["items"] else "")
        )

    def _panel_exportar(self, panel):
        """Guarda los ítems marcados (en el orden que se ven) en un .xlsx
        NUEVO e independiente. No abre ni toca el libro de precios."""
        orden = self._panel_items_ordenados(panel)
        if not orden:
            return
        proveedor = re.sub(r"[^\w\-]+", "_", panel.get("proveedor_corrida") or "").strip("_")
        sugerido = f"atipicos_{proveedor or 'proveedor'}_{datetime.date.today():%Y-%m-%d}.xlsx"
        ruta = filedialog.asksaveasfilename(
            parent=self.root, title="Exportar ítems marcados a Excel", defaultextension=".xlsx",
            filetypes=[("Libro de Excel", "*.xlsx")], initialfile=sugerido,
        )
        if not ruta:
            return
        ruta = Path(ruta)
        try:
            if ruta.resolve() == ARCHIVO_EXCEL_PRINCIPAL.resolve():
                messagebox.showerror(
                    "Destino no permitido",
                    "No se puede exportar sobre la lista de precios. Elegí otro nombre o carpeta.",
                )
                return
            from openpyxl import Workbook
            from openpyxl.styles import Font

            libro = Workbook()
            hoja = libro.active
            hoja.title = "Atípicos"
            hoja.append([c[1] for c in COLUMNAS_ITEMS_MARCADOS])
            for celda in hoja[1]:
                celda.font = Font(bold=True)
            for i in orden:
                fila_datos = [
                    self._valor_columna_item(c[0], panel["items"][i])
                    for c in COLUMNAS_ITEMS_MARCADOS
                ]
                if isinstance(fila_datos[1], float) and fila_datos[1].is_integer():
                    fila_datos[1] = int(fila_datos[1])  # Fila como entero
                hoja.append(fila_datos)
            formatos = {"anterior": "#,##0.00", "nuevo": "#,##0.00", "variacion": "0.0", "fila": "0"}
            for pos, (clave, _t, ancho, _a, _tipo) in enumerate(COLUMNAS_ITEMS_MARCADOS, start=1):
                letra = hoja.cell(row=1, column=pos).column_letter
                hoja.column_dimensions[letra].width = max(10, ancho // 7)
                if clave in formatos:
                    for fila in range(2, hoja.max_row + 1):
                        hoja.cell(row=fila, column=pos).number_format = formatos[clave]
            hoja.freeze_panes = "A2"
            hoja.auto_filter.ref = hoja.dimensions
            libro.save(str(ruta))
        except Exception as e:
            messagebox.showerror("No se pudo exportar", f"{type(e).__name__}: {e}")
            return
        messagebox.showinfo("Exportación terminada", f"Se guardó el archivo:\n{ruta}")

    @staticmethod
    def _existe(widget):
        """True si el widget sigue vivo (las pantallas se destruyen al
        navegar, y una sincronización puede terminar después)."""
        try:
            return widget is not None and bool(widget.winfo_exists())
        except tk.TclError:
            return False

    @staticmethod
    def _resumir_lista(items, maximo=5):
        if len(items) <= maximo:
            return ", ".join(items)
        return ", ".join(items[:maximo]) + f" (+{len(items) - maximo} más)"

    # ------------------------------------------------------------------
    # Sincronización con GitHub (sincronizar_git.py)
    # ------------------------------------------------------------------
    def _sync_async(self, funcion, on_finish, *args):
        """Corre bajar_cambios() / subir_cambios() en un hilo aparte, con el
        mismo patrón que _ejecutar_comando_async(): el hilo solo deja el
        ResultadoSync en una cola y root.after() es el único que toca widgets."""
        self.sync_en_curso = True
        self.estado_sync = ("Sincronizando con GitHub…", COLOR_TEXTO_SECUNDARIO)
        self.estado_sync_detalle = ""
        self._refrescar_controles_inicio()
        cola = queue.Queue()

        def trabajo_en_hilo():
            try:
                cola.put(funcion(*args))
            except Exception as e:  # sincronizar_git no debería lanzar, pero por las dudas
                cola.put(ResultadoSync("error", f"Error inesperado al sincronizar: {e}"))

        threading.Thread(target=trabajo_en_hilo, daemon=True).start()

        def sondear():
            try:
                resultado = cola.get_nowait()
            except queue.Empty:
                self.root.after(80, sondear)
                return
            self.sync_en_curso = False
            if resultado.estado == "desactivado":
                self.sync_desactivado = True
            self._actualizar_estado_sync(resultado)
            on_finish(resultado)

        sondear()

    def _actualizar_estado_sync(self, resultado):
        """Arma la línea de estado: qué está más actualizado (GitHub o esta
        PC), cuándo y desde qué PC fue el último cambio en GitHub, y la
        verificación del Excel. El texto de cada caso sale de
        describir_estado() (sincronizar_git.py)."""
        hora = datetime.datetime.now().strftime("%H:%M")
        lineas, nivel = describir_estado(resultado)
        if resultado.estado in ("ok", "sin_cambios", "conflicto"):
            if (resultado.estado != "conflicto" and resultado.trajo_cambios
                    and any(a.endswith(".py") for a in resultado.archivos)):
                lineas.append("Se actualizaron scripts del programa: cerralo y volvé a abrirlo "
                              "para usar la versión nueva.")
            consulta = f"Consultado a las {hora}."
            # "pendiente" (Excel con cambios sin subir) ya lo dice la línea de
            # archivos sin guardar; no se repite.
            if resultado.verificacion and resultado.verificacion_nivel != "pendiente":
                consulta += " " + resultado.verificacion
                if resultado.verificacion_nivel == "aviso" and nivel == "ok":
                    nivel = "alerta"
            detalle = consulta
        else:
            detalle = ""
        color = {"ok": COLOR_ACENTO, "alerta": COLOR_ALERTA, "error": COLOR_ERROR}[nivel]
        self.estado_sync = ("\n".join(lineas), color)
        self.estado_sync_detalle = detalle
        self._refrescar_controles_inicio()

    def _refrescar_controles_inicio(self):
        """Línea de estado, tarjetas y botón 'Sincronizar ahora' de la
        pantalla de inicio (si está a la vista)."""
        texto, color = self.estado_sync
        if self._existe(self.lbl_estado_sync):
            self.lbl_estado_sync.configure(text=texto, fg=color)
        if self._existe(self.lbl_estado_sync_detalle):
            self.lbl_estado_sync_detalle.configure(text=self.estado_sync_detalle)
            # Vacía no ocupa lugar en el encabezado.
            if self.estado_sync_detalle:
                self.lbl_estado_sync_detalle.pack(fill="x")
            else:
                self.lbl_estado_sync_detalle.pack_forget()
        estado_tarjetas = "disabled" if self.sync_en_curso else "normal"
        for boton in self.botones_tarjetas:
            if self._existe(boton):
                boton.configure(state=estado_tarjetas)
        if self._existe(self.btn_sync_ahora):
            bloqueado = self.sync_en_curso or self.proceso_en_curso or self.sync_desactivado
            self.btn_sync_ahora.configure(state="disabled" if bloqueado else "normal")

    def _sync_a_salida(self, widget_texto, resultado):
        if not self._existe(widget_texto):
            return
        etiqueta = {
            "conflicto": "error", "error": "error",
            "sin_conexion": "alerta", "desactivado": "alerta",
        }.get(resultado.estado)
        widget_texto.insert(tk.END, f"[GitHub] {resultado.mensaje}\n", etiqueta)
        # Subida terminada bien: lista los archivos realmente subidos (en la
        # bajada, `archivos` son los que se bajaron: ahí no se lista).
        if resultado.estado == "ok" and not resultado.trajo_cambios and resultado.archivos:
            widget_texto.insert(tk.END, f"Archivos subidos ({len(resultado.archivos)}):\n")
            for nombre in resultado.archivos[:50]:
                widget_texto.insert(tk.END, f"  - {nombre}\n")
            if len(resultado.archivos) > 50:
                widget_texto.insert(tk.END, f"  … y {len(resultado.archivos) - 50} más\n")
        if resultado.detalle and resultado.estado not in ("ok", "sin_cambios"):
            widget_texto.insert(tk.END, resultado.detalle.rstrip() + "\n", etiqueta)
        if resultado.detalle_verificacion:
            etiqueta_verif = "alerta" if resultado.verificacion_nivel == "aviso" else etiqueta
            widget_texto.insert(
                tk.END, resultado.detalle_verificacion.rstrip() + "\n", etiqueta_verif
            )
        sin_guardar = resultado.archivos_sin_guardar or []
        if sin_guardar:
            widget_texto.insert(
                tk.END,
                f"Archivos modificados sin guardar en esta PC ({len(sin_guardar)}):\n",
                "alerta",
            )
            for nombre in sin_guardar[:50]:
                widget_texto.insert(tk.END, f"  - {nombre}\n")
            if len(sin_guardar) > 50:
                widget_texto.insert(tk.END, f"  … y {len(sin_guardar) - 50} más\n")
        widget_texto.see(tk.END)

    @staticmethod
    def _texto_estado_dialogo(resultado, maximo=15):
        """Líneas de estado (sin repetir el mensaje del resultado) y nombres
        de los archivos sin guardar, para los diálogos de 'Sincronizar ahora'."""
        partes = list(describir_estado_detalle(resultado))
        sin_guardar = resultado.archivos_sin_guardar or []
        if sin_guardar:
            partes.append("Archivos modificados sin guardar:")
            partes.extend(f"  - {n}" for n in sin_guardar[:maximo])
            if len(sin_guardar) > maximo:
                partes.append(f"  … y {len(sin_guardar) - maximo} más")
        return "\n".join(partes)

    def _bajar_antes(self, widget_texto, botones, continuar):
        """Limpia la salida, corre bajar_cambios() y llama a
        continuar(resultado). resultado es None si la sincronización está
        desactivada."""
        if self.proceso_en_curso or self.sync_en_curso:
            return
        for b in botones:
            b.configure(state="disabled")
        widget_texto.delete("1.0", tk.END)
        if self.sync_desactivado:
            continuar(None)
            return
        widget_texto.insert(tk.END, "Buscando cambios en GitHub…\n")

        def fin(resultado):
            if not self._existe(widget_texto):
                return  # se cambió de pantalla mientras se sincronizaba
            self._sync_a_salida(widget_texto, resultado)
            continuar(resultado)

        self._sync_async(bajar_cambios, fin)

    def _bajar_antes_de_preview(self, widget_texto, botones, ejecutar):
        """Antes de una vista previa: baja cambios e informa. La vista previa
        corre siempre (es de solo lectura); el bloqueo real está en Confirmar."""
        def continuar(resultado):
            if resultado is not None and resultado.estado in ("conflicto", "error"):
                widget_texto.insert(
                    tk.END,
                    "La vista previa corre igual, pero no vas a poder confirmar hasta "
                    "resolver esto.\n",
                    "alerta",
                )
            elif resultado is not None and resultado.trajo_cambios:
                widget_texto.insert(tk.END, "La vista previa usa la versión recién bajada.\n")
            widget_texto.insert(tk.END, "\n")
            ejecutar()

        self._bajar_antes(widget_texto, botones, continuar)

    def _bajar_antes_de_confirmar(self, widget_texto, botones, restaurar, invalidar, aplicar):
        """Antes de 'Confirmar y aplicar': baja cambios otra vez.
        - Si llegaron cambios nuevos desde la vista previa: invalida la firma
          y exige una vista previa nueva.
        - Conflicto o error: cancela.
        - Sin conexión: pregunta si continuar igual.
        restaurar() deja los botones de la pantalla en su estado real;
        aplicar() sigue con la confirmación de siempre."""
        def continuar(resultado):
            if resultado is None or resultado.estado in ("sin_cambios", "desactivado"):
                widget_texto.insert(tk.END, "\n")
                aplicar()
                return
            if resultado.trajo_cambios:
                invalidar()
                restaurar()
                widget_texto.insert(
                    tk.END,
                    "\nSe canceló la confirmación: llegaron cambios nuevos desde la vista "
                    "previa. Corré de nuevo la vista previa.\n",
                    "error",
                )
                messagebox.showwarning(
                    "Hay que repetir la vista previa",
                    "Se bajaron cambios nuevos de GitHub desde la última vista previa.\n\n"
                    "Corré de nuevo la vista previa antes de confirmar.",
                )
                return
            if resultado.estado == "sin_conexion":
                if messagebox.askyesno(
                    "Sin conexión con GitHub",
                    "No se pudo comprobar si la otra PC subió cambios.\n\n"
                    "¿Querés aplicar los cambios igual? Quedan guardados en esta PC y se "
                    "suben en la próxima sincronización.",
                ):
                    widget_texto.insert(tk.END, "\n")
                    aplicar()
                else:
                    restaurar()
                return
            restaurar()
            widget_texto.insert(
                tk.END, "\nSe canceló la confirmación por el problema de sincronización.\n",
                "error",
            )
            messagebox.showerror("No se puede confirmar", resultado.mensaje)

        self._bajar_antes(widget_texto, botones, continuar)

    def _al_terminar_ejecucion(self, codigo, widget_texto, botones, restaurar, operacion,
                               detalle, texto_listo="Cambios aplicados correctamente."):
        """Cierre común de cada ejecución real. Con código 0 sube los
        cambios a GitHub con el mensaje automático; con otro código no sube
        nada."""
        if codigo != 0:
            restaurar()
            messagebox.showerror("Hubo un problema", "Revisá el detalle en el cuadro de salida.")
            return
        if self.sync_desactivado:
            restaurar()
            messagebox.showinfo("Listo", texto_listo)
            return

        for b in botones:
            b.configure(state="disabled")
        widget_texto.insert(tk.END, "\nSubiendo los cambios a GitHub…\n")
        widget_texto.see(tk.END)

        def fin(resultado):
            self._sync_a_salida(widget_texto, resultado)
            if self._existe(widget_texto):
                restaurar()
            texto = f"{texto_listo}\n\nGitHub: {resultado.mensaje}"
            if resultado.estado in ("ok", "sin_cambios"):
                messagebox.showinfo("Listo", texto)
            else:
                messagebox.showwarning("Listo, con un aviso de GitHub", texto)

        self._sync_async(subir_cambios, fin, mensaje_commit(operacion, detalle))

    def _sync_manual(self):
        """Botón 'Sincronizar ahora': baja cambios y después sube lo
        pendiente (por ejemplo, ediciones hechas en el Excel o en el código
        fuera del programa), pero solo tras mostrar qué se sube y recibir la
        confirmación del usuario (DialogoSubida). La subida automática de
        _al_terminar_ejecucion no pasa por acá y no pide confirmación."""
        if self.sync_en_curso or self.proceso_en_curso or self.sync_desactivado:
            return

        def tras_subir(bajada, subida):
            texto = f"Bajar: {bajada.mensaje}\n\nSubir: {subida.mensaje}"
            if subida.estado == "ok" and subida.archivos:
                texto += f"\n\nArchivos subidos ({len(subida.archivos)}):"
                texto += "".join(f"\n  - {a}" for a in subida.archivos[:15])
                if len(subida.archivos) > 15:
                    texto += f"\n  … y {len(subida.archivos) - 15} más"
            estado = self._texto_estado_dialogo(subida)
            if estado:
                texto += f"\n\n{estado}"
            if subida.detalle_verificacion:
                texto += f"\n\n{subida.detalle_verificacion}"
            if subida.estado in ("ok", "sin_cambios"):
                messagebox.showinfo("Sincronización", texto)
            else:
                if subida.detalle:
                    texto += f"\n\n{subida.detalle}"
                messagebox.showwarning("Sincronización", texto)

        def tras_bajar(bajada):
            if bajada.estado not in ("ok", "sin_cambios"):
                texto = bajada.mensaje + (f"\n\n{bajada.detalle}" if bajada.detalle else "")
                estado = self._texto_estado_dialogo(bajada)
                if estado:
                    texto += f"\n\n{estado}"
                if bajada.detalle_verificacion:
                    texto += f"\n\n{bajada.detalle_verificacion}"
                if bajada.estado in ("conflicto", "error"):
                    messagebox.showerror("Sincronización", texto)
                else:
                    messagebox.showwarning("Sincronización", texto)
                return
            self._sync_async(listar_pendientes_subida, lambda previa: tras_listar(bajada, previa))

        def subir(bajada):
            self._sync_async(
                subir_cambios, lambda subida: tras_subir(bajada, subida),
                mensaje_commit("sincronización manual", "cambios hechos fuera del programa"),
            )

        def tras_listar(bajada, previa):
            if previa.estado not in ("ok", "sin_cambios"):
                # No se pudo saber qué se subiría: no se sube a ciegas.
                texto = previa.mensaje + (f"\n\n{previa.detalle}" if previa.detalle else "")
                messagebox.showerror(
                    "No se pudo preparar la subida", f"{texto}\n\nNo se subió nada."
                )
                return
            if not previa.pendientes_subida:
                subir(bajada)  # nada para confirmar: el flujo de siempre informa "no había cambios"
                return
            if not DialogoSubida.preguntar(self.root, armar_texto_subida(previa)):
                # Cancelado: ni commit ni push. La línea de estado vuelve a lo
                # que dejó la bajada, que sigue mostrando lo pendiente.
                self._actualizar_estado_sync(bajada)
                hora = datetime.datetime.now().strftime("%H:%M")
                nota = f"Subida cancelada a las {hora}: los cambios siguen pendientes en esta PC."
                self.estado_sync_detalle = f"{self.estado_sync_detalle} {nota}".strip()
                self._refrescar_controles_inicio()
                return
            subir(bajada)

        self._sync_async(bajar_cambios, tras_bajar)

    # ------------------------------------------------------------------
    # Ejecución de comandos en segundo plano (no congela la ventana)
    # ------------------------------------------------------------------
    def _ejecutar_comando_async(self, cmd, widget_texto, botones, tabla=None, on_finish=None,
                                limpiar_salida=True, conservar_tabla=False):
        if self.proceso_en_curso or self.sync_en_curso:
            return
        self.proceso_en_curso = True
        for b in botones:
            b.configure(state="disabled")
        if tabla is not None:
            self._reiniciar_tabla_items(tabla, conservar=conservar_tabla)

        # limpiar_salida=False cuando la sincronización previa ya escribió
        # su resultado en el cuadro y no hay que borrarlo.
        if limpiar_salida:
            widget_texto.delete("1.0", tk.END)
        widget_texto.insert(tk.END, f"$ {' '.join(cmd[1:])}\n\n")

        cola = queue.Queue()

        def trabajo_en_hilo():
            try:
                env = os.environ.copy()
                env["PYTHONUTF8"] = "1"
                env["PYTHONIOENCODING"] = "utf-8"
                proceso = subprocess.Popen(
                    cmd, cwd=str(SCRIPT_DIR), stdout=subprocess.PIPE,
                    stderr=subprocess.STDOUT, text=True, encoding="utf-8",
                    errors="replace", bufsize=1, env=env,
                )
                for linea in proceso.stdout:
                    cola.put(("linea", linea))
                proceso.wait()
                cola.put(("fin", proceso.returncode))
            except Exception as e:
                cola.put(("excepcion", str(e)))

        threading.Thread(target=trabajo_en_hilo, daemon=True).start()

        def sondear():
            try:
                while True:
                    tipo, dato = cola.get_nowait()
                    if tipo == "linea":
                        coincidencia = PATRON_ITEMS_JSON.search(dato)
                        if coincidencia:
                            if tabla is not None:
                                try:
                                    items = json.loads(coincidencia.group(1))
                                except json.JSONDecodeError:
                                    items = []
                                self._llenar_tabla_items(tabla, items)
                            continue  # no se muestra el JSON crudo en el cuadro de texto
                        coincidencia = PATRON_INDIVIDUAL_JSON.search(dato)
                        if coincidencia:
                            try:
                                self.ind_json = json.loads(coincidencia.group(1))
                            except json.JSONDecodeError:
                                self.ind_json = None
                            continue
                        coincidencia = PATRON_RESUMEN_JSON.search(dato)
                        if coincidencia:
                            if tabla is not None and tabla.get("es_panel"):
                                try:
                                    tabla["resumen"] = json.loads(coincidencia.group(1))
                                except json.JSONDecodeError:
                                    tabla["resumen"] = None
                            continue

                        etiqueta = None
                        if "ERROR" in dato.upper():
                            etiqueta = "error"
                        elif "AVISO" in dato.upper() or "atípic" in dato.lower():
                            etiqueta = "alerta"
                        widget_texto.insert(tk.END, dato, etiqueta)
                        widget_texto.see(tk.END)
                    elif tipo == "fin":
                        self._finalizar_proceso(botones)
                        if tabla is not None and tabla.get("es_panel"):
                            self._panel_fin_corrida(tabla)
                        if on_finish:
                            on_finish(dato)
                        return
                    elif tipo == "excepcion":
                        widget_texto.insert(tk.END, f"\nERROR al ejecutar: {dato}\n", "error")
                        self._finalizar_proceso(botones)
                        if tabla is not None and tabla.get("es_panel"):
                            self._panel_fin_corrida(tabla)
                        return
            except queue.Empty:
                pass
            self.root.after(80, sondear)

        sondear()

    def _finalizar_proceso(self, botones):
        self.proceso_en_curso = False
        for b in botones:
            b.configure(state="normal")


def _activar_nitidez_windows():
    """Evita que Windows agrande la ventana como imagen (texto borroso)."""
    if sys.platform != "win32":
        return
    try:
        import ctypes
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass


def main():
    _activar_nitidez_windows()
    root = tk.Tk()
    InterfazGiroVivo(root)
    root.mainloop()


if __name__ == "__main__":
    main()
