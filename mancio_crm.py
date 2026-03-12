"""
╔══════════════════════════════════════════════════════════════╗
║           MANCIO CRM v5.0 — by Joshua                       ║
║           Ingeniería de Procesos Aplicada                    ║
╚══════════════════════════════════════════════════════════════╝

INSTALACIÓN (ejecuta en CMD):
    pip install customtkinter requests pillow tkcalendar openpyxl beautifulsoup4

PARA COMPILAR A .EXE:
    pip install pyinstaller
    pyinstaller --onefile --windowed --name "MancioCRM" mancio_crm.py
"""

import customtkinter as ctk
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import requests
import sqlite3
import json
import os
import threading
import webbrowser
import datetime
from PIL import Image, ImageTk
import io
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
import urllib.request
import re
try:
    from bs4 import BeautifulSoup
    BS4_OK = True
except ImportError:
    BS4_OK = False

# ─────────────────────────────────────────────
#  CONFIGURACIÓN GLOBAL
# ─────────────────────────────────────────────
API_KEY = "AIzaSyAI_f-MyTDIDHA8aXdIu0kd0Nu07RN5Xc4"  # <- Pon tu key aqui
DB_FILE = "mancio_crm_v5.db"

# ─────────────────────────────────────────────
#  SISTEMA DE DISEÑO — DARK INDUSTRIAL MINIMAL
# ─────────────────────────────────────────────
COLORES = {
    # Fondos
    "bg":       "#050505",
    "bg2":      "#0d0d0d",
    "bg3":      "#161616",
    "bg4":      "#1f1f1f",
    # Bordes
    "border":   "#222222",
    "border2":  "#2d2d2d",
    # Tipografia
    "white":    "#f0f0f0",
    "grey":     "#707070",
    "grey2":    "#383838",
    # Acento cian electrico
    "acento":   "#00d4ff",
    "acento2":  "#0099bb",
    # Estados
    "verde":    "#10b981",
    "azul":     "#00d4ff",
    "amarillo": "#d4a017",
    "negro":    "#3d3d3d",
    "rojo":     "#e05555",
}

FUENTE_TITULO = "Segoe UI"
FUENTE_MONO   = "Consolas"
FUENTE_CUERPO = "Segoe UI"

ESTADOS = {
    "Verde":    {"color": COLORES["verde"],    "label": "- Cliente Perfecto"},
    "Azul":     {"color": COLORES["azul"],     "label": "- En Proceso"},
    "Amarillo": {"color": COLORES["amarillo"], "label": "- Posible"},
    "Negro":    {"color": COLORES["negro"],    "label": "- Descartado"},
    "Sin":      {"color": COLORES["grey2"],    "label": "  Sin clasificar"},
}

INTERACCIONES = [
    "Primer contacto enviado",
    "Contestó — interesado",
    "Contestó — no interesado",
    "Me dejó en visto",
    "Llamada realizada",
    "Reunión agendada",
    "Propuesta enviada",
    "Negociación activa",
    "CERRADO — GANADO ✦",
    "CERRADO — PERDIDO",
    "Follow-up pendiente",
]


# ─────────────────────────────────────────────
#  BASE DE DATOS
# ─────────────────────────────────────────────
def init_db():
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("""
        CREATE TABLE IF NOT EXISTS prospectos (
            id          INTEGER PRIMARY KEY AUTOINCREMENT,
            place_id    TEXT UNIQUE,
            nombre      TEXT,
            direccion   TEXT,
            telefono    TEXT,
            sitio_web   TEXT,
            rating      REAL,
            resenas     INTEGER,
            lat         REAL,
            lng         REAL,
            ciudad      TEXT,
            giro        TEXT,
            correo      TEXT DEFAULT '',
            estado      TEXT DEFAULT 'Sin',
            fecha_add   TEXT,
            notas       TEXT DEFAULT ''
        )
    """)
    c.execute("""
        CREATE TABLE IF NOT EXISTS bitacora (
            id              INTEGER PRIMARY KEY AUTOINCREMENT,
            prospecto_id    INTEGER,
            fecha           TEXT,
            interaccion     TEXT,
            notas           TEXT,
            FOREIGN KEY (prospecto_id) REFERENCES prospectos(id)
        )
    """)
    conn.commit()
    conn.close()


def get_conn():
    return sqlite3.connect(DB_FILE)


# ─────────────────────────────────────────────
#  GOOGLE PLACES API
# ─────────────────────────────────────────────
# ─────────────────────────────────────────────
#  FILTROS DE CALIDAD
# ─────────────────────────────────────────────
PALABRAS_DESCARTE = [
    "imss", "issste", "gobierno", "municipal", "dif", "secretaria", "secretaría",
    "centro de salud", "clinica del seguro", "clínica del seguro", "hospital general",
    "hospital civil", "hospital regional", "cruz roja", "bomberos", "policia", "policía",
    "ministerio", "ssp", "sep ", "inegi", "pemex", "cfe ", "comision federal",
    "comisión federal", "presidencia", "ayuntamiento", "delegacion", "delegación",
    "universidad publica", "universidad pública", "tecnologico nacional", "tecnológico nacional",
    "conalep", "cecyte", "cbtis", "cetis", " sap ", "cdmx gobierno", "banco del ejercito",
    "banjercito", "hospital militar", "clinica militar", "clínica militar",
]

TIPOS_DESCARTE = [
    "local_government_office", "post_office", "fire_station", "police",
    "embassy", "city_hall", "courthouse",
]

def es_negocio_valido(nombre, tipos, business_status):
    """Retorna True si el negocio debe incluirse, False si debe filtrarse."""
    # Filtrar cerrados
    if business_status and business_status != "OPERATIONAL":
        return False
    # Filtrar por tipo de Google
    for t in (tipos or []):
        if t in TIPOS_DESCARTE:
            return False
    # Filtrar por palabras clave en el nombre
    nombre_lower = nombre.lower()
    for palabra in PALABRAS_DESCARTE:
        if palabra in nombre_lower:
            return False
    return True


# ─────────────────────────────────────────────
#  SCRAPING DE CORREO
# ─────────────────────────────────────────────
def buscar_correo_en_web(sitio_web):
    """Intenta extraer un correo del sitio web del negocio."""
    if not sitio_web:
        return ""
    try:
        headers = {"User-Agent": "Mozilla/5.0"}
        resp = requests.get(sitio_web, timeout=8, headers=headers)
        texto = resp.text
        # Buscar patron de correo
        correos = re.findall(r'[a-zA-Z0-9._%+\\-]+@[a-zA-Z0-9.\\-]+\.[a-zA-Z]{2,}', texto)
        # Filtrar correos genericos / de plataformas
        ignorar = ["sentry", "example", "wixpress", "schema", "googleapis",
                   "w3.org", "jquery", "bootstrap", "cloudflare", "wordpress"]
        for c in correos:
            c_lower = c.lower()
            if not any(x in c_lower for x in ignorar):
                return c.lower()
    except:
        pass
    return ""


def buscar_prospectos(ciudad, giro, callback_log, callback_done):
    """Busca prospectos en Google Places con filtros de calidad."""
    resultados = []
    filtrados = 0
    url_base = "https://maps.googleapis.com/maps/api/place/textsearch/json"
    query = f"{giro} en {ciudad}"
    params = {"query": query, "key": API_KEY, "language": "es"}

    pagina = 0
    next_token = None

    while pagina < 3:
        if next_token:
            import time; time.sleep(2)
            params = {"pagetoken": next_token, "key": API_KEY}

        try:
            resp = requests.get(url_base, params=params, timeout=10)
            data = resp.json()
        except Exception as e:
            callback_log(f"! Error de red: {e}")
            break

        if data.get("status") not in ("OK", "ZERO_RESULTS"):
            callback_log(f"! API: {data.get('status')} — {data.get('error_message','')}")
            break

        lugares = data.get("results", [])
        callback_log(f"-> Pagina {pagina+1}: {len(lugares)} resultados")

        for lugar in lugares:
            nombre = lugar.get("name", "")
            tipos  = lugar.get("types", [])
            status = lugar.get("business_status", "OPERATIONAL")

            # Aplicar filtros
            if not es_negocio_valido(nombre, tipos, status):
                filtrados += 1
                callback_log(f"   [FILTRADO] {nombre}")
                continue

            pid = lugar.get("place_id", "")
            det = obtener_detalle(pid)

            # Buscar correo en web (en segundo plano ya que puede tardar)
            correo = buscar_correo_en_web(det.get("sitio_web", ""))

            resultados.append({
                "place_id":  pid,
                "nombre":    nombre,
                "direccion": lugar.get("formatted_address", ""),
                "telefono":  det.get("telefono", ""),
                "sitio_web": det.get("sitio_web", ""),
                "correo":    correo,
                "rating":    lugar.get("rating", 0),
                "resenas":   lugar.get("user_ratings_total", 0),
                "lat":       lugar.get("geometry", {}).get("location", {}).get("lat", 0),
                "lng":       lugar.get("geometry", {}).get("location", {}).get("lng", 0),
                "ciudad":    ciudad,
                "giro":      giro,
            })

        next_token = data.get("next_page_token")
        pagina += 1
        if not next_token:
            break

    # Guardar en DB
    conn = get_conn()
    c = conn.cursor()
    nuevos = 0
    for r in resultados:
        try:
            c.execute("""
                INSERT OR IGNORE INTO prospectos
                (place_id,nombre,direccion,telefono,sitio_web,correo,rating,resenas,lat,lng,ciudad,giro,fecha_add)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)
            """, (r["place_id"], r["nombre"], r["direccion"], r["telefono"],
                  r["sitio_web"], r["correo"], r["rating"], r["resenas"], r["lat"], r["lng"],
                  r["ciudad"], r["giro"], datetime.datetime.now().strftime("%Y-%m-%d %H:%M")))
            if conn.total_changes:
                nuevos += 1
        except Exception as e:
            callback_log(f"! DB error: {e}")
    conn.commit()
    conn.close()

    callback_log(f"OK — {len(resultados)} validos, {filtrados} filtrados, {nuevos} nuevos guardados")
    callback_done(resultados)

    callback_log(f"✦ Completado — {len(resultados)} encontrados, {nuevos} nuevos guardados")
    callback_done(resultados)


def obtener_detalle(place_id):
    url = "https://maps.googleapis.com/maps/api/place/details/json"
    params = {
        "place_id": place_id,
        "fields": "formatted_phone_number,website",
        "key": API_KEY,
        "language": "es"
    }
    try:
        resp = requests.get(url, params=params, timeout=8)
        data = resp.json().get("result", {})
        return {
            "telefono":  data.get("formatted_phone_number", ""),
            "sitio_web": data.get("website", ""),
        }
    except:
        return {"telefono": "", "sitio_web": ""}


def get_street_view_url(lat, lng, w=400, h=250):
    return (f"https://maps.googleapis.com/maps/api/streetview"
            f"?size={w}x{h}&location={lat},{lng}&key={API_KEY}")


def corregir_telefono(tel):
    """Normaliza teléfono mexicano a formato +52XXXXXXXXXX."""
    digits = "".join(c for c in tel if c.isdigit())
    if digits.startswith("52") and len(digits) >= 12:
        return "+" + digits
    if len(digits) == 10:
        return "+52" + digits
    return "+" + digits if digits else tel


# ─────────────────────────────────────────────
#  UTILIDADES UI
# ─────────────────────────────────────────────
def label(parent, text, size=13, weight="normal", color=None, **kw):
    return ctk.CTkLabel(
        parent, text=text,
        font=ctk.CTkFont(family=FUENTE_CUERPO, size=size, weight=weight),
        text_color=color or COLORES["white"], **kw
    )


def label_mono(parent, text, size=11, color=None, **kw):
    """Etiqueta con fuente monoespaciada para datos tecnicos."""
    return ctk.CTkLabel(
        parent, text=text,
        font=ctk.CTkFont(family=FUENTE_MONO, size=size),
        text_color=color or COLORES["grey"], **kw
    )


def btn(parent, text, cmd, color=None, fg=None, w=None, **kw):
    """Boton con estilo minimal — borde sutil por defecto."""
    _color = color or COLORES["bg3"]
    _fg    = fg    or COLORES["white"]
    b = ctk.CTkButton(
        parent, text=text, command=cmd,
        fg_color=_color,
        hover_color=COLORES["bg4"],
        border_width=1,
        border_color=COLORES["border2"],
        text_color=_fg,
        font=ctk.CTkFont(family=FUENTE_MONO, size=10, weight="bold"),
        corner_radius=2, height=34,
        width=w or 0, **kw
    )
    return b


def btn_acento(parent, text, cmd, w=None, **kw):
    """Boton primario con acento cian."""
    b = ctk.CTkButton(
        parent, text=text, command=cmd,
        fg_color=COLORES["bg3"],
        hover_color=COLORES["bg4"],
        border_width=1,
        border_color=COLORES["acento"],
        text_color=COLORES["acento"],
        font=ctk.CTkFont(family=FUENTE_MONO, size=10, weight="bold"),
        corner_radius=2, height=34,
        width=w or 0, **kw
    )
    return b


def tag_label(parent, text, color=None):
    """Etiqueta pequenia tipo badge/chip."""
    c = color or COLORES["grey2"]
    f = ctk.CTkFrame(parent, fg_color=c, corner_radius=2)
    ctk.CTkLabel(
        f, text=text,
        font=ctk.CTkFont(family=FUENTE_MONO, size=9),
        text_color=COLORES["grey"], padx=6, pady=1
    ).pack()
    return f


def separador(parent, color=None):
    f = ctk.CTkFrame(parent, height=1, fg_color=color or COLORES["border"])
    f.pack(fill="x", pady=6)
    return f


def entry(parent, placeholder="", w=None, **kw):
    """Entry estandarizado con estilo dark."""
    return ctk.CTkEntry(
        parent,
        placeholder_text=placeholder,
        fg_color=COLORES["bg3"],
        border_color=COLORES["border2"],
        border_width=1,
        text_color=COLORES["white"],
        placeholder_text_color=COLORES["grey2"],
        corner_radius=2,
        height=36,
        font=ctk.CTkFont(family=FUENTE_CUERPO, size=12),
        width=w or 0, **kw
    )


# ─────────────────────────────────────────────
#  VENTANA PRINCIPAL
# ─────────────────────────────────────────────
class MancioApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("dark-blue")

        self.title("Mancio CRM v5.0")
        self.geometry("1360x860")
        self.minsize(1100, 700)
        self.configure(fg_color=COLORES["bg"])

        init_db()
        self._build_ui()
        self.cargar_tabla_crm()

    # ── ESTRUCTURA PRINCIPAL ──
    def _build_ui(self):
        self._build_header()
        self.tabs = ctk.CTkTabview(
            self, fg_color=COLORES["bg2"],
            segmented_button_fg_color=COLORES["bg"],
            segmented_button_selected_color=COLORES["bg3"],
            segmented_button_selected_hover_color=COLORES["bg4"],
            segmented_button_unselected_color=COLORES["bg"],
            segmented_button_unselected_hover_color=COLORES["bg2"],
            text_color=COLORES["acento"],
            text_color_disabled=COLORES["grey2"],
            corner_radius=0,
            border_width=0,
        )
        self.tabs.pack(fill="both", expand=True, padx=0, pady=0)
        self.tabs.add("  BUSQUEDA  ")
        self.tabs.add("  CRM  ")
        self.tabs.add("  SEGUIMIENTO  ")
        self.tabs.add("  DASHBOARD  ")

        self._build_tab_busqueda(self.tabs.tab("  BUSQUEDA  "))
        self._build_tab_crm(self.tabs.tab("  CRM  "))
        self._build_tab_seguimiento(self.tabs.tab("  SEGUIMIENTO  "))
        self._build_tab_dashboard(self.tabs.tab("  DASHBOARD  "))

    def _build_header(self):
        h = ctk.CTkFrame(self, fg_color=COLORES["bg"], height=52, corner_radius=0)
        h.pack(fill="x")
        h.pack_propagate(False)

        # Linea acento debajo del header
        ctk.CTkFrame(h, height=1, fg_color=COLORES["border"]).pack(side="bottom", fill="x")

        # Indicador acento izquierda
        ctk.CTkFrame(h, width=3, fg_color=COLORES["acento"], corner_radius=0).pack(side="left", fill="y", padx=(0,0))

        label(h, "MANCIO", size=15, weight="bold",
              color=COLORES["white"]).pack(side="left", padx=(16,8), pady=14)
        label(h, "CRM", size=11,
              color=COLORES["acento"]).pack(side="left", pady=14)
        label(h, "v5.0", size=10,
              color=COLORES["grey2"]).pack(side="left", padx=(4,0), pady=14)

        # Derecha — info sistema
        label(h, "INGENIERIA DE PROCESOS APLICADA",
              size=9, color=COLORES["grey2"]).pack(side="right", padx=20)

    def _build_tab_busqueda(self, parent):
        parent.configure(fg_color=COLORES["bg"])

        # Panel izquierdo — formulario
        left = ctk.CTkFrame(parent, fg_color=COLORES["bg2"], width=300, corner_radius=0)
        left.pack(side="left", fill="y")
        left.pack_propagate(False)

        # Linea borde derecha del panel
        ctk.CTkFrame(left, width=1, fg_color=COLORES["border"]).pack(side="right", fill="y")

        inner = ctk.CTkFrame(left, fg_color="transparent")
        inner.pack(fill="both", expand=True, padx=0)

        # Cabecera seccion
        hdr = ctk.CTkFrame(inner, fg_color=COLORES["bg3"], height=42, corner_radius=0)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)
        ctk.CTkFrame(hdr, height=1, fg_color=COLORES["border"]).pack(side="bottom", fill="x")
        label_mono(hdr, "// NUEVA_BUSQUEDA", size=10,
                   color=COLORES["acento"]).pack(side="left", padx=16, pady=11)

        pad = {"padx": 20, "pady": 0}

        ctk.CTkFrame(inner, height=20, fg_color="transparent").pack()

        label(inner, "Ciudad", size=10, color=COLORES["grey"]).pack(anchor="w", **pad)
        ctk.CTkFrame(inner, height=4, fg_color="transparent").pack()
        self.inp_ciudad = entry(inner, "Queretaro, CDMX, Monterrey...")
        self.inp_ciudad.pack(fill="x", **pad)

        ctk.CTkFrame(inner, height=14, fg_color="transparent").pack()

        label(inner, "Giro de negocio", size=10, color=COLORES["grey"]).pack(anchor="w", **pad)
        ctk.CTkFrame(inner, height=4, fg_color="transparent").pack()
        self.inp_giro = entry(inner, "clinicas dentales, gimnasios...")
        self.inp_giro.pack(fill="x", **pad)

        ctk.CTkFrame(inner, height=20, fg_color="transparent").pack()

        self.btn_buscar = btn_acento(inner, "BUSCAR PROSPECTOS  ->", self._iniciar_busqueda)
        self.btn_buscar.pack(fill="x", padx=20)

        separador(inner)

        # Log
        log_hdr = ctk.CTkFrame(inner, fg_color="transparent")
        log_hdr.pack(fill="x", padx=20, pady=(4,6))
        label_mono(log_hdr, "// LOG", size=9, color=COLORES["grey2"]).pack(side="left")

        self.log_box = ctk.CTkTextbox(
            inner,
            fg_color=COLORES["bg3"],
            text_color=COLORES["grey"],
            font=ctk.CTkFont(family=FUENTE_MONO, size=10),
            corner_radius=2,
            border_width=1,
            border_color=COLORES["border"],
            wrap="word", state="disabled"
        )
        self.log_box.pack(fill="both", expand=True, padx=20, pady=(0,20))

        # Panel derecho — resultados
        right = ctk.CTkFrame(parent, fg_color=COLORES["bg"], corner_radius=0)
        right.pack(side="left", fill="both", expand=True)

        top_bar = ctk.CTkFrame(right, fg_color=COLORES["bg3"], height=42, corner_radius=0)
        top_bar.pack(fill="x")
        top_bar.pack_propagate(False)
        ctk.CTkFrame(top_bar, height=1, fg_color=COLORES["border"]).pack(side="bottom", fill="x")
        label_mono(top_bar, "// RESULTADOS", size=10,
                   color=COLORES["grey"]).pack(side="left", padx=20, pady=11)
        self.lbl_total_busq = label_mono(top_bar, "0 prospectos", size=10,
                                         color=COLORES["acento"])
        self.lbl_total_busq.pack(side="right", padx=20)

        self.tabla_busq = self._make_tabla(
            right,
            cols=["Nombre", "Ciudad", "Giro", "Telefono", "Rating", "Resenas", "Web"],
            widths=[240, 120, 130, 130, 70, 80, 200]
        )

    def _iniciar_busqueda(self):
        ciudad = self.inp_ciudad.get().strip()
        giro   = self.inp_giro.get().strip()
        if not ciudad or not giro:
            messagebox.showwarning("Mancio", "Ingresa ciudad y giro de negocio.")
            return

        self.btn_buscar.configure(state="disabled", text="  Buscando...")
        self._log_clear()
        self._log(f"Iniciando búsqueda: {giro} en {ciudad}")

        threading.Thread(
            target=buscar_prospectos,
            args=(ciudad, giro, self._log, self._on_busqueda_done),
            daemon=True
        ).start()

    def _on_busqueda_done(self, resultados):
        self.after(0, lambda: self._actualizar_tabla_busq(resultados))
        self.after(0, lambda: self.btn_buscar.configure(state="normal", text="  BUSCAR PROSPECTOS →"))
        self.after(0, self.cargar_tabla_crm)
        self.after(0, self.cargar_tabla_seguimiento)

    def _actualizar_tabla_busq(self, datos):
        self.tabla_busq.delete(*self.tabla_busq.get_children())
        for d in datos:
            self.tabla_busq.insert("", "end", values=(
                d["nombre"], d["ciudad"], d["giro"],
                d["telefono"], d["rating"], d["resenas"], d["sitio_web"]
            ))
        self.lbl_total_busq.configure(text=f"{len(datos)} prospectos")

    def _log(self, msg):
        def _do():
            self.log_box.configure(state="normal")
            self.log_box.insert("end", msg + "\n")
            self.log_box.see("end")
            self.log_box.configure(state="disabled")
        self.after(0, _do)

    def _log_clear(self):
        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.configure(state="disabled")

    def _build_tab_crm(self, parent):
        parent.configure(fg_color=COLORES["bg"])
        self._sel_id = None

        # Barra superior
        top = ctk.CTkFrame(parent, fg_color=COLORES["bg3"], height=44, corner_radius=0)
        top.pack(fill="x")
        top.pack_propagate(False)
        ctk.CTkFrame(top, height=1, fg_color=COLORES["border"]).pack(side="bottom", fill="x")

        label_mono(top, "// CLASIFICADOR", size=10,
                   color=COLORES["grey"]).pack(side="left", padx=20, pady=12)

        btn(top, "EXPORTAR .XLSX", self._exportar_excel, w=150).pack(side="right", padx=12, pady=6)

        # Buscar
        self.inp_buscar_crm = entry(top, "buscar...", w=200)
        self.inp_buscar_crm.pack(side="right", padx=8, pady=6)
        self.inp_buscar_crm.bind("<KeyRelease>", lambda e: self.cargar_tabla_crm())

        # Filtro
        self.filtro_var = tk.StringVar(value="Todos")
        opciones = ["Todos", "Verde", "Azul", "Amarillo", "Negro", "Sin"]
        self.filtro_menu = ctk.CTkOptionMenu(
            top, values=opciones, variable=self.filtro_var,
            command=lambda _: self.cargar_tabla_crm(),
            fg_color=COLORES["bg3"],
            button_color=COLORES["border2"],
            button_hover_color=COLORES["bg4"],
            dropdown_fg_color=COLORES["bg2"],
            dropdown_hover_color=COLORES["bg4"],
            text_color=COLORES["white"],
            width=120, height=32, corner_radius=2
        )
        self.filtro_menu.pack(side="right", padx=4, pady=6)
        label_mono(top, "filtro:", size=9, color=COLORES["grey2"]).pack(side="right", padx=(12,0), pady=6)

        # Layout principal
        body = ctk.CTkFrame(parent, fg_color=COLORES["bg"], corner_radius=0)
        body.pack(fill="both", expand=True)

        # Tabla
        tabla_frame = ctk.CTkFrame(body, fg_color=COLORES["bg"], corner_radius=0)
        tabla_frame.pack(side="left", fill="both", expand=True)

        self.tabla_crm = self._make_tabla(
            tabla_frame,
            cols=["#", "Nombre", "Ciudad", "Telefono", "Rating", "Estado", "Fecha"],
            widths=[40, 240, 130, 140, 70, 120, 130],
            select_cmd=self._on_crm_select
        )

        # Panel lateral
        self.panel_lat = ctk.CTkFrame(body, fg_color=COLORES["bg2"], width=340, corner_radius=0)
        self.panel_lat.pack(side="right", fill="y")
        self.panel_lat.pack_propagate(False)
        ctk.CTkFrame(self.panel_lat, width=1, fg_color=COLORES["border"]).pack(side="left", fill="y")
        self._build_panel_lateral()

        # Barra de clasificacion (abajo)
        self._build_barra_clasificacion(parent)

    def _build_panel_lateral(self):
        p = self.panel_lat
        pad = {"padx": 18}

        # Cabecera panel
        phdr = ctk.CTkFrame(p, fg_color=COLORES["bg3"], height=42, corner_radius=0)
        phdr.pack(fill="x")
        phdr.pack_propagate(False)
        ctk.CTkFrame(phdr, height=1, fg_color=COLORES["border"]).pack(side="bottom", fill="x")
        label_mono(phdr, "// DETALLE", size=10, color=COLORES["grey"]).pack(side="left", padx=16, pady=11)

        # Scroll interior
        scroll_panel = ctk.CTkScrollableFrame(
            p, fg_color="transparent", corner_radius=0,
            scrollbar_button_color=COLORES["bg3"],
            scrollbar_button_hover_color=COLORES["bg4"],
        )
        scroll_panel.pack(fill="both", expand=True)
        p = scroll_panel  # apuntar al frame scrollable

        # Street View
        self.sv_label = ctk.CTkLabel(
            p, text="Selecciona un prospecto",
            fg_color=COLORES["bg3"], width=302, height=155,
            text_color=COLORES["grey2"], corner_radius=0,
            font=ctk.CTkFont(family=FUENTE_MONO, size=10)
        )
        self.sv_label.pack(pady=(14,0), **pad)

        # Nombre y direccion
        ctk.CTkFrame(p, height=10, fg_color="transparent").pack()
        self.lbl_nombre_lat = label(p, "—", size=13, weight="bold")
        self.lbl_nombre_lat.pack(anchor="w", padx=18)
        self.lbl_dir_lat = label(p, "—", size=10, color=COLORES["grey"], wraplength=280)
        self.lbl_dir_lat.pack(anchor="w", padx=18, pady=(2,0))

        separador(p, COLORES["border"])

        # Correo autodetectado
        correo_hdr = ctk.CTkFrame(p, fg_color="transparent")
        correo_hdr.pack(fill="x", padx=18)
        label_mono(correo_hdr, "correo:", size=9, color=COLORES["grey2"]).pack(side="left")
        self.lbl_correo_status = label_mono(correo_hdr, "", size=9, color=COLORES["verde"])
        self.lbl_correo_status.pack(side="right")
        ctk.CTkFrame(p, height=4, fg_color="transparent").pack()
        self.inp_correo = entry(p, "correo@empresa.com")
        self.inp_correo.pack(fill="x", **pad)
        ctk.CTkFrame(p, height=6, fg_color="transparent").pack()
        bf_correo = ctk.CTkFrame(p, fg_color="transparent")
        bf_correo.pack(fill="x", **pad)
        btn(bf_correo, "GUARDAR", self._guardar_correo, w=130).pack(side="left", padx=(0,6))
        btn(bf_correo, "BUSCAR EN WEB", self._buscar_correo_web, w=152).pack(side="left")

        separador(p, COLORES["border"])

        # Acciones — Web y WhatsApp
        label_mono(p, "acciones:", size=9, color=COLORES["grey2"]).pack(anchor="w", **pad)
        ctk.CTkFrame(p, height=6, fg_color="transparent").pack()
        bf1 = ctk.CTkFrame(p, fg_color="transparent")
        bf1.pack(fill="x", **pad)
        btn(bf1, "WEB", self._abrir_web, w=130).pack(side="left", padx=(0,6))
        btn(bf1, "WHATSAPP", self._abrir_whatsapp,
            color=COLORES["bg3"], fg=COLORES["verde"], w=145).pack(side="left")

        # Redes sociales
        ctk.CTkFrame(p, height=6, fg_color="transparent").pack()
        bf2 = ctk.CTkFrame(p, fg_color="transparent")
        bf2.pack(fill="x", **pad)
        btn(bf2, "INSTAGRAM", self._abrir_instagram,
            color=COLORES["bg3"], fg="#e1306c", w=130).pack(side="left", padx=(0,6))
        btn(bf2, "FACEBOOK", self._abrir_facebook,
            color=COLORES["bg3"], fg="#1877f2", w=145).pack(side="left")

        ctk.CTkFrame(p, height=6, fg_color="transparent").pack()
        bf3 = ctk.CTkFrame(p, fg_color="transparent")
        bf3.pack(fill="x", **pad)
        btn(bf3, "GOOGLE MAPS", self._abrir_maps,
            color=COLORES["bg3"], fg="#34a853", w=130).pack(side="left", padx=(0,6))
        btn(bf3, "LINKEDIN", self._abrir_linkedin,
            color=COLORES["bg3"], fg="#0a66c2", w=145).pack(side="left")

        separador(p, COLORES["border"])

        # Borrar prospecto
        btn(p, "ELIMINAR PROSPECTO", self._eliminar_prospecto,
            color=COLORES["bg3"], fg=COLORES["rojo"]).pack(fill="x", **pad)

        separador(p, COLORES["border"])

        # Webhook Make.com
        label_mono(p, "// MAKE.COM", size=9, color=COLORES["grey2"]).pack(anchor="w", **pad)
        ctk.CTkFrame(p, height=6, fg_color="transparent").pack()
        self.inp_webhook = entry(p, "https://hook.make.com/...")
        self.inp_webhook.pack(fill="x", **pad)
        ctk.CTkFrame(p, height=6, fg_color="transparent").pack()
        btn_acento(p, "DISPARAR SECUENCIA  ->", self._disparar_webhook).pack(fill="x", padx=18, pady=(0,16))

    def _buscar_correo_web(self):
        """Busca el correo en el sitio web del prospecto seleccionado."""
        if not self._sel_id:
            return
        web = getattr(self, "_crm_data", {}).get("web", "")
        if not web:
            self.lbl_correo_status.configure(text="sin sitio web", text_color=COLORES["grey"])
            return
        self.lbl_correo_status.configure(text="buscando...", text_color=COLORES["amarillo"])

        def _buscar():
            correo = buscar_correo_en_web(web)
            def _done():
                if correo:
                    self.inp_correo.delete(0, "end")
                    self.inp_correo.insert(0, correo)
                    self.lbl_correo_status.configure(text="encontrado", text_color=COLORES["verde"])
                else:
                    self.lbl_correo_status.configure(text="no encontrado", text_color=COLORES["rojo"])
            self.after(0, _done)
        threading.Thread(target=_buscar, daemon=True).start()

    def _abrir_instagram(self):
        nombre = getattr(self, "_crm_data", {}).get("nombre", "")
        if nombre:
            query = nombre.replace(" ", "+")
            webbrowser.open(f"https://www.instagram.com/explore/search/?q={query}")

    def _abrir_facebook(self):
        nombre = getattr(self, "_crm_data", {}).get("nombre", "")
        if nombre:
            query = nombre.replace(" ", "+")
            webbrowser.open(f"https://www.facebook.com/search/pages/?q={query}")

    def _abrir_maps(self):
        data = getattr(self, "_crm_data", {})
        lat, lng = data.get("lat"), data.get("lng")
        if lat and lng:
            webbrowser.open(f"https://maps.google.com/?q={lat},{lng}")

    def _abrir_linkedin(self):
        nombre = getattr(self, "_crm_data", {}).get("nombre", "")
        if nombre:
            query = nombre.replace(" ", "+")
            webbrowser.open(f"https://www.linkedin.com/search/results/companies/?keywords={query}")

    def _eliminar_prospecto(self):
        if not self._sel_id:
            messagebox.showinfo("Mancio", "Selecciona un prospecto primero.")
            return
        conn = get_conn()
        c = conn.cursor()
        c.execute("SELECT nombre FROM prospectos WHERE id=?", (self._sel_id,))
        row = c.fetchone()
        conn.close()
        nombre = row[0] if row else "este prospecto"
        confirm = messagebox.askyesno("Mancio", f"Eliminar permanentemente: {nombre}?")
        if not confirm:
            return
        conn = get_conn()
        conn.execute("DELETE FROM bitacora WHERE prospecto_id=?", (self._sel_id,))
        conn.execute("DELETE FROM prospectos WHERE id=?", (self._sel_id,))
        conn.commit()
        conn.close()
        self._sel_id = None
        self.lbl_nombre_lat.configure(text="—")
        self.lbl_dir_lat.configure(text="—")
        self.cargar_tabla_crm()
        self.cargar_tabla_seguimiento()
        self._actualizar_dashboard()

    def _build_barra_clasificacion(self, parent):
        bar = ctk.CTkFrame(parent, fg_color=COLORES["bg2"], height=50, corner_radius=0)
        bar.pack(fill="x", side="bottom")
        ctk.CTkFrame(bar, height=1, fg_color=COLORES["border"]).pack(side="top", fill="x")

        label_mono(bar, "CLASIFICAR:", size=9, color=COLORES["grey2"]).pack(side="left", padx=16, pady=16)

        colores_btn = {
            "Verde":    COLORES["verde"],
            "Azul":     COLORES["azul"],
            "Amarillo": COLORES["amarillo"],
            "Negro":    COLORES["grey"],
        }
        for estado, info in ESTADOS.items():
            if estado == "Sin":
                continue
            c_acento = colores_btn.get(estado, COLORES["white"])
            b = ctk.CTkButton(
                bar, text=info["label"],
                command=lambda e=estado: self._clasificar(e),
                fg_color=COLORES["bg3"],
                hover_color=COLORES["bg4"],
                border_width=1,
                border_color=c_acento,
                text_color=c_acento,
                font=ctk.CTkFont(family=FUENTE_MONO, size=10, weight="bold"),
                corner_radius=2, height=32, width=155
            )
            b.pack(side="left", padx=4, pady=9)

        btn(bar, "DESHACER", self._deshacer, w=100).pack(side="right", padx=16, pady=9)

    def _build_tab_seguimiento(self, parent):
        parent.configure(fg_color=COLORES["bg"])
        self._seg_id = None

        top = ctk.CTkFrame(parent, fg_color=COLORES["bg3"], height=42, corner_radius=0)
        top.pack(fill="x")
        top.pack_propagate(False)
        ctk.CTkFrame(top, height=1, fg_color=COLORES["border"]).pack(side="bottom", fill="x")
        label_mono(top, "// EMBUDO DE VENTAS  /  SEGUIMIENTO", size=10,
                   color=COLORES["grey"]).pack(side="left", padx=20, pady=11)

        body = ctk.CTkFrame(parent, fg_color=COLORES["bg"], corner_radius=0)
        body.pack(fill="both", expand=True)

        # Tabla seguimiento
        left = ctk.CTkFrame(body, fg_color=COLORES["bg"], corner_radius=0)
        left.pack(side="left", fill="both", expand=True)

        self.tabla_seg = self._make_tabla(
            left,
            cols=["Nombre", "Ciudad", "Teléfono", "Estado", "Última interacción"],
            widths=[220, 120, 140, 120, 220],
            select_cmd=self._on_seg_select,
            dbl_cmd=self._abrir_expediente
        )

        # Panel expediente
        self.panel_exp = ctk.CTkFrame(body, fg_color=COLORES["bg2"], width=420, corner_radius=0)
        self.panel_exp.pack(side="right", fill="y")
        self.panel_exp.pack_propagate(False)
        ctk.CTkFrame(self.panel_exp, width=1, fg_color=COLORES["border"]).pack(side="left", fill="y")
        self._build_panel_expediente()

    def _build_panel_expediente(self):
        p = self.panel_exp
        pad = {"padx": 18}

        phdr = ctk.CTkFrame(p, fg_color=COLORES["bg3"], height=42, corner_radius=0)
        phdr.pack(fill="x")
        phdr.pack_propagate(False)
        ctk.CTkFrame(phdr, height=1, fg_color=COLORES["border"]).pack(side="bottom", fill="x")
        label_mono(phdr, "// EXPEDIENTE", size=10, color=COLORES["grey"]).pack(side="left", padx=16, pady=11)

        self.sv_seg = ctk.CTkLabel(
            p, text="Selecciona un prospecto",
            fg_color=COLORES["bg3"], width=382, height=150,
            text_color=COLORES["grey2"], corner_radius=0,
            font=ctk.CTkFont(family=FUENTE_MONO, size=10)
        )
        self.sv_seg.pack(pady=(14,0), **pad)

        ctk.CTkFrame(p, height=10, fg_color="transparent").pack()
        self.lbl_exp_nombre = label(p, "—", size=13, weight="bold")
        self.lbl_exp_nombre.pack(anchor="w", **pad)
        self.lbl_exp_tel = label(p, "—", size=10, color=COLORES["grey"])
        self.lbl_exp_tel.pack(anchor="w", padx=18, pady=(2,0))

        ctk.CTkFrame(p, height=8, fg_color="transparent").pack()
        bf = ctk.CTkFrame(p, fg_color="transparent")
        bf.pack(fill="x", **pad)
        btn(bf, "WHATSAPP", self._seg_whatsapp, fg=COLORES["verde"], w=130).pack(side="left", padx=(0,6))
        btn(bf, "WEB", self._seg_web, w=120).pack(side="left")

        ctk.CTkFrame(p, height=6, fg_color="transparent").pack()
        btn(p, "ELIMINAR PROSPECTO", self._eliminar_desde_seguimiento,
            color=COLORES["bg3"], fg=COLORES["rojo"]).pack(fill="x", **pad)

        separador(p, COLORES["border"])

        label_mono(p, "// NUEVA_INTERACCION", size=9, color=COLORES["grey2"]).pack(anchor="w", **pad)
        ctk.CTkFrame(p, height=6, fg_color="transparent").pack()

        fecha_frame = ctk.CTkFrame(p, fg_color="transparent")
        fecha_frame.pack(fill="x", **pad)
        label_mono(fecha_frame, "fecha:", size=9, color=COLORES["grey2"]).pack(side="left", padx=(0,8))
        self.inp_fecha = entry(fecha_frame, datetime.date.today().strftime("%Y-%m-%d"))
        self.inp_fecha.pack(side="left", fill="x", expand=True)
        self.inp_fecha.insert(0, datetime.date.today().strftime("%Y-%m-%d"))

        ctk.CTkFrame(p, height=6, fg_color="transparent").pack()
        self.seg_interaccion = ctk.CTkOptionMenu(
            p, values=INTERACCIONES,
            fg_color=COLORES["bg3"],
            button_color=COLORES["border2"],
            button_hover_color=COLORES["bg4"],
            dropdown_fg_color=COLORES["bg2"],
            dropdown_hover_color=COLORES["bg4"],
            text_color=COLORES["white"],
            height=34, corner_radius=2
        )
        self.seg_interaccion.pack(fill="x", **pad)

        ctk.CTkFrame(p, height=6, fg_color="transparent").pack()
        self.seg_notas = ctk.CTkTextbox(
            p, fg_color=COLORES["bg3"], text_color=COLORES["white"],
            corner_radius=2, height=70, border_width=1,
            border_color=COLORES["border"],
            font=ctk.CTkFont(family=FUENTE_CUERPO, size=12)
        )
        self.seg_notas.pack(fill="x", **pad)

        ctk.CTkFrame(p, height=6, fg_color="transparent").pack()
        btn_acento(p, "GUARDAR INTERACCION  ->", self._guardar_interaccion).pack(fill="x", **pad)

        separador(p, COLORES["border"])

        label_mono(p, "// HISTORIAL", size=9, color=COLORES["grey2"]).pack(anchor="w", **pad)
        ctk.CTkFrame(p, height=6, fg_color="transparent").pack()
        self.bitacora_box = ctk.CTkTextbox(
            p, fg_color=COLORES["bg3"], text_color=COLORES["grey"],
            corner_radius=2, border_width=1, border_color=COLORES["border"],
            font=ctk.CTkFont(family=FUENTE_MONO, size=10),
            state="disabled"
        )
        self.bitacora_box.pack(fill="both", expand=True, padx=18, pady=(0,18))

    def _build_tab_dashboard(self, parent):
        parent.configure(fg_color=COLORES["bg"])

        top = ctk.CTkFrame(parent, fg_color=COLORES["bg3"], height=42, corner_radius=0)
        top.pack(fill="x")
        top.pack_propagate(False)
        ctk.CTkFrame(top, height=1, fg_color=COLORES["border"]).pack(side="bottom", fill="x")
        label_mono(top, "// DASHBOARD  /  METRICAS", size=10,
                   color=COLORES["grey"]).pack(side="left", padx=20, pady=11)
        btn(top, "ACTUALIZAR", self._actualizar_dashboard, w=110).pack(side="right", padx=16, pady=6)

        self.dash_frame = ctk.CTkScrollableFrame(
            parent, fg_color=COLORES["bg"], corner_radius=0,
            scrollbar_button_color=COLORES["bg3"],
            scrollbar_button_hover_color=COLORES["bg4"],
        )
        self.dash_frame.pack(fill="both", expand=True)

        self._actualizar_dashboard()

    def _actualizar_dashboard(self):
        for w in self.dash_frame.winfo_children():
            w.destroy()

        conn = get_conn()
        c = conn.cursor()

        c.execute("SELECT estado, COUNT(*) FROM prospectos GROUP BY estado")
        por_estado = dict(c.fetchall())

        total    = sum(por_estado.values())
        verde    = por_estado.get("Verde", 0)
        azul     = por_estado.get("Azul", 0)
        amarillo = por_estado.get("Amarillo", 0)
        negro    = por_estado.get("Negro", 0)
        sin_cl   = por_estado.get("Sin", 0) + por_estado.get(None, 0)

        c.execute("SELECT interaccion, COUNT(*) FROM bitacora GROUP BY interaccion ORDER BY COUNT(*) DESC")
        interacciones = c.fetchall()

        c.execute("SELECT COUNT(*) FROM bitacora")
        total_int = c.fetchone()[0]

        c.execute("SELECT COUNT(DISTINCT prospecto_id) FROM bitacora")
        contactados = c.fetchone()[0]

        c.execute("SELECT COUNT(*) FROM bitacora WHERE interaccion LIKE '%GANADO%'")
        cerrados = c.fetchone()[0]
        conn.close()

        tasa_contacto = round((contactados / total * 100), 1) if total else 0
        tasa_cierre   = round((cerrados / contactados * 100), 1) if contactados else 0

        # ── KPI CARDS ──
        kpi_frame = ctk.CTkFrame(self.dash_frame, fg_color="transparent")
        kpi_frame.pack(fill="x", padx=20, pady=(20,0))

        kpis = [
            ("TOTAL",       str(total),           COLORES["grey"]),
            ("CONTACTADOS", str(contactados),      COLORES["acento"]),
            ("CLIENTES",    str(verde),            COLORES["verde"]),
            ("EN PROCESO",  str(azul),             COLORES["azul"]),
            ("POSIBLES",    str(amarillo),         COLORES["amarillo"]),
            ("CERRADOS",    str(cerrados),         COLORES["verde"]),
            ("T.CONTACTO",  f"{tasa_contacto}%",  COLORES["acento"]),
            ("T.CIERRE",    f"{tasa_cierre}%",     COLORES["verde"]),
        ]

        for i, (titulo, valor, color) in enumerate(kpis):
            card = ctk.CTkFrame(kpi_frame, fg_color=COLORES["bg2"],
                                corner_radius=2, width=145, height=100,
                                border_width=1, border_color=COLORES["border"])
            card.grid(row=0, column=i, padx=4, pady=0, sticky="nsew")
            card.grid_propagate(False)
            kpi_frame.grid_columnconfigure(i, weight=1)

            # Linea superior de color
            ctk.CTkFrame(card, height=2, fg_color=color, corner_radius=0).pack(fill="x")
            label(card, valor, size=28, weight="bold", color=color).pack(pady=(8,0))
            label_mono(card, titulo, size=8, color=COLORES["grey2"]).pack()

        # ── EMBUDO ──
        ctk.CTkFrame(self.dash_frame, height=16, fg_color="transparent").pack()
        sec = ctk.CTkFrame(self.dash_frame, fg_color=COLORES["bg2"],
                           corner_radius=2, border_width=1, border_color=COLORES["border"])
        sec.pack(fill="x", padx=20)

        shdr = ctk.CTkFrame(sec, fg_color=COLORES["bg3"], height=36, corner_radius=0)
        shdr.pack(fill="x")
        shdr.pack_propagate(False)
        label_mono(shdr, "// EMBUDO DE CONVERSION", size=9, color=COLORES["grey"]).pack(side="left", padx=14, pady=9)

        funnel = [
            ("Prospectos encontrados", total,              COLORES["grey"]),
            ("Clasificados activos",   verde+azul+amarillo, COLORES["acento"]),
            ("Contactados",            contactados,         COLORES["azul"]),
            ("Cerrados ganados",       cerrados,            COLORES["verde"]),
        ]
        for titulo, valor, color in funnel:
            pct = round((valor / total * 100), 1) if total else 0
            row = ctk.CTkFrame(sec, fg_color="transparent")
            row.pack(fill="x", padx=14, pady=4)
            label_mono(row, titulo, size=10, color=COLORES["grey"], width=210, anchor="w").pack(side="left")
            bar = ctk.CTkProgressBar(row, height=4, corner_radius=1,
                                     fg_color=COLORES["bg4"],
                                     progress_color=color)
            bar.pack(side="left", fill="x", expand=True, padx=10)
            bar.set(pct / 100)
            label_mono(row, f"{pct}%", size=9, color=color, width=40, anchor="w").pack(side="left")

        ctk.CTkFrame(sec, height=1, fg_color=COLORES["border"]).pack(fill="x", pady=8, padx=14)

        # ── DISTRIBUCION ──
        label_mono(sec, "// DISTRIBUCION_ESTADOS", size=9, color=COLORES["grey2"]).pack(anchor="w", padx=14, pady=(0,8))

        est_datos = [
            ("Verde    — Cliente Perfecto", verde,    COLORES["verde"]),
            ("Azul     — En Proceso",       azul,     COLORES["azul"]),
            ("Amarillo — Posible",          amarillo, COLORES["amarillo"]),
            ("Negro    — Descartado",       negro,    COLORES["negro"]),
            ("Sin      — Sin clasificar",   sin_cl,   COLORES["grey2"]),
        ]
        for titulo, valor, color in est_datos:
            row = ctk.CTkFrame(sec, fg_color="transparent")
            row.pack(fill="x", padx=14, pady=2)
            ctk.CTkLabel(row, text="▐", text_color=color,
                         font=ctk.CTkFont(family=FUENTE_MONO, size=10)).pack(side="left", padx=(0,8))
            label_mono(row, titulo, size=10, color=COLORES["grey"]).pack(side="left")
            label_mono(row, str(valor), size=10, color=color).pack(side="right")

        # ── INTERACCIONES ──
        if interacciones:
            ctk.CTkFrame(sec, height=1, fg_color=COLORES["border"]).pack(fill="x", pady=8, padx=14)
            label_mono(sec, f"// TOP_INTERACCIONES  [total: {total_int}]", size=9,
                       color=COLORES["grey2"]).pack(anchor="w", padx=14, pady=(0,8))
            for inter, cnt in interacciones[:8]:
                row = ctk.CTkFrame(sec, fg_color="transparent")
                row.pack(fill="x", padx=14, pady=2)
                label_mono(row, inter or "—", size=10, color=COLORES["grey"]).pack(side="left")
                label_mono(row, str(cnt), size=10, color=COLORES["white"]).pack(side="right")

        ctk.CTkFrame(sec, height=16, fg_color="transparent").pack()

    # ══════════════════════════════════════════
    #  LOGICA CRM
    # ══════════════════════════════════════════
    def cargar_tabla_crm(self):
        conn  = get_conn()
        c     = conn.cursor()
        filtro = self.filtro_var.get() if hasattr(self, "filtro_var") else "Todos"
        buscar = self.inp_buscar_crm.get().strip().lower() if hasattr(self, "inp_buscar_crm") else ""

        if filtro == "Todos":
            c.execute("SELECT id,nombre,ciudad,telefono,rating,estado,fecha_add FROM prospectos ORDER BY id DESC")
        else:
            c.execute("SELECT id,nombre,ciudad,telefono,rating,estado,fecha_add FROM prospectos WHERE estado=? ORDER BY id DESC", (filtro,))

        rows = c.fetchall()
        conn.close()

        if buscar:
            rows = [r for r in rows if buscar in (r[1] or "").lower() or buscar in (r[2] or "").lower()]

        self.tabla_crm.delete(*self.tabla_crm.get_children())
        for i, row in enumerate(rows, 1):
            rid, nombre, ciudad, tel, rating, estado, fecha = row
            color = ESTADOS.get(estado or "Sin", ESTADOS["Sin"])["color"]
            tag = f"est_{estado or 'Sin'}"
            self.tabla_crm.insert("", "end", iid=str(rid),
                                  values=(i, nombre, ciudad, tel, rating or "", estado or "Sin", fecha or ""),
                                  tags=(tag,))
            self.tabla_crm.tag_configure(tag, foreground=color)

    def _on_crm_select(self, event):
        sel = self.tabla_crm.selection()
        if not sel:
            return
        self._sel_id = int(sel[0])
        self._cargar_panel_lateral(self._sel_id)

    def _cargar_panel_lateral(self, pid):
        conn = get_conn()
        c = conn.cursor()
        c.execute("SELECT nombre,direccion,telefono,sitio_web,lat,lng,correo FROM prospectos WHERE id=?", (pid,))
        row = c.fetchone()
        conn.close()
        if not row:
            return
        nombre, dir_, tel, web, lat, lng, correo = row
        self.lbl_nombre_lat.configure(text=nombre or "—")
        self.lbl_dir_lat.configure(text=dir_ or "—")
        self.inp_correo.delete(0, "end")
        self.lbl_correo_status.configure(text="", text_color=COLORES["verde"])
        if correo:
            self.inp_correo.insert(0, correo)
            self.lbl_correo_status.configure(text="guardado", text_color=COLORES["verde"])
        # Street View async
        if lat and lng:
            threading.Thread(
                target=self._cargar_street_view,
                args=(lat, lng, self.sv_label),
                daemon=True
            ).start()
        self._crm_data = {"tel": tel, "web": web, "lat": lat, "lng": lng, "nombre": nombre}

    def _cargar_street_view(self, lat, lng, widget):
        try:
            url = get_street_view_url(lat, lng, 300, 170)
            data = urllib.request.urlopen(url, timeout=8).read()
            img = Image.open(io.BytesIO(data)).resize((300, 170))
            photo = ImageTk.PhotoImage(img)
            self.after(0, lambda: widget.configure(image=photo, text=""))
            widget._photo = photo
        except:
            self.after(0, lambda: widget.configure(text="Sin imagen disponible"))

    def _clasificar(self, estado):
        if not self._sel_id:
            messagebox.showinfo("Mancio", "Selecciona un prospecto primero.")
            return
        self._ultimo_estado = self._get_estado_actual(self._sel_id)
        conn = get_conn()
        conn.execute("UPDATE prospectos SET estado=? WHERE id=?", (estado, self._sel_id))
        conn.commit()
        conn.close()
        self.cargar_tabla_crm()
        self.cargar_tabla_seguimiento()

    def _get_estado_actual(self, pid):
        conn = get_conn()
        c = conn.cursor()
        c.execute("SELECT estado FROM prospectos WHERE id=?", (pid,))
        row = c.fetchone()
        conn.close()
        return row[0] if row else "Sin"

    def _deshacer(self):
        if not self._sel_id or not hasattr(self, "_ultimo_estado"):
            return
        conn = get_conn()
        conn.execute("UPDATE prospectos SET estado=? WHERE id=?",
                     (self._ultimo_estado, self._sel_id))
        conn.commit()
        conn.close()
        self.cargar_tabla_crm()

    def _guardar_correo(self):
        if not self._sel_id:
            return
        correo = self.inp_correo.get().strip()
        conn = get_conn()
        conn.execute("UPDATE prospectos SET correo=? WHERE id=?", (correo, self._sel_id))
        conn.commit()
        conn.close()
        messagebox.showinfo("Mancio", "Correo guardado ✦")

    def _abrir_web(self):
        web = getattr(self, "_crm_data", {}).get("web", "")
        if web:
            webbrowser.open(web)

    def _abrir_whatsapp(self):
        tel = getattr(self, "_crm_data", {}).get("tel", "")
        if tel:
            numero = corregir_telefono(tel).replace("+", "")
            webbrowser.open(f"https://wa.me/{numero}")

    def _disparar_webhook(self):
        if not self._sel_id:
            messagebox.showinfo("Mancio", "Selecciona un prospecto primero.")
            return
        url = self.inp_webhook.get().strip()
        if not url:
            messagebox.showwarning("Mancio", "Ingresa la URL del webhook de Make.com.")
            return

        conn = get_conn()
        c = conn.cursor()
        c.execute("SELECT nombre,correo,telefono,ciudad,giro FROM prospectos WHERE id=?",
                  (self._sel_id,))
        row = c.fetchone()
        conn.close()

        if not row:
            return
        nombre, correo, telefono, ciudad, giro = row
        payload = {
            "nombre":   nombre,
            "correo":   correo,
            "telefono": telefono,
            "ciudad":   ciudad,
            "giro":     giro,
            "origen":   "Mancio CRM v5.0"
        }
        try:
            r = requests.post(url, json=payload, timeout=10)
            if r.status_code in (200, 201, 202):
                messagebox.showinfo("Mancio", f"✦ Secuencia disparada para {nombre}")
            else:
                messagebox.showerror("Mancio", f"Error: {r.status_code} — {r.text[:200]}")
        except Exception as e:
            messagebox.showerror("Mancio", f"Error de conexión: {e}")

    def _exportar_excel(self):
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile="mancio_prospectos.xlsx"
        )
        if not path:
            return

        conn = get_conn()
        c = conn.cursor()
        c.execute("SELECT nombre,ciudad,giro,telefono,correo,sitio_web,rating,resenas,estado,fecha_add FROM prospectos ORDER BY estado, nombre")
        rows = c.fetchall()
        conn.close()

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Prospectos Mancio"

        headers = ["Nombre","Ciudad","Giro","Teléfono","Correo","Sitio Web","Rating","Reseñas","Estado","Fecha"]
        header_fill = PatternFill("solid", fgColor="0a0a0a")
        header_font = Font(color="FFFFFF", bold=True, name="Segoe UI", size=10)

        for col, h in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=h)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")

        estado_colors = {
            "Verde": "22c55e", "Azul": "3b82f6",
            "Amarillo": "f59e0b", "Negro": "6b7280", "Sin": "333333"
        }
        for row_idx, row in enumerate(rows, 2):
            for col_idx, val in enumerate(row, 1):
                cell = ws.cell(row=row_idx, column=col_idx, value=val)
                cell.font = Font(name="Segoe UI", size=10)
            estado = row[8] or "Sin"
            color = estado_colors.get(estado, "333333")
            for col_idx in range(1, len(headers)+1):
                ws.cell(row=row_idx, column=col_idx).fill = PatternFill("solid", fgColor=color if col_idx == 9 else "1a1a1a")
                ws.cell(row=row_idx, column=col_idx).font = Font(name="Segoe UI", size=10,
                    color="000000" if col_idx == 9 and estado in ("Verde","Amarillo") else "CCCCCC")

        for col in ws.columns:
            max_len = max((len(str(cell.value or "")) for cell in col), default=10)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 45)

        wb.save(path)
        messagebox.showinfo("Mancio", f"✦ Excel exportado:\n{path}")

    # ══════════════════════════════════════════
    #  LÓGICA SEGUIMIENTO
    # ══════════════════════════════════════════
    def cargar_tabla_seguimiento(self):
        conn = get_conn()
        c = conn.cursor()
        c.execute("""
            SELECT p.id, p.nombre, p.ciudad, p.telefono, p.estado,
                   (SELECT b.interaccion FROM bitacora b
                    WHERE b.prospecto_id=p.id ORDER BY b.id DESC LIMIT 1) as ultima
            FROM prospectos p
            WHERE p.estado IN ('Verde','Azul','Amarillo')
            ORDER BY p.estado, p.nombre
        """)
        rows = c.fetchall()
        conn.close()

        self.tabla_seg.delete(*self.tabla_seg.get_children())
        for row in rows:
            pid, nombre, ciudad, tel, estado, ultima = row
            color = ESTADOS.get(estado, ESTADOS["Sin"])["color"]
            tag = f"seg_{estado}"
            self.tabla_seg.insert("", "end", iid=str(pid),
                                  values=(nombre, ciudad, tel, estado, ultima or "Sin interacciones"),
                                  tags=(tag,))
            self.tabla_seg.tag_configure(tag, foreground=color)

    def _on_seg_select(self, event):
        sel = self.tabla_seg.selection()
        if not sel:
            return
        self._seg_id = int(sel[0])
        self._cargar_expediente(self._seg_id)

    def _abrir_expediente(self, event):
        sel = self.tabla_seg.selection()
        if sel:
            self._seg_id = int(sel[0])
            self._cargar_expediente(self._seg_id)

    def _cargar_expediente(self, pid):
        conn = get_conn()
        c = conn.cursor()
        c.execute("SELECT nombre,telefono,sitio_web,lat,lng FROM prospectos WHERE id=?", (pid,))
        row = c.fetchone()
        c.execute("SELECT fecha,interaccion,notas FROM bitacora WHERE prospecto_id=? ORDER BY id DESC", (pid,))
        hist = c.fetchall()
        conn.close()

        if not row:
            return
        nombre, tel, web, lat, lng = row
        self.lbl_exp_nombre.configure(text=nombre or "—")
        self.lbl_exp_tel.configure(text=tel or "—")
        self._seg_data = {"tel": tel, "web": web}

        if lat and lng:
            threading.Thread(
                target=self._cargar_street_view,
                args=(lat, lng, self.sv_seg),
                daemon=True
            ).start()

        # Bitácora
        self.bitacora_box.configure(state="normal")
        self.bitacora_box.delete("1.0", "end")
        if hist:
            for fecha, inter, notas in hist:
                self.bitacora_box.insert("end", f"[{fecha}]\n")
                self.bitacora_box.insert("end", f"  {inter}\n")
                if notas:
                    self.bitacora_box.insert("end", f"  → {notas}\n")
                self.bitacora_box.insert("end", "\n")
        else:
            self.bitacora_box.insert("end", "Sin interacciones registradas.")
        self.bitacora_box.configure(state="disabled")

    def _guardar_interaccion(self):
        if not self._seg_id:
            messagebox.showinfo("Mancio", "Selecciona un prospecto.")
            return
        fecha  = self.inp_fecha.get().strip() or datetime.date.today().strftime("%Y-%m-%d")
        inter  = self.seg_interaccion.get()
        notas  = self.seg_notas.get("1.0", "end").strip()

        conn = get_conn()
        conn.execute("INSERT INTO bitacora (prospecto_id,fecha,interaccion,notas) VALUES (?,?,?,?)",
                     (self._seg_id, fecha, inter, notas))
        conn.commit()
        conn.close()

        self.seg_notas.delete("1.0", "end")
        self._cargar_expediente(self._seg_id)
        self.cargar_tabla_seguimiento()
        self._actualizar_dashboard()

    def _seg_whatsapp(self):
        tel = getattr(self, "_seg_data", {}).get("tel", "")
        if tel:
            numero = corregir_telefono(tel).replace("+", "")
            webbrowser.open(f"https://wa.me/{numero}")

    def _seg_web(self):
        web = getattr(self, "_seg_data", {}).get("web", "")
        if web:
            webbrowser.open(web)

    def _eliminar_desde_seguimiento(self):
        if not self._seg_id:
            messagebox.showinfo("Mancio", "Selecciona un prospecto primero.")
            return
        conn = get_conn()
        c = conn.cursor()
        c.execute("SELECT nombre FROM prospectos WHERE id=?", (self._seg_id,))
        row = c.fetchone()
        conn.close()
        nombre = row[0] if row else "este prospecto"
        confirm = messagebox.askyesno("Mancio", f"Eliminar permanentemente: {nombre}?")
        if not confirm:
            return
        conn = get_conn()
        conn.execute("DELETE FROM bitacora WHERE prospecto_id=?", (self._seg_id,))
        conn.execute("DELETE FROM prospectos WHERE id=?", (self._seg_id,))
        conn.commit()
        conn.close()
        self._seg_id = None
        self.lbl_exp_nombre.configure(text="—")
        self.lbl_exp_tel.configure(text="—")
        self.bitacora_box.configure(state="normal")
        self.bitacora_box.delete("1.0", "end")
        self.bitacora_box.configure(state="disabled")
        self.cargar_tabla_crm()
        self.cargar_tabla_seguimiento()
        self._actualizar_dashboard()

    # ══════════════════════════════════════════
    #  HELPERS
    # ══════════════════════════════════════════
    def _make_tabla(self, parent, cols, widths, select_cmd=None, dbl_cmd=None):
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Mancio.Treeview",
            background=COLORES["bg2"],
            foreground=COLORES["white"],
            fieldbackground=COLORES["bg2"],
            borderwidth=0,
            rowheight=34,
            font=(FUENTE_MONO, 10)
        )
        style.configure("Mancio.Treeview.Heading",
            background=COLORES["bg3"],
            foreground=COLORES["grey2"],
            borderwidth=0, relief="flat",
            font=(FUENTE_MONO, 8, "bold")
        )
        style.map("Mancio.Treeview",
            background=[("selected", COLORES["bg4"])],
            foreground=[("selected", COLORES["acento"])]
        )

        frame = ctk.CTkFrame(parent, fg_color=COLORES["bg2"], corner_radius=0)
        frame.pack(fill="both", expand=True)

        scroll_y = ttk.Scrollbar(frame, orient="vertical")
        scroll_y.pack(side="right", fill="y")
        scroll_x = ttk.Scrollbar(frame, orient="horizontal")
        scroll_x.pack(side="bottom", fill="x")

        tree = ttk.Treeview(
            frame, columns=cols, show="headings",
            style="Mancio.Treeview",
            yscrollcommand=scroll_y.set,
            xscrollcommand=scroll_x.set,
            selectmode="browse"
        )
        scroll_y.config(command=tree.yview)
        scroll_x.config(command=tree.xview)

        for col, w in zip(cols, widths):
            tree.heading(col, text=col.upper(), anchor="w")
            tree.column(col, width=w, anchor="w", minwidth=40)

        tree.pack(fill="both", expand=True)

        if select_cmd:
            tree.bind("<<TreeviewSelect>>", select_cmd)
        if dbl_cmd:
            tree.bind("<Double-1>", dbl_cmd)

        return tree


# ─────────────────────────────────────────────
#  ARRANQUE
# ─────────────────────────────────────────────
if __name__ == "__main__":
    app = MancioApp()
    app.mainloop()
