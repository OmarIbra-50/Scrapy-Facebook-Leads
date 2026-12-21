import os
import sys
import io
import json
import math
import time
import random
import re
import csv
import queue
import socket
import shutil
import sqlite3
import hashlib
import threading
import subprocess
import webbrowser
import unicodedata
from datetime import datetime, timedelta
from urllib.parse import quote, urlparse, parse_qs, unquote

import numpy as np
import requests
import customtkinter as ctk
from tkinter import ttk, messagebox, Canvas
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.edge.options import Options
from PIL import Image

try:
    from rapidocr_onnxruntime import RapidOCR
    OCR_OK = True
except ImportError:
    OCR_OK = False

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    OPENPYXL_OK = True
except ImportError:
    OPENPYXL_OK = False

ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")

if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

RESULTS_DIR = os.path.join(BASE_DIR, "resultados")
EVIDENCIAS_DIR = os.path.join(RESULTS_DIR, "evidencias")
DB_PATH = os.path.join(RESULTS_DIR, "resultados.db")
CSV_PATH = os.path.join(RESULTS_DIR, "resultados.csv")
XLSX_PATH = os.path.join(RESULTS_DIR, "resultados.xlsx")
CONFIG_PATH = os.path.join(BASE_DIR, "config.json")
CUENTAS_PATH = os.path.join(BASE_DIR, "cuentas.json")
COOKIES_PATH = os.path.join(RESULTS_DIR, "cookies_backup.json")

RESERVADAS = {
    "feed", "discover", "explore", "search", "create", "joins",
    "notifications", "your_groups", "invites", "highlights",
    "categories", "posts", "members", "about", "media", "files",
    "events", "people"
}

OCR_ENGINE = RapidOCR() if OCR_OK else None
OCR_LOCK = threading.Lock()


class StopScraping(Exception):
    pass


def normalizar_texto(texto: str) -> str:
    if not texto:
        return ""
    t = unicodedata.normalize("NFKD", str(texto))
    t = t.encode("ascii", "ignore").decode("utf-8")
    return t.lower().strip()


# ==========================================================
# CLASIFICACIÓN AUTOMÁTICA POR CATEGORÍA
# ==========================================================
CATEGORIAS_REGLAS = [
    ("Empleo", [
        "empleo", "empleos", "trabajo", "vacante", "vacantes", "contratando",
        "sueldo", "buscamos", "reclut", "postula", "postulate", "cv", "curriculum",
        "medio tiempo", "tiempo completo", "oportunidad laboral", "analista",
        "asesor", "vendedor", "chofer", "operador", "auxiliar", "recepcionista",
        "guardia", "mesero", "bolsa de trabajo"
    ]),
    ("Renta / Inmuebles", [
        "renta", "rento", "departamento", "casa en venta", "cuarto", "habitacion",
        "inmueble", "terreno", "local comercial", "alquiler", "arrendamiento",
        "se renta", "en renta", "amueblado"
    ]),
    ("Comida / Restaurante", [
        "comida", "desayuno", "desayunos", "menu", "pedido", "pedidos",
        "tacos", "pizza", "antojitos", "hamburguesa", "hot dog", "pastel",
        "panaderia", "cafe", "tamales", "pozole", "buffet", "alitas", "sushi",
        "ordenes", "domicilio", "reposteria"
    ]),
    ("Ropa / Moda", [
        "ropa", "vestido", "vestidos", "zapatos", "tenis", "blusa", "pantalon",
        "playera", "chamarra", "boutique", "moda", "liquidacion", "talla",
        "calzado", "bolsa", "accesorios"
    ]),
    ("Autos / Servicios", [
        "auto", "carro", "camioneta", "moto", "refaccion", "refacciones",
        "mecanico", "taller", "servicio", "reparacion", "plomero",
        "electricista", "flete", "mudanza", "limpieza", "herreria",
        "carpinteria", "pintura", "soldadura"
    ]),
    ("Mascotas", [
        "mascota", "perro", "cachorro", "gato", "gatito", "veterinaria",
        "adopcion", "criadero", "alimento para"
    ]),
    ("Salud / Belleza", [
        "belleza", "unas", "maquillaje", "estetica", "masaje", "spa",
        "consultorio", "dental", "dentista", "salud", "terapia", "nutriologo"
    ]),
    ("Ventas / Compras", [
        "venta", "ventas", "vendo", "compro", "precio", "oferta",
        "promocion", "remate", "articulo", "producto", "envio", "mayoreo",
        "menudeo", "catalogo"
    ]),
]

PLANTILLAS_DEFECTO = {
    "General": "Hola, vi tu publicación en Facebook y me interesa más información. ¿Me puedes apoyar?",
    "Empleo": "Hola, vi la vacante que publicaste en Facebook. Me gustaría postularme y enviar mi CV.",
    "Ventas / Compras": "Hola, vi tu publicación y quisiera preguntar si aún está disponible y el precio.",
    "Renta / Inmuebles": "Hola, vi tu publicación del inmueble y me interesa saber más detalles.",
    "Comida / Restaurante": "Hola, me interesa hacer un pedido. ¿Me compartes el menú y formas de pago?",
    "Ropa / Moda": "Hola, vi tu publicación de ropa y me interesa cotizar. ¿Tienes disponibilidad?",
    "Autos / Servicios": "Hola, vi tu publicación y quisiera pedir informes sobre el servicio/producto.",
    "Mascotas": "Hola, vi tu publicación sobre mascotas y me gustaría tener más información.",
    "Salud / Belleza": "Hola, vi tu publicación y quisiera agendar o preguntar costos.",
}


def clasificar_categoria(texto: str) -> str:
    if not texto:
        return "General"
    t = normalizar_texto(texto)
    mejor = ("General", 0)
    for cat, palabras in CATEGORIAS_REGLAS:
        score = 0
        for p in palabras:
            pn = normalizar_texto(p)
            if pn in t:
                score += 1
        if score > mejor[1]:
            mejor = (cat, score)
    return mejor[0]


def cargar_config():
    data = {
        "plantillas": dict(PLANTILLAS_DEFECTO),
        "max_minutos": 0,
        "pausa_larga_cada": 5,
        "pausa_larga_min": 15,
        "pausa_larga_max": 35,
        "usar_ia_mensaje": True,
        "ia_api_key": "",
    }
    if os.path.exists(CONFIG_PATH):
        try:
            with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                saved = json.load(f)
            if isinstance(saved, dict):
                data["plantillas"].update(saved.get("plantillas", {}))
                for k in ("max_minutos", "pausa_larga_cada", "pausa_larga_min", "pausa_larga_max", "usar_ia_mensaje", "ia_api_key"):
                    if k in saved:
                        data[k] = saved[k]
        except Exception:
            pass
    return data


def guardar_config(data):
    try:
        with open(CONFIG_PATH, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def cargar_cuentas():
    defaults = [
        {
            "id": "cuenta_1",
            "nombre": "Cuenta Ibrahim",
            "port": 9222,
            "profile_dir": "EdgeProfile_Cuenta1",
            "proxy": "",
            "keywords": ["Ventas", "Compras", "Servicios", "Rentas", "Empleos"],
            "locations": ["Merida", "Cancun", "CDMX"],
            "termino": "WhatsApp",
            "max_scrolls": 5,
            "max_posts": 30,
            "max_grupos": 3,
            "max_ocr": 10,
            "enabled": True,
        },
        {
            "id": "cuenta_2",
            "nombre": "Cuenta 2",
            "port": 9223,
            "profile_dir": "EdgeProfile_Cuenta2",
            "proxy": "",
            "keywords": ["Ropa", "Comida", "Mascotas", "Autos", "Salud"],
            "locations": ["Monterrey", "Puebla", "Guadalajara"],
            "termino": "WhatsApp",
            "max_scrolls": 5,
            "max_posts": 30,
            "max_grupos": 3,
            "max_ocr": 10,
            "enabled": True,
        },
        {
            "id": "cuenta_3",
            "nombre": "Cuenta 3",
            "port": 9224,
            "profile_dir": "EdgeProfile_Cuenta3",
            "proxy": "",
            "keywords": ["Ofertas", "Empleo", "Cursos", "Eventos", "Reparaciones"],
            "locations": ["Tijuana", "Leon", "Queretaro"],
            "termino": "WhatsApp",
            "max_scrolls": 5,
            "max_posts": 30,
            "max_grupos": 3,
            "max_ocr": 10,
            "enabled": True,
        },
    ]
    if os.path.exists(CUENTAS_PATH):
        try:
            with open(CUENTAS_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, list) and data:
                for c in data:
                    c.setdefault("proxy", "")
                return data
        except Exception:
            pass
    return defaults


def guardar_cuentas(cuentas):
    try:
        with open(CUENTAS_PATH, "w", encoding="utf-8") as f:
            json.dump(cuentas, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


# ==========================================================
# NORMALIZACIÓN, FILTRO DE BASURA Y TELÉFONOS
# ==========================================================
CONTEXTO_CONTACTO_PALABRAS = (
    "whats", "whatsapp", "wsp", "wa.me", "telefono", "teléfono", "tel", "cel",
    "celular", "llama", "llamar", "pedido", "pedidos", "informes", "información",
    "informacion", "contacto", "cita", "citas", "reserva", "orden", "encargo",
    "más info", "mas info", "contáctanos", "contactanos", "escríbeme", "escribeme",
    "manda mensaje", "inbox", "domicilio"
)

PREFIJOS_MX_VALIDOS = {
    "55", "33", "81", "99", "98", "96", "95", "94", "93", "92", "91", "89",
    "87", "86", "84", "83", "82", "79", "78", "77", "76", "75", "74", "73",
    "72", "71", "69", "68", "67", "66", "64", "62", "61", "59", "56", "52",
    "49", "48", "47", "46", "45", "44", "43", "42", "41", "39", "38", "37",
    "35", "34", "32", "31", "29", "28", "27", "26", "24", "23", "22", "21"
}


def es_telefono_basura(tel10: str, contexto: str = "", es_ocr: bool = False) -> bool:
    if not tel10 or len(tel10) != 10 or not tel10.isdigit():
        return True
    if len(set(tel10)) <= 3:
        return True
    if tel10 in ("0000000000", "1111111111", "1234567890", "0123456789"):
        return True

    ctx = normalizar_texto(contexto)
    if re.search(r'\b(c\.?p\.?|codigo postal)\s*:?\s*' + tel10, ctx):
        return True
    if re.search(r'\b(19[5-9]\d|20[0-2]\d)\b', tel10) and re.search(r'\b(año|ano|desde|desde el|vigencia)\b', ctx):
        return True
    if any(k in ctx for k in ["clabe", "cuenta bancaria", "tarjeta", "bbva", "banorte", "santander", "spei", "transferencia"]):
        if len(re.findall(r'\d', ctx)) > 12:
            return True

    prefijo = tel10[:2]
    hay_contexto = any(p in ctx for p in CONTEXTO_CONTACTO_PALABRAS)

    if es_ocr:
        if prefijo not in PREFIJOS_MX_VALIDOS and not hay_contexto:
            return True
        if not hay_contexto and prefijo.startswith(("19", "20")):
            return True
        if not hay_contexto:
            if "$" in ctx or "pesos" in ctx or "precio" in ctx:
                return True
    else:
        if not hay_contexto and any(k in ctx for k in ["$", "pesos", "precio", "mxn"]) and prefijo not in PREFIJOS_MX_VALIDOS:
            return True

    return False


def limpiar_link_wa(url: str) -> str:
    if not url:
        return ""
    try:
        u = url.strip()
        ul = u.lower()
        if "chat.whatsapp.com/" in ul:
            parsed = urlparse(u)
            partes = [x for x in parsed.path.split("/") if x]
            if partes:
                return f"https://chat.whatsapp.com/{partes[0]}"
        if "wa.me/" in ul:
            parsed = urlparse(u)
            partes = [x for x in parsed.path.split("/") if x]
            if partes:
                tel = normalizar_telefono(partes[0])
                if tel:
                    return f"https://wa.me/52{tel}"
        if "api.whatsapp.com/send" in ul or "whatsapp.com/send" in ul:
            tel = extraer_telefono_de_link(u)
            if tel:
                return f"https://wa.me/52{tel}"
        if len(u) > 220:
            return u[:220]
        return u
    except Exception:
        return url


def normalizar_telefono(tel_str: str):
    if not tel_str:
        return None
    digits = re.sub(r'\D', '', str(tel_str))
    if len(digits) == 13 and digits.startswith("521"):
        digits = digits[3:]
    elif len(digits) == 12 and digits.startswith("52"):
        digits = digits[2:]
    elif len(digits) == 11 and digits.startswith("1"):
        digits = digits[1:]

    if len(digits) == 10:
        if len(set(digits)) <= 2:
            return None
        if digits.startswith("000") or digits[3:6] == "000":
            return None
        return digits
    return None


def extraer_telefono_de_link(url: str):
    if not url:
        return None
    u = url.lower()
    try:
        parsed = urlparse(url)
        qs = parse_qs(parsed.query)
        if "phone" in qs and qs["phone"]:
            return normalizar_telefono(qs["phone"][0])
        if "wa.me" in u:
            partes = [x for x in parsed.path.split("/") if x]
            if partes:
                return normalizar_telefono(partes[0])
    except Exception:
        pass
    m = re.search(r'(?:phone=|wa\.me/)(\+?\d{10,13})', url, re.IGNORECASE)
    if m:
        return normalizar_telefono(m.group(1))
    return None


def extraer_telefonos_de_texto(texto: str, es_ocr: bool = False):
    encontrados = set()
    if not texto:
        return encontrados

    texto_norm = texto.replace("O", "0").replace("o", "0").replace("|", "1")
    texto_norm = re.sub(r'[ \t]+', ' ', texto_norm)
    texto_norm = re.sub(r'\n+', ' ', texto_norm)

    def agregar(tel_candidate, contexto_local):
        tel = normalizar_telefono(tel_candidate)
        if not tel:
            return
        if es_telefono_basura(tel, contexto_local, es_ocr=es_ocr):
            return
        encontrados.add(tel)

    p334 = re.compile(
        r'(?<!\d)(?:\+?52[\s\-\.]*)?(?:1[\s\-\.]*)?\(?(\d{3})\)?[\s\-\.]*(\d{3})[\s\-\.]*(\d{4})(?!\d)'
    )
    for m in p334.finditer(texto_norm):
        start = max(0, m.start() - 60)
        end = min(len(texto_norm), m.end() + 60)
        agregar("".join(m.groups()), texto_norm[start:end])

    p244 = re.compile(
        r'(?<!\d)(?:\+?52[\s\-\.]*)?(?:1[\s\-\.]*)?\(?(\d{2})\)?[\s\-\.]*(\d{4})[\s\-\.]*(\d{4})(?!\d)'
    )
    for m in p244.finditer(texto_norm):
        d1, d2, d3 = m.groups()
        if d2.startswith("20") and d3.startswith("20"):
            continue
        start = max(0, m.start() - 60)
        end = min(len(texto_norm), m.end() + 60)
        agregar(d1 + d2 + d3, texto_norm[start:end])

    p10 = re.compile(r'(?<!\d)(?:\+?52)?(\d{10})(?!\d)')
    for m in p10.finditer(texto_norm):
        start = max(0, m.start() - 60)
        end = min(len(texto_norm), m.end() + 60)
        agregar(m.group(1), texto_norm[start:end])

    return encontrados


def formatear_telefono(tel10: str) -> str:
    if tel10 and len(tel10) == 10:
        return f"{tel10[:3]} {tel10[3:6]} {tel10[6:]}"
    return tel10 or ""


def telefono_a_wa_link(tel10: str) -> str:
    return f"https://wa.me/52{tel10}"


def ocr_a_imagen_pil(pil_img: Image.Image, log_err=None) -> str:
    if not OCR_OK or OCR_ENGINE is None:
        return ""
    try:
        pil_rgb = pil_img.convert("RGB")
        w, h = pil_rgb.size
        if max(w, h) < 900:
            factor = 2.0 if max(w, h) < 500 else 1.5
            pil_rgb = pil_rgb.resize((int(w * factor), int(h * factor)), Image.LANCZOS)

        arr = np.array(pil_rgb)
        with OCR_LOCK:
            resultado, _ = OCR_ENGINE(arr)
        if not resultado:
            return ""
        textos = []
        for item in resultado:
            if len(item) >= 2 and item[1]:
                textos.append(str(item[1]))
        return "\n".join(textos)
    except Exception as e:
        if log_err:
            log_err(f"⚠️ Error OCR: {e}")
        return ""


def validar_link_whatsapp(url: str, proxy: str = ""):
    if not url:
        return ("", "")
    url = limpiar_link_wa(url)
    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/124.0.0.0 Safari/537.36"
        )
    }
    proxies = {}
    if proxy:
        proxies = {"http": proxy, "https": proxy}
    u = url.lower()
    try:
        if "chat.whatsapp.com" in u:
            r = requests.get(url, headers=headers, timeout=8, allow_redirects=True, proxies=proxies or None)
            text = r.text.lower()
            if r.status_code >= 400 or any(k in text for k in [
                "revoked", "no longer", "inválido", "invalid", "expirado", "couldn't find"
            ]):
                return ("❌ Expirado/Inválido", f"HTTP {r.status_code}")
            title = ""
            m = re.search(r'<meta[^>]+property=["\']og:title["\'][^>]+content=["\']([^"\']+)["\']', r.text, re.I)
            if not m:
                m = re.search(r'<title[^>]*>(.*?)</title>', r.text, re.I | re.S)
            if m:
                title = re.sub(r'\s+', ' ', m.group(1)).strip()[:90]
                if "whatsapp group invite" in title.lower() and len(title) < 40:
                    title = ""
            return ("✅ Activo", title or "Enlace de grupo válido")

        elif "wa.me" in u or "api.whatsapp.com" in u:
            r = requests.get(url, headers=headers, timeout=8, allow_redirects=True, proxies=proxies or None)
            text = r.text.lower()
            if r.status_code >= 400 or "invalid" in text or "no válido" in text or "not on whatsapp" in text:
                return ("⚠️ Inválido / No WA", f"HTTP {r.status_code}")
            return ("✅ Activo", "Chat directo")

        return ("⚠️ No verificado", "")
    except Exception as e:
        return ("⚠️ No verificado", str(e)[:60])


# ==========================================================
# IA OPCIONAL PARA PERSONALIZAR MENSAJES
# ==========================================================
def extraer_resumen_contexto(contexto: str, categoria: str) -> str:
    if not contexto:
        return categoria
    limpio = re.sub(r'https?://\S+', '', contexto)
    limpio = re.sub(r'[\U00010000-\U0010ffff]', '', limpio)
    limpio = re.sub(r'\s+', ' ', limpio).strip()
    palabras = [w for w in limpio.split() if len(w) > 2]
    resumen = " ".join(palabras[:10])
    return resumen[:80] if resumen else categoria


def generar_mensaje_ia(contexto: str, categoria: str, plantilla_base: str, api_key: str = "") -> str:
    resumen = extraer_resumen_contexto(contexto, categoria)

    if api_key and api_key.strip().startswith("sk-"):
        try:
            prompt = (
                f"Escribe un mensaje corto de WhatsApp (máx 220 caracteres) en español mexicano, "
                f"amable y natural, para contactar a alguien que publicó esto en Facebook:\n"
                f"Categoría: {categoria}\nTexto: {contexto[:350]}\n"
                f"Debe mencionar brevemente de qué trata la publicación y pedir informes."
            )
            r = requests.post(
                "https://api.openai.com/v1/chat/completions",
                headers={"Authorization": f"Bearer {api_key.strip()}", "Content-Type": "application/json"},
                json={
                    "model": "gpt-4o-mini",
                    "messages": [{"role": "user", "content": prompt}],
                    "max_tokens": 90,
                    "temperature": 0.6,
                },
                timeout=8,
            )
            if r.status_code == 200:
                data = r.json()
                msg = data["choices"][0]["message"]["content"].strip().strip('"')
                if msg:
                    return msg
        except Exception:
            pass

    if resumen and resumen.lower() != normalizar_texto(categoria):
        return f"Hola 👋 Vi tu publicación sobre «{resumen}» y me interesa mucho. ¿Me compartes más información?"
    return plantilla_base or "Hola, vi tu publicación en Facebook y me interesa más información."


# ==========================================================
# EVIDENCIAS
# ==========================================================
def guardar_evidencia_imagen(pil_img: Image.Image, prefijo="img") -> str:
    try:
        os.makedirs(EVIDENCIAS_DIR, exist_ok=True)
        img_copy = pil_img.copy()
        img_copy.thumbnail((900, 900))
        if img_copy.mode in ("RGBA", "P"):
            img_copy = img_copy.convert("RGB")
        fname = f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{prefijo}_{random.randint(1000,9999)}.jpg"
        path = os.path.join(EVIDENCIAS_DIR, fname)
        img_copy.save(path, "JPEG", quality=82)
        return path
    except Exception:
        return ""


def guardar_evidencia_png(png_bytes: bytes, prefijo="post") -> str:
    try:
        if not png_bytes:
            return ""
        os.makedirs(EVIDENCIAS_DIR, exist_ok=True)
        pil_img = Image.open(io.BytesIO(png_bytes))
        return guardar_evidencia_imagen(pil_img, prefijo=prefijo)
    except Exception:
        return ""


# ==========================================================
# BASE DE DATOS, MÉTRICAS Y EXPORTACIÓN
# ==========================================================
class Storage:
    def __init__(self):
        os.makedirs(RESULTS_DIR, exist_ok=True)
        self.lock = threading.Lock()
        self.conn = sqlite3.connect(DB_PATH, check_same_thread=False)
        self._crear_tablas()
        self.reclasificar_todo()

    def _crear_tablas(self):
        with self.lock:
            cur = self.conn.cursor()
            cur.execute("PRAGMA table_info(hallazgos)")
            cols = [row[1] for row in cur.fetchall()]

            if not cols:
                cur.execute("""
                    CREATE TABLE IF NOT EXISTS hallazgos (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        fecha TEXT,
                        cuenta TEXT DEFAULT '',
                        keyword TEXT,
                        ubicacion TEXT,
                        grupo_nombre TEXT,
                        grupo_url TEXT,
                        miembros TEXT,
                        termino_busqueda TEXT,
                        wa_link TEXT,
                        telefono TEXT,
                        telefono_link TEXT,
                        wa_link_telefono TEXT,
                        origen TEXT,
                        contexto TEXT,
                        categoria TEXT DEFAULT 'General',
                        estado_link TEXT DEFAULT '',
                        info_wa TEXT DEFAULT '',
                        evidencia TEXT DEFAULT '',
                        UNIQUE(grupo_url, wa_link, telefono, telefono_link)
                    )
                """)
            else:
                for col, tipo in [
                    ("cuenta", "TEXT DEFAULT ''"),
                    ("telefono", "TEXT DEFAULT ''"),
                    ("telefono_link", "TEXT DEFAULT ''"),
                    ("wa_link_telefono", "TEXT DEFAULT ''"),
                    ("origen", "TEXT DEFAULT ''"),
                    ("contexto", "TEXT DEFAULT ''"),
                    ("categoria", "TEXT DEFAULT 'General'"),
                    ("estado_link", "TEXT DEFAULT ''"),
                    ("info_wa", "TEXT DEFAULT ''"),
                    ("evidencia", "TEXT DEFAULT ''"),
                ]:
                    if col not in cols:
                        cur.execute(f"ALTER TABLE hallazgos ADD COLUMN {col} {tipo}")

            cur.execute("""
                CREATE TABLE IF NOT EXISTS grupos_visitados (
                    grupo_url TEXT PRIMARY KEY,
                    fecha TEXT
                )
            """)
            self.conn.commit()

    def renombrar_cuenta(self, old_nombre: str, new_nombre: str):
        if not old_nombre or not new_nombre or old_nombre == new_nombre:
            return
        with self.lock:
            cur = self.conn.cursor()
            cur.execute("UPDATE hallazgos SET cuenta = ? WHERE cuenta = ?", (new_nombre, old_nombre))
            self.conn.commit()

    def reclasificar_todo(self):
        with self.lock:
            cur = self.conn.cursor()
            cur.execute("SELECT id, keyword, ubicacion, grupo_nombre, contexto, categoria FROM hallazgos")
            rows = cur.fetchall()
            cambios = 0
            for id_, kw, ub, grupo, ctx, cat in rows:
                texto = f"{kw or ''} {ub or ''} {grupo or ''} {ctx or ''}"
                nueva = clasificar_categoria(texto)
                if nueva != (cat or "General"):
                    cur.execute("UPDATE hallazgos SET categoria = ? WHERE id = ?", (nueva, id_))
                    cambios += 1
            if cambios:
                self.conn.commit()
            return cambios

    def grupo_ya_visitado(self, grupo_url: str) -> bool:
        with self.lock:
            cur = self.conn.cursor()
            cur.execute("SELECT 1 FROM grupos_visitados WHERE grupo_url = ?", (grupo_url,))
            return cur.fetchone() is not None

    def marcar_grupo_visitado(self, grupo_url: str):
        with self.lock:
            cur = self.conn.cursor()
            cur.execute(
                "INSERT OR IGNORE INTO grupos_visitados (grupo_url, fecha) VALUES (?, ?)",
                (grupo_url, datetime.now().isoformat(timespec="seconds")),
            )
            self.conn.commit()

    def limpiar_visitados(self):
        with self.lock:
            cur = self.conn.cursor()
            cur.execute("DELETE FROM grupos_visitados")
            self.conn.commit()

    def guardar_hallazgo(self, cuenta, keyword, ubicacion, grupo_nombre, grupo_url, miembros, termino,
                         wa_link="", telefono_ocr="", telefono_link="", wa_link_telefono="",
                         origen="", contexto="", categoria="General", estado_link="",
                         info_wa="", evidencia="") -> bool:
        wa_link = limpiar_link_wa(wa_link) if wa_link else ""
        wa_link_telefono = limpiar_link_wa(wa_link_telefono) if wa_link_telefono else ""
        with self.lock:
            cur = self.conn.cursor()
            try:
                cur.execute("""
                    INSERT INTO hallazgos
                    (fecha, cuenta, keyword, ubicacion, grupo_nombre, grupo_url, miembros, termino_busqueda,
                     wa_link, telefono, telefono_link, wa_link_telefono, origen, contexto,
                     categoria, estado_link, info_wa, evidencia)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, (
                    datetime.now().isoformat(timespec="seconds"),
                    cuenta or "", keyword, ubicacion, grupo_nombre, grupo_url, miembros, termino,
                    wa_link or "", telefono_ocr or "", telefono_link or "",
                    wa_link_telefono or "", origen or "", (contexto or "")[:300],
                    categoria or "General", estado_link or "", info_wa or "", evidencia or ""
                ))
                self.conn.commit()
                return True
            except sqlite3.IntegrityError:
                cur.execute("""
                    UPDATE hallazgos SET
                        contexto = COALESCE(NULLIF(?, ''), contexto),
                        categoria = CASE WHEN categoria IS NULL OR categoria IN ('', 'General') THEN ? ELSE categoria END,
                        evidencia = COALESCE(NULLIF(?, ''), evidencia),
                        estado_link = COALESCE(NULLIF(?, ''), estado_link),
                        info_wa = COALESCE(NULLIF(?, ''), info_wa),
                        wa_link_telefono = COALESCE(NULLIF(?, ''), wa_link_telefono),
                        cuenta = COALESCE(NULLIF(?, ''), cuenta)
                    WHERE grupo_url=? AND wa_link=? AND telefono=? AND telefono_link=?
                """, (
                    (contexto or "")[:300], categoria or "General", evidencia or "",
                    estado_link or "", info_wa or "", wa_link_telefono or "", cuenta or "",
                    grupo_url, wa_link or "", telefono_ocr or "", telefono_link or ""
                ))
                self.conn.commit()
                return False

    def actualizar_estado_link(self, wa_link: str, estado: str, info_wa: str):
        with self.lock:
            cur = self.conn.cursor()
            cur.execute("""
                UPDATE hallazgos
                SET estado_link = ?, info_wa = ?
                WHERE wa_link = ? OR wa_link_telefono = ?
            """, (estado, info_wa, wa_link, wa_link))
            self.conn.commit()

    def obtener_links_wa_distintos(self):
        with self.lock:
            cur = self.conn.cursor()
            cur.execute("""
                SELECT DISTINCT wa_link FROM hallazgos WHERE wa_link != ''
                UNION
                SELECT DISTINCT wa_link_telefono FROM hallazgos WHERE wa_link_telefono != ''
            """)
            return [row[0] for row in cur.fetchall() if row[0]]

    def obtener_hallazgos_por_cuenta(self, cuenta_nombre: str, limite=500):
        with self.lock:
            cur = self.conn.cursor()
            cur.execute("""
                SELECT fecha, keyword, ubicacion, grupo_nombre, miembros, categoria,
                       telefono, telefono_link, wa_link_telefono, wa_link,
                       estado_link, origen, contexto, evidencia
                FROM hallazgos
                WHERE cuenta = ?
                ORDER BY id DESC
                LIMIT ?
            """, (cuenta_nombre, limite))
            rows = cur.fetchall()
            resultado = []
            for row in rows:
                resultado.append({
                    "fecha": row[0] or "",
                    "keyword": row[1] or "",
                    "ubicacion": row[2] or "",
                    "grupo": row[3] or "",
                    "miembros": row[4] or "",
                    "categoria": row[5] or "General",
                    "telefono_ocr": row[6] or "",
                    "telefono_link": row[7] or "",
                    "wa_link": row[9] or row[8] or "",
                    "estado_link": row[10] or "",
                    "origen": row[11] or "",
                    "contexto": row[12] or "",
                    "evidencia": row[13] or ""
                })
            return resultado

    def obtener_leads_unicos(self):
        with self.lock:
            cur = self.conn.cursor()
            resultado = []

            def resolver_categoria(cat_sql, grupos_txt, ctx_txt, valor_txt=""):
                if cat_sql and cat_sql not in ("", "General"):
                    return cat_sql
                return clasificar_categoria(f"{valor_txt} {grupos_txt} {ctx_txt}")

            cur.execute("""
                SELECT telefono, wa_link_telefono, COUNT(*), GROUP_CONCAT(DISTINCT grupo_nombre),
                       MAX(contexto), MAX(categoria), MAX(estado_link), MAX(info_wa), MAX(evidencia),
                       GROUP_CONCAT(DISTINCT cuenta)
                FROM hallazgos
                WHERE telefono IS NOT NULL AND telefono != ''
                GROUP BY telefono
                ORDER BY COUNT(*) DESC, telefono ASC
            """)
            for tel, wa_link, veces, grupos, ctx, cat, estado, info, ev, cuentas in cur.fetchall():
                cat_final = resolver_categoria(cat, grupos, ctx, tel)
                resultado.append({
                    "tipo": "Teléfono (OCR)",
                    "valor": tel,
                    "link": wa_link or telefono_a_wa_link(re.sub(r'\D', '', tel)),
                    "categoria": cat_final,
                    "estado_link": estado or "",
                    "info_wa": info or "",
                    "veces": veces,
                    "grupos": grupos or "",
                    "contexto": ctx or "",
                    "evidencia": ev or "",
                    "cuentas": cuentas or ""
                })

            cur.execute("""
                SELECT telefono_link, wa_link_telefono, COUNT(*), GROUP_CONCAT(DISTINCT grupo_nombre),
                       MAX(contexto), MAX(categoria), MAX(estado_link), MAX(info_wa), MAX(evidencia),
                       GROUP_CONCAT(DISTINCT cuenta)
                FROM hallazgos
                WHERE telefono_link IS NOT NULL AND telefono_link != ''
                GROUP BY telefono_link
                ORDER BY COUNT(*) DESC, telefono_link ASC
            """)
            for tel, wa_link, veces, grupos, ctx, cat, estado, info, ev, cuentas in cur.fetchall():
                cat_final = resolver_categoria(cat, grupos, ctx, tel)
                resultado.append({
                    "tipo": "Teléfono (Link/Texto)",
                    "valor": tel,
                    "link": wa_link or telefono_a_wa_link(re.sub(r'\D', '', tel)),
                    "categoria": cat_final,
                    "estado_link": estado or "",
                    "info_wa": info or "",
                    "veces": veces,
                    "grupos": grupos or "",
                    "contexto": ctx or "",
                    "evidencia": ev or "",
                    "cuentas": cuentas or ""
                })

            cur.execute("""
                SELECT wa_link, COUNT(*), GROUP_CONCAT(DISTINCT grupo_nombre),
                       MAX(contexto), MAX(categoria), MAX(estado_link), MAX(info_wa), MAX(evidencia),
                       GROUP_CONCAT(DISTINCT cuenta)
                FROM hallazgos
                WHERE wa_link IS NOT NULL AND wa_link != ''
                GROUP BY wa_link
                ORDER BY COUNT(*) DESC
            """)
            for link, veces, grupos, ctx, cat, estado, info, ev, cuentas in cur.fetchall():
                cat_final = resolver_categoria(cat, grupos, ctx, link)
                resultado.append({
                    "tipo": "Link WhatsApp",
                    "valor": link,
                    "link": link,
                    "categoria": cat_final,
                    "estado_link": estado or "",
                    "info_wa": info or "",
                    "veces": veces,
                    "grupos": grupos or "",
                    "contexto": ctx or "",
                    "evidencia": ev or "",
                    "cuentas": cuentas or ""
                })
            return resultado

    def obtener_metricas_dashboard(self):
        with self.lock:
            cur = self.conn.cursor()

            cur.execute("SELECT COUNT(*) FROM hallazgos")
            total_registros = cur.fetchone()[0] or 0

            cur.execute("SELECT COUNT(*) FROM grupos_visitados")
            grupos_visitados = cur.fetchone()[0] or 0

            cur.execute("SELECT COUNT(DISTINCT telefono) FROM hallazgos WHERE telefono != ''")
            tels_ocr_unicos = cur.fetchone()[0] or 0

            cur.execute("SELECT COUNT(DISTINCT telefono_link) FROM hallazgos WHERE telefono_link != ''")
            tels_link_unicos = cur.fetchone()[0] or 0

            cur.execute("SELECT COUNT(DISTINCT wa_link) FROM hallazgos WHERE wa_link != ''")
            links_unicos = cur.fetchone()[0] or 0

            cur.execute("""
                SELECT
                    SUM(CASE WHEN estado_link LIKE '✅%' THEN 1 ELSE 0 END),
                    SUM(CASE WHEN estado_link LIKE '❌%' OR estado_link LIKE '⚠️%' THEN 1 ELSE 0 END),
                    SUM(CASE WHEN estado_link = '' OR estado_link IS NULL THEN 1 ELSE 0 END)
                FROM hallazgos
                WHERE wa_link != '' OR wa_link_telefono != ''
            """)
            row_est = cur.fetchone() or (0, 0, 0)
            links_activos = row_est[0] or 0
            links_expirados = row_est[1] or 0
            links_sin_verificar = row_est[2] or 0

            cur.execute("SELECT COALESCE(NULLIF(cuenta,''),'Sin cuenta'), COUNT(*) FROM hallazgos GROUP BY 1 ORDER BY 2 DESC")
            por_cuenta = cur.fetchall()

            cur.execute("SELECT COALESCE(NULLIF(ubicacion,''),'Sin ubicación'), COUNT(*) FROM hallazgos GROUP BY 1 ORDER BY 2 DESC LIMIT 12")
            por_ciudad = cur.fetchall()

            cur.execute("SELECT COALESCE(NULLIF(categoria,''),'General'), COUNT(*) FROM hallazgos GROUP BY 1 ORDER BY 2 DESC")
            por_categoria = cur.fetchall()

            cur.execute("SELECT COALESCE(NULLIF(origen,''),'Otro'), COUNT(*) FROM hallazgos GROUP BY 1 ORDER BY 2 DESC")
            por_origen = cur.fetchall()

            cur.execute("""
                SELECT grupo_nombre, MAX(cuenta), MAX(miembros), COUNT(*) as total,
                       SUM(CASE WHEN estado_link LIKE '✅%' THEN 1 ELSE 0 END) as activos,
                       SUM(CASE WHEN estado_link LIKE '❌%' THEN 1 ELSE 0 END) as expirados
                FROM hallazgos
                WHERE grupo_nombre != ''
                GROUP BY grupo_nombre
                ORDER BY total DESC
                LIMIT 15
            """)
            top_grupos = cur.fetchall()

            return {
                "total_registros": total_registros,
                "grupos_visitados": grupos_visitados,
                "tels_ocr_unicos": tels_ocr_unicos,
                "tels_link_unicos": tels_link_unicos,
                "links_unicos": links_unicos,
                "links_activos": links_activos,
                "links_expirados": links_expirados,
                "links_sin_verificar": links_sin_verificar,
                "por_cuenta": por_cuenta,
                "por_ciudad": por_ciudad,
                "por_categoria": por_categoria,
                "por_origen": por_origen,
                "top_grupos": top_grupos,
            }

    def exportar(self):
        with self.lock:
            cur = self.conn.cursor()
            cur.execute("""
                SELECT fecha, cuenta, keyword, ubicacion, grupo_nombre, grupo_url, miembros, termino_busqueda,
                       wa_link, telefono, telefono_link, wa_link_telefono, origen, contexto,
                       categoria, estado_link, info_wa, evidencia
                FROM hallazgos ORDER BY id ASC
            """)
            filas = cur.fetchall()

        with open(CSV_PATH, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow([
                "Fecha", "Cuenta", "Palabra clave", "Ubicación", "Grupo", "URL Grupo", "Miembros",
                "Término", "Link WhatsApp", "Teléfono (OCR)", "Teléfono (Link/Texto)",
                "Link wa.me", "Origen", "Contexto", "Categoría", "Estado Link", "Info WA", "Evidencia"
            ])
            w.writerows(filas)

        if OPENPYXL_OK:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Hallazgos"
            headers = [
                "Fecha", "Cuenta", "Palabra clave", "Ubicación", "Grupo", "URL Grupo", "Miembros",
                "Término", "Link WhatsApp", "Teléfono (OCR)", "Teléfono (Link/Texto)",
                "Link wa.me", "Origen", "Contexto", "Categoría", "Estado Link", "Info WA", "Evidencia"
            ]
            ws.append(headers)
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="1F4E78")
            for fila in filas:
                ws.append(list(fila))
            widths = [20, 16, 16, 16, 30, 36, 14, 14, 36, 18, 20, 34, 16, 45, 20, 20, 24, 40]
            for i, w in enumerate(widths, start=1):
                ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

            ws2 = wb.create_sheet("Leads_Unicos")
            headers2 = ["Tipo", "Teléfono / Link", "Link Acción", "Categoría", "Estado Link", "Info WA", "Veces", "Grupos", "Cuentas", "Contexto", "Evidencia"]
            ws2.append(headers2)
            for cell in ws2[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="1F6F43")
            for lead in self.obtener_leads_unicos():
                ws2.append([
                    lead["tipo"], lead["valor"], lead["link"], lead["categoria"],
                    lead["estado_link"], lead["info_wa"], lead["veces"],
                    lead["grupos"], lead["cuentas"], lead["contexto"], lead["evidencia"]
                ])
            widths2 = [20, 34, 36, 20, 20, 24, 10, 40, 24, 45, 40]
            for i, w in enumerate(widths2, start=1):
                ws2.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

            wb.save(XLSX_PATH)

    def cerrar(self):
        try:
            self.exportar()
        except Exception:
            pass
        with self.lock:
            try:
                self.conn.close()
            except Exception:
                pass


# ==========================================================
# FUNCIONES AUXILIARES
# ==========================================================
def es_url_grupo_valida(href: str) -> bool:
    if not href:
        return False
    try:
        p = urlparse(href)
        if not p.netloc.endswith("facebook.com"):
            return False
        partes = [x for x in p.path.split("/") if x]
        if len(partes) < 2 or partes[0] != "groups":
            return False
        slug = partes[1]
        if slug.isdigit():
            return True
        return slug.lower() not in RESERVADAS
    except Exception:
        return False


def url_grupo_limpia(href: str) -> str:
    p = urlparse(href)
    partes = [x for x in p.path.split("/") if x]
    return f"{p.scheme}://{p.netloc}/groups/{partes[1]}/"


def decodificar_link_facebook(href: str) -> str:
    if not href:
        return ""
    if "l.facebook.com/l.php" in href or "/l.php?u=" in href:
        try:
            parsed = urlparse(href)
            qs = parse_qs(parsed.query)
            if "u" in qs and qs["u"]:
                return unquote(qs["u"][0])
        except Exception:
            pass
    return href


def es_link_whatsapp(url: str) -> bool:
    u = (url or "").lower()
    return any(k in u for k in [
        "wa.me/", "chat.whatsapp.com/", "api.whatsapp.com",
        "whatsapp.com/send", "whatsapp.com/channel/"
    ])


def abrir_en_nueva_pestana(url: str):
    if not url:
        return
    rutas_edge = [
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    ]
    for ruta in rutas_edge:
        if os.path.exists(ruta):
            try:
                subprocess.Popen([ruta, url])
                return
            except Exception:
                pass
    webbrowser.open_new_tab(url)


def abrir_whatsapp_con_mensaje(tel10: str, mensaje: str):
    if not tel10:
        return False
    url = f"https://wa.me/52{tel10}?text={quote(mensaje or '')}"
    abrir_en_nueva_pestana(url)
    return True


def abrir_archivo_evidencia(path: str):
    if not path or not os.path.exists(path):
        return False
    try:
        os.startfile(path)
        return True
    except Exception:
        try:
            webbrowser.open_new_tab("file:///" + path.replace("\\", "/"))
            return True
        except Exception:
            return False


def puerto_abierto(host="127.0.0.1", port=9222) -> bool:
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            s.settimeout(0.5)
            return s.connect_ex((host, port)) == 0
    except Exception:
        return False


def encontrar_edge_exe():
    candidatos = [
        shutil.which("msedge"),
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    ]
    for c in candidatos:
        if c and os.path.exists(c):
            return c
    return ""


# ==========================================================
# SCRAPER DE FACEBOOK (UNA INSTANCIA POR CUENTA/HILO)
# ==========================================================
class FacebookScraper:
    def __init__(self, account_id, account_name, log_cb, result_cb, status_cb, alert_cb,
                 stop_event, pause_event, storage, debug_address="127.0.0.1:9222",
                 proxy="", validar_links=True, auto_pausa_bloqueo=True,
                 max_minutos=0, pausa_larga_cada=5, pausa_larga_min=15, pausa_larga_max=35):
        self.account_id = account_id
        self.account_name = account_name
        self.log = log_cb
        self.on_result = result_cb
        self.on_status = status_cb
        self.on_alert = alert_cb
        self.stop_event = stop_event
        self.pause_event = pause_event
        self.storage = storage
        self.debug_address = debug_address
        self.proxy = proxy or ""
        self.validar_links = validar_links
        self.auto_pausa_bloqueo = auto_pausa_bloqueo

        self.max_minutos = max_minutos
        self.pausa_larga_cada = pausa_larga_cada
        self.pausa_larga_min = pausa_larga_min
        self.pausa_larga_max = pausa_larga_max

        self.inicio_sesion = None
        self.grupos_procesados = 0
        self._feed_vacios_consec = 0
        self.time_limit_reached = False

        self.driver = None
        self.session = requests.Session()
        if self.proxy:
            self.session.proxies = {"http": self.proxy, "https": self.proxy}
        self._ocr_vistos = set()

    def _check_control(self):
        if self.inicio_sesion and self.max_minutos and self.max_minutos > 0 and not self.time_limit_reached:
            transcurrido = time.time() - self.inicio_sesion
            if transcurrido >= self.max_minutos * 60:
                self.time_limit_reached = True
                self.log(
                    f"\n⏱️ [{self.account_name}] Límite de sesión ({self.max_minutos} min) alcanzado. "
                    "Se guardará el grupo actual y luego se detendrá."
                )
                self.on_status("⏱️ Límite alcanzado (terminando grupo actual)...")

        while self.pause_event.is_set():
            if self.stop_event.is_set():
                raise StopScraping()
            time.sleep(0.4)
        if self.stop_event.is_set():
            raise StopScraping()

    def _sleep(self, segundos):
        if self.time_limit_reached:
            return
        fin = time.time() + segundos
        while time.time() < fin:
            self._check_control()
            if self.time_limit_reached:
                return
            time.sleep(0.25)

    def _ir_a(self, url):
        for intento in range(2):
            try:
                self.driver.get(url)
                self._sleep(random.uniform(1.8, 3.0))
                for _ in range(12):
                    try:
                        if self.driver.execute_script("return document.readyState") == "complete":
                            break
                    except Exception:
                        pass
                    self._sleep(0.5)
                return True
            except Exception as e:
                self.log(f"      ⚠️ Error navegando ({intento+1}/2): {e}")
                self._sleep(2)
        return False

    def _pagina_bloqueada(self):
        try:
            url = (self.driver.current_url or "").lower()
            if any(x in url for x in ["/login", "/checkpoint", "/recover", "/suspended"]):
                return f"Redirección a {url}"

            body = (self.driver.find_element(By.TAG_NAME, "body").text or "").lower()
            patrones = [
                "temporalmente bloqueado", "has alcanzado el límite",
                "cuenta suspendida", "confirmar tu identidad",
                "algo salió mal", "try again later", "inténtalo de nuevo más tarde",
                "iniciaste sesión", "log in to continue",
                "security check", "we suspended your account",
                "trying too often", "captcha", "verifica que eres humano",
                "este contenido no está disponible", "content isn't available"
            ]
            for pat in patrones:
                if pat in body:
                    return pat

            if self.driver.find_elements(By.XPATH, "//iframe[contains(@src,'captcha') or contains(@title,'captcha')]"):
                return "captcha iframe"
        except Exception:
            pass
        return ""

    def _manejar_bloqueo(self, motivo):
        self.log(f"      🚨 [{self.account_name}] RESTRICCIÓN/BLOQUEO: {motivo}")
        if self.auto_pausa_bloqueo:
            self.pause_event.set()
            self.log("      ⏸️ Solo esta cuenta fue PAUSADA automáticamente. Las demás continúan.")
            self.on_status("🚨 Restringida / Pausada (aislada)")
        self.on_alert(
            f"Restricción en {self.account_name}",
            f"Motivo: {motivo}\n\nEsta cuenta fue pausada automáticamente sin detener las demás.\n"
            "Revisa la ventana de Edge de esta cuenta y presiona 'Reanudar' cuando esté resuelto."
        )

    def _respaldar_cookies(self):
        try:
            cookies = self.driver.get_cookies()
            os.makedirs(RESULTS_DIR, exist_ok=True)
            with open(COOKIES_PATH, "w", encoding="utf-8") as f:
                json.dump({"cuenta": self.account_name, "cookies": cookies}, f, ensure_ascii=False, indent=2)
            self.log(f"🍪 Cookies respaldadas ({len(cookies)})")
        except Exception as e:
            self.log(f"⚠️ No se pudieron respaldar cookies: {e}")

    def conectar(self):
        self.log(f"Conectando a Edge en {self.debug_address}...")
        opts = Options()
        opts.add_experimental_option("debuggerAddress", self.debug_address)
        self.driver = webdriver.Edge(options=opts)
        handles = self.driver.window_handles
        if not handles:
            raise RuntimeError(f"[{self.account_name}] Edge está abierto pero no tiene pestañas.")
        self.driver.switch_to.window(handles[-1])
        try:
            ua = self.driver.execute_script("return navigator.userAgent;")
            self.session.headers.update({"User-Agent": ua})
            for c in self.driver.get_cookies():
                self.session.cookies.set(c["name"], c["value"], domain=c.get("domain"))
        except Exception:
            pass
        self._respaldar_cookies()
        self.log(f"✅ Conectado. Pestaña actual: {self.driver.current_url}")

        bloqueo = self._pagina_bloqueada()
        if bloqueo:
            self._manejar_bloqueo(bloqueo)

    def activar_grupos_publicos(self):
        try:
            switches = self.driver.find_elements(By.XPATH, "//*[@role='switch']")
            for sw in switches:
                try:
                    label = (sw.get_attribute("aria-label") or "").lower()
                    parent_text = ""
                    try:
                        parent_text = sw.find_element(By.XPATH, "..").text.lower()
                    except Exception:
                        pass
                    if any(t in label or t in parent_text for t in ["grupos públicos", "grupos publicos"]):
                        if sw.get_attribute("aria-checked") != "true":
                            self.driver.execute_script("arguments[0].click();", sw)
                            self.log("   ✅ Filtro 'Grupos públicos' activado.")
                            self._sleep(random.uniform(2.5, 3.8))
                        else:
                            self.log("   ℹ️ Filtro 'Grupos públicos' ya activo.")
                        return True
                except Exception:
                    continue
        except Exception as e:
            self.log(f"   ⚠️ Error activando filtro: {e}")
        return False

    def extraer_grupos(self):
        grupos = []
        vistos = set()
        enlaces = self.driver.find_elements(By.XPATH, "//a[@href]")
        for a in enlaces:
            href = a.get_attribute("href") or ""
            if not es_url_grupo_valida(href):
                continue
            base = url_grupo_limpia(href)
            if base in vistos:
                continue
            try:
                contenedor = a.find_element(By.XPATH, "./ancestor::div[@role='article'][1] | ./ancestor::div[2]")
                texto_tarjeta = contenedor.text or ""
            except Exception:
                texto_tarjeta = a.text or ""
            lineas = [l.strip() for l in texto_tarjeta.split("\n") if l.strip()]
            nombre = lineas[0] if lineas else (a.text or "").strip().split("\n")[0]
            miembros = "No visible"
            m = re.search(r'([\d.,]+\s*(?:mil|K|M)?\s*miembros?|[\d.,]+\s*members?)', texto_tarjeta, re.IGNORECASE)
            if m:
                miembros = m.group(1)
            vistos.add(base)
            grupos.append((nombre, base, miembros))
        return grupos

    def _clic_lupa_interna(self):
        try:
            inputs = self.driver.find_elements(
                By.XPATH,
                "//input[contains(@placeholder, 'Buscar en este grupo') or "
                "contains(@placeholder, 'Buscar en el grupo') or "
                "contains(@placeholder, 'Search this group') or "
                "contains(@aria-label, 'Buscar en este grupo')]"
            )
            for inp in inputs:
                if inp.is_displayed():
                    return True
        except Exception:
            pass

        try:
            tablists = self.driver.find_elements(By.XPATH, "//div[@role='tablist']")
            for tl in tablists:
                if not tl.is_displayed():
                    continue
                txt = tl.text or ""
                if any(p in txt for p in ["Archivos", "Multimedia", "Conversación", "Personas", "Eventos"]):
                    candidatos = tl.find_elements(
                        By.XPATH,
                        "./following::div[@role='button'][.//*[local-name()='svg']][1] | "
                        "./following-sibling::div[@role='button'][.//*[local-name()='svg']]"
                    )
                    for btn in candidatos[:3]:
                        if not btn.is_displayed():
                            continue
                        if btn.find_elements(By.XPATH, "./ancestor::div[@role='banner']"):
                            continue
                        self.driver.execute_script("arguments[0].click();", btn)
                        self.log("      [✓] Clic en lupa interna.")
                        return True
        except Exception:
            pass

        try:
            botones = self.driver.find_elements(
                By.XPATH,
                "//div[@role='button' and "
                "(contains(@aria-label, 'Buscar en este grupo') or "
                "contains(@aria-label, 'Buscar en el grupo') or "
                "contains(@aria-label, 'Search this group') or "
                "contains(@aria-label, 'Buscar') or contains(@aria-label, 'Search')) and "
                ".//*[local-name()='svg'] and not(ancestor::div[@role='banner'])]"
            )
            for btn in botones:
                if btn.is_displayed():
                    self.driver.execute_script("arguments[0].click();", btn)
                    self.log("      [✓] Clic en lupa interna (alternativa).")
                    return True
        except Exception:
            pass
        return False

    def _descargar_imagen_pil(self, img):
        src = (img.get_attribute("currentSrc")
               or img.get_attribute("src")
               or img.get_attribute("data-src") or "")
        if src.startswith("http"):
            try:
                r = self.session.get(src, timeout=12)
                if r.status_code == 200 and len(r.content) > 2000:
                    return Image.open(io.BytesIO(r.content))
            except Exception:
                pass
        try:
            self.driver.execute_script("arguments[0].scrollIntoView({block:'center'});", img)
            self._sleep(0.5)
            png = img.screenshot_as_png
            if png and len(png) > 1000:
                return Image.open(io.BytesIO(png))
        except Exception:
            pass
        return None

    def _ocr_en_imagenes(self, articulos, max_imagenes=10):
        telefonos_info = {}
        if not OCR_OK or OCR_ENGINE is None:
            self.log("      ⚠️ OCR no instalado.")
            return telefonos_info

        candidatas = []
        vistos_src = set()

        def agregar_img(img):
            try:
                if not img.is_displayed():
                    return
                rect = img.rect
                w, h = rect.get("width", 0), rect.get("height", 0)
                if w < 140 or h < 140:
                    return
                src = img.get_attribute("currentSrc") or img.get_attribute("src") or img.get_attribute("data-src") or ""
                if not src or src.startswith("data:") or src in vistos_src or src in self._ocr_vistos:
                    return
                vistos_src.add(src)
                candidatas.append((img, src))
            except Exception:
                pass

        if articulos:
            for art in articulos:
                try:
                    for img in art.find_elements(By.XPATH, ".//img"):
                        agregar_img(img)
                except Exception:
                    continue

        if not candidatas:
            try:
                for img in self.driver.find_elements(By.XPATH, "//div[@role='main']//img | //div[@role='feed']//img | //img"):
                    agregar_img(img)
            except Exception:
                pass

        if not candidatas:
            self.log("      ⚠️ No se encontraron imágenes nuevas grandes para OCR.")
            return telefonos_info

        self.log(f"      🖼️ Imágenes candidatas para OCR: {len(candidatas)} (máx {max_imagenes})")

        for idx, (img, src) in enumerate(candidatas[:max_imagenes], start=1):
            if self.stop_event.is_set() or self.time_limit_reached:
                self.log("      ⏱️ Deteniendo OCR y guardando lo encontrado hasta ahora...")
                break
            try:
                pil_img = self._descargar_imagen_pil(img)
                self._ocr_vistos.add(src)
                if pil_img is None:
                    continue
                texto_ocr = ocr_a_imagen_pil(pil_img, log_err=self.log)
                self.log(f"      🖼️ OCR {idx}/{min(len(candidatas), max_imagenes)} leído.")
                if texto_ocr:
                    preview = texto_ocr.replace("\n", " | ")[:250]
                    self.log(f"         🔤 Texto OCR: {preview[:160]}")
                    tels = extraer_telefonos_de_texto(texto_ocr, es_ocr=True)
                    if tels:
                        ev_path = guardar_evidencia_imagen(pil_img, prefijo="ocr")
                        for t in tels:
                            if t not in telefonos_info:
                                telefonos_info[t] = {"contexto": preview, "evidencia": ev_path}
                                self.log(f"         📞 [OCR] Teléfono válido: {formatear_telefono(t)}")
            except Exception as e:
                self.log(f"      ⚠️ Error OCR imagen {idx}: {e}")
                continue

        return telefonos_info

    def _buscar_dentro_grupo(self, group_url, termino, max_scrolls, max_posts, max_imagenes_ocr=10):
        self.log(f"      🔍 Buscando '{termino}' dentro del grupo...")
        self._clic_lupa_interna()
        self._sleep(random.uniform(1.8, 2.8))

        search_box = None
        for _ in range(8):
            self._check_control()
            inputs = self.driver.find_elements(By.XPATH, "//input[@type='search' or @type='text' or @role='searchbox']")
            for inp in inputs:
                if not inp.is_displayed():
                    continue
                if inp.find_elements(By.XPATH, "./ancestor::div[@role='banner']"):
                    continue
                label = ((inp.get_attribute("aria-label") or "") + " " + (inp.get_attribute("placeholder") or "")).lower()
                if "facebook" in label:
                    continue
                if any(k in label for k in ["grupo", "group", "buscar", "search"]):
                    search_box = inp
                    break
            if search_box:
                break
            time.sleep(0.5)

        if search_box:
            search_box.click()
            time.sleep(random.uniform(0.3, 0.6))
            try:
                search_box.send_keys(Keys.CONTROL, "a")
                search_box.send_keys(Keys.BACKSPACE)
            except Exception:
                pass
            search_box.send_keys(termino)
            time.sleep(random.uniform(0.6, 1.0))
            search_box.send_keys(Keys.ENTER)
            self.log("      [✓] Búsqueda enviada desde el cuadro interno.")
            self._sleep(random.uniform(2.8, 3.8))
        else:
            self.log("      [!] No apareció el cuadro interno. Usando URL de búsqueda interna del grupo.")

        cur_url = (self.driver.current_url or "").lower()
        if "/search" not in cur_url:
            search_url = f"{group_url.rstrip('/')}/search/?q={quote(termino)}"
            self._ir_a(search_url)

        self._sleep(random.uniform(3.2, 4.5))

        bloqueo = self._pagina_bloqueada()
        if bloqueo:
            self._manejar_bloqueo(bloqueo)
            return {}, {}, {}, 0, 0, False

        publicaciones = {}
        scrolls = 0
        while scrolls < max_scrolls:
            self._check_control()
            articulos = self.driver.find_elements(By.XPATH, "//div[@role='article']")
            if not articulos:
                articulos = self.driver.find_elements(By.XPATH, "//div[@role='feed']/div | //div[@aria-posinset]")
            if not articulos:
                articulos = self.driver.find_elements(By.XPATH, "//div[@dir='auto']")

            for art in articulos:
                if len(publicaciones) >= max_posts:
                    break
                try:
                    txt = (art.text or "").strip()
                    if not txt:
                        continue
                    fp = hashlib.md5(txt[:400].encode("utf-8", errors="ignore")).hexdigest()
                    if fp not in publicaciones:
                        publicaciones[fp] = art
                except Exception:
                    continue

            if len(publicaciones) >= max_posts:
                break

            delta = random.randint(650, 1400)
            self.driver.execute_script(f"window.scrollBy(0, {delta});")
            scrolls += 1
            self.log(f"      ↕️ Scroll {scrolls}/{max_scrolls} (posts: {len(publicaciones)})")
            self._sleep(random.uniform(1.8, 3.2))

        articulos_revisados = list(publicaciones.values())[:max_posts]

        links_info = {}
        telefonos_link_info = {}

        patron_texto = re.compile(
            r'((?:https?://)?(?:wa\.me|chat\.whatsapp\.com|api\.whatsapp\.com|(?:www\.)?whatsapp\.com/send)[^\s"<>]+)',
            re.IGNORECASE
        )

        for art in articulos_revisados:
            try:
                txt = (art.text or "").strip()
                snippet = txt[:220].replace("\n", " ")
                tels_texto = extraer_telefonos_de_texto(txt, es_ocr=False)
                links_encontrados_art = []

                for a in art.find_elements(By.XPATH, ".//a[@href]"):
                    real = decodificar_link_facebook(a.get_attribute("href") or "")
                    if es_link_whatsapp(real):
                        links_encontrados_art.append(limpiar_link_wa(real))

                for m in patron_texto.findall(txt):
                    link = m.strip().rstrip(".,);]}")
                    if not link.lower().startswith("http"):
                        link = "https://" + link
                    if es_link_whatsapp(link):
                        links_encontrados_art.append(limpiar_link_wa(link))

                ev_path = ""
                if tels_texto or links_encontrados_art:
                    try:
                        png = art.screenshot_as_png
                        ev_path = guardar_evidencia_png(png, prefijo="post")
                    except Exception:
                        ev_path = ""

                for t in tels_texto:
                    if t not in telefonos_link_info:
                        telefonos_link_info[t] = {"contexto": snippet, "evidencia": ev_path}
                        self.log(f"         📞 [Link/Texto] Teléfono en post: {formatear_telefono(t)}")

                for link in set(links_encontrados_art):
                    if link not in links_info:
                        links_info[link] = {"contexto": snippet, "evidencia": ev_path}
                    tel_from_link = extraer_telefono_de_link(link)
                    if tel_from_link and tel_from_link not in telefonos_link_info:
                        telefonos_link_info[tel_from_link] = {"contexto": snippet, "evidencia": ev_path}
                        self.log(f"         📞 [Link/Texto] Teléfono de link: {formatear_telefono(tel_from_link)}")
            except Exception:
                pass

        if not links_info:
            try:
                for a in self.driver.find_elements(By.XPATH, "//div[@role='main']//a[@href] | //a[@href]"):
                    real = decodificar_link_facebook(a.get_attribute("href") or "")
                    if es_link_whatsapp(real):
                        clean = limpiar_link_wa(real)
                        if clean not in links_info:
                            links_info[clean] = {"contexto": "", "evidencia": ""}
                            tel_from_link = extraer_telefono_de_link(clean)
                            if tel_from_link and tel_from_link not in telefonos_link_info:
                                telefonos_link_info[tel_from_link] = {"contexto": "", "evidencia": ""}
            except Exception:
                pass

        telefonos_ocr_info = self._ocr_en_imagenes(articulos_revisados, max_imagenes=max_imagenes_ocr)
        return links_info, telefonos_link_info, telefonos_ocr_info, len(publicaciones), scrolls, True

    def _validar_link_si_aplica(self, url):
        if not self.validar_links or not url:
            return "", ""
        estado, info = validar_link_whatsapp(url, proxy=self.proxy)
        if estado:
            self.log(f"         🔎 Validación WA: {estado} ({info})")
        return estado, info

    def run(self, keywords, locations, termino_interno="WhatsApp",
            max_scrolls=5, max_posts=30, max_grupos_por_busqueda=3,
            saltar_visitados=True, max_imagenes_ocr=10):
        self.inicio_sesion = time.time()
        self.grupos_procesados = 0
        self._feed_vacios_consec = 0
        self.time_limit_reached = False

        try:
            self.conectar()
            total = len(keywords) * len(locations)
            actual = 0

            for kw in keywords:
                for loc in locations:
                    self._check_control()
                    if self.time_limit_reached:
                        raise StopScraping()

                    actual += 1
                    query = f"{kw} {loc}"
                    self.on_status(f"Buscando {actual}/{total}: {query}")
                    self.log(f"\n🔎 BUSCANDO GRUPOS: {query}")

                    url = f"https://es-la.facebook.com/search/groups/?q={quote(query)}"
                    if not self._ir_a(url):
                        self.log("   [X] No se pudo abrir la búsqueda de grupos.")
                        continue
                    self._sleep(random.uniform(2.5, 3.8))

                    bloqueo = self._pagina_bloqueada()
                    if bloqueo:
                        self._manejar_bloqueo(bloqueo)
                        return

                    self.activar_grupos_publicos()
                    self._sleep(random.uniform(1.5, 2.5))

                    for _ in range(2):
                        self._check_control()
                        self.driver.execute_script(f"window.scrollBy(0, {random.randint(600, 1100)});")
                        self._sleep(random.uniform(1.2, 2.2))

                    grupos = self.extraer_grupos()
                    total_g = len(grupos)

                    if saltar_visitados:
                        nuevos = [g for g in grupos if not self.storage.grupo_ya_visitado(g[1])]
                        visitados = total_g - len(nuevos)
                        self.log(f"   Encontrados: {total_g} | Ya visitados: {visitados} | Nuevos: {len(nuevos)}")
                        grupos_a_usar = nuevos
                    else:
                        self.log(f"   Encontrados: {total_g} (sin saltar visitados)")
                        grupos_a_usar = grupos

                    if not grupos_a_usar:
                        self.log("   [-] No hay grupos nuevos para revisar.")
                        continue

                    for nombre, group_url, miembros in grupos_a_usar[:max_grupos_por_busqueda]:
                        self._check_control()
                        if self.time_limit_reached:
                            raise StopScraping()

                        self.log(f"\n  ➡️ Entrando: {nombre or group_url}")
                        if not self._ir_a(group_url):
                            self.log("     [X] No se pudo cargar el grupo.")
                            continue

                        self._sleep(random.uniform(2.8, 4.2))

                        bloqueo = self._pagina_bloqueada()
                        if bloqueo:
                            self._manejar_bloqueo(bloqueo)
                            return

                        if not es_url_grupo_valida(self.driver.current_url):
                            self.log(f"     [X] URL no válida: {self.driver.current_url}")
                            continue

                        if self.driver.find_elements(
                            By.XPATH,
                            "//span[contains(text(), 'Solicitar unirse') or contains(text(), 'Request to join')]"
                        ):
                            self.log("     [X] Grupo privado. Saltando...")
                            continue

                        try:
                            nombre_real = self.driver.find_element(By.XPATH, "//h1").text.strip()
                        except Exception:
                            nombre_real = nombre

                        links_info, tels_link_info, tels_ocr_info, posts_vistos, scrolls_hechos, busqueda_ok = self._buscar_dentro_grupo(
                            group_url, termino_interno, max_scrolls, max_posts, max_imagenes_ocr
                        )

                        if busqueda_ok:
                            self.storage.marcar_grupo_visitado(group_url)

                        if posts_vistos == 0:
                            self._feed_vacios_consec += 1
                            if self._feed_vacios_consec >= 3:
                                self._manejar_bloqueo("Feed vacío repetido 3 veces (posible restricción)")
                                return
                        else:
                            self._feed_vacios_consec = 0

                        self.log(
                            f"     [Resumen] Posts: {posts_vistos} | Scrolls: {scrolls_hechos} | "
                            f"Links: {len(links_info)} | Tels Link/Texto: {len(tels_link_info)} | Tels OCR: {len(tels_ocr_info)}"
                        )

                        for link, info in links_info.items():
                            ctx = info.get("contexto", "")
                            ev = info.get("evidencia", "")
                            cat = clasificar_categoria(f"{kw} {loc} {nombre_real or nombre} {ctx}")
                            estado, info_wa = self._validar_link_si_aplica(link)
                            nuevo = self.storage.guardar_hallazgo(
                                self.account_name, kw, loc, nombre_real or nombre, group_url, miembros, termino_interno,
                                wa_link=link, origen="Link WhatsApp", contexto=ctx, categoria=cat,
                                estado_link=estado, info_wa=info_wa, evidencia=ev
                            )
                            self.on_result({
                                "cuenta": self.account_name,
                                "fecha": time.strftime("%H:%M:%S"),
                                "keyword": kw,
                                "ubicacion": loc,
                                "grupo": nombre_real or nombre,
                                "miembros": miembros,
                                "telefono_ocr": "",
                                "telefono_link": "",
                                "wa_link": link,
                                "categoria": cat,
                                "estado_link": estado,
                                "origen": "Link WhatsApp",
                                "contexto": ctx,
                                "evidencia": ev
                            })
                            self.log(f"     [🔗 {'NUEVO' if nuevo else 'REPETIDO'}] {link} | Cat: {cat} | {estado}")

                        for tel10, info in tels_link_info.items():
                            ctx = info.get("contexto", "")
                            ev = info.get("evidencia", "")
                            cat = clasificar_categoria(f"{kw} {loc} {nombre_real or nombre} {ctx}")
                            tel_fmt = formatear_telefono(tel10)
                            wa_tel = telefono_a_wa_link(tel10)
                            estado, info_wa = self._validar_link_si_aplica(wa_tel)
                            nuevo = self.storage.guardar_hallazgo(
                                self.account_name, kw, loc, nombre_real or nombre, group_url, miembros, termino_interno,
                                telefono_link=tel_fmt, wa_link_telefono=wa_tel,
                                origen="Link/Texto", contexto=ctx, categoria=cat,
                                estado_link=estado, info_wa=info_wa, evidencia=ev
                            )
                            self.on_result({
                                "cuenta": self.account_name,
                                "fecha": time.strftime("%H:%M:%S"),
                                "keyword": kw,
                                "ubicacion": loc,
                                "grupo": nombre_real or nombre,
                                "miembros": miembros,
                                "telefono_ocr": "",
                                "telefono_link": tel_fmt,
                                "wa_link": wa_tel,
                                "categoria": cat,
                                "estado_link": estado,
                                "origen": "Link/Texto",
                                "contexto": ctx,
                                "evidencia": ev
                            })
                            self.log(f"     [📞 Link/Texto {'NUEVO' if nuevo else 'REPETIDO'}] {tel_fmt} -> {wa_tel} | Cat: {cat}")

                        for tel10, info in tels_ocr_info.items():
                            ctx = info.get("contexto", "")
                            ev = info.get("evidencia", "")
                            cat = clasificar_categoria(f"{kw} {loc} {nombre_real or nombre} {ctx}")
                            tel_fmt = formatear_telefono(tel10)
                            wa_tel = telefono_a_wa_link(tel10)
                            estado, info_wa = self._validar_link_si_aplica(wa_tel)
                            nuevo = self.storage.guardar_hallazgo(
                                self.account_name, kw, loc, nombre_real or nombre, group_url, miembros, termino_interno,
                                telefono_ocr=tel_fmt, wa_link_telefono=wa_tel,
                                origen="OCR Imagen", contexto=ctx, categoria=cat,
                                estado_link=estado, info_wa=info_wa, evidencia=ev
                            )
                            self.on_result({
                                "cuenta": self.account_name,
                                "fecha": time.strftime("%H:%M:%S"),
                                "keyword": kw,
                                "ubicacion": loc,
                                "grupo": nombre_real or nombre,
                                "miembros": miembros,
                                "telefono_ocr": tel_fmt,
                                "telefono_link": "",
                                "wa_link": wa_tel,
                                "categoria": cat,
                                "estado_link": estado,
                                "origen": "OCR Imagen",
                                "contexto": ctx,
                                "evidencia": ev
                            })
                            self.log(f"     [📞 OCR {'NUEVO' if nuevo else 'REPETIDO'}] {tel_fmt} -> {wa_tel} | Cat: {cat}")

                        if not links_info and not tels_link_info and not tels_ocr_info:
                            self.log("     [-] Sin enlaces ni teléfonos en este grupo.")

                        self.grupos_procesados += 1
                        if self.pausa_larga_cada and self.grupos_procesados % self.pausa_larga_cada == 0:
                            pausa = random.uniform(self.pausa_larga_min, self.pausa_larga_max)
                            self.log(f"     ☕ Pausa anti-bloqueo ({pausa:.1f}s)...")
                            self._sleep(pausa)
                        else:
                            self._sleep(random.uniform(2.2, 4.5))

                        if self.time_limit_reached:
                            self.storage.exportar()
                            raise StopScraping()

                    self._sleep(random.uniform(2.0, 4.0))
                    if self.time_limit_reached:
                        self.storage.exportar()
                        raise StopScraping()

            self.storage.exportar()
            self.on_status("✅ Cuenta terminó.")
            self.log("\n✅ PROCESO TERMINADO EN ESTA CUENTA.")

        except StopScraping:
            self.log("\n⛔ Detenido. Resultados guardados hasta el último grupo completado.")
            self.on_status("⛔ Detenido.")
            try:
                self.storage.exportar()
            except Exception:
                pass
        except Exception as e:
            self.log(f"\n❌ Error general: {e}")
            self.on_status("❌ Error.")


# ==========================================================
# PANEL DE DASHBOARD DE MÉTRICAS
# ==========================================================
class DashboardPanel(ctk.CTkScrollableFrame):
    def __init__(self, master, app):
        super().__init__(master, label_text="📊 Dashboard de Métricas y Rendimiento")
        self.app = app
        self.grid_columnconfigure((0, 1), weight=1)

        top_bar = ctk.CTkFrame(self)
        top_bar.grid(row=0, column=0, columnspan=2, sticky="ew", padx=8, pady=(4, 8))
        ctk.CTkLabel(top_bar, text="Resumen global de prospección", font=ctk.CTkFont(size=16, weight="bold")).pack(side="left", padx=10, pady=6)
        ctk.CTkButton(top_bar, text="🔄 Actualizar métricas", command=self.actualizar, width=170).pack(side="right", padx=10, pady=6)

        self.kpi_frame = ctk.CTkFrame(self)
        self.kpi_frame.grid(row=1, column=0, columnspan=2, sticky="ew", padx=8, pady=4)
        for i in range(6):
            self.kpi_frame.grid_columnconfigure(i, weight=1)

        self.kpi_labels = {}
        kpis = [
            ("total_registros", "Total Hallazgos", "#2563eb"),
            ("tels_ocr_unicos", "Tels OCR Únicos", "#7c3aed"),
            ("tels_link_unicos", "Tels Link/Texto", "#0891b2"),
            ("links_activos", "Links WA Activos", "#16a34a"),
            ("links_expirados", "Links Expirados", "#dc2626"),
            ("grupos_visitados", "Grupos Visitados", "#d97706"),
        ]
        for idx, (key, titulo, color) in enumerate(kpis):
            card = ctk.CTkFrame(self.kpi_frame, fg_color="#232533", corner_radius=10)
            card.grid(row=0, column=idx, sticky="ew", padx=4, pady=4)
            ctk.CTkLabel(card, text=titulo, font=ctk.CTkFont(size=11), text_color="#a0aec0").pack(padx=6, pady=(6, 0))
            val_lbl = ctk.CTkLabel(card, text="0", font=ctk.CTkFont(size=22, weight="bold"), text_color=color)
            val_lbl.pack(padx=6, pady=(0, 8))
            self.kpi_labels[key] = val_lbl

        self.frame_cuenta = self._crear_chart_box("Leads por Cuenta", row=2, col=0)
        self.frame_ciudad = self._crear_chart_box("Leads por Ciudad / Estado", row=2, col=1)
        self.frame_categoria = self._crear_chart_box("Distribución por Categoría", row=3, col=0)
        self.frame_estado = self._crear_chart_box("Estado de Links WhatsApp & Origen", row=3, col=1)

        frame_tabla = ctk.CTkFrame(self)
        frame_tabla.grid(row=4, column=0, columnspan=2, sticky="ew", padx=8, pady=10)
        ctk.CTkLabel(frame_tabla, text="🏆 Efectividad por Grupo (Top 15)", font=ctk.CTkFont(size=14, weight="bold")).pack(anchor="w", padx=10, pady=(8, 4))

        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Dash.Treeview", background="#2b2b2b", foreground="white", fieldbackground="#2b2b2b", rowheight=26)
        style.configure("Dash.Treeview.Heading", background="#1f4e78", foreground="white", font=("Segoe UI", 10, "bold"))

        cols = ("grupo", "cuenta", "miembros", "total", "activos", "expirados", "tasa")
        self.tree_grupos = ttk.Treeview(frame_tabla, columns=cols, show="headings", style="Dash.Treeview", height=10)
        for c, t, w in [
            ("grupo", "Grupo", 280), ("cuenta", "Cuenta", 140), ("miembros", "Miembros", 100),
            ("total", "Hallazgos", 90), ("activos", "Links Activos", 100),
            ("expirados", "Expirados", 90), ("tasa", "Tasa Éxito", 95)
        ]:
            self.tree_grupos.heading(c, text=t)
            self.tree_grupos.column(c, width=w, anchor="center" if c != "grupo" else "w")
        self.tree_grupos.pack(fill="x", padx=10, pady=(0, 10))

        self.actualizar()

    def _crear_chart_box(self, titulo, row, col):
        box = ctk.CTkFrame(self, fg_color="#1e1e2e", corner_radius=10)
        box.grid(row=row, column=col, sticky="nsew", padx=8, pady=6)
        ctk.CTkLabel(box, text=titulo, font=ctk.CTkFont(size=13, weight="bold")).pack(anchor="w", padx=10, pady=(8, 2))
        canvas = Canvas(box, height=210, bg="#1e1e2e", highlightthickness=0)
        canvas.pack(fill="both", expand=True, padx=8, pady=6)
        canvas.bind("<Configure>", lambda e, c=canvas: self._redibujar_si_guarda(c))
        return {"box": box, "canvas": canvas, "data": []}

    def _redibujar_si_guarda(self, canvas):
        for info in (self.frame_cuenta, self.frame_ciudad, self.frame_categoria, self.frame_estado):
            if info["canvas"] is canvas:
                self._dibujar_barras(canvas, info["data"])
                break

    def _dibujar_barras(self, canvas: Canvas, data, horizontal=False):
        canvas.delete("all")
        w = max(canvas.winfo_width(), 420)
        h = max(canvas.winfo_height(), 200)
        if not data:
            canvas.create_text(w / 2, h / 2, text="Sin datos aún", fill="#888", font=("Segoe UI", 11))
            return

        data = data[:8]
        max_val = max(v for _, v in data) or 1
        pad_left = 110 if horizontal else 36
        pad_bottom = 40
        pad_top = 16
        pad_right = 16
        plot_w = w - pad_left - pad_right
        plot_h = h - pad_top - pad_bottom

        colores = ["#3b82f6", "#22c55e", "#f59e0b", "#ec4899", "#8b5cf6", "#06b6d4", "#ef4444", "#84cc16"]

        if horizontal:
            bar_h = max(14, int(plot_h / max(len(data), 1)) - 8)
            for i, (label, val) in enumerate(data):
                y = pad_top + i * (bar_h + 8)
                bar_w = int((val / max_val) * plot_w)
                color = colores[i % len(colores)]
                canvas.create_text(pad_left - 6, y + bar_h / 2, text=str(label)[:16], anchor="e", fill="#d1d5db", font=("Segoe UI", 9))
                canvas.create_rectangle(pad_left, y, pad_left + max(bar_w, 2), y + bar_h, fill=color, outline="")
                canvas.create_text(pad_left + bar_w + 6, y + bar_h / 2, text=str(val), anchor="w", fill="white", font=("Segoe UI", 9, "bold"))
        else:
            bar_w = max(18, int(plot_w / max(len(data), 1)) - 10)
            for i, (label, val) in enumerate(data):
                x = pad_left + i * (bar_w + 10)
                bar_h = int((val / max_val) * plot_h)
                y0 = pad_top + plot_h - bar_h
                color = colores[i % len(colores)]
                canvas.create_rectangle(x, y0, x + bar_w, pad_top + plot_h, fill=color, outline="")
                canvas.create_text(x + bar_w / 2, y0 - 8, text=str(val), fill="white", font=("Segoe UI", 9, "bold"))
                canvas.create_text(x + bar_w / 2, pad_top + plot_h + 14, text=str(label)[:12], fill="#d1d5db", font=("Segoe UI", 8))

    def _dibujar_estado_y_origen(self, canvas: Canvas, estados, origenes):
        canvas.delete("all")
        w = max(canvas.winfo_width(), 420)
        h = max(canvas.winfo_height(), 200)

        activos = estados.get("activos", 0)
        expirados = estados.get("expirados", 0)
        sin_ver = estados.get("sin_verificar", 0)
        total = activos + expirados + sin_ver or 1

        cx = w * 0.25
        cy = h / 2
        r = min(w * 0.18, h * 0.36)

        start = 90.0
        segmentos = [
            (activos, "#22c55e", f"Activos: {activos}"),
            (expirados, "#ef4444", f"Expirados: {expirados}"),
            (sin_ver, "#f59e0b", f"Sin verif.: {sin_ver}"),
        ]
        for val, color, label in segmentos:
            if val <= 0:
                continue
            extent = -360.0 * (val / total)
            canvas.create_arc(cx - r, cy - r, cx + r, cy + r, start=start, extent=extent, fill=color, outline="#1e1e2e")
            start += extent
        canvas.create_oval(cx - r * 0.55, cy - r * 0.55, cx + r * 0.55, cy + r * 0.55, fill="#1e1e2e", outline="")
        canvas.create_text(cx, cy, text=f"{total}\nlinks", fill="white", font=("Segoe UI", 10, "bold"), justify="center")

        lx = w * 0.48
        ly = 24
        for val, color, label in segmentos:
            canvas.create_rectangle(lx, ly, lx + 12, ly + 12, fill=color, outline="")
            canvas.create_text(lx + 18, ly + 6, text=label, anchor="w", fill="#e5e7eb", font=("Segoe UI", 9))
            ly += 22

        ly += 10
        canvas.create_text(lx, ly, text="Origen de hallazgos:", anchor="w", fill="#93c5fd", font=("Segoe UI", 9, "bold"))
        ly += 20
        total_o = sum(v for _, v in origenes) or 1
        for label, val in origenes[:4]:
            pct = int((val / total_o) * 100)
            canvas.create_text(lx, ly, text=f"• {label}: {val} ({pct}%)", anchor="w", fill="#d1d5db", font=("Segoe UI", 9))
            ly += 18

    def actualizar(self):
        try:
            m = self.app.storage.obtener_metricas_dashboard()
        except Exception:
            return

        self.kpi_labels["total_registros"].configure(text=str(m["total_registros"]))
        self.kpi_labels["tels_ocr_unicos"].configure(text=str(m["tels_ocr_unicos"]))
        self.kpi_labels["tels_link_unicos"].configure(text=str(m["tels_link_unicos"]))
        self.kpi_labels["links_activos"].configure(text=str(m["links_activos"]))
        self.kpi_labels["links_expirados"].configure(text=str(m["links_expirados"]))
        self.kpi_labels["grupos_visitados"].configure(text=str(m["grupos_visitados"]))

        self.frame_cuenta["data"] = m["por_cuenta"]
        self._dibujar_barras(self.frame_cuenta["canvas"], m["por_cuenta"], horizontal=False)

        self.frame_ciudad["data"] = m["por_ciudad"]
        self._dibujar_barras(self.frame_ciudad["canvas"], m["por_ciudad"], horizontal=False)

        self.frame_categoria["data"] = m["por_categoria"]
        self._dibujar_barras(self.frame_categoria["canvas"], m["por_categoria"], horizontal=True)

        self.frame_estado["data"] = m["por_origen"]
        self._dibujar_estado_y_origen(
            self.frame_estado["canvas"],
            {
                "activos": m["links_activos"],
                "expirados": m["links_expirados"],
                "sin_verificar": m["links_sin_verificar"]
            },
            m["por_origen"]
        )

        for item in self.tree_grupos.get_children():
            self.tree_grupos.delete(item)
        for grupo, cuenta, miembros, total, activos, expirados in m["top_grupos"]:
            tasa = f"{int((activos / total) * 100)}%" if total else "0%"
            self.tree_grupos.insert("", "end", values=(grupo, cuenta or "", miembros or "", total, activos, expirados, tasa))


# ==========================================================
# PESTAÑA DE CUENTA (CON EDICIÓN EN VIVO, PUERTO Y ELIMINAR)
# ==========================================================
class AccountPanel(ctk.CTkFrame):
    def __init__(self, master, app, account_data, es_nueva=False):
        super().__init__(master)
        self.app = app
        self.account = account_data
        self.account_id = account_data["id"]
        self.es_nueva = es_nueva
        self.hallazgos_mem = []
        self._editando = False
        self._ultimo_estado_puerto = None

        self.grid_columnconfigure(0, weight=0)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self.left_frame = ctk.CTkScrollableFrame(self, width=330, label_text=f"Configuración: {self.account.get('nombre', 'Cuenta')}")
        self.left_frame.grid(row=0, column=0, sticky="nsew", padx=(6, 4), pady=6)
        left = self.left_frame

        ctk.CTkLabel(left, text="Nombre de la cuenta", font=ctk.CTkFont(weight="bold")).pack(anchor="w", padx=6, pady=(4, 2))
        self.ent_nombre = ctk.CTkEntry(left)
        self.ent_nombre.pack(fill="x", padx=6, pady=(0, 4))
        self.ent_nombre.insert(0, self.account.get("nombre", "Cuenta"))

        ctk.CTkLabel(left, text="Palabras clave (una por línea)", font=ctk.CTkFont(weight="bold")).pack(anchor="w", padx=6, pady=(4, 2))
        self.txt_keywords = ctk.CTkTextbox(left, height=100)
        self.txt_keywords.pack(fill="x", padx=6, pady=(0, 4))
        if not es_nueva and self.account.get("keywords"):
            self.txt_keywords.insert("1.0", "\n".join(self.account.get("keywords", [])))

        ctk.CTkLabel(left, text="Ciudades / Estados (uno por línea)", font=ctk.CTkFont(weight="bold")).pack(anchor="w", padx=6, pady=(4, 2))
        self.txt_locations = ctk.CTkTextbox(left, height=70)
        self.txt_locations.pack(fill="x", padx=6, pady=(0, 4))
        if not es_nueva and self.account.get("locations"):
            self.txt_locations.insert("1.0", "\n".join(self.account.get("locations", [])))

        ctk.CTkLabel(left, text="Término dentro del grupo", font=ctk.CTkFont(weight="bold")).pack(anchor="w", padx=6, pady=(4, 2))
        self.ent_termino = ctk.CTkEntry(left, placeholder_text="WhatsApp")
        self.ent_termino.pack(fill="x", padx=6, pady=(0, 4))
        if not es_nueva:
            self.ent_termino.insert(0, self.account.get("termino", "WhatsApp"))

        frame_lim = ctk.CTkFrame(left)
        frame_lim.pack(fill="x", padx=6, pady=4)
        ctk.CTkLabel(frame_lim, text="Máx. scrolls:").grid(row=0, column=0, padx=4, pady=2, sticky="w")
        self.ent_scrolls = ctk.CTkEntry(frame_lim, width=50)
        self.ent_scrolls.grid(row=0, column=1, padx=4, pady=2)
        self.ent_scrolls.insert(0, str(self.account.get("max_scrolls", 5)))

        ctk.CTkLabel(frame_lim, text="Máx. publicaciones:").grid(row=1, column=0, padx=4, pady=2, sticky="w")
        self.ent_posts = ctk.CTkEntry(frame_lim, width=50)
        self.ent_posts.grid(row=1, column=1, padx=4, pady=2)
        self.ent_posts.insert(0, str(self.account.get("max_posts", 30)))

        ctk.CTkLabel(frame_lim, text="Grupos por búsqueda:").grid(row=2, column=0, padx=4, pady=2, sticky="w")
        self.ent_grupos = ctk.CTkEntry(frame_lim, width=50)
        self.ent_grupos.grid(row=2, column=1, padx=4, pady=2)
        self.ent_grupos.insert(0, str(self.account.get("max_grupos", 3)))

        ctk.CTkLabel(frame_lim, text="Máx. imágenes OCR:").grid(row=3, column=0, padx=4, pady=2, sticky="w")
        self.ent_ocr = ctk.CTkEntry(frame_lim, width=50)
        self.ent_ocr.grid(row=3, column=1, padx=4, pady=2)
        self.ent_ocr.insert(0, str(self.account.get("max_ocr", 10)))

        ctk.CTkLabel(left, text="Puerto depuración Edge (esta cuenta)", font=ctk.CTkFont(weight="bold")).pack(anchor="w", padx=6, pady=(6, 2))
        self.ent_port = ctk.CTkEntry(left)
        self.ent_port.pack(fill="x", padx=6, pady=(0, 2))
        self.ent_port.insert(0, str(self.account.get("port", 9225)))

        self.lbl_port_status = ctk.CTkLabel(
            left,
            text="⚪ Verificando puerto...",
            font=ctk.CTkFont(size=11),
            text_color="#f59e0b",
            wraplength=290,
            justify="left"
        )
        self.lbl_port_status.pack(anchor="w", padx=6, pady=(0, 4))

        ctk.CTkLabel(left, text="Proxy opcional (ej. http://ip:puerto)", font=ctk.CTkFont(weight="bold")).pack(anchor="w", padx=6, pady=(4, 2))
        self.ent_proxy = ctk.CTkEntry(left, placeholder_text="http://user:pass@ip:port")
        self.ent_proxy.pack(fill="x", padx=6, pady=(0, 2))
        if self.account.get("proxy"):
            self.ent_proxy.insert(0, self.account["proxy"])

        self.lbl_profile = ctk.CTkLabel(
            left,
            text=f"Perfil: {self.account.get('profile_dir', f'EdgeProfile_{self.account_id}')}",
            font=ctk.CTkFont(size=11),
            wraplength=290,
            justify="left"
        )
        self.lbl_profile.pack(anchor="w", padx=6, pady=(0, 6))

        self.btn_edge = ctk.CTkButton(
            left, text="🚀 Abrir Edge de esta cuenta",
            fg_color="#2563eb", hover_color="#1d4ed8",
            command=self.abrir_edge_cuenta
        )
        self.btn_edge.pack(fill="x", padx=6, pady=2)

        self.btn_iniciar = ctk.CTkButton(
            left, text="▶ Iniciar esta cuenta",
            fg_color="#1f6f43", hover_color="#175432",
            command=self.iniciar_cuenta
        )
        self.btn_iniciar.pack(fill="x", padx=6, pady=2)

        self.btn_pausa = ctk.CTkButton(
            left, text="⏸ Pausar cuenta",
            fg_color="#b5651d", hover_color="#8a4c15",
            state="disabled",
            command=self.toggle_pausa_cuenta
        )
        self.btn_pausa.pack(fill="x", padx=6, pady=2)

        self.btn_detener = ctk.CTkButton(
            left, text="⏹ Detener cuenta",
            fg_color="#8b1e1e", hover_color="#661414",
            state="disabled",
            command=self.detener_cuenta
        )
        self.btn_detener.pack(fill="x", padx=6, pady=2)

        self.btn_eliminar = ctk.CTkButton(
            left, text="🗑️ Eliminar esta cuenta",
            fg_color="#7f1d1d", hover_color="#991b1b",
            command=self.eliminar_cuenta
        )
        self.btn_eliminar.pack(fill="x", padx=6, pady=(8, 2))

        self.lbl_status = ctk.CTkLabel(left, text="Cuenta nueva (sin registros)." if es_nueva else "Listo.", wraplength=290, justify="left")
        self.lbl_status.pack(anchor="w", padx=6, pady=(4, 8))

        right = ctk.CTkFrame(self)
        right.grid(row=0, column=1, sticky="nsew", padx=(4, 6), pady=6)
        right.grid_rowconfigure(0, weight=3)
        right.grid_rowconfigure(1, weight=2)
        right.grid_columnconfigure(0, weight=1)

        frame_tabla = ctk.CTkFrame(right)
        frame_tabla.grid(row=0, column=0, sticky="nsew", padx=4, pady=(4, 2))
        frame_tabla.grid_rowconfigure(2, weight=1)
        frame_tabla.grid_columnconfigure(0, weight=1)

        filtro = ctk.CTkFrame(frame_tabla)
        filtro.grid(row=0, column=0, columnspan=2, sticky="ew", padx=2, pady=(2, 1))
        ctk.CTkLabel(filtro, text="Filtrar categoría:").pack(side="left", padx=(4, 2))
        self.cmb_filtro_cat = ctk.CTkComboBox(
            filtro,
            values=["Todas"] + [c for c, _ in CATEGORIAS_REGLAS] + ["General"],
            command=lambda _: self._refrescar_tabla(),
            width=150
        )
        self.cmb_filtro_cat.pack(side="left", padx=3)
        self.cmb_filtro_cat.set("Todas")

        ctk.CTkLabel(filtro, text="Buscar:").pack(side="left", padx=(6, 2))
        self.ent_buscar = ctk.CTkEntry(filtro, width=170, placeholder_text="grupo, número, texto...")
        self.ent_buscar.pack(side="left", padx=3)
        self.ent_buscar.bind("<KeyRelease>", lambda e: self._refrescar_tabla())

        ctk.CTkButton(filtro, text="🔄 Historial", command=self.cargar_historial, width=100).pack(side="left", padx=6)

        bar = ctk.CTkFrame(frame_tabla)
        bar.grid(row=1, column=0, columnspan=2, sticky="ew", padx=2, pady=(1, 2))
        ctk.CTkButton(bar, text="🔗 Abrir link", command=lambda: self.app._abrir_link_tree(self.tree), width=100).pack(side="left", padx=2)
        ctk.CTkButton(bar, text="💬 WhatsApp", command=lambda: self.app._abrir_whatsapp_tree(self.tree), width=105, fg_color="#15803d", hover_color="#166534").pack(side="left", padx=2)
        ctk.CTkButton(bar, text="✨ WhatsApp IA", command=lambda: self.app._abrir_whatsapp_tree(self.tree, usar_ia=True), width=125, fg_color="#7c3aed", hover_color="#6d28d9").pack(side="left", padx=2)
        ctk.CTkButton(bar, text="🖼️ Evidencia", command=lambda: self.app._ver_evidencia_tree(self.tree), width=100).pack(side="left", padx=2)
        ctk.CTkButton(bar, text="📋 Copiar link", command=lambda: self.app._copiar_link_tree(self.tree), width=100).pack(side="left", padx=2)

        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Treeview", background="#2b2b2b", foreground="white", fieldbackground="#2b2b2b", rowheight=24)
        style.configure("Treeview.Heading", background="#1f4e78", foreground="white", font=("Segoe UI", 9, "bold"))
        style.map("Treeview", background=[("selected", "#1f6f43")])

        columnas = ("hora", "keyword", "ubicacion", "grupo", "miembros", "categoria",
                    "telefono_ocr", "telefono_link", "wa_link", "estado_link",
                    "origen", "contexto", "evidencia")
        self.tree = ttk.Treeview(frame_tabla, columns=columnas, show="headings")
        headings = [
            ("hora", "Hora", 50), ("keyword", "Palabra", 60), ("ubicacion", "Ubicación", 60),
            ("grupo", "Grupo", 120), ("miembros", "Miembros", 60),
            ("categoria", "Categoría", 105),
            ("telefono_ocr", "Teléfono (OCR)", 95), ("telefono_link", "Teléfono (Link/Texto)", 110),
            ("wa_link", "Link WhatsApp / wa.me", 170), ("estado_link", "Estado Link", 105),
            ("origen", "Origen", 85), ("contexto", "Contexto", 140), ("evidencia", "Evidencia", 80)
        ]
        for col, txt, w in headings:
            self.tree.heading(col, text=txt)
            self.tree.column(col, width=w, anchor="center" if col in ("hora", "miembros", "origen", "estado_link", "categoria") else "w")

        self.tree.grid(row=2, column=0, sticky="nsew")
        sy = ttk.Scrollbar(frame_tabla, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sy.set)
        sy.grid(row=2, column=1, sticky="ns")
        self.tree.bind("<Double-1>", lambda e: self.app._abrir_link_tree(self.tree))

        frame_log = ctk.CTkFrame(right)
        frame_log.grid(row=1, column=0, sticky="nsew", padx=4, pady=(2, 4))
        self.lbl_log_titulo = ctk.CTkLabel(frame_log, text=f"Registro en vivo - {self.account.get('nombre', '')}")
        self.lbl_log_titulo.pack(anchor="w", padx=6, pady=(4, 2))
        self.txt_log = ctk.CTkTextbox(frame_log, font=ctk.CTkFont(family="Consolas", size=11))
        self.txt_log.pack(fill="both", expand=True, padx=6, pady=(0, 6))
        self.txt_log.configure(state="disabled")

        if es_nueva:
            self.log("🆕 Cuenta nueva creada. No hay registros previos.")
            self.log("👉 Configura el puerto (ej. 9225) y el proxy si lo necesitas; luego abre Edge para iniciar sesión.")
        else:
            self.cargar_historial(silencioso=True)

        self.ent_nombre.bind("<KeyRelease>", self._al_editar_campos)
        self.ent_nombre.bind("<FocusOut>", self._al_editar_campos)
        self.txt_keywords.bind("<KeyRelease>", self._al_editar_campos)
        self.txt_locations.bind("<KeyRelease>", self._al_editar_campos)
        self.ent_termino.bind("<KeyRelease>", self._al_editar_campos)
        self.ent_proxy.bind("<KeyRelease>", self._al_editar_campos)
        self.ent_proxy.bind("<FocusOut>", self._al_editar_campos)
        for ent in (self.ent_scrolls, self.ent_posts, self.ent_grupos, self.ent_ocr):
            ent.bind("<KeyRelease>", self._al_editar_campos)
            ent.bind("<FocusOut>", self._al_editar_campos)

        self.ent_port.bind("<KeyRelease>", self._al_cambiar_puerto)
        self.ent_port.bind("<FocusOut>", self._al_cambiar_puerto)

        self.verificar_estado_puerto()

    def _al_cambiar_puerto(self, event=None):
        self._al_editar_campos()
        self.verificar_estado_puerto()

    def verificar_estado_puerto(self, forzar=False):
        port_str = self.ent_port.get().strip()
        try:
            port = int(port_str)
            if not (1024 <= port <= 65535):
                raise ValueError()
        except ValueError:
            if forzar or self._ultimo_estado_puerto != "invalid":
                self._ultimo_estado_puerto = "invalid"
                self.lbl_port_status.configure(text="⚠️ Puerto inválido (usa ej. 9225)", text_color="#ef4444")
            return

        activo = puerto_abierto("127.0.0.1", port)
        estado = f"{port}_{activo}"
        if not forzar and self._ultimo_estado_puerto == estado:
            return
        self._ultimo_estado_puerto = estado

        hilo_activo = False
        th = self.app.threads.get(self.account_id)
        if th and th.is_alive():
            hilo_activo = True

        if activo:
            self.lbl_port_status.configure(text=f"🟢 Puerto {port} activo (Edge detectado)", text_color="#22c55e")
            self.btn_edge.configure(text=f"🟢 Edge detectado en puerto {port}", fg_color="#0d9488", hover_color="#0f766e")
            if not hilo_activo:
                self.btn_iniciar.configure(state="normal")
        else:
            self.lbl_port_status.configure(text=f"⚪ Puerto {port} libre (listo para abrir Edge)", text_color="#f59e0b")
            self.btn_edge.configure(text=f"🚀 Abrir Edge de esta cuenta (Puerto {port})", fg_color="#2563eb", hover_color="#1d4ed8")
            if not hilo_activo:
                self.btn_iniciar.configure(state="disabled" if self.es_nueva else "normal")

    def _al_editar_campos(self, event=None):
        if self._editando:
            return
        self._editando = True
        try:
            nuevo_nombre = self.ent_nombre.get().strip()
            nombre_anterior = self.account.get("nombre", "")
            if nuevo_nombre and nuevo_nombre != nombre_anterior:
                self.account["nombre"] = nuevo_nombre
                self.app.cambiar_nombre_cuenta_en_vivo(self, nombre_anterior, nuevo_nombre)

            self.account["keywords"] = [k.strip() for k in self.txt_keywords.get("1.0", "end").splitlines() if k.strip()]
            self.account["locations"] = [l.strip() for l in self.txt_locations.get("1.0", "end").splitlines() if l.strip()]
            self.account["termino"] = self.ent_termino.get().strip() or "WhatsApp"
            self.account["proxy"] = self.ent_proxy.get().strip()

            for key, ent in [
                ("max_scrolls", self.ent_scrolls),
                ("max_posts", self.ent_posts),
                ("max_grupos", self.ent_grupos),
                ("max_ocr", self.ent_ocr),
                ("port", self.ent_port),
            ]:
                try:
                    val = int(ent.get().strip())
                    if val >= 0:
                        self.account[key] = val
                except ValueError:
                    pass

            self.app.guardar_cuentas_en_vivo()
        finally:
            self._editando = False

    def obtener_datos(self):
        self._al_editar_campos()
        nombre = self.ent_nombre.get().strip() or self.account_id
        keywords = [k.strip() for k in self.txt_keywords.get("1.0", "end").splitlines() if k.strip()]
        locations = [l.strip() for l in self.txt_locations.get("1.0", "end").splitlines() if l.strip()]
        termino = self.ent_termino.get().strip() or "WhatsApp"
        proxy = self.ent_proxy.get().strip()
        try:
            max_scrolls = int(self.ent_scrolls.get() or 5)
            max_posts = int(self.ent_posts.get() or 30)
            max_grupos = int(self.ent_grupos.get() or 3)
            max_ocr = int(self.ent_ocr.get() or 10)
            port = int(self.ent_port.get())
        except ValueError:
            raise ValueError("Los límites y el puerto deben ser números enteros.")

        self.account.update({
            "nombre": nombre,
            "keywords": keywords,
            "locations": locations,
            "termino": termino,
            "proxy": proxy,
            "max_scrolls": max_scrolls,
            "max_posts": max_posts,
            "max_grupos": max_grupos,
            "max_ocr": max_ocr,
            "port": port,
        })
        return self.account

    def abrir_edge_cuenta(self):
        try:
            data = self.obtener_datos()
        except ValueError as e:
            self.log(f"⚠️ {e}")
            return
        edge_exe = encontrar_edge_exe()
        if not edge_exe:
            self.log("❌ No se encontró msedge.exe.")
            return
        port = data["port"]
        if puerto_abierto("127.0.0.1", port):
            self.log(f"✅ Edge ya está escuchando en el puerto {port}.")
            self.verificar_estado_puerto(forzar=True)
            return
        profile_dir = os.path.join(BASE_DIR, data.get("profile_dir", f"EdgeProfile_{self.account_id}"))
        os.makedirs(profile_dir, exist_ok=True)
        cmd = [
            edge_exe,
            f"--remote-debugging-port={port}",
            f"--user-data-dir={profile_dir}",
        ]
        if data.get("proxy"):
            cmd.append(f"--proxy-server={data['proxy']}")
        cmd.append("https://es-la.facebook.com")

        self.log(f"🚀 Lanzando Edge (puerto {port}, perfil {profile_dir}, proxy: {data.get('proxy') or 'sin proxy'})...")
        self.lbl_port_status.configure(text=f"⏳ Abriendo Edge en puerto {port}...", text_color="#93c5fd")
        try:
            subprocess.Popen(cmd)
        except Exception as e:
            self.log(f"❌ Error lanzando Edge: {e}")
            return
        for _ in range(25):
            if puerto_abierto("127.0.0.1", port):
                self.log(f"✅ Edge listo en 127.0.0.1:{port}. Inicia sesión en esa ventana.")
                self.verificar_estado_puerto(forzar=True)
                self.lbl_status.configure(text="🟢 Edge listo para conectar.", text_color="#22c55e")
                return
            time.sleep(0.5)
        self.log(f"⚠️ Edge lanzado, pero el puerto {port} aún no responde.")
        self.verificar_estado_puerto(forzar=True)

    def iniciar_cuenta(self):
        self.app.iniciar_una_cuenta(self)

    def toggle_pausa_cuenta(self):
        self.app.toggle_pausa_cuenta(self)

    def detener_cuenta(self):
        self.app.detener_cuenta(self)

    def eliminar_cuenta(self):
        self.app.eliminar_cuenta(self)

    def log(self, msg):
        self.txt_log.configure(state="normal")
        self.txt_log.insert("end", msg + "\n")
        self.txt_log.see("end")
        self.txt_log.configure(state="disabled")

    def cargar_historial(self, silencioso=False):
        nombre_cuenta = self.ent_nombre.get().strip() or self.account.get("nombre", "")
        try:
            datos = self.app.storage.obtener_hallazgos_por_cuenta(nombre_cuenta)
            self.hallazgos_mem = datos
            self._refrescar_tabla()
            if not silencioso:
                self.log(f"🔄 Historial cargado para '{nombre_cuenta}': {len(datos)} registros.")
        except Exception as e:
            self.log(f"⚠️ Error cargando historial: {e}")

    def _refrescar_tabla(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        cat_sel = self.cmb_filtro_cat.get() if hasattr(self, "cmb_filtro_cat") else "Todas"
        q = normalizar_texto(self.ent_buscar.get() if hasattr(self, "ent_buscar") else "")

        for r in self.hallazgos_mem:
            if cat_sel != "Todas" and (r.get("categoria") or "General") != cat_sel:
                continue
            if q:
                blob = normalizar_texto(" ".join(str(r.get(k, "")) for k in (
                    "keyword", "ubicacion", "grupo", "telefono_ocr",
                    "telefono_link", "wa_link", "contexto", "origen", "categoria"
                )))
                if q not in blob:
                    continue
            self.tree.insert(
                "", "end",
                values=(
                    r.get("fecha", ""), r.get("keyword", ""), r.get("ubicacion", ""), r.get("grupo", ""),
                    r.get("miembros", ""), r.get("categoria", "General"),
                    r.get("telefono_ocr", ""), r.get("telefono_link", ""), r.get("wa_link", ""),
                    r.get("estado_link", ""), r.get("origen", ""),
                    r.get("contexto", ""), r.get("evidencia", "")
                )
            )

    def agregar_resultado(self, item):
        self.hallazgos_mem.append(item)
        cat_sel = self.cmb_filtro_cat.get() if hasattr(self, "cmb_filtro_cat") else "Todas"
        q = normalizar_texto(self.ent_buscar.get() if hasattr(self, "ent_buscar") else "")
        if cat_sel != "Todas" and (item.get("categoria") or "General") != cat_sel:
            return
        if q:
            blob = normalizar_texto(" ".join(str(item.get(k, "")) for k in (
                "keyword", "ubicacion", "grupo", "telefono_ocr",
                "telefono_link", "wa_link", "contexto", "origen", "categoria"
            )))
            if q not in blob:
                return
        self.tree.insert(
            "", "end",
            values=(
                item["fecha"], item["keyword"], item["ubicacion"], item["grupo"],
                item["miembros"], item.get("categoria", "General"),
                item["telefono_ocr"], item["telefono_link"], item["wa_link"],
                item.get("estado_link", ""), item.get("origen", ""),
                item.get("contexto", ""), item.get("evidencia", "")
            )
        )


# ==========================================================
# INTERFAZ PRINCIPAL MULTICUENTA
# ==========================================================
class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Scrolleo de Info MULTICUENTA - Dashboard, Programador, Proxy y Gestión de Cuentas")
        self.geometry("1480x940")
        self.minsize(1280, 840)

        self.log_queue = queue.Queue()
        self.result_queue = queue.Queue()
        self.status_queue = queue.Queue()
        self.alert_queue = queue.Queue()

        self.storage = Storage()
        self.config_data = cargar_config()
        self.cuentas = cargar_cuentas()

        self.stop_events = {}
        self.pause_events = {}
        self.threads = {}
        self.scrapers = {}

        self.account_panels = {}
        self.leads_mem = []
        self.hallazgos_global = []

        # Scheduler state
        self.scheduler_active = False
        self.scheduler_next_ts = None
        self.scheduler_mode = "hours"
        self.scheduler_interval_sec = 0
        self.scheduler_daily_time = (0, 0)
        self.scheduler_post_finish_min = 30
        self.scheduler_target = "Todas las cuentas"
        self.scheduler_waiting_finish = False
        self.scheduler_target_cids = []
        self._scheduler_stop = threading.Event()
        self._last_port_poll = 0.0

        self._construir_ui()
        self.after(150, self._procesar_colas)
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def _construir_ui(self):
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        top = ctk.CTkFrame(self)
        top.grid(row=0, column=0, sticky="ew", padx=10, pady=(8, 4))

        self.btn_all_start = ctk.CTkButton(
            top, text="▶ Iniciar TODAS las cuentas",
            fg_color="#1f6f43", hover_color="#175432",
            command=self.iniciar_todas
        )
        self.btn_all_start.pack(side="left", padx=4, pady=4)

        self.btn_all_pause = ctk.CTkButton(
            top, text="⏸ Pausar TODAS",
            fg_color="#b5651d", hover_color="#8a4c15",
            command=self.pausar_todas
        )
        self.btn_all_pause.pack(side="left", padx=4, pady=4)

        self.btn_all_stop = ctk.CTkButton(
            top, text="⏹ Detener TODAS",
            fg_color="#8b1e1e", hover_color="#661414",
            command=self.detener_todas
        )
        self.btn_all_stop.pack(side="left", padx=4, pady=4)

        ctk.CTkButton(
            top, text="🧹 Limpiar visitados",
            fg_color="#444444", hover_color="#555555",
            command=self.limpiar_visitados
        ).pack(side="left", padx=4, pady=4)

        ctk.CTkButton(
            top, text="🏷️ Reclasificar",
            fg_color="#0f766e", hover_color="#115e59",
            command=self.reclasificar_db
        ).pack(side="left", padx=4, pady=4)

        ctk.CTkButton(
            top, text="📂 Resultados",
            fg_color="#333333", hover_color="#444444",
            command=self.abrir_resultados
        ).pack(side="left", padx=4, pady=4)

        ctk.CTkButton(
            top, text="➕ Añadir Cuenta",
            fg_color="#2563eb", hover_color="#1d4ed8",
            command=self.agregar_nueva_cuenta
        ).pack(side="left", padx=6, pady=4)

        ctk.CTkButton(
            top, text="❌ Cerrar Programa",
            fg_color="#991b1b", hover_color="#7f1d1d",
            command=self._on_close
        ).pack(side="right", padx=4, pady=4)

        self.tabview = ctk.CTkTabview(self)
        self.tabview.grid(row=1, column=0, sticky="nsew", padx=10, pady=(2, 8))

        tab_dash = self.tabview.add("📊 Dashboard")
        self.dashboard_panel = DashboardPanel(tab_dash, self)
        self.dashboard_panel.pack(fill="both", expand=True)

        tab_global = self.tabview.add("⚙️ Global / Plantillas / Programador")
        self._construir_tab_global(tab_global)

        for cuenta in self.cuentas:
            self._crear_panel_cuenta(cuenta, es_nueva=False)

        self.btn_plus_tab = None
        try:
            seg_btn = getattr(self.tabview, "_segmented_button", None)
            if seg_btn is not None:
                self.btn_plus_tab = ctk.CTkButton(
                    seg_btn,
                    text="➕",
                    width=34,
                    height=26,
                    fg_color="#1f6f43",
                    hover_color="#175432",
                    command=self.agregar_nueva_cuenta
                )
                self._reposicionar_boton_mas()
        except Exception:
            pass

        tab_leads = self.tabview.add("⭐ Leads Únicos (Todas)")
        self._construir_tab_leads(tab_leads)
        self._reposicionar_boton_mas()

        self.cargar_leads_unicos()

        if not OCR_OK:
            messagebox.showwarning("OCR no detectado", "Instala rapidocr-onnxruntime, pillow y numpy para el OCR.")

    def _reposicionar_boton_mas(self):
        if getattr(self, "btn_plus_tab", None) is not None:
            try:
                self.btn_plus_tab.pack_forget()
                self.btn_plus_tab.pack(side="right", padx=(6, 2), pady=3)
            except Exception:
                pass

    def _crear_panel_cuenta(self, cuenta, es_nueva=False):
        nombre_tab = f"👤 {cuenta.get('nombre', cuenta['id'])}"
        tab = self.tabview.add(nombre_tab)
        panel = AccountPanel(tab, self, cuenta, es_nueva=es_nueva)
        panel.tab_title = nombre_tab
        panel.pack(fill="both", expand=True)
        self.account_panels[cuenta["id"]] = panel

        self.stop_events[cuenta["id"]] = threading.Event()
        self.pause_events[cuenta["id"]] = threading.Event()
        return panel, nombre_tab

    def agregar_nueva_cuenta(self):
        nums = []
        for cid in self.account_panels.keys():
            m = re.search(r'(\d+)$', cid)
            if m:
                nums.append(int(m.group(1)))
        siguiente_num = (max(nums) if nums else 0) + 1
        nuevo_id = f"cuenta_{siguiente_num}"

        puertos = []
        for p in self.account_panels.values():
            try:
                puertos.append(int(p.ent_port.get()))
            except Exception:
                pass
        siguiente_puerto = (max(puertos) if puertos else 9224) + 1
        while puerto_abierto("127.0.0.1", siguiente_puerto):
            siguiente_puerto += 1

        nombre_base = f"Cuenta {siguiente_num}"
        nueva_cuenta = {
            "id": nuevo_id,
            "nombre": nombre_base,
            "port": siguiente_puerto,
            "profile_dir": f"EdgeProfile_Cuenta{siguiente_num}",
            "proxy": "",
            "keywords": [],
            "locations": [],
            "termino": "",
            "max_scrolls": 5,
            "max_posts": 30,
            "max_grupos": 3,
            "max_ocr": 10,
            "enabled": True,
        }
        self.cuentas.append(nueva_cuenta)

        panel, nombre_tab = self._crear_panel_cuenta(nueva_cuenta, es_nueva=True)
        self._reposicionar_boton_mas()
        self.guardar_cuentas_en_vivo()
        self.actualizar_opciones_scheduler()

        try:
            self.tabview.set(nombre_tab)
        except Exception:
            pass
        self._log_global(f"🆕 Cuenta agregada: {nombre_base} (Puerto {siguiente_puerto} listo para abrir Edge)")
        panel.verificar_estado_puerto(forzar=True)

    def eliminar_cuenta(self, panel: AccountPanel):
        cid = panel.account_id
        nombre = panel.ent_nombre.get().strip() or panel.account.get("nombre", cid)
        profile_dir_name = panel.account.get("profile_dir", f"EdgeProfile_{cid}")
        profile_dir = os.path.join(BASE_DIR, profile_dir_name)

        if not messagebox.askyesno(
            "Eliminar cuenta",
            f"¿Eliminar la cuenta '{nombre}' del programa?\n\n"
            f"Se borrará su pestaña y su configuración de cuentas.json.\n"
            f"Los registros históricos en la base de datos no se borran automáticamente."
        ):
            return

        borrar_perfil = messagebox.askyesno(
            "¿Eliminar perfil de Edge?",
            f"¿Deseas eliminar también la carpeta del perfil de Edge ({profile_dir_name})?\n\n"
            f"• Sí = borra la sesión de Facebook de esta cuenta.\n"
            f"• No = conserva la carpeta por si deseas reutilizarla."
        )

        # 1. Detener hilo si está activo
        th = self.threads.get(cid)
        if th and th.is_alive():
            self.stop_events.setdefault(cid, threading.Event()).set()
            self.pause_events.setdefault(cid, threading.Event()).clear()
            try:
                th.join(timeout=2.5)
            except Exception:
                pass

        # 2. Eliminar pestaña de la interfaz
        tab_title = getattr(panel, "tab_title", f"👤 {nombre}")
        try:
            self.tabview.delete(tab_title)
        except Exception:
            pass

        # 3. Limpiar referencias
        self.account_panels.pop(cid, None)
        self.stop_events.pop(cid, None)
        self.pause_events.pop(cid, None)
        self.threads.pop(cid, None)
        self.scrapers.pop(cid, None)
        self.cuentas = [c for c in self.cuentas if c.get("id") != cid]

        # 4. Reposicionar botón +
        self._reposicionar_boton_mas()

        # 5. Guardar configuración y actualizar UI
        self.guardar_cuentas_en_vivo()
        self.actualizar_opciones_scheduler()
        if self.scheduler_target == nombre:
            self.scheduler_target = "Todas las cuentas"
            if hasattr(self, "cmb_sched_target"):
                self.cmb_sched_target.set("Todas las cuentas")

        try:
            self.tabview.set("📊 Dashboard")
        except Exception:
            pass

        self.cargar_leads_unicos()
        self.dashboard_panel.actualizar()
        self._log_global(f"🗑️ Cuenta eliminada: {nombre}")

        # 6. Eliminar carpeta de perfil si lo pidió
        if borrar_perfil and os.path.exists(profile_dir):
            try:
                shutil.rmtree(profile_dir, ignore_errors=True)
                self._log_global(f"🧹 Perfil eliminado: {profile_dir_name}")
            except Exception as e:
                self._log_global(f"⚠️ No se pudo eliminar perfil {profile_dir_name}: {e}")

    def _construir_tab_global(self, parent):
        parent.grid_columnconfigure(0, weight=1)
        parent.grid_rowconfigure(0, weight=1)

        frame = ctk.CTkScrollableFrame(parent, label_text="Configuración Global, Plantillas, IA y Programador")
        frame.grid(row=0, column=0, sticky="nsew", padx=8, pady=8)

        ctk.CTkLabel(frame, text="⏰ Programador automático de rondas", font=ctk.CTkFont(size=14, weight="bold")).pack(anchor="w", padx=8, pady=(8, 4))
        f_sched = ctk.CTkFrame(frame)
        f_sched.pack(fill="x", padx=8, pady=4)

        ctk.CTkLabel(f_sched, text="Modo:").grid(row=0, column=0, padx=6, pady=4, sticky="w")
        self.cmb_sched_modo = ctk.CTkComboBox(
            f_sched,
            values=["Cada X minutos", "Cada X horas", "Hora específica (HH:MM)"],
            width=220,
            command=self._cambiar_modo_scheduler
        )
        self.cmb_sched_modo.grid(row=0, column=1, padx=4, pady=4)
        self.cmb_sched_modo.set("Cada X horas")

        self.lbl_sched_val = ctk.CTkLabel(f_sched, text="Valor (horas, ej. 2 o 4):")
        self.lbl_sched_val.grid(row=1, column=0, padx=6, pady=4, sticky="w")
        self.ent_sched_val = ctk.CTkEntry(f_sched, width=110)
        self.ent_sched_val.grid(row=1, column=1, padx=4, pady=4, sticky="w")
        self.ent_sched_val.insert(0, "2")

        self.lbl_sched_post = ctk.CTkLabel(f_sched, text="Minutos tras terminar (solo si repite):")
        self.lbl_sched_post.grid(row=2, column=0, padx=6, pady=4, sticky="w")
        self.ent_sched_post_min = ctk.CTkEntry(f_sched, width=110)
        self.ent_sched_post_min.grid(row=2, column=1, padx=4, pady=4, sticky="w")
        self.ent_sched_post_min.insert(0, "30")

        ctk.CTkLabel(f_sched, text="Aplicar a:").grid(row=3, column=0, padx=6, pady=4, sticky="w")
        opciones_cuentas = ["Todas las cuentas"] + [c.get("nombre", c["id"]) for c in self.cuentas]
        self.cmb_sched_target = ctk.CTkComboBox(f_sched, values=opciones_cuentas, width=220)
        self.cmb_sched_target.grid(row=3, column=1, padx=4, pady=4, sticky="w")
        self.cmb_sched_target.set("Todas las cuentas")

        f_sched_btns = ctk.CTkFrame(f_sched)
        f_sched_btns.grid(row=4, column=0, columnspan=2, sticky="w", padx=6, pady=6)
        ctk.CTkButton(f_sched_btns, text="⏰ Activar programación", command=self.activar_programador, fg_color="#2563eb").pack(side="left", padx=4)
        ctk.CTkButton(f_sched_btns, text="⏹ Cancelar programación", command=self.cancelar_programador, fg_color="#b91c1c").pack(side="left", padx=4)

        self.lbl_sched_estado = ctk.CTkLabel(f_sched, text="Programador inactivo.", font=ctk.CTkFont(size=12), text_color="#93c5fd")
        self.lbl_sched_estado.grid(row=5, column=0, columnspan=2, padx=6, pady=(0, 6), sticky="w")

        self._cambiar_modo_scheduler("Cada X horas")

        ctk.CTkLabel(frame, text="💬 Plantilla por categoría", font=ctk.CTkFont(size=14, weight="bold")).pack(anchor="w", padx=8, pady=(14, 2))
        self.cmb_plantilla = ctk.CTkComboBox(
            frame,
            values=list(self.config_data["plantillas"].keys()),
            command=self._cambiar_plantilla,
            width=260
        )
        self.cmb_plantilla.pack(anchor="w", padx=8, pady=2)
        self.cmb_plantilla.set("General")

        self.txt_plantilla = ctk.CTkTextbox(frame, height=80)
        self.txt_plantilla.pack(fill="x", padx=8, pady=4)
        self.txt_plantilla.insert("1.0", self.config_data["plantillas"].get("General", ""))

        ctk.CTkButton(frame, text="💾 Guardar plantilla", command=self._guardar_plantilla, width=180).pack(anchor="w", padx=8, pady=4)

        ctk.CTkLabel(frame, text="✨ Personalización de mensajes con IA (opcional)", font=ctk.CTkFont(size=14, weight="bold")).pack(anchor="w", padx=8, pady=(14, 2))
        self.chk_ia = ctk.CTkCheckBox(frame, text="Usar personalización inteligente / IA al abrir WhatsApp")
        if self.config_data.get("usar_ia_mensaje", True):
            self.chk_ia.select()
        self.chk_ia.pack(anchor="w", padx=8, pady=4)

        ctk.CTkLabel(frame, text="OpenAI API Key opcional (si se deja vacío usa generador local):").pack(anchor="w", padx=8, pady=(4, 0))
        self.ent_ia_key = ctk.CTkEntry(frame, width=360, placeholder_text="sk-...")
        self.ent_ia_key.pack(anchor="w", padx=8, pady=4)
        if self.config_data.get("ia_api_key"):
            self.ent_ia_key.insert(0, self.config_data["ia_api_key"])

        ctk.CTkLabel(frame, text="🛡️ Anti-bloqueo global", font=ctk.CTkFont(size=14, weight="bold")).pack(anchor="w", padx=8, pady=(14, 2))
        f_anti = ctk.CTkFrame(frame)
        f_anti.pack(fill="x", padx=8, pady=4)

        ctk.CTkLabel(f_anti, text="Límite sesión (min, 0 = sin límite):").grid(row=0, column=0, padx=6, pady=4, sticky="w")
        self.ent_max_min = ctk.CTkEntry(f_anti, width=60)
        self.ent_max_min.grid(row=0, column=1, padx=4, pady=4)
        self.ent_max_min.insert(0, str(self.config_data.get("max_minutos", 0)))

        ctk.CTkLabel(f_anti, text="Pausa larga cada N grupos:").grid(row=1, column=0, padx=6, pady=4, sticky="w")
        self.ent_pausa_cada = ctk.CTkEntry(f_anti, width=60)
        self.ent_pausa_cada.grid(row=1, column=1, padx=4, pady=4)
        self.ent_pausa_cada.insert(0, str(self.config_data.get("pausa_larga_cada", 5)))

        ctk.CTkLabel(f_anti, text="Pausa min/max (seg):").grid(row=2, column=0, padx=6, pady=4, sticky="w")
        f_ps = ctk.CTkFrame(f_anti)
        f_ps.grid(row=2, column=1, sticky="w", padx=4, pady=4)
        self.ent_pausa_min = ctk.CTkEntry(f_ps, width=45)
        self.ent_pausa_min.pack(side="left", padx=2)
        self.ent_pausa_min.insert(0, str(self.config_data.get("pausa_larga_min", 15)))
        self.ent_pausa_max = ctk.CTkEntry(f_ps, width=45)
        self.ent_pausa_max.pack(side="left", padx=2)
        self.ent_pausa_max.insert(0, str(self.config_data.get("pausa_larga_max", 35)))

        self.chk_validar = ctk.CTkCheckBox(frame, text="Validar links de WhatsApp automáticamente")
        self.chk_validar.select()
        self.chk_validar.pack(anchor="w", padx=8, pady=4)

        self.chk_skip = ctk.CTkCheckBox(frame, text="Saltar grupos ya visitados")
        self.chk_skip.select()
        self.chk_skip.pack(anchor="w", padx=8, pady=4)

        self.chk_pausa_bloqueo = ctk.CTkCheckBox(frame, text="Auto-pausar cuenta si Facebook bloquea/captcha")
        self.chk_pausa_bloqueo.select()
        self.chk_pausa_bloqueo.pack(anchor="w", padx=8, pady=4)

        self.lbl_global_status = ctk.CTkLabel(frame, text="Listo.", wraplength=700, justify="left")
        self.lbl_global_status.pack(anchor="w", padx=8, pady=(10, 4))

    def _construir_tab_leads(self, parent):
        parent.grid_rowconfigure(2, weight=1)
        parent.grid_columnconfigure(0, weight=1)

        filtro = ctk.CTkFrame(parent)
        filtro.grid(row=0, column=0, sticky="ew", padx=4, pady=(2, 2))
        ctk.CTkLabel(filtro, text="Filtrar categoría:").pack(side="left", padx=(4, 2))
        self.cmb_filtro_cat_u = ctk.CTkComboBox(
            filtro,
            values=["Todas"] + [c for c, _ in CATEGORIAS_REGLAS] + ["General"],
            command=lambda _: self._refrescar_tabla_leads()
        )
        self.cmb_filtro_cat_u.pack(side="left", padx=4)
        self.cmb_filtro_cat_u.set("Todas")
        ctk.CTkLabel(filtro, text="Buscar:").pack(side="left", padx=(8, 2))
        self.ent_buscar_u = ctk.CTkEntry(filtro, width=200, placeholder_text="texto, grupo, número, cuenta...")
        self.ent_buscar_u.pack(side="left", padx=4)
        self.ent_buscar_u.bind("<KeyRelease>", lambda e: self._refrescar_tabla_leads())

        bar = ctk.CTkFrame(parent)
        bar.grid(row=1, column=0, sticky="ew", padx=4, pady=(2, 4))
        ctk.CTkButton(bar, text="🔗 Abrir link", command=lambda: self._abrir_link_tree(self.tree_unicos), width=105).pack(side="left", padx=2)
        ctk.CTkButton(bar, text="💬 WhatsApp", command=lambda: self._abrir_whatsapp_tree(self.tree_unicos), width=110, fg_color="#15803d", hover_color="#166534").pack(side="left", padx=2)
        ctk.CTkButton(bar, text="✨ WhatsApp IA", command=lambda: self._abrir_whatsapp_tree(self.tree_unicos, usar_ia=True), width=125, fg_color="#7c3aed", hover_color="#6d28d9").pack(side="left", padx=2)
        ctk.CTkButton(bar, text="🖼️ Ver evidencia", command=lambda: self._ver_evidencia_tree(self.tree_unicos), width=125).pack(side="left", padx=2)
        ctk.CTkButton(bar, text="📋 Copiar link", command=lambda: self._copiar_link_tree(self.tree_unicos), width=105).pack(side="left", padx=2)
        ctk.CTkButton(bar, text="🔄 Recargar", command=self.cargar_leads_unicos, width=90).pack(side="left", padx=2)
        ctk.CTkButton(bar, text="🔍 Validar Links WA", command=self.validar_links_existentes, width=145).pack(side="left", padx=2)

        cols_u = ("tipo", "valor", "link", "categoria", "estado_link", "veces", "grupos", "cuentas", "contexto", "evidencia")
        self.tree_unicos = ttk.Treeview(parent, columns=cols_u, show="headings")
        headings_u = [
            ("tipo", "Tipo / Origen", 115), ("valor", "Teléfono / Link", 140),
            ("link", "Link Acción", 180), ("categoria", "Categoría", 105),
            ("estado_link", "Estado Link", 110), ("veces", "Veces", 50),
            ("grupos", "Grupos", 160), ("cuentas", "Cuentas", 130),
            ("contexto", "Contexto", 150), ("evidencia", "Evidencia", 80)
        ]
        for col, txt, w in headings_u:
            self.tree_unicos.heading(col, text=txt)
            self.tree_unicos.column(col, width=w, anchor="center" if col in ("tipo", "veces", "estado_link", "categoria") else "w")

        self.tree_unicos.grid(row=2, column=0, sticky="nsew")
        scroll_u = ttk.Scrollbar(parent, orient="vertical", command=self.tree_unicos.yview)
        self.tree_unicos.configure(yscrollcommand=scroll_u.set)
        scroll_u.grid(row=2, column=1, sticky="ns")
        self.tree_unicos.bind("<Double-1>", lambda e: self._abrir_link_tree(self.tree_unicos))

    # ---------- Edición en vivo de cuentas ----------
    def cambiar_nombre_cuenta_en_vivo(self, panel: AccountPanel, old_name: str, new_name: str):
        old_tab_title = getattr(panel, "tab_title", f"👤 {old_name}")
        new_tab_title = f"👤 {new_name}"
        try:
            seg_btn = getattr(self.tabview, "_segmented_button", None)
            tab_dict = getattr(self.tabview, "_tab_dict", None)
            if seg_btn is not None and hasattr(seg_btn, "_buttons_dict") and isinstance(tab_dict, dict):
                buttons_dict = seg_btn._buttons_dict
                if old_tab_title in tab_dict and old_tab_title in buttons_dict:
                    tab_dict[new_tab_title] = tab_dict.pop(old_tab_title)
                    btn = buttons_dict.pop(old_tab_title)
                    btn.configure(text=new_tab_title)
                    buttons_dict[new_tab_title] = btn
                    if seg_btn.get() == old_tab_title:
                        seg_btn.set(new_tab_title)
                else:
                    for key, btn in list(buttons_dict.items()):
                        try:
                            if key == old_tab_title or btn.cget("text") == old_tab_title:
                                btn.configure(text=new_tab_title)
                                buttons_dict.pop(key, None)
                                buttons_dict[new_tab_title] = btn
                                if key in tab_dict:
                                    tab_dict[new_tab_title] = tab_dict.pop(key)
                                if seg_btn.get() == key:
                                    seg_btn.set(new_tab_title)
                                break
                        except Exception:
                            pass
            panel.tab_title = new_tab_title
        except Exception:
            pass

        try:
            panel.left_frame.configure(label_text=f"Configuración: {new_name}")
            panel.lbl_log_titulo.configure(text=f"Registro en vivo - {new_name}")
        except Exception:
            pass

        self.actualizar_opciones_scheduler()

        if old_name and new_name and old_name != new_name:
            try:
                self.storage.renombrar_cuenta(old_name, new_name)
            except Exception:
                pass

        scraper = self.scrapers.get(panel.account_id)
        if scraper is not None:
            scraper.account_name = new_name

        panel.cargar_historial(silencioso=True)
        self.cargar_leads_unicos()
        self.dashboard_panel.actualizar()

    def actualizar_opciones_scheduler(self):
        if not hasattr(self, "cmb_sched_target"):
            return
        actual = self.cmb_sched_target.get()
        opciones = ["Todas las cuentas"] + [
            (p.ent_nombre.get().strip() or p.account_id) for p in self.account_panels.values()
        ]
        self.cmb_sched_target.configure(values=opciones)
        if actual in opciones:
            self.cmb_sched_target.set(actual)
        else:
            self.cmb_sched_target.set("Todas las cuentas")

    def guardar_cuentas_en_vivo(self):
        guardar_cuentas([p.account for p in self.account_panels.values()])

    # ---------- Programador ----------
    def _cambiar_modo_scheduler(self, modo):
        if modo == "Cada X minutos":
            self.lbl_sched_val.configure(text="Valor (minutos, ej. 10 o 20):")
            self.ent_sched_val.delete(0, "end")
            self.ent_sched_val.insert(0, "20")
            self.lbl_sched_post.configure(text="Minutos tras terminar (opcional):")
        elif modo == "Cada X horas":
            self.lbl_sched_val.configure(text="Valor (horas, ej. 2 o 4):")
            self.ent_sched_val.delete(0, "end")
            self.ent_sched_val.insert(0, "2")
            self.lbl_sched_post.configure(text="Minutos tras terminar (opcional):")
        else:
            self.lbl_sched_val.configure(text="Hora de inicio (HH:MM, ej. 09:30):")
            self.ent_sched_val.delete(0, "end")
            self.ent_sched_val.insert(0, "09:30")
            self.lbl_sched_post.configure(text="Minutos para repetir tras terminar (0 = solo diario):")
            self.ent_sched_post_min.delete(0, "end")
            self.ent_sched_post_min.insert(0, "30")

    def activar_programador(self):
        modo = self.cmb_sched_modo.get()
        val_txt = self.ent_sched_val.get().strip()
        target = self.cmb_sched_target.get()

        try:
            post_min = int(self.ent_sched_post_min.get() or 0)
            if post_min < 0:
                post_min = 0
        except ValueError:
            messagebox.showerror("Valor inválido", "Los minutos tras terminar deben ser un entero >= 0.")
            return

        if modo == "Cada X minutos":
            try:
                mins = float(val_txt)
                if mins < 1:
                    raise ValueError()
            except ValueError:
                messagebox.showerror("Valor inválido", "Ingresa un número de minutos mayor o igual a 1 (ej. 10, 20).")
                return
            self.scheduler_mode = "minutes"
            self.scheduler_interval_sec = mins * 60
            self.scheduler_next_ts = time.time() + self.scheduler_interval_sec

        elif modo == "Cada X horas":
            try:
                horas = float(val_txt)
                if horas <= 0:
                    raise ValueError()
            except ValueError:
                messagebox.showerror("Valor inválido", "Ingresa un número de horas mayor a 0 (ej. 1, 2, 4).")
                return
            self.scheduler_mode = "hours"
            self.scheduler_interval_sec = horas * 3600
            self.scheduler_next_ts = time.time() + self.scheduler_interval_sec

        else:
            m = re.match(r'^(\d{1,2}):(\d{2})$', val_txt)
            if not m:
                messagebox.showerror("Hora inválida", "Usa formato HH:MM (ej. 09:30).")
                return
            hh, mm = int(m.group(1)), int(m.group(2))
            if not (0 <= hh < 24 and 0 <= mm < 60):
                messagebox.showerror("Hora inválida", "Hora fuera de rango.")
                return
            self.scheduler_mode = "daily"
            self.scheduler_daily_time = (hh, mm)
            self.scheduler_post_finish_min = post_min
            now = datetime.now()
            nxt = now.replace(hour=hh, minute=mm, second=0, microsecond=0)
            if nxt <= now:
                nxt += timedelta(days=1)
            self.scheduler_next_ts = nxt.timestamp()

        self.scheduler_target = target
        self.scheduler_post_finish_min = post_min
        self.scheduler_waiting_finish = False
        self.scheduler_target_cids = []
        self.scheduler_active = True
        self._scheduler_stop.clear()

        threading.Thread(target=self._scheduler_loop, daemon=True).start()
        self._actualizar_label_programador()
        self._log_global(f"⏰ Programador activado ({modo} -> {target})")

    def cancelar_programador(self):
        self.scheduler_active = False
        self.scheduler_waiting_finish = False
        self._scheduler_stop.set()
        self.lbl_sched_estado.configure(text="Programador cancelado.")
        self._log_global("⏹️ Programador cancelado.")

    def _scheduler_loop(self):
        while self.scheduler_active and not self._scheduler_stop.is_set():
            if self.scheduler_waiting_finish:
                vivas = []
                for cid in self.scheduler_target_cids:
                    th = self.threads.get(cid)
                    if th and th.is_alive():
                        vivas.append(cid)
                if not vivas:
                    self.scheduler_waiting_finish = False
                    self.scheduler_target_cids = []
                    if self.scheduler_mode == "daily":
                        if self.scheduler_post_finish_min > 0:
                            self.scheduler_next_ts = time.time() + self.scheduler_post_finish_min * 60
                        else:
                            hh, mm = self.scheduler_daily_time
                            now = datetime.now()
                            nxt = now.replace(hour=hh, minute=mm, second=0, microsecond=0)
                            if nxt <= now:
                                nxt += timedelta(days=1)
                            self.scheduler_next_ts = nxt.timestamp()
                    else:
                        self.scheduler_next_ts = time.time() + self.scheduler_interval_sec

            elif self.scheduler_next_ts and time.time() >= self.scheduler_next_ts:
                target = self.scheduler_target
                self.after(0, lambda t=target: self._ejecutar_ronda_programada(t))

            self.after(0, self._actualizar_label_programador)
            time.sleep(2)

    def _actualizar_label_programador(self):
        if not self.scheduler_active:
            return
        if self.scheduler_waiting_finish:
            self.lbl_sched_estado.configure(
                text=f"⏰ Ronda en ejecución ({self.scheduler_target})... esperando a que termine para calcular la siguiente."
            )
            return
        if not self.scheduler_next_ts:
            return
        restante = max(0, int(self.scheduler_next_ts - time.time()))
        h = restante // 3600
        m = (restante % 3600) // 60
        s = restante % 60
        dt = datetime.fromtimestamp(self.scheduler_next_ts).strftime("%H:%M:%S")
        self.lbl_sched_estado.configure(
            text=f"⏰ ACTIVO ({self.scheduler_target}) | Próxima ejecución: {dt} (en {h:02d}:{m:02d}:{s:02d})"
        )

    def _ejecutar_ronda_programada(self, target):
        self._log_global(f"⏰ Ejecutando ronda programada para: {target}")
        started_cids = []

        if target == "Todas las cuentas":
            datos = self._obtener_todas_las_cuentas_ui()
            if datos is None:
                return
            cruces = self._validar_cruces_palabras(datos)
            if cruces:
                self._log_global("⚠️ Ronda programada omitida: hay palabras clave repetidas entre cuentas.")
                self.scheduler_next_ts = time.time() + 60
                return
            for cid, panel in self.account_panels.items():
                if self.threads.get(cid) and self.threads[cid].is_alive():
                    continue
                ok = self._lanzar_cuenta(panel, actualizar_datos=False)
                if ok:
                    started_cids.append(cid)
        else:
            for cid, panel in self.account_panels.items():
                nombre = panel.ent_nombre.get().strip() or panel.account.get("nombre", "")
                if nombre == target:
                    ok = self._lanzar_cuenta(panel, actualizar_datos=False)
                    if ok:
                        started_cids.append(cid)
                    break

        if started_cids:
            self.scheduler_target_cids = started_cids
            self.scheduler_waiting_finish = True
        else:
            self._log_global("⚠️ No se pudo iniciar ninguna cuenta en la ronda programada (¿Edge no está abierto?). Reintentando en 1 min.")
            self.scheduler_next_ts = time.time() + 60

    # ---------- Plantillas ----------
    def _cambiar_plantilla(self, cat):
        texto = self.config_data["plantillas"].get(cat, "")
        self.txt_plantilla.delete("1.0", "end")
        self.txt_plantilla.insert("1.0", texto)

    def _guardar_plantilla(self):
        cat = self.cmb_plantilla.get().strip() or "General"
        texto = self.txt_plantilla.get("1.0", "end").strip()
        self.config_data["plantillas"][cat] = texto
        guardar_config(self.config_data)
        self.cmb_plantilla.configure(values=list(self.config_data["plantillas"].keys()))
        self._log_global(f"💾 Plantilla guardada para: {cat}")

    # ---------- Validación de cruces de palabras ----------
    def _validar_cruces_palabras(self, cuentas_datos):
        mapa = {}
        for c in cuentas_datos:
            for kw in c.get("keywords", []):
                k = normalizar_texto(kw)
                if not k:
                    continue
                mapa.setdefault(k, []).append(c.get("nombre") or c.get("id"))
        return {k: lista for k, lista in mapa.items() if len(set(lista)) > 1}

    def _obtener_todas_las_cuentas_ui(self):
        resultado = []
        try:
            for cid, panel in self.account_panels.items():
                resultado.append(panel.obtener_datos())
        except ValueError as e:
            messagebox.showerror("Datos inválidos", str(e))
            return None
        guardar_cuentas(resultado)
        return resultado

    # ---------- Iniciar / Pausar / Detener ----------
    def iniciar_una_cuenta(self, panel):
        datos = self._obtener_todas_las_cuentas_ui()
        if datos is None:
            return
        cruces = self._validar_cruces_palabras(datos)
        if cruces:
            texto = "\n".join(f"• {k}: {', '.join(v)}" for k, v in cruces.items())
            messagebox.showerror(
                "Palabras repetidas entre cuentas",
                f"Las siguientes palabras clave se repiten entre cuentas y no deben cruzarse:\n\n{texto}"
            )
            return
        self._lanzar_cuenta(panel)

    def iniciar_todas(self):
        datos = self._obtener_todas_las_cuentas_ui()
        if datos is None:
            return
        cruces = self._validar_cruces_palabras(datos)
        if cruces:
            texto = "\n".join(f"• {k}: {', '.join(v)}" for k, v in cruces.items())
            messagebox.showerror(
                "Palabras repetidas entre cuentas",
                f"Cada cuenta debe tener palabras clave distintas. Corrige:\n\n{texto}"
            )
            return

        try:
            self.config_data["max_minutos"] = int(self.ent_max_min.get() or 0)
            self.config_data["pausa_larga_cada"] = int(self.ent_pausa_cada.get() or 0)
            self.config_data["pausa_larga_min"] = int(self.ent_pausa_min.get() or 15)
            self.config_data["pausa_larga_max"] = int(self.ent_pausa_max.get() or 35)
            self.config_data["usar_ia_mensaje"] = bool(self.chk_ia.get())
            self.config_data["ia_api_key"] = self.ent_ia_key.get().strip()
            guardar_config(self.config_data)
        except ValueError:
            messagebox.showerror("Error", "Los valores anti-bloqueo deben ser números enteros.")
            return

        lanzadas = 0
        for cid, panel in self.account_panels.items():
            if self.threads.get(cid) and self.threads[cid].is_alive():
                panel.log("ℹ️ Esta cuenta ya está en ejecución.")
                continue
            ok = self._lanzar_cuenta(panel, actualizar_datos=False)
            if ok:
                lanzadas += 1

        if lanzadas:
            self._log_global(f"🚀 {lanzadas} cuentas iniciadas en paralelo.")
        else:
            self._log_global("⚠️ No se inició ninguna cuenta.")

    def _lanzar_cuenta(self, panel: AccountPanel, actualizar_datos=True):
        cid = panel.account_id
        if self.threads.get(cid) and self.threads[cid].is_alive():
            panel.log("ℹ️ Esta cuenta ya está en ejecución.")
            return False

        if actualizar_datos:
            try:
                data = panel.obtener_datos()
            except ValueError as e:
                panel.log(f"⚠️ {e}")
                return False
        else:
            data = panel.account

        if not data.get("keywords") or not data.get("locations"):
            panel.log("⚠️ Ingresa al menos una palabra clave y una ubicación.")
            return False

        stop_ev = self.stop_events.setdefault(cid, threading.Event())
        pause_ev = self.pause_events.setdefault(cid, threading.Event())
        stop_ev.clear()
        pause_ev.clear()

        port = data.get("port", 9222)
        debug_addr = f"127.0.0.1:{port}"

        if not puerto_abierto("127.0.0.1", port):
            panel.log(f"⚠️ Edge no está escuchando en el puerto {port}. Usa '🚀 Abrir Edge de esta cuenta' primero.")
            panel.verificar_estado_puerto(forzar=True)
            return False

        panel.btn_iniciar.configure(state="disabled")
        panel.btn_pausa.configure(state="normal", text="⏸ Pausar cuenta")
        panel.btn_detener.configure(state="normal")
        panel.lbl_status.configure(text="Ejecutando...", text_color="white")
        panel.log(f"🚀 Iniciando cuenta en puerto {port} (proxy: {data.get('proxy') or 'ninguno'})...")

        scraper = FacebookScraper(
            account_id=cid,
            account_name=data.get("nombre", cid),
            log_cb=lambda m, _cid=cid: self.log_queue.put((_cid, m)),
            result_cb=lambda r, _cid=cid: self.result_queue.put((_cid, r)),
            status_cb=lambda s, _cid=cid: self.status_queue.put((_cid, s)),
            alert_cb=lambda t, m, _cid=cid: self.alert_queue.put((_cid, t, m)),
            stop_event=stop_ev,
            pause_event=pause_ev,
            storage=self.storage,
            debug_address=debug_addr,
            proxy=data.get("proxy", ""),
            validar_links=bool(self.chk_validar.get()),
            auto_pausa_bloqueo=bool(self.chk_pausa_bloqueo.get()),
            max_minutos=self.config_data.get("max_minutos", 0),
            pausa_larga_cada=self.config_data.get("pausa_larga_cada", 5),
            pausa_larga_min=self.config_data.get("pausa_larga_min", 15),
            pausa_larga_max=self.config_data.get("pausa_larga_max", 35),
        )
        self.scrapers[cid] = scraper

        th = threading.Thread(
            target=scraper.run,
            kwargs=dict(
                keywords=data["keywords"],
                locations=data["locations"],
                termino_interno=data.get("termino", "WhatsApp"),
                max_scrolls=data.get("max_scrolls", 5),
                max_posts=data.get("max_posts", 30),
                max_grupos_por_busqueda=data.get("max_grupos", 3),
                saltar_visitados=bool(self.chk_skip.get()),
                max_imagenes_ocr=data.get("max_ocr", 10),
            ),
            daemon=True
        )
        self.threads[cid] = th
        th.start()
        return True

    def toggle_pausa_cuenta(self, panel: AccountPanel):
        cid = panel.account_id
        ev = self.pause_events.setdefault(cid, threading.Event())
        if ev.is_set():
            ev.clear()
            panel.btn_pausa.configure(text="⏸ Pausar cuenta")
            panel.log("▶️ Reanudado.")
        else:
            ev.set()
            panel.btn_pausa.configure(text="▶ Reanudar cuenta")
            panel.log("⏸️ Pausado.")

    def detener_cuenta(self, panel: AccountPanel):
        cid = panel.account_id
        ev = self.stop_events.setdefault(cid, threading.Event())
        ev.set()
        self.pause_events.setdefault(cid, threading.Event()).clear()
        panel.log("⏹️ Deteniendo...")

    def pausar_todas(self):
        for cid, panel in self.account_panels.items():
            th = self.threads.get(cid)
            if th and th.is_alive():
                self.pause_events.setdefault(cid, threading.Event()).set()
                panel.btn_pausa.configure(text="▶ Reanudar cuenta")
                panel.log("⏸️ Pausado (global).")

    def detener_todas(self):
        for cid, panel in self.account_panels.items():
            ev = self.stop_events.setdefault(cid, threading.Event())
            ev.set()
            self.pause_events.setdefault(cid, threading.Event()).clear()
            panel.log("⏹️ Deteniendo (global)...")

    # ---------- Limpieza y exportación ----------
    def limpiar_visitados(self):
        try:
            self.storage.limpiar_visitados()
            self._log_global("🧹 Lista de grupos visitados borrada.")
            self.dashboard_panel.actualizar()
        except Exception as e:
            self._log_global(f"⚠️ Error: {e}")

    def reclasificar_db(self):
        cambios = self.storage.reclasificar_todo()
        self._log_global(f"🏷️ Reclasificación completada. Registros actualizados: {cambios}")
        self.cargar_leads_unicos()
        for panel in self.account_panels.values():
            panel.cargar_historial(silencioso=True)
        self.dashboard_panel.actualizar()

    def abrir_resultados(self):
        os.makedirs(RESULTS_DIR, exist_ok=True)
        try:
            subprocess.Popen(f'explorer "{RESULTS_DIR}"')
        except Exception as e:
            self._log_global(f"No se pudo abrir carpeta: {e}")

    def validar_links_existentes(self):
        links = self.storage.obtener_links_wa_distintos()
        if not links:
            self._log_global("ℹ️ No hay links de WhatsApp guardados para validar.")
            return
        self._log_global(f"🔍 Validando {len(links)} links de WhatsApp...")

        def worker():
            for i, link in enumerate(links, start=1):
                clean = limpiar_link_wa(link)
                estado, info = validar_link_whatsapp(clean)
                self.storage.actualizar_estado_link(clean, estado, info)
                if clean != link:
                    self.storage.actualizar_estado_link(link, estado, info)
            self.log_queue.put(("__global__", "✅ Validación de links terminada."))
            self.result_queue.put(("__reload_leads__", None))

        threading.Thread(target=worker, daemon=True).start()

    # ---------- Tablas / Filtros ----------
    def cargar_leads_unicos(self):
        try:
            self.leads_mem = self.storage.obtener_leads_unicos()
            self._refrescar_tabla_leads()
            self._log_global(f"🔄 Leads únicos cargados: {len(self.leads_mem)}")
            self.dashboard_panel.actualizar()
        except Exception as e:
            self._log_global(f"⚠️ Error cargando leads únicos: {e}")

    def _refrescar_tabla_leads(self):
        for item in self.tree_unicos.get_children():
            self.tree_unicos.delete(item)
        cat_sel = self.cmb_filtro_cat_u.get() if hasattr(self, "cmb_filtro_cat_u") else "Todas"
        q = normalizar_texto(self.ent_buscar_u.get() if hasattr(self, "ent_buscar_u") else "")
        for l in self.leads_mem:
            if cat_sel != "Todas" and (l.get("categoria") or "General") != cat_sel:
                continue
            if q:
                blob = normalizar_texto(" ".join(str(l.get(k, "")) for k in (
                    "tipo", "valor", "link", "categoria", "estado_link",
                    "grupos", "contexto", "info_wa", "cuentas"
                )))
                if q not in blob:
                    continue
            self.tree_unicos.insert(
                "", "end",
                values=(
                    l["tipo"], l["valor"], l["link"], l.get("categoria", "General"),
                    l.get("estado_link", ""), l["veces"], l["grupos"],
                    l.get("cuentas", ""), l["contexto"], l.get("evidencia", "")
                )
            )

    # ---------- Acciones sobre filas ----------
    def _vals_de_fila(self, tree):
        item = tree.focus()
        if not item:
            return None
        return tree.item(item, "values")

    def _obtener_link_de_fila(self, tree):
        vals = self._vals_de_fila(tree)
        if not vals:
            return ""
        if tree is self.tree_unicos:
            return vals[2] if len(vals) >= 3 else ""
        return vals[8] if len(vals) >= 9 else ""

    def _obtener_evidencia_de_fila(self, tree):
        vals = self._vals_de_fila(tree)
        if not vals:
            return ""
        if tree is self.tree_unicos:
            return vals[9] if len(vals) >= 10 else ""
        return vals[12] if len(vals) >= 13 else ""

    def _obtener_datos_contacto_de_fila(self, tree):
        vals = self._vals_de_fila(tree)
        if not vals:
            return "", "General", "", ""
        if tree is self.tree_unicos:
            tel = vals[1] or ""
            cat = vals[3] or "General"
            link = vals[2] or ""
            ctx = vals[8] if len(vals) >= 9 else ""
        else:
            tel = vals[6] or vals[7] or ""
            cat = vals[5] or "General"
            link = vals[8] or ""
            ctx = vals[11] if len(vals) >= 12 else ""
        tel10 = normalizar_telefono(tel) or extraer_telefono_de_link(link)
        return tel10, cat, link, ctx

    def _abrir_link_tree(self, tree):
        link = self._obtener_link_de_fila(tree)
        if link:
            abrir_en_nueva_pestana(link)
        else:
            messagebox.showinfo("Sin link", "Selecciona una fila con link.")

    def _abrir_whatsapp_tree(self, tree, usar_ia=False):
        tel10, cat, link, ctx = self._obtener_datos_contacto_de_fila(tree)
        if not tel10:
            if link and "chat.whatsapp.com" in link.lower():
                abrir_en_nueva_pestana(link)
            else:
                messagebox.showinfo("Sin teléfono", "La fila seleccionada no tiene teléfono válido.")
            return

        plantilla = self.config_data["plantillas"].get(cat) or self.config_data["plantillas"].get("General", "")
        mensaje_actual = self.txt_plantilla.get("1.0", "end").strip()
        if mensaje_actual and self.cmb_plantilla.get().strip() == cat:
            plantilla = mensaje_actual

        usar_ia_cfg = bool(self.chk_ia.get()) if hasattr(self, "chk_ia") else self.config_data.get("usar_ia_mensaje", True)
        api_key = self.ent_ia_key.get().strip() if hasattr(self, "ent_ia_key") else self.config_data.get("ia_api_key", "")

        if usar_ia or usar_ia_cfg:
            mensaje = generar_mensaje_ia(ctx, cat, plantilla, api_key=api_key)
            self._log_global(f"✨ Mensaje personalizado generado: {mensaje[:90]}...")
        else:
            mensaje = plantilla

        abrir_whatsapp_con_mensaje(tel10, mensaje)

    def _ver_evidencia_tree(self, tree):
        ev = self._obtener_evidencia_de_fila(tree)
        if ev and os.path.exists(ev):
            abrir_archivo_evidencia(ev)
        else:
            messagebox.showinfo("Sin evidencia", "Esta fila no tiene imagen de evidencia.")

    def _copiar_link_tree(self, tree):
        link = self._obtener_link_de_fila(tree)
        if link:
            self.clipboard_clear()
            self.clipboard_append(link)
            messagebox.showinfo("Copiado", "Link copiado al portapapeles.")

    # ---------- Colas y logs ----------
    def _log_global(self, msg):
        if hasattr(self, "lbl_global_status"):
            self.lbl_global_status.configure(text=msg)

    def _mostrar_alerta(self, cid, titulo, mensaje):
        try:
            self.bell()
            win = ctk.CTkToplevel(self)
            win.title(titulo)
            win.geometry("460x230")
            win.attributes("-topmost", True)
            ctk.CTkLabel(win, text=f"🚨 {titulo}", font=ctk.CTkFont(size=18, weight="bold"), text_color="#ff4d4d").pack(pady=(18, 8))
            ctk.CTkLabel(win, text=mensaje, wraplength=420, justify="left").pack(padx=18, pady=8)
            ctk.CTkButton(win, text="Entendido", command=win.destroy).pack(pady=12)
        except Exception:
            pass

    def _procesar_colas(self):
        try:
            while True:
                cid, msg = self.log_queue.get_nowait()
                if cid == "__global__":
                    self._log_global(msg)
                elif cid in self.account_panels:
                    self.account_panels[cid].log(msg)
        except queue.Empty:
            pass

        try:
            while True:
                cid, item = self.result_queue.get_nowait()
                if cid == "__reload_leads__":
                    self.cargar_leads_unicos()
                elif cid in self.account_panels and isinstance(item, dict):
                    self.account_panels[cid].agregar_resultado(item)
                    self.hallazgos_global.append(item)
        except queue.Empty:
            pass

        try:
            while True:
                cid, status = self.status_queue.get_nowait()
                if cid in self.account_panels:
                    color = "#ff6b6b" if "Restringida" in status else "white"
                    self.account_panels[cid].lbl_status.configure(text=status, text_color=color)
        except queue.Empty:
            pass

        try:
            while True:
                cid, titulo, msg = self.alert_queue.get_nowait()
                self._mostrar_alerta(cid, titulo, msg)
        except queue.Empty:
            pass

        self._vigilar_hilos()
        self.after(150, self._procesar_colas)

    def _vigilar_hilos(self):
        for cid, panel in self.account_panels.items():
            th = self.threads.get(cid)
            if th and not th.is_alive():
                if panel.btn_iniciar.cget("state") == "disabled":
                    panel.btn_iniciar.configure(state="normal")
                    panel.btn_pausa.configure(state="disabled", text="⏸ Pausar cuenta")
                    panel.btn_detener.configure(state="disabled")
                    panel.cargar_historial(silencioso=True)
                    self.cargar_leads_unicos()

        ahora = time.time()
        if ahora - self._last_port_poll >= 1.2:
            self._last_port_poll = ahora
            for panel in self.account_panels.values():
                panel.verificar_estado_puerto()

    def _on_close(self):
        self.scheduler_active = False
        self._scheduler_stop.set()
        activos = [cid for cid, th in self.threads.items() if th and th.is_alive()]
        if activos:
            if not messagebox.askyesno(
                "Salir",
                f"Hay {len(activos)} cuenta(s) en ejecución.\n¿Deseas detenerlas y cerrar el programa?"
            ):
                return
            for cid in activos:
                self.stop_events.setdefault(cid, threading.Event()).set()
                self.pause_events.setdefault(cid, threading.Event()).clear()
            for cid in activos:
                try:
                    self.threads[cid].join(timeout=3)
                except Exception:
                    pass
        try:
            self.storage.cerrar()
        except Exception:
            pass
        self.destroy()


if __name__ == "__main__":
    try:
        app = App()
        app.mainloop()
    except Exception:
        import traceback
        try:
            os.makedirs(RESULTS_DIR, exist_ok=True)
            with open(os.path.join(RESULTS_DIR, "error_log.txt"), "a", encoding="utf-8") as f:
                f.write(f"\n--- {datetime.now().isoformat()} ---\n")
                f.write(traceback.format_exc())
        except Exception:
            pass
        raise