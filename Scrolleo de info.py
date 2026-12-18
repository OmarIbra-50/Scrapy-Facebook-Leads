import os
import sys
import io
import json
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
from datetime import datetime
from urllib.parse import quote, urlparse, parse_qs, unquote

import numpy as np
import requests
import customtkinter as ctk
from tkinter import ttk, messagebox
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


# CLASIFICACIÓN AUTOMÁTICA POR CATEGORÍA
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
        "max_minutos": 20,
        "pausa_larga_cada": 5,
        "pausa_larga_min": 15,
        "pausa_larga_max": 35,
    }
    if os.path.exists(CONFIG_PATH):
        try:
            with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                saved = json.load(f)
            if isinstance(saved, dict):
                data["plantillas"].update(saved.get("plantillas", {}))
                for k in ("max_minutos", "pausa_larga_cada", "pausa_larga_min", "pausa_larga_max"):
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


#NORMALIZACIÓN, TELÉFONOS Y VALIDACIÓN WHATSAPP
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


def extraer_telefonos_de_texto(texto: str):
    encontrados = set()
    if not texto:
        return encontrados

    texto_norm = texto.replace("O", "0").replace("o", "0").replace("|", "1")
    texto_norm = re.sub(r'[ \t]+', ' ', texto_norm)
    texto_norm = re.sub(r'\n+', ' ', texto_norm)

    p334 = re.compile(
        r'(?<!\d)(?:\+?52[\s\-\.]*)?(?:1[\s\-\.]*)?\(?(\d{3})\)?[\s\-\.]*(\d{3})[\s\-\.]*(\d{4})(?!\d)'
    )
    for m in p334.finditer(texto_norm):
        tel = normalizar_telefono("".join(m.groups()))
        if tel:
            encontrados.add(tel)

    p244 = re.compile(
        r'(?<!\d)(?:\+?52[\s\-\.]*)?(?:1[\s\-\.]*)?\(?(\d{2})\)?[\s\-\.]*(\d{4})[\s\-\.]*(\d{4})(?!\d)'
    )
    for m in p244.finditer(texto_norm):
        d1, d2, d3 = m.groups()
        if d2.startswith("20") and d3.startswith("20"):
            continue
        tel = normalizar_telefono(d1 + d2 + d3)
        if tel:
            encontrados.add(tel)

    p10 = re.compile(r'(?<!\d)(?:\+?52)?(\d{10})(?!\d)')
    for m in p10.finditer(texto_norm):
        tel = normalizar_telefono(m.group(1))
        if tel:
            encontrados.add(tel)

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


def validar_link_whatsapp(url: str):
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
    u = url.lower()
    try:
        if "chat.whatsapp.com" in u:
            r = requests.get(url, headers=headers, timeout=8, allow_redirects=True)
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
            r = requests.get(url, headers=headers, timeout=8, allow_redirects=True)
            text = r.text.lower()
            if r.status_code >= 400 or "invalid" in text or "no válido" in text or "not on whatsapp" in text:
                return ("⚠️ Inválido / No WA", f"HTTP {r.status_code}")
            return ("✅ Activo", "Chat directo")

        return ("⚠️ No verificado", "")
    except Exception as e:
        return ("⚠️ No verificado", str(e)[:60])


#EVIDENCIAS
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


#BASE DE DATOS Y EXPORTACIÓN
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



#FUNCIONES AUXILIARES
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
            s.settimeout(0.6)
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


#SCRAPER DE FACEBOOK (UNA INSTANCIA POR CUENTA/HILO)
class FacebookScraper:
    def __init__(self, account_id, account_name, log_cb, result_cb, status_cb, alert_cb,
                 stop_event, pause_event, storage, debug_address="127.0.0.1:9222",
                 validar_links=True, auto_pausa_bloqueo=True,
                 max_minutos=20, pausa_larga_cada=5, pausa_larga_min=15, pausa_larga_max=35):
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
                self.on_status("⏱️ Límite de sesión alcanzado (terminando grupo actual)...")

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
        self.log(f"      🚨 [{self.account_name}] BLOQUEO/ALERTA: {motivo}")
        if self.auto_pausa_bloqueo:
            self.pause_event.set()
            self.log("      ⏸️ Proceso pausado automáticamente por seguridad.")
        self.on_alert(
            f"Bloqueo en {self.account_name}",
            f"Motivo: {motivo}\n\nRevisa la ventana de Edge de esta cuenta y luego presiona 'Reanudar'."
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
                    tels = extraer_telefonos_de_texto(texto_ocr)
                    if tels:
                        ev_path = guardar_evidencia_imagen(pil_img, prefijo="ocr")
                        for t in tels:
                            if t not in telefonos_info:
                                telefonos_info[t] = {"contexto": preview, "evidencia": ev_path}
                                self.log(f"         📞 [OCR] Teléfono: {formatear_telefono(t)}")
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
                tels_texto = extraer_telefonos_de_texto(txt)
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
        estado, info = validar_link_whatsapp(url)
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
                        continue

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
                            continue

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
                                self._manejar_bloqueo("Feed vacío repetido 3 veces")
                                self._feed_vacios_consec = 0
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


#PESTAÑA DE CUENTA (UI CON FILTROS RESTAURADOS)
class AccountPanel(ctk.CTkFrame):
    def __init__(self, master, app, account_data):
        super().__init__(master)
        self.app = app
        self.account = account_data
        self.account_id = account_data["id"]
        self.hallazgos_mem = []

        self.grid_columnconfigure(0, weight=0)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        left = ctk.CTkScrollableFrame(self, width=330, label_text=f"Configuración: {self.account.get('nombre', 'Cuenta')}")
        left.grid(row=0, column=0, sticky="nsew", padx=(6, 4), pady=6)

        ctk.CTkLabel(left, text="Nombre de la cuenta", font=ctk.CTkFont(weight="bold")).pack(anchor="w", padx=6, pady=(4, 2))
        self.ent_nombre = ctk.CTkEntry(left)
        self.ent_nombre.pack(fill="x", padx=6, pady=(0, 4))
        self.ent_nombre.insert(0, self.account.get("nombre", "Cuenta"))

        ctk.CTkLabel(left, text="Palabras clave (una por línea)", font=ctk.CTkFont(weight="bold")).pack(anchor="w", padx=6, pady=(4, 2))
        self.txt_keywords = ctk.CTkTextbox(left, height=110)
        self.txt_keywords.pack(fill="x", padx=6, pady=(0, 4))
        self.txt_keywords.insert("1.0", "\n".join(self.account.get("keywords", [])))

        ctk.CTkLabel(left, text="Ciudades / Estados (uno por línea)", font=ctk.CTkFont(weight="bold")).pack(anchor="w", padx=6, pady=(4, 2))
        self.txt_locations = ctk.CTkTextbox(left, height=75)
        self.txt_locations.pack(fill="x", padx=6, pady=(0, 4))
        self.txt_locations.insert("1.0", "\n".join(self.account.get("locations", [])))

        ctk.CTkLabel(left, text="Término dentro del grupo", font=ctk.CTkFont(weight="bold")).pack(anchor="w", padx=6, pady=(4, 2))
        self.ent_termino = ctk.CTkEntry(left)
        self.ent_termino.pack(fill="x", padx=6, pady=(0, 4))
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

        ctk.CTkLabel(left, text="Puerto depuración Edge (esta cuenta)", font=ctk.CTkFont(weight="bold")).pack(anchor="w", padx=6, pady=(4, 2))
        self.ent_port = ctk.CTkEntry(left)
        self.ent_port.pack(fill="x", padx=6, pady=(0, 2))
        self.ent_port.insert(0, str(self.account.get("port", 9222)))

        self.lbl_profile = ctk.CTkLabel(
            left,
            text=f"Perfil: {self.account.get('profile_dir', 'EdgeProfile')}",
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

        self.lbl_status = ctk.CTkLabel(left, text="Listo.", wraplength=290, justify="left")
        self.lbl_status.pack(anchor="w", padx=6, pady=(4, 8))

        #Panel derecho
        right = ctk.CTkFrame(self)
        right.grid(row=0, column=1, sticky="nsew", padx=(4, 6), pady=6)
        right.grid_rowconfigure(0, weight=3)
        right.grid_rowconfigure(1, weight=2)
        right.grid_columnconfigure(0, weight=1)

        frame_tabla = ctk.CTkFrame(right)
        frame_tabla.grid(row=0, column=0, sticky="nsew", padx=4, pady=(4, 2))
        frame_tabla.grid_rowconfigure(2, weight=1)
        frame_tabla.grid_columnconfigure(0, weight=1)

        #Filtros de esta cuenta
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

        ctk.CTkButton(
            filtro, text="🔄 Historial de cuenta",
            command=self.cargar_historial,
            width=150
        ).pack(side="left", padx=6)

        bar = ctk.CTkFrame(frame_tabla)
        bar.grid(row=1, column=0, columnspan=2, sticky="ew", padx=2, pady=(1, 2))
        ctk.CTkButton(bar, text="🔗 Abrir link", command=lambda: self.app._abrir_link_tree(self.tree), width=105).pack(side="left", padx=2)
        ctk.CTkButton(bar, text="💬 WhatsApp", command=lambda: self.app._abrir_whatsapp_tree(self.tree), width=120, fg_color="#15803d", hover_color="#166534").pack(side="left", padx=2)
        ctk.CTkButton(bar, text="🖼️ Evidencia", command=lambda: self.app._ver_evidencia_tree(self.tree), width=105).pack(side="left", padx=2)
        ctk.CTkButton(bar, text="📋 Copiar link", command=lambda: self.app._copiar_link_tree(self.tree), width=105).pack(side="left", padx=2)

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
        ctk.CTkLabel(frame_log, text=f"Registro en vivo - {self.account.get('nombre', '')}").pack(anchor="w", padx=6, pady=(4, 2))
        self.txt_log = ctk.CTkTextbox(frame_log, font=ctk.CTkFont(family="Consolas", size=11))
        self.txt_log.pack(fill="both", expand=True, padx=6, pady=(0, 6))
        self.txt_log.configure(state="disabled")

        self.cargar_historial(silencioso=True)

    def obtener_datos(self):
        nombre = self.ent_nombre.get().strip() or self.account_id
        keywords = [k.strip() for k in self.txt_keywords.get("1.0", "end").splitlines() if k.strip()]
        locations = [l.strip() for l in self.txt_locations.get("1.0", "end").splitlines() if l.strip()]
        termino = self.ent_termino.get().strip() or "WhatsApp"
        try:
            max_scrolls = int(self.ent_scrolls.get())
            max_posts = int(self.ent_posts.get())
            max_grupos = int(self.ent_grupos.get())
            max_ocr = int(self.ent_ocr.get())
            port = int(self.ent_port.get())
        except ValueError:
            raise ValueError("Los límites y el puerto deben ser números enteros.")

        self.account.update({
            "nombre": nombre,
            "keywords": keywords,
            "locations": locations,
            "termino": termino,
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
            return
        profile_dir = os.path.join(BASE_DIR, data.get("profile_dir", f"EdgeProfile_{self.account_id}"))
        os.makedirs(profile_dir, exist_ok=True)
        cmd = [
            edge_exe,
            f"--remote-debugging-port={port}",
            f"--user-data-dir={profile_dir}",
            "https://es-la.facebook.com"
        ]
        self.log(f"🚀 Lanzando Edge (puerto {port}, perfil {profile_dir})...")
        try:
            subprocess.Popen(cmd)
        except Exception as e:
            self.log(f"❌ Error lanzando Edge: {e}")
            return
        for _ in range(20):
            if puerto_abierto("127.0.0.1", port):
                self.log(f"✅ Edge listo en 127.0.0.1:{port}. Inicia sesión en esa ventana.")
                return
            time.sleep(0.5)
        self.log(f"⚠️ Edge lanzado, pero el puerto {port} aún no responde.")

    def iniciar_cuenta(self):
        self.app.iniciar_una_cuenta(self)

    def toggle_pausa_cuenta(self):
        self.app.toggle_pausa_cuenta(self)

    def detener_cuenta(self):
        self.app.detener_cuenta(self)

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


#INTERFAZ PRINCIPAL MULTICUENTA
class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Scrolleo de Info MULTICUENTA - Hilos Simultáneos")
        self.geometry("1460x920")
        self.minsize(1260, 820)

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

        self.account_panels = {}
        self.leads_mem = []
        self.hallazgos_global = []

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
            top, text="❌ Cerrar Programa",
            fg_color="#991b1b", hover_color="#7f1d1d",
            command=self._on_close
        ).pack(side="right", padx=4, pady=4)

        self.tabview = ctk.CTkTabview(self)
        self.tabview.grid(row=1, column=0, sticky="nsew", padx=10, pady=(2, 8))

        tab_global = self.tabview.add("⚙️ Global / Plantillas")
        self._construir_tab_global(tab_global)

        for cuenta in self.cuentas:
            nombre_tab = f"👤 {cuenta.get('nombre', cuenta['id'])}"
            tab = self.tabview.add(nombre_tab)
            panel = AccountPanel(tab, self, cuenta)
            panel.pack(fill="both", expand=True)
            self.account_panels[cuenta["id"]] = panel

            self.stop_events[cuenta["id"]] = threading.Event()
            self.pause_events[cuenta["id"]] = threading.Event()

        tab_leads = self.tabview.add("⭐ Leads Únicos (Todas)")
        self._construir_tab_leads(tab_leads)

        self.cargar_leads_unicos()

        if not OCR_OK:
            messagebox.showwarning("OCR no detectado", "Instala rapidocr-onnxruntime, pillow y numpy para el OCR.")

    def _construir_tab_global(self, parent):
        parent.grid_columnconfigure(0, weight=1)
        parent.grid_rowconfigure(0, weight=1)

        frame = ctk.CTkScrollableFrame(parent, label_text="Configuración Global y Plantillas WhatsApp")
        frame.grid(row=0, column=0, sticky="nsew", padx=8, pady=8)

        ctk.CTkLabel(frame, text="💬 Plantilla por categoría", font=ctk.CTkFont(weight="bold")).pack(anchor="w", padx=8, pady=(6, 2))
        self.cmb_plantilla = ctk.CTkComboBox(
            frame,
            values=list(self.config_data["plantillas"].keys()),
            command=self._cambiar_plantilla,
            width=260
        )
        self.cmb_plantilla.pack(anchor="w", padx=8, pady=2)
        self.cmb_plantilla.set("General")

        self.txt_plantilla = ctk.CTkTextbox(frame, height=90)
        self.txt_plantilla.pack(fill="x", padx=8, pady=4)
        self.txt_plantilla.insert("1.0", self.config_data["plantillas"].get("General", ""))

        ctk.CTkButton(frame, text="💾 Guardar plantilla", command=self._guardar_plantilla, width=180).pack(anchor="w", padx=8, pady=4)

        ctk.CTkLabel(frame, text="🛡️ Anti-bloqueo global", font=ctk.CTkFont(weight="bold")).pack(anchor="w", padx=8, pady=(12, 2))
        f_anti = ctk.CTkFrame(frame)
        f_anti.pack(fill="x", padx=8, pady=4)

        ctk.CTkLabel(f_anti, text="Límite sesión (min, 0 = sin límite):").grid(row=0, column=0, padx=6, pady=4, sticky="w")
        self.ent_max_min = ctk.CTkEntry(f_anti, width=60)
        self.ent_max_min.grid(row=0, column=1, padx=4, pady=4)
        self.ent_max_min.insert(0, str(self.config_data.get("max_minutos", 20)))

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

        self.chk_pausa_bloqueo = ctk.CTkCheckBox(frame, text="Auto-pausar si Facebook bloquea/captcha")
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
        ctk.CTkButton(bar, text="🔗 Abrir link", command=lambda: self._abrir_link_tree(self.tree_unicos), width=110).pack(side="left", padx=2)
        ctk.CTkButton(bar, text="💬 WhatsApp con mensaje", command=lambda: self._abrir_whatsapp_tree(self.tree_unicos), width=175, fg_color="#15803d", hover_color="#166534").pack(side="left", padx=2)
        ctk.CTkButton(bar, text="🖼️ Ver evidencia", command=lambda: self._ver_evidencia_tree(self.tree_unicos), width=130).pack(side="left", padx=2)
        ctk.CTkButton(bar, text="📋 Copiar link", command=lambda: self._copiar_link_tree(self.tree_unicos), width=110).pack(side="left", padx=2)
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

    #Plantillas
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

    #Validación de cruces de palabras
    def _validar_cruces_palabras(self, cuentas_datos):
        mapa = {}
        for c in cuentas_datos:
            for kw in c.get("keywords", []):
                k = normalizar_texto(kw)
                if not k:
                    continue
                mapa.setdefault(k, []).append(c.get("nombre") or c.get("id"))
        cruces = {k: lista for k, lista in mapa.items() if len(set(lista)) > 1}
        return cruces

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
#Botones de iniciar, pausar y detener cuentas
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
            guardar_config(self.config_data)
        except ValueError:
            messagebox.showerror("Error", "Los valores anti-bloqueo deben ser números enteros.")
            return

        lanzadas = 0
        for cid, panel in self.account_panels.items():
            if self.threads.get(cid) and self.threads[cid].is_alive():
                panel.log("ℹ️ Esta cuenta ya está en ejecución.")
                continue
            self._lanzar_cuenta(panel, actualizar_datos=False)
            lanzadas += 1

        if lanzadas:
            self._log_global(f"🚀 {lanzadas} cuentas iniciadas en paralelo.")
        else:
            self._log_global("⚠️ No se inició ninguna cuenta (todas estaban activas o sin datos).")

    def _lanzar_cuenta(self, panel: AccountPanel, actualizar_datos=True):
        cid = panel.account_id
        if self.threads.get(cid) and self.threads[cid].is_alive():
            panel.log("ℹ️ Esta cuenta ya está en ejecución.")
            return

        if actualizar_datos:
            try:
                data = panel.obtener_datos()
            except ValueError as e:
                panel.log(f"⚠️ {e}")
                return
        else:
            data = panel.account

        if not data.get("keywords") or not data.get("locations"):
            panel.log("⚠️ Ingresa al menos una palabra clave y una ubicación.")
            return

        stop_ev = self.stop_events.setdefault(cid, threading.Event())
        pause_ev = self.pause_events.setdefault(cid, threading.Event())
        stop_ev.clear()
        pause_ev.clear()

        port = data.get("port", 9222)
        debug_addr = f"127.0.0.1:{port}"

        if not puerto_abierto("127.0.0.1", port):
            panel.log(f"⚠️ Edge no está escuchando en el puerto {port}. Usa '🚀 Abrir Edge de esta cuenta' primero.")
            return

        panel.btn_iniciar.configure(state="disabled")
        panel.btn_pausa.configure(state="normal", text="⏸ Pausar cuenta")
        panel.btn_detener.configure(state="normal")
        panel.log(f"🚀 Iniciando cuenta en puerto {port}...")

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
            validar_links=bool(self.chk_validar.get()),
            auto_pausa_bloqueo=bool(self.chk_pausa_bloqueo.get()),
            max_minutos=self.config_data.get("max_minutos", 20),
            pausa_larga_cada=self.config_data.get("pausa_larga_cada", 5),
            pausa_larga_min=self.config_data.get("pausa_larga_min", 15),
            pausa_larga_max=self.config_data.get("pausa_larga_max", 35),
        )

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

    #Limpieza y exportación
    
    def limpiar_visitados(self):
        try:
            self.storage.limpiar_visitados()
            self._log_global("🧹 Lista de grupos visitados borrada.")
        except Exception as e:
            self._log_global(f"⚠️ Error: {e}")

    def reclasificar_db(self):
        cambios = self.storage.reclasificar_todo()
        self._log_global(f"🏷️ Reclasificación completada. Registros actualizados: {cambios}")
        self.cargar_leads_unicos()
        for panel in self.account_panels.values():
            panel.cargar_historial(silencioso=True)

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

    #Tablas y filtros
    def cargar_leads_unicos(self):
        try:
            self.leads_mem = self.storage.obtener_leads_unicos()
            self._refrescar_tabla_leads()
            self._log_global(f"🔄 Leads únicos cargados: {len(self.leads_mem)}")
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

    # acciones de filas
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

    def _obtener_telefono_y_categoria_de_fila(self, tree):
        vals = self._vals_de_fila(tree)
        if not vals:
            return "", "General", ""
        if tree is self.tree_unicos:
            tel = vals[1] or ""
            cat = vals[3] or "General"
            link = vals[2] or ""
        else:
            tel = vals[6] or vals[7] or ""
            cat = vals[5] or "General"
            link = vals[8] or ""
        tel10 = normalizar_telefono(tel) or extraer_telefono_de_link(link)
        return tel10, cat, link

    def _abrir_link_tree(self, tree):
        link = self._obtener_link_de_fila(tree)
        if link:
            abrir_en_nueva_pestana(link)
        else:
            messagebox.showinfo("Sin link", "Selecciona una fila con link.")

    def _abrir_whatsapp_tree(self, tree):
        tel10, cat, link = self._obtener_telefono_y_categoria_de_fila(tree)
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

        abrir_whatsapp_con_mensaje(tel10, plantilla)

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

    Colas y logs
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
                    self.account_panels[cid].lbl_status.configure(text=status)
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

    def _on_close(self):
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