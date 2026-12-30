# -*- coding: utf-8 -*-
APP_VERSION = "10.10"

"""
ZINTEGROWANY SYSTEM MAGAZYNOWO-REMANENTOWY & WYCENIARKA
Jednolity program: chmura Google Sheets jako źródło prawdy, SQLite/JSON tylko cache offline.
Języki: PL / EN / ES. Eksport: XLSX / CSV / PDF z jednego modułu.

UWAGA (RBAC): uprawnienia (role/PIN) są egzekwowane wyłącznie po stronie klienta.
Osoba z dostępem edycji do arkusza Google może je obejść. RBAC chroni przed pomyłką,
nie przed złośliwością — dostęp do arkusza nadawaj tylko zaufanym stanowiskom.
"""
import csv
from contextlib import closing
import glob
import io
import json
import math
import os
import queue
import random
import re
import shutil
import smtplib
import socket
import sqlite3
import struct
import threading
import time
import zipfile
import urllib.request
import urllib.error
from collections import Counter
from datetime import datetime, timedelta
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
import tkinter as tk
import tkinter.ttk as ttk
from tkinter import filedialog, messagebox, simpledialog

import ttkbootstrap as tb
from ttkbootstrap.constants import *

try:
    from ttkbootstrap.toast import ToastNotification
except (ModuleNotFoundError, ImportError):
    ToastNotification = None

_APP_REF = None


def _app_log_error(msg: str):
    """Zapis błędu do error_log aplikacji, nawet gdy brak instancji (moduł/konsola)."""
    app = globals().get("_APP_REF")
    if app is not None:
        try:
            app.log_error(msg)
            return
        except Exception:
            pass
    print("BLAD:", msg)


def norm_code(value) -> str:
    """Jednolita normalizacja kodu części: spacje usunięte, wielkie litery.
    Stosowana wszędzie, gdzie kody są porównywane (arkusz vs skan vs kartoteka).
    Uwaga: celowo bez łańcucha .replace().upper(), aby mechaniczne podmiany
    normalizacji nie nadpisały własnego ciała tej funkcji."""
    return str(value or "").strip().upper().replace(" ", "")


def _thread_excepthook(args):
    """Błędy w wątkach tła trafiają do log_error (nie tylko do konsoli)."""
    try:
        import traceback as _tbmod
        tb_txt = "".join(_tbmod.format_exception(args.exc_type, args.exc_value, args.exc_traceback))[-1500:]
    except Exception:
        tb_txt = ""
    msg = f"Watek tla ({args.thread.name if args.thread else '?'}): {args.exc_type.__name__}: {args.exc_value}"
    print("BLAD:", msg)
    app = globals().get("_APP_REF")
    if app is not None:
        try:
            app.log_error(msg)
            if tb_txt:
                app.log_error(f"traceback:\n{tb_txt}")
        except Exception:
            pass


threading.excepthook = _thread_excepthook

import gspread
from google.oauth2.credentials import Credentials

# Wykresy (Dashboard, historia cen)
import matplotlib
matplotlib.use("TkAgg")
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

# PDF
try:
    from fpdf import FPDF
    try:
        from fpdf.enums import XPos, YPos
        HAS_FPDF_ENUMS = True
    except ImportError:
        XPos = YPos = None
        HAS_FPDF_ENUMS = False
except ImportError:
    FPDF = None
    XPos = YPos = None
    HAS_FPDF_ENUMS = False

# Excel
try:
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# Etykiety / kody kreskowe
try:
    from PIL import Image, ImageDraw, ImageFont, ImageTk, ImageChops
except ImportError:
    Image = ImageDraw = ImageFont = ImageTk = ImageChops = None

try:
    import barcode
    from barcode.writer import ImageWriter
except ImportError:
    barcode = None
    ImageWriter = None

try:
    import qrcode
    HAS_QRCODE = True
except ImportError:
    qrcode = None
    HAS_QRCODE = False


# =============================================================================
# ETYKIETY — drukarka: Brother QL-600, taśma DK-22212 (62 mm, ciągła), 300 dpi
# =============================================================================
LABEL_PRINT_HEIGHT_PX = 696          # wysokość druku dla taśmy 62 mm przy 300 dpi
LABEL_TAPE_WIDTH_PX = round(62 * 300 / 25.4)
LABEL_QL_DEVICE_WIDTH_PX = 720
LABEL_QL_MIN_HEIGHT_PX = 150
LABEL_QL_MAX_HEIGHT_PX = 11811
LABEL_PRINTER_INFO = "Brother QL-600 — taśma DK-22212 (62 mm), 300 dpi"

_LABEL_FONT_CANDIDATES = (
    r"C:\Windows\Fonts\arialbd.ttf",
    r"C:\Windows\Fonts\arial.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
)


def _label_font(size, bold=True):
    paths = (_LABEL_FONT_CANDIDATES[0], _LABEL_FONT_CANDIDATES[2]) if bold \
        else (_LABEL_FONT_CANDIDATES[1], _LABEL_FONT_CANDIDATES[3])
    for pth in paths:
        try:
            return ImageFont.truetype(pth, int(size))
        except Exception:
            continue
    try:
        return ImageFont.load_default(size=int(size))
    except Exception:
        return ImageFont.load_default()


def _default_label_layout():
    """Domyślny układ elementów szablonu (wyrównanie, przesunięcia, skala, rozmiary kodu/QR)."""
    return {
        "text_align": "center",
        "pos": {k: [0, 0] for k in ("badge", "part", "zam", "name", "loc", "barcode", "barcode2", "qr")},
        "scale": {k: 100 for k in ("badge", "part", "zam", "name", "loc", "barcode", "barcode2", "qr")},
        "barcode_h": 0,
        "qr_size": 0,
        "content_rotation": 0,
        "center_h": False,
        "center_v": False,
        "line_spacing": 0,
        "manual_length_mm": 0,
    }


def _label_content_bbox(img):
    if img is None or ImageChops is None:
        return None
    try:
        background = Image.new("RGB", img.size, "white")
        return ImageChops.difference(img.convert("RGB"), background).getbbox()
    except Exception:
        return None


def _postprocess_label_image(img, template):
    if img is None:
        return None
    center_h = bool(template.get("center_h", False))
    center_v = bool(template.get("center_v", False))
    if not center_h and not center_v:
        return img
    bbox = _label_content_bbox(img)
    if not bbox:
        return img
    content = img.crop(bbox)
    dx = img.width // 2 - (bbox[0] + bbox[2]) // 2 if center_h else 0
    dy = img.height // 2 - (bbox[1] + bbox[3]) // 2 if center_v else 0
    output = Image.new("RGB", img.size, "white")
    output.paste(content, (bbox[0] + dx, bbox[1] + dy))
    return output


def _pad_label_to_tape(img, content_rotation):
    if img is None:
        return None
    target = LABEL_TAPE_WIDTH_PX
    if img.width >= target:
        return img
    output = Image.new("RGB", (target, img.height), "white")
    output.paste(img, ((target - img.width) // 2, 0))
    return output


def _default_label_templates():
    """Wbudowane szablony etykiet dla Brother QL-600 (taśma 62 mm, długość dowolna)."""
    out = [
        {"name": "Standardowa", "length_mm": 97, "font_badge": 52, "font_part": 42, "font_info": 38,
         "number_mode": "numer", "barcode_mode": "numer", "show_name": True, "show_warehouse": True,
         "show_location": True, "show_qr": True, "badge_text": ""},
        {"name": "Mała część — kod i numer", "length_mm": 45, "font_badge": 40, "font_part": 34, "font_info": 28,
         "number_mode": "numer", "barcode_mode": "numer", "show_name": False, "show_warehouse": False,
         "show_location": False, "show_qr": False, "badge_text": ""},
        {"name": "Mała część — STOK", "length_mm": 55, "font_badge": 46, "font_part": 36, "font_info": 30,
         "number_mode": "numer", "barcode_mode": "numer", "show_name": False, "show_warehouse": True,
         "show_location": False, "show_qr": False, "badge_text": "STOK"},
        {"name": "Duża część", "length_mm": 120, "font_badge": 64, "font_part": 56, "font_info": 46,
         "number_mode": "oba", "barcode_mode": "numer", "show_name": True, "show_warehouse": True,
         "show_location": True, "show_qr": True, "badge_text": ""},
        {"name": "Etykieta zamiennika", "length_mm": 70, "font_badge": 44, "font_part": 40, "font_info": 32,
         "number_mode": "zamienny", "barcode_mode": "zamienny", "show_name": True, "show_warehouse": False,
         "show_location": True, "show_qr": True, "badge_text": ""},
    ]
    for _t in out:
        _t.update(_default_label_layout())
    return out


# =============================================================================
# KONFIGURACJA SYSTEMU
# =============================================================================
SHEET_ID = '1Bxb3CgxSqLV8ybicjyU6VhH1IIOIUpeGw6kyFS93GyM'
LOCAL_DB_FILE = 'magazyn_local.json'      # cache ustawien / kolejka offline (NIE zrodlo prawdy)
CACHE_DB_FILE = 'cache.db'                # SQLite = TYLKO cache offline (stare pricer.db wycofane)
SQLITE_DB_FILE = CACHE_DB_FILE            # zgodnosc ze starymi wywolanami
TOKEN_FILE = 'token.json'
SCOPES = ['https://www.googleapis.com/auth/spreadsheets']

# DEMOBIL — osobna aplikacja/arkusz. Z tej aplikacji TYLKO podgląd stanów
# (arkusz CZĘŚCI, kolumna CZĘŚĆ = numer części, 1 wiersz = 1 sztuka).
# Wydania z demobilu odbywają się wyłącznie w aplikacji DEMOBIL.
DEMOBIL_SHEET_ID = '13F1-4S94rqom4ZNKwdFezC2LtG3fVffxM-bHqPCM_J0'
DEMOBIL_CZESCI_SHEET = 'CZĘŚCI'
DEMOBIL_PART_COL = 2  # kolumna C: CZĘŚĆ

BACKUP_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "backups")
BACKUP_FILE = "kopia_magazyn.zip"         # JEDEN plik kopii zapasowej (nadpisywany)

WAREHOUSES = {
    "ILOŚĆ_STOK": {"col_idx": 2, "sheet_col": 3, "short": "STOK"},
    "ILOŚĆ_MAGAZYN": {"col_idx": 3, "sheet_col": 4, "short": "MAG"},
    "ILOŚĆ_S2I3": {"col_idx": 4, "sheet_col": 5, "short": "S2I3"},
    "ILOŚĆ_SPR": {"col_idx": 5, "sheet_col": 6, "short": "SPR"},
}


def is_unwritten_warehouse(value) -> bool:
    return str(value or "").strip().lower() in {"niewpisana", "niewpisane"}


def default_receipt_warehouse(info: dict) -> str:
    stocks = (info or {}).get("stocks", {}) or {}
    def positive(key):
        try:
            return float(stocks.get(key, 0) or 0) > 0
        except (TypeError, ValueError):
            return False
    if positive("ILOŚĆ_STOK"):
        return "ILOŚĆ_STOK"
    if positive("ILOŚĆ_S2I3"):
        return "ILOŚĆ_S2I3"
    return "ILOŚĆ_MAGAZYN"

PRACOWNICY = ["Oliwia", "Igor", "Jakub", "Grzegorz"]

ARKUSZ1_HEADERS = {
    1: "KOD", 2: "NAZWA", 7: "OSTATNIE_WYDANIE", 8: "OSTATNIE_PRZYJECIE",
    9: "LOKALIZACJA", 10: "ZAMIENNIK", 11: "CENA_KUPNA", 12: "CENA_SPRZEDAZY", 13: "CENA_VAT",
    14: "KODY_ZAMIENNE",
}

APP_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_FILE = os.path.join(APP_DIR, "config.json")
LOGO_FILE = os.path.join(APP_DIR, "logo.png")
_DEFAULT_COMPANY = "GHP Eko-Serwis"
_DEFAULT_SHEET_ID = "1Bxb3CgxSqLV8ybicjyU6VhH1IIOIUpeGw6kyFS93GyM"

_DEFAULT_CONFIG = {
    "SHEET_ID": _DEFAULT_SHEET_ID,
    "PRACOWNICY": list(PRACOWNICY),
    "COMPANY_NAME": _DEFAULT_COMPANY,
    "SMTP": {"host": "smtp.gmail.com", "port": 465, "user": "", "password": ""},
    # ETAP 2: jednolity punkt zapisu Google Apps Script (puste = fallback gspread)
    "APPS_SCRIPT_URL": "",
    "APPS_SCRIPT_KEY": "",
}


def _load_app_config():
    cfg = json.loads(json.dumps(_DEFAULT_CONFIG))
    try:
        if os.path.exists(CONFIG_FILE):
            with open(CONFIG_FILE, "r", encoding="utf-8") as fh:
                user_cfg = json.load(fh) or {}
            if user_cfg.get("SHEET_ID"):
                cfg["SHEET_ID"] = str(user_cfg["SHEET_ID"]).strip()
            if user_cfg.get("COMPANY_NAME"):
                cfg["COMPANY_NAME"] = str(user_cfg["COMPANY_NAME"]).strip()
            if user_cfg.get("APPS_SCRIPT_URL"):
                cfg["APPS_SCRIPT_URL"] = str(user_cfg["APPS_SCRIPT_URL"]).strip()
            if user_cfg.get("APPS_SCRIPT_KEY"):
                cfg["APPS_SCRIPT_KEY"] = str(user_cfg["APPS_SCRIPT_KEY"]).strip()
            if isinstance(user_cfg.get("PRACOWNICY"), list) and user_cfg["PRACOWNICY"]:
                cfg["PRACOWNICY"] = [str(p) for p in user_cfg["PRACOWNICY"]]
            smtp_in = user_cfg.get("SMTP") or {}
            for key in ("host", "port", "user", "password"):
                if key in smtp_in:
                    cfg["SMTP"][key] = smtp_in[key]
        else:
            with open(CONFIG_FILE, "w", encoding="utf-8") as fh:
                json.dump(cfg, fh, ensure_ascii=False, indent=2)
    except Exception as exc:
        print(f"[config.json] Blad wczytywania konfiguracji: {exc}")
    return cfg


APP_CONFIG = _load_app_config()
SHEET_ID = APP_CONFIG["SHEET_ID"]
PRACOWNICY = APP_CONFIG["PRACOWNICY"]
COMPANY_NAME = APP_CONFIG["COMPANY_NAME"]
SMTP_HOST = str(APP_CONFIG["SMTP"].get("host") or "smtp.gmail.com")
SMTP_PORT = int(APP_CONFIG["SMTP"].get("port") or 465)
SMTP_USER = str(APP_CONFIG["SMTP"].get("user") or "")
SMTP_PASSWORD = str(APP_CONFIG["SMTP"].get("password") or "")
APPS_SCRIPT_URL = str(APP_CONFIG.get("APPS_SCRIPT_URL") or "").strip()
APPS_SCRIPT_KEY = str(APP_CONFIG.get("APPS_SCRIPT_KEY") or "").strip()

SHEET_SCHEMAS = {
    'WYDANIA': ["ID Wydania", "Data", "Kod części", "Nazwa", "PV/REP", "FV/REP", "ILOŚĆ", "MAGAZYN"],
    'PRZYJĘCIA': ["ID", "DATA", "NUMER_CZESCI", "NAZWA", "MAGAZYN", "ILOSC"],
    'COFNIĘCIA': ["ID Wydania", "Kod części", "Nazwa magazynu", "Kolumna Arkusz1", "Opis Akcji", "Komentarz"],
    'AKCJE': ["ID Wydania", "Opis Akcji", "Stara Wartość", "Nowa Wartość", "Komentarz", "Data Zgłoszenia", "Status"],
    'STOK_WYMAGANE': ["Kod kreskowy", "Nazwa części", "Ilość wymagana", "Ilość wymagana S2I3 (Stok 2/3)"],
    'log_data': ["Timestamp", "Action Type", "Details"],
    'HISTORIA_OPERACJI': ["Data i godzina", "Typ operacji", "ID Dokumentu", "Kod części", "Nazwa części", "Magazyn", "Ilość", "Stan po operacji", "Stanowisko"],
    'WYCENY': ["ID Wyceny", "Data", "Kod części", "Nazwa", "Koszt netto", "Robocizna", "Mnożnik", "Cena netto", "Cena brutto", "Pracownik", "Status FV"],
    'HISTORIA_WYC': ["Data", "Kod części", "Rodzaj", "Stara wartość", "Nowa wartość", "Pracownik", "Uwagi"],
    'HISTORIA_REMANENTÓW': ["ID Sesji", "Tytuł", "Data rozpoczęcia", "Data zakończenia", "Czas [s]", "Tryb", "Magazyny", "Liczba pozycji", "Suma różnic", "Wartość różnic [PLN]", "Status", "Pracownik"],
    'USTAWIENIA': ["KLUCZ", "WARTOŚĆ", "OPIS"],
    'REZERWACJE': ["Kod", "Nazwa", "PV/REP (naprawa)", "Ilość", "Magazyn", "Data", "Status", "Uwagi"],
    'UŻYTKOWNICY': ["UŻYTKOWNIK", "PIN", "ROLA", "UKRYTE_ZAKŁADKI", "AKTYWNY", "WAŻNE_DO", "ZMIENIONO", "ZMIENIŁ"],
    'DZIENNIK_UPRAWNIEŃ': ["Data", "Kto", "Akcja", "Cel", "Przed", "Po"],
    'ZAMOWIENIA': ["ID Zamówienia", "Data", "Kod części", "Nazwa", "Ilość zamówiona", "Ilość przyjęta", "Status", "PV/REP", "Notatka", "Utworzył"],
    'ZWROTY': ["ID Zwrotu", "Data", "Kod części", "Nazwa", "Ilość", "Magazyn", "Wydanie (ID)", "PV/REP", "Stan części", "Lokalizacja zwrotu", "Utworzył", "Notatka"],
    # Karta naprawy = jeden wiersz na REP; pozycje (wydane części) w JSON-ie.
    'NAPRAWY': ["REP", "Data", "Pracownik", "Pozycje (JSON)", "Rozliczono", "Rozliczył", "Data rozliczenia", "Notatka"],
}


# =============================================================================
# KONTROLA DOSTĘPU (RBAC) — ROLE, ZAKŁADKI, UPRAWNIENIA
# =============================================================================
DEFAULT_ADMIN_PASSWORD = "admin123"

TAB_KEYS = [
    "magazynier", "zwroty", "dashboard", "wydania", "przyjecia", "stan", "scanning", "stock",
    "history", "logi", "pricer", "panasonic", "proformy", "reports", "control", "fgazy",
]

TAB_LABELS = {
    "magazynier": "Magazynier",
    "zwroty": "Zwroty / Rozliczenia",
    "dashboard": "Dashboard",
    "wydania": "Wydania",
    "przyjecia": "Przyjęcia",
    "stan": "Stan Magazynowy",
    "scanning": "Remanent",
    "stock": "Wymagane & Zakupy",
    "history": "Historia & Sesje",
    "logi": "Logi Przyjęć & Wydań",
    "pricer": "Wyceniarka",
    "panasonic": "Mail Panasonic & Odbiór",
    "proformy": "Proformy & Dokumenty",
    "reports": "Raporty",
    "control": "Kontrola & Dane",
    "fgazy": "F-Gazy (butle, księga UE)",
}


def _all_tabs():
    return list(TAB_KEYS)


ROLES = {
    "admin": {
        "label": "Administrator",
        "tabs": _all_tabs(),
        "read_only": False,
        "perms": {"edit_part", "delete_part", "undo", "manage_users", "approve_undo_requests",
                  "resolve_conflicts", "self_hide_tabs", "issue", "receive", "inventory",
                  "prices_edit", "settle_proforma", "edit_required", "blind_scan"},
    },
    "office_worker": {
        "label": "Pracownik biura (office worker)",
        "tabs": ["zwroty", "dashboard", "wydania", "przyjecia", "stan", "pricer", "panasonic", "proformy", "reports", "control"],
        "read_only": False,
        "hidden_by_default": ["scanning", "stock", "history"],
        "perms": {"undo", "self_hide_tabs", "issue", "receive", "settle_proforma"},
    },
    "magazynier": {
        "label": "Magazynier",
        "tabs": ["magazynier", "zwroty", "dashboard", "wydania", "przyjecia", "stan", "logi", "scanning", "stock", "reports", "control"],
        "read_only": False,
        # Ekran Magazynier + Zwroty/Rozliczenia na wierzchu; reszta zakładek
        # schowana głębiej (Moje zakładki → pokaż/ukryj).
        "hidden_by_default": [k for k in TAB_KEYS if k not in ("magazynier", "zwroty")],
        "perms": {"edit_part", "undo", "issue", "receive", "inventory", "edit_required", "blind_scan", "self_hide_tabs"},
    },
    "serwisant": {
        "label": "Serwisant",
        "tabs": ["dashboard", "wydania", "przyjecia", "stan"],
        "read_only": False,
        "read_only_tabs": ["stan"],
        "perms": {"undo", "issue", "receive", "inventory", "blind_scan"},
    },
    "szef": {
        "label": "Szef (odczyt + dokumenty)",
        "tabs": _all_tabs(),
        "read_only": True,
        "perms": {"documents_generate"},
    },
    "kierownik_magazynu": {
        "label": "Kierownik magazynu (zatwierdzający)",
        "tabs": ["magazynier", "zwroty", "dashboard", "wydania", "przyjecia", "stan", "logi", "scanning", "stock", "proformy", "reports", "control"],
        "read_only": False,
        "perms": {"edit_part", "delete_part", "undo", "approve_undo_requests", "resolve_conflicts",
                  "issue", "receive", "inventory", "edit_required", "prices_edit", "settle_proforma", "blind_scan"},
    },
    "ksiegowosc": {
        "label": "Księgowość / fakturowanie",
        "tabs": ["dashboard", "logi", "proformy", "reports"],
        "read_only": False,
        "perms": {"settle_proforma", "documents_generate"},
    },
    "wycenowiec": {
        "label": "Wycenowiec / handlowiec",
        "tabs": ["dashboard", "pricer", "panasonic", "stan"],
        "read_only": False,
        "read_only_tabs": ["stan"],
        "perms": {"prices_edit", "documents_generate"},
    },
    "zakupiec": {
        "label": "Zakupowiec",
        "tabs": ["dashboard", "stock", "stan", "reports"],
        "read_only": False,
        "read_only_tabs": ["stan"],
        "perms": {"edit_required", "documents_generate"},
    },
    "audytor": {
        "label": "Audytor (tylko odczyt)",
        "tabs": ["dashboard", "history", "logi", "reports", "control"],
        "read_only": True,
        "perms": {"documents_generate"},
    },
    "liczacy_remanent": {
        "label": "Liczący remanent (tymczasowy)",
        "tabs": ["scanning"],
        "read_only": False,
        "perms": {"inventory", "blind_scan"},
        "force_blind": True,
    },
    "gosc": {
        "label": "Gość / podgląd",
        "tabs": ["dashboard", "stan"],
        "read_only": True,
        "read_only_tabs": ["stan"],
        "perms": set(),
    },
}

# Nowe zakładki (Magazynier, Zwroty/Rozliczenia) dostępne dla wszystkich ról
# z prawem zapisu — operacje w nich i tak sprawdzają uprawnienia.
for _role_def in ROLES.values():
    if _role_def.get("read_only"):
        continue
    for _tab in ("magazynier", "zwroty"):
        if _tab not in _role_def["tabs"]:
            _role_def["tabs"].append(_tab)

ROLE_ORDER = list(ROLES.keys())


def get_role_def(role: str) -> dict:
    return ROLES.get(str(role).strip().lower(), ROLES["gosc"])


def role_label(role: str) -> str:
    return get_role_def(role)["label"]


def parse_tab_list(raw) -> list:
    if isinstance(raw, (list, tuple, set)):
        return [str(t).strip() for t in raw if str(t).strip() in TAB_KEYS]
    if raw is None:
        return []
    return [t.strip() for t in str(raw).split(",") if t.strip() in TAB_KEYS]


def _var_int(var, default=0):
    """Bezpieczny odczyt liczby ze zmiennej Tk (Spinbox/Entry moze byc pusty).
    Puste pole = default, bez TclError 'expected floating-point/integer number'."""
    try:
        raw = str(var.get()).strip().replace(",", ".")
        return int(float(raw)) if raw else int(default)
    except Exception:
        return int(default)


def _label_content_rotation(value):
    try:
        rotation = int(float(value or 0)) % 360
    except Exception:
        return 0
    return rotation if rotation in (0, 90, 180, 270) else 0


# =============================================================================
# I18N — TŁUMACZENIA PL / EN / ES
# =============================================================================
I18N = {
    "pl": {
        "app.title": "Zintegrowany System Magazynowy, Remanentowy & Wyceniarka v10.9",
        "tab.dashboard": " 1. Dashboard ", "tab.wydania": " 2. Wydania ", "tab.przyjecia": " 3. Przyjęcia ",
        "tab.stan": " 4. Stan Magazynowy ", "tab.remanent": " 5. Remanent ", "tab.stock": " 6. Wymagane & Zakupy ",
        "tab.history": " 7. Historia & Sesje ", "tab.logi": " 8. Logi Przyjęć & Wydań ", "tab.pricer": " 9. Wyceniarka ",
        "tab.panasonic": " 10. Mail Panasonic & Odbiór ",
        "tab.proformy": " 11. Proformy & Dokumenty ", "tab.reports": " 12. Raporty ", "tab.control": " 13. Kontrola & Dane ",
        "menu.settings": "Ustawienia i Widok", "menu.db": "Dane & Eksport", "menu.help": "Pomoc",
        "menu.lang": "Język / Language / Idioma",
        "status.online": "Połączono z Google Sheets", "status.offline": "Tryb Offline — praca lokalna, zmiany zostaną zsynchronizowane",
        "status.syncing": "Synchronizacja z Google Sheets...", "status.refreshing": "Pobieranie danych z Google Sheets...",
        "btn.refresh": "Odśwież (F5)", "btn.save": "Zapisz", "btn.backup_now": "Zrób kopię teraz",
        "offline.info": "Tryb offline — zmiany trafiają do kolejki i zostaną wysłane po powrocie sieci.",
        "shortcut.title": "Skróty klawiszowe",
    },
    "en": {
        "app.title": "Integrated Warehouse, Inventory-Count & Quotation System",
        "tab.dashboard": " 1. Dashboard ", "tab.wydania": " 2. Issues (Out) ", "tab.przyjecia": " 3. Receipts (In) ",
        "tab.stan": " 4. Stock Levels ", "tab.remanent": " 5. Inventory Count ", "tab.stock": " 6. Targets & Purchasing ",
        "tab.history": " 7. History & Sessions ", "tab.logi": " 8. Receipts & Issues Log ", "tab.pricer": " 9. Quotations ",
        "tab.panasonic": " 10. Panasonic Mail & Pickup ",
        "tab.proformy": " 11. Proformas & Documents ", "tab.reports": " 12. Reports ", "tab.control": " 13. Control & Data ",
        "menu.settings": "Settings & View", "menu.db": "Data & Export", "menu.help": "Help",
        "menu.lang": "Language / Język / Idioma",
        "status.online": "Connected to Google Sheets", "status.offline": "Offline mode — working locally, changes will be synced",
        "status.syncing": "Syncing with Google Sheets...", "status.refreshing": "Fetching data from Google Sheets...",
        "btn.refresh": "Refresh (F5)", "btn.save": "Save", "btn.backup_now": "Back up now",
        "offline.info": "Offline mode — changes are queued and sent once the network is back.",
        "shortcut.title": "Keyboard shortcuts",
    },
    "es": {
        "app.title": "Sistema Integrado de Almacén, Inventario y Cotizaciones",
        "tab.dashboard": " 1. Panel ", "tab.wydania": " 2. Salidas ", "tab.przyjecia": " 3. Entradas ",
        "tab.stan": " 4. Existencias ", "tab.remanent": " 5. Inventario ", "tab.stock": " 6. Mínimos & Compras ",
        "tab.history": " 7. Historial & Sesiones ", "tab.logi": " 8. Registro de Entradas & Salidas ", "tab.pricer": " 9. Cotizaciones ",
        "tab.panasonic": " 10. Correo Panasonic & Recogida ",
        "tab.proformy": " 11. Proformas & Documentos ", "tab.reports": " 12. Informes ", "tab.control": " 13. Control & Datos ",
        "menu.settings": "Ajustes y Vista", "menu.db": "Datos & Exportación", "menu.help": "Ayuda",
        "menu.lang": "Idioma / Language / Język",
        "status.online": "Conectado a Google Sheets", "status.offline": "Modo sin conexión: cambios en cola, se sincronizarán",
        "status.syncing": "Sincronizando con Google Sheets...", "status.refreshing": "Descargando datos de Google Sheets...",
        "btn.refresh": "Actualizar (F5)", "btn.save": "Guardar", "btn.backup_now": "Hacer copia ahora",
        "offline.info": "Modo sin conexión: los cambios se ponen en cola y se envían al volver la red.",
        "shortcut.title": "Atajos de teclado",
    },
}

_CURRENT_LANG = "pl"


def set_language(lang: str):
    global _CURRENT_LANG
    if lang in I18N:
        _CURRENT_LANG = lang


def get_language() -> str:
    return _CURRENT_LANG


I18N["pl"].update({
    "btn.ok": "OK", "btn.cancel": "Anuluj",
    "scan.receipt_ok": "PZ zapisane: {code} ({qty} szt.) -> {wh}",
    "lowstock.title": "Niski stan — ostrzeżenie",
    "lowstock.msg": "Część {code} ({name}): chcesz wydać {qty} szt. z {wh}, stan {cur} szt.",
    "lowstock.others": "Ta część jest w innych magazynach:",
    "lowstock.substitutes": "Dostępne zamienniki:",
    "lowstock.total": "razem",
    "lowstock.nothing": "Brak stanu w innych magazynach i brak zamienników.",
    "lowstock.transfer": "Przenieś teraz",
    "lowstock.issue_anyway": "Wydaj mimo to",
    "qtrans.title": "Szybkie przesunięcie X -> Y",
    "qtrans.hint": "Jedna operacja: część znika z jednego magazynu i pojawia się w drugim.",
    "qtrans.part": "Część:", "qtrans.from": "Z magazynu:", "qtrans.to": "Do magazynu:", "qtrans.qty": "Ilość:",
    "qtrans.stocks": "Stany", "qtrans.unknown_part": "Nie znaleziono części w bazie.",
    "qtrans.same_wh": "Wybierz dwa różne magazyny.",
    "qtrans.not_enough": "Za mało stanu w magazynie źródłowym ({avail} szt.).",
    "qtrans.no_row": "Nie można znaleźć wiersza części w Arkusz1.",
    "qtrans.done": "Przesunięto {code}: {qty} szt. {frm} -> {to}",
    "qtrans.execute": "Wykonaj przesunięcie",
    "basket.title": "Kosz dokumentu",
    "basket.kind": "Rodzaj:", "basket.issue": "Wydanie (WZ)", "basket.receipt": "Przyjęcie (PZ)",
    "basket.pv": "PV/REP:", "basket.fv": "FV/REP:", "basket.part": "Część:", "basket.wh": "Magazyn:",
    "basket.qty": "Ilość:", "basket.add": "Dodaj do kosza", "basket.remove": "Usuń zaznaczone",
    "basket.empty": "Kosz jest pusty.", "basket.no_pv": "Brak numeru PV/REP — kontynuować?",
    "basket.applied": "Zapisano {n} pozycji jako dokument {doc}", "basket.apply": "Zatwierdź dokument",
    "docsearch.title": "Szukaj dokumentu",
    "docsearch.prompt": "Numer PV/REP lub FV/REP:",
    "docsearch.searching": "Szukam dokumentu {q}...",
    "docsearch.results": "Wyniki dla: {q}",
    "docsearch.tab_issues": "Wydania", "docsearch.tab_receipts": "Przyjęcia", "docsearch.tab_history": "Historia",
    "docsearch.count": "Znaleziono {n} powiązanych wpisów.",
    "proforma.settled": "ROZLICZONA", "proforma.pending": "OCZEKUJE (PROFORMA)",
    "proforma.refresh": "Odśwież",
    "proforma.aging_alert": "{n} proform czeka dłużej niż {days} dni!",
    "proforma.aging_ok": "Brak przeterminowanych proform (próg: {days} dni)",
    "editissue.title": "Edycja wydania",
    "editissue.select": "Zaznacz wydanie na liście.",
    "editissue.pv": "Nowy numer PV/REP (aktualny: {cur}):",
    "editissue.fv": "Nowy numer FV/REP (aktualny: {cur}):",
    "editissue.saved": "Zapisano zmiany wydania.",
    "editissue.not_found": "Nie znaleziono wydania {doc} w arkuszu.",
    "remind.title": "Przypomnienia na start",
    "remind.summary": "Proformy oczekujące na FV: {proformas}\nProformy przeterminowane: {old}\nProśby o cofnięcie w AKCJE: {undo}",
    "remind.open_proformas": "Otwórz zakładkę Proformy",
    "report.dead": "Martwe stany", "report.movement": "Ruch: pracownik/dzień",
    "report.shopping": "Lista zakupowa (grupowana)", "report.export": "Eksport",
    "report.items": "pozycji", "report.frozen": "Zamrożona wartość", "report.nothing": "Brak danych do eksportu.",
    "dead.title": "Martwe stany (brak ruchu od {months} mies.)",
    "dead.col_code": "Kod", "dead.col_name": "Nazwa", "dead.col_qty": "Stan razem",
    "dead.col_last": "Ostatni ruch", "dead.col_value": "Wartość [PLN]", "dead.col_loc": "Lokalizacja",
    "mov.title": "Ruch towaru na pracownika i dzień",
    "mov.col_emp": "Pracownik", "mov.col_date": "Dzień", "mov.col_issues": "Wydania [szt.]",
    "mov.col_receipts": "Przyjęcia [szt.]", "mov.col_transfers": "Przesunięcia [szt.]", "mov.col_other": "Pozostałe",
    "shop.title": "Lista zakupowa — poniżej minimum (wszystkie magazyny)",
    "shop.col_code": "Kod", "shop.col_name": "Nazwa", "shop.col_req": "Wymagane",
    "shop.col_total": "Stan razem", "shop.col_to_buy": "Do zamówienia", "shop.col_loc": "Lokalizacja",
    "shop.note": "Braki liczone po zsumowaniu stanu ze WSZYSTKICH magazynów.",
    "ctrl.consistency": "Kontrola spójności", "ctrl.diagnostics": "Diagnostyka połączenia",
    "ctrl.journal": "Dziennik zmian", "ctrl.errors": "Log błędów",
    "ctrl.queue_conflicts": "Kolejka i konflikty", "ctrl.export_db": "Eksport całej bazy",
    "ctrl.settings": "Ustawienia programu", "ctrl.saved": "Zapisano ustawienia.",
    "ctrl.save_settings": "Zapisz ustawienia",
    "ctrl.set_proforma": "Alert proform [dni]:", "ctrl.set_dead": "Martwe stany [miesiące]:",
    "ctrl.set_cycle": "Rotacja remanentu [tygodnie]:", "ctrl.set_backup_keep": "Liczba kopii:",
    "ctrl.set_backup_min": "Backup co X minut:",
    "backup.freq": "Częstotliwość kopii:",
    "cons.title": "Kontrola spójności danych", "cons.summary": "Znaleziono {n} problemów.",
    "cons.empty_name": "Wiersz {row}: pusta nazwa", "cons.short_name": "Wiersz {row}: podejrzanie krótka nazwa '{name}'",
    "cons.bad_type": "Wiersz {row}: nieprawidłowa wartość '{val}' w kolumnie {col}",
    "cons.negative": "Wiersz {row}: ujemna ilość ({val})",
    "cons.duplicate": "Zdublowany kod {code} w wierszach: {rows}",
    "diag.title": "Diagnostyka i test połączenia",
    "diag.token_ok": "token.json obecny", "diag.token_missing": "Brak token.json — połącz z Google Sheets",
    "diag.creds_ok": "credentials.json obecny", "diag.creds_missing": "Brak credentials.json",
    "diag.sheet_ok": "Arkusz Google otwarty", "diag.sheet_missing": "Brak połączenia z arkuszem",
    "diag.missing_sheets": "Brakujące arkusze: {sheets}", "diag.all_sheets": "Wszystkie wymagane arkusze istnieją",
    "diag.bad_headers": "Brakujące nagłówki Arkusz1: {cols}", "diag.headers_ok": "Nagłówki Arkusz1 poprawne",
    "diag.sheet_error": "Błąd odczytu struktury arkusza", "diag.online": "Połączenie sieciowe: ONLINE",
    "diag.offline": "Połączenie sieciowe: OFFLINE", "diag.queue": "Kolejka offline: {n} operacji",
    "diag.conflicts": "Konflikty do rozpatrzenia: {n}",
    "gsearch.title": "Globalna wyszukiwarka części",
    "gsearch.prompt": "Szukaj (kod / nazwa / lokalizacja):",
    "gsearch.kod": "Kod", "gsearch.nazwa": "Nazwa", "gsearch.lokalizacja": "Lokalizacja",
    "gsearch.stany": "Stany", "gsearch.koszt": "Koszt", "gsearch.found": "Znaleziono: {n}",
    "labels.multi": "Wydruk wielu etykiet", "labels.select": "Zaznacz części w tabeli stanów.",
    "labels.queue_title": "Kolejka etykiet",
    "labels.pick_wh": "Magazyn dla lokalizacji (kolumna LOKALIZACJA):",
    "labels.print_all": "Drukuj etykiety", "labels.done": "Przygotowano {n} etykiet.",
    "clipval.title": "Wycena ze schowka", "clipval.empty": "Schowek nie zawiera kodów.",
    "clipval.count": "Wklejone kody: {n}", "clipval.cost": "Koszt", "clipval.net": "Netto", "clipval.gross": "Brutto",
    "clipval.not_in_db": "(poza bazą)",
    "pricehist.title": "Historia ceny części", "pricehist.prompt": "Kod części:",
    "pricehist.title2": "Historia kosztu i ceny sprzedaży — {code}",
    "pricehist.none": "Brak historii wycen dla tej części (arkusz HISTORIA_WYC).",
    "pricehist.cost": "Koszt netto", "pricehist.net": "Cena sprzedaży netto",
    "pricehist.jump": "⚠ Duży skok ceny (>25%) w historii!",
    "pricehist.no_matplotlib": "Matplotlib niedostępny — zainstaluj, aby zobaczyć wykres.",
    "ptpl.title": "Szablony Panasonic", "ptpl.none": "Brak szablonu.",
    "ptpl.overwrite": "Zastąpić aktualną treść wiadomości?",
    "ptpl.applied": "Zastosowano szablon: {name}", "ptpl.name_prompt": "Nazwa szablonu:",
    "ptpl.saved": "Zapisano szablon: {name}", "ptpl.manage": "Zarządzanie szablonami",
    "ptpl.name": "Nazwa", "ptpl.preview": "Podgląd", "ptpl.edit": "Edytuj", "ptpl.delete": "Usuń",
    "ptpl.edit_prompt": "Nowa treść szablonu '{name}':", "ptpl.delete_confirm": "Usunąć szablon '{name}'?",
    "email.no_password": "Brak hasła SMTP w config.json — uzupełnij sekcję SMTP (password), aby wysyłać raporty.",
    "kpi.capital": "Zamrożony kapitał",
    "alt.title": "Zamienniki",
    "alt.select": "Zaznacz część w tabeli stanu magazynowego.",
    "alt.prompt": "Część: {code} — {name}\nPodaj zamienniki rozdzielone przecinkiem:",
    "alt.csv_hint": "Przykład: 5901234567890, ABC-123, XYZ999",
    "alt.saved": "Zapisano zamienniki dla {code}.",
    "res.title": "Rezerwacje serwisowe (PV/REP)",
    "res.repair_nr": "Nr naprawy (PV/REP):",
    "res.created": "Utworzono rezerwację {pv}: {code} × {qty} szt.",
    "res.warn_msg": "UWAGA — część zarezerwowana pod naprawę!\n{code} ({name})\nMagazyn {wh}: stan {stock} szt., zarezerwowane {reserved} szt., dostępne {avail} szt.\nPróbujesz wydać {qty} szt.",
    "res.warn_question": "Czy mimo to wydać tę część?",
    "res.select": "Zaznacz rezerwację na liście.",
    "res.release_confirm": "Zwolnić rezerwację {pv} dla {code}?",
    "res.release_btn": "Zwolnij zaznaczoną",
    "res.col_code": "Kod", "res.col_name": "Nazwa", "res.col_pv": "PV/REP (naprawa)", "res.col_qty": "Ilość",
    "res.col_wh": "Magazyn", "res.col_date": "Data", "res.col_status": "Status", "res.col_note": "Uwagi",
    "abc.title": "Analiza rotacji ABC (A = najczęściej rotujące)",
    "abc.cls": "Klasa", "abc.value": "Obrót [PLN]", "abc.share": "Udział", "abc.cumul": "Skumulowane", "abc.stok": "STOK",
    "offer.generate": "Generuj ofertę PDF",
    "offer.title": "Oferta / kosztorys dla klienta",
    "offer.client": "Klient:",
    "offer.repair": "Nr naprawy (opcjonalnie):",
    "offer.valid_days": "Ważność oferty [dni]:",
    "offer.no_items": "Brak pozycji wyceny — dodaj pozycje do kosztorysu.",
    "offer.doc_title": "Oferta / kosztorys",
    "offer.doc_subtitle": "Oferta cenowa",
    "offer.col_name": "Nazwa", "offer.col_qty": "Ilość", "offer.col_cost": "Koszt netto", "offer.col_net": "Netto", "offer.col_gross": "Brutto",
    "offer.net_total": "RAZEM NETTO", "offer.gross_total": "RAZEM BRUTTO (23% VAT)",
    "offer.valid_until": "Oferta ważna do",
    "offer.saved": "Ofertę PDF zapisano",
    "offer.sign_issued": "Wystawił (GHP Eko-Serwis)", "offer.sign_client": "Akceptacja klienta (podpis)",
    "issuepdf.title": "PDF wydania (WZ)",
    "issuepdf.select": "Zaznacz wydanie na liście wydań.",
    "issuepdf.doc_title": "Wydanie wewnętrzne (WZ)",
    "issuepdf.doc_id": "Dokument", "issuepdf.date": "Data",
    "issuepdf.items": "Wydane pozycje ({n}):",
    "issuepdf.col_code": "Kod części", "issuepdf.col_name": "Nazwa", "issuepdf.col_wh": "Magazyn",
    "issuepdf.col_qty": "Ilość", "issuepdf.col_state": "Stan po",
    "issuepdf.sign_issued_by": "Wydał (osoba wydająca)", "issuepdf.sign_warehouseman": "Magazynier",
    "issuepdf.sign_boss": "Zatwierdził (szef)", "issuepdf.sign_receiver": "Odebrał",
    "issuepdf.sign_prepared": "Sporządził",
    "issuepdf.need_fpdf": "Zainstaluj pakiet 'fpdf2' (pip install fpdf2).",
    "lowstock.reserved": "⚠ Zarezerwowane pod naprawy: {n} szt. (stan dostępny jest mniejszy!)",
    "lowstock.alt_codes": "Stany pod zamiennikami:",
    "gsearch.alt_of": "(zamiennik {code})",
    "report.abc": "Analiza ABC",
    "report.pdf_pro": "Eksport PDF (dokument)",
    "common.nolib": "Brak biblioteki fpdf2",
})

I18N["en"].update({
    "btn.ok": "OK", "btn.cancel": "Cancel",
    "scan.receipt_ok": "Receipt saved: {code} ({qty} pcs) -> {wh}",
    "lowstock.title": "Low stock warning",
    "lowstock.msg": "Part {code} ({name}): you want to issue {qty} pcs from {wh}, stock is {cur} pcs.",
    "lowstock.others": "This part is available in other warehouses:",
    "lowstock.substitutes": "Available substitutes:",
    "lowstock.total": "total", "lowstock.nothing": "No stock elsewhere and no substitutes.",
    "lowstock.transfer": "Transfer now", "lowstock.issue_anyway": "Issue anyway",
    "qtrans.title": "Quick transfer X -> Y",
    "qtrans.hint": "Single operation: stock leaves one warehouse and appears in another.",
    "qtrans.part": "Part:", "qtrans.from": "From warehouse:", "qtrans.to": "To warehouse:", "qtrans.qty": "Qty:",
    "qtrans.stocks": "Stocks", "qtrans.unknown_part": "Part not found in database.",
    "qtrans.same_wh": "Choose two different warehouses.",
    "qtrans.not_enough": "Not enough stock in source warehouse ({avail} pcs).",
    "qtrans.no_row": "Part row not found in Arkusz1.",
    "qtrans.done": "Transferred {code}: {qty} pcs {frm} -> {to}",
    "qtrans.execute": "Execute transfer",
    "basket.title": "Document basket",
    "basket.kind": "Type:", "basket.issue": "Issue (out)", "basket.receipt": "Receipt (in)",
    "basket.pv": "PV/REP:", "basket.fv": "FV/REP:", "basket.part": "Part:", "basket.wh": "Warehouse:",
    "basket.qty": "Qty:", "basket.add": "Add to basket", "basket.remove": "Remove selected",
    "basket.empty": "Basket is empty.", "basket.no_pv": "No PV/REP number — continue?",
    "basket.applied": "Saved {n} items as document {doc}", "basket.apply": "Confirm document",
    "docsearch.title": "Find document", "docsearch.prompt": "PV/REP or FV/REP number:",
    "docsearch.searching": "Searching document {q}...", "docsearch.results": "Results for: {q}",
    "docsearch.tab_issues": "Issues", "docsearch.tab_receipts": "Receipts", "docsearch.tab_history": "History",
    "docsearch.count": "Found {n} related entries.",
    "proforma.settled": "SETTLED", "proforma.pending": "PENDING (PROFORMA)", "proforma.refresh": "Refresh",
    "proforma.aging_alert": "{n} proformas open longer than {days} days!",
    "proforma.aging_ok": "No overdue proformas (threshold: {days} days)",
    "editissue.title": "Edit issue", "editissue.select": "Select an issue row first.",
    "editissue.pv": "New PV/REP number (current: {cur}):", "editissue.fv": "New FV/REP number (current: {cur}):",
    "editissue.saved": "Issue updated.", "editissue.not_found": "Issue {doc} not found in the sheet.",
    "remind.title": "Startup reminders",
    "remind.summary": "Proformas awaiting invoice: {proformas}\nOverdue proformas: {old}\nUndo requests in ACTIONS: {undo}",
    "remind.open_proformas": "Open Proformas tab",
    "report.dead": "Dead stock", "report.movement": "Movement: employee/day",
    "report.shopping": "Grouped shopping list", "report.export": "Export",
    "report.items": "items", "report.frozen": "Frozen value", "report.nothing": "Nothing to export.",
    "dead.title": "Dead stock (no movement for {months} months)",
    "dead.col_code": "Code", "dead.col_name": "Name", "dead.col_qty": "Total stock",
    "dead.col_last": "Last movement", "dead.col_value": "Value [PLN]", "dead.col_loc": "Location",
    "mov.title": "Movement per employee and day",
    "mov.col_emp": "Employee", "mov.col_date": "Day", "mov.col_issues": "Issues [pcs]",
    "mov.col_receipts": "Receipts [pcs]", "mov.col_transfers": "Transfers [pcs]", "mov.col_other": "Other",
    "shop.title": "Shopping list — below minimum (all warehouses)",
    "shop.col_code": "Code", "shop.col_name": "Name", "shop.col_req": "Required",
    "shop.col_total": "Total stock", "shop.col_to_buy": "To order", "shop.col_loc": "Location",
    "shop.note": "Shortage counts stock from ALL warehouses combined.",
    "ctrl.consistency": "Data consistency", "ctrl.diagnostics": "Connection diagnostics",
    "ctrl.journal": "Change journal", "ctrl.errors": "Error log",
    "ctrl.queue_conflicts": "Queue & conflicts", "ctrl.export_db": "Full database export",
    "ctrl.settings": "Application settings", "ctrl.saved": "Settings saved.", "ctrl.save_settings": "Save settings",
    "ctrl.set_proforma": "Proforma alert [days]:", "ctrl.set_dead": "Dead stock [months]:",
    "ctrl.set_cycle": "Count rotation [weeks]:", "ctrl.set_backup_keep": "Backups kept:",
    "ctrl.set_backup_min": "Backup every X min:", "backup.freq": "Backup frequency:",
    "cons.title": "Data consistency check", "cons.summary": "Found {n} problems.",
    "cons.empty_name": "Row {row}: empty name", "cons.short_name": "Row {row}: suspiciously short name '{name}'",
    "cons.bad_type": "Row {row}: invalid value '{val}' in column {col}",
    "cons.negative": "Row {row}: negative quantity ({val})",
    "cons.duplicate": "Duplicate code {code} in rows: {rows}",
    "diag.title": "Diagnostics & connection test",
    "diag.token_ok": "token.json present", "diag.token_missing": "token.json missing — connect to Google Sheets",
    "diag.creds_ok": "credentials.json present", "diag.creds_missing": "credentials.json missing",
    "diag.sheet_ok": "Google Sheet open", "diag.sheet_missing": "No sheet connection",
    "diag.missing_sheets": "Missing sheets: {sheets}", "diag.all_sheets": "All required sheets exist",
    "diag.bad_headers": "Missing Arkusz1 headers: {cols}", "diag.headers_ok": "Arkusz1 headers OK",
    "diag.sheet_error": "Error reading sheet structure", "diag.online": "Network: ONLINE",
    "diag.offline": "Network: OFFLINE", "diag.queue": "Offline queue: {n} operations",
    "diag.conflicts": "Conflicts to resolve: {n}",
    "gsearch.title": "Global part search", "gsearch.prompt": "Search (code / name / location):",
    "gsearch.kod": "Code", "gsearch.nazwa": "Name", "gsearch.lokalizacja": "Location",
    "gsearch.stany": "Stocks", "gsearch.koszt": "Cost", "gsearch.found": "Found: {n}",
    "labels.multi": "Print multiple labels", "labels.select": "Select parts in the stock table first.",
    "labels.queue_title": "Label queue", "labels.pick_wh": "Warehouse for location (LOKALIZACJA column):",
    "labels.print_all": "Print labels", "labels.done": "Prepared {n} labels.",
    "clipval.title": "Valuation from clipboard", "clipval.empty": "Clipboard contains no codes.",
    "clipval.count": "Pasted codes: {n}", "clipval.cost": "Cost", "clipval.net": "Net", "clipval.gross": "Gross",
    "clipval.not_in_db": "(not in database)",
    "pricehist.title": "Part price history", "pricehist.prompt": "Part code:",
    "pricehist.title2": "Cost & sell price history — {code}",
    "pricehist.none": "No valuation history for this part (HISTORIA_WYC sheet).",
    "pricehist.cost": "Net cost", "pricehist.net": "Net sell price",
    "pricehist.jump": "⚠ Big price jump (>25%) in history!",
    "pricehist.no_matplotlib": "Matplotlib unavailable — install it to see the chart.",
    "ptpl.title": "Panasonic templates", "ptpl.none": "No template.",
    "ptpl.overwrite": "Replace the current message text?",
    "ptpl.applied": "Template applied: {name}", "ptpl.name_prompt": "Template name:",
    "ptpl.saved": "Template saved: {name}", "ptpl.manage": "Manage templates",
    "ptpl.name": "Name", "ptpl.preview": "Preview", "ptpl.edit": "Edit", "ptpl.delete": "Delete",
    "ptpl.edit_prompt": "New content for template '{name}':", "ptpl.delete_confirm": "Delete template '{name}'?",
    "email.no_password": "No SMTP password in config.json — fill in the SMTP section (password) to send reports.",
    "kpi.capital": "Frozen capital",
    "alt.title": "Alternative barcodes",
    "alt.select": "Select a part in the stock table.",
    "alt.prompt": "Part: {code} — {name}\nEnter substitutes separated by commas:",
    "alt.csv_hint": "Example: 5901234567890, ABC-123, XYZ999",
    "alt.saved": "Substitutes saved for {code}.",
    "res.title": "Service reservations (PV/REP)",
    "res.repair_nr": "Repair no. (PV/REP):",
    "res.created": "Reservation created {pv}: {code} × {qty}",
    "res.warn_msg": "WARNING — part reserved for a repair!\n{code} ({name})\nWarehouse {wh}: stock {stock}, reserved {reserved}, available {avail}.\nYou are trying to issue {qty}.",
    "res.warn_question": "Issue anyway?",
    "res.select": "Select a reservation in the list.",
    "res.release_confirm": "Release reservation {pv} for {code}?",
    "res.release_btn": "Release selected",
    "res.col_code": "Code", "res.col_name": "Name", "res.col_pv": "PV/REP (repair)", "res.col_qty": "Qty",
    "res.col_wh": "Warehouse", "res.col_date": "Date", "res.col_status": "Status", "res.col_note": "Notes",
    "abc.title": "ABC rotation analysis (A = most rotating)",
    "abc.cls": "Class", "abc.value": "Turnover [PLN]", "abc.share": "Share", "abc.cumul": "Cumulative", "abc.stok": "STOK",
    "offer.generate": "Generate PDF quote",
    "offer.title": "Customer quote / estimate",
    "offer.client": "Client:",
    "offer.repair": "Repair no. (optional):",
    "offer.valid_days": "Quote validity [days]:",
    "offer.no_items": "No valuation items — add items to the estimate.",
    "offer.doc_title": "Quote / estimate",
    "offer.doc_subtitle": "Price offer",
    "offer.col_name": "Name", "offer.col_qty": "Qty", "offer.col_cost": "Net cost", "offer.col_net": "Net", "offer.col_gross": "Gross",
    "offer.net_total": "TOTAL NET", "offer.gross_total": "TOTAL GROSS (23% VAT)",
    "offer.valid_until": "Offer valid until",
    "offer.saved": "PDF quote saved",
    "offer.sign_issued": "Issued by (GHP Eko-Serwis)", "offer.sign_client": "Client acceptance (signature)",
    "issuepdf.title": "Issue PDF (WZ)",
    "issuepdf.select": "Select an issue in the issue list.",
    "issuepdf.doc_title": "Internal issue note (WZ)",
    "issuepdf.doc_id": "Document", "issuepdf.date": "Date",
    "issuepdf.items": "Issued items ({n}):",
    "issuepdf.col_code": "Part code", "issuepdf.col_name": "Name", "issuepdf.col_wh": "Warehouse",
    "issuepdf.col_qty": "Qty", "issuepdf.col_state": "State after",
    "issuepdf.sign_issued_by": "Issued by", "issuepdf.sign_warehouseman": "Warehouseman",
    "issuepdf.sign_boss": "Approved by (manager)", "issuepdf.sign_receiver": "Received by",
    "issuepdf.sign_prepared": "Prepared by",
    "issuepdf.need_fpdf": "Install the 'fpdf2' package (pip install fpdf2).",
    "lowstock.reserved": "⚠ Reserved for repairs: {n} pcs. (available stock is lower!)",
    "lowstock.alt_codes": "Stock under substitutes:",
    "gsearch.alt_of": "(alt. of {code})",
    "report.abc": "ABC analysis",
    "report.pdf_pro": "PDF export (document)",
    "common.nolib": "Missing fpdf2 library",
})

I18N["es"].update({
    "btn.ok": "Aceptar", "btn.cancel": "Cancelar",
    "scan.receipt_ok": "Entrada guardada: {code} ({qty} ud.) -> {wh}",
    "lowstock.title": "Advertencia de existencias bajas",
    "lowstock.msg": "Repuesto {code} ({name}): quiere emitir {qty} ud. de {wh}, existencias {cur} ud.",
    "lowstock.others": "Este repuesto está en otros almacenes:",
    "lowstock.substitutes": "Sustitutos disponibles:",
    "lowstock.total": "total", "lowstock.nothing": "Sin existencias en otros almacenes ni sustitutos.",
    "lowstock.transfer": "Transferir ahora", "lowstock.issue_anyway": "Emitir de todos modos",
    "qtrans.title": "Traslado rápido X -> Y",
    "qtrans.hint": "Una sola operación: la mercancía sale de un almacén y aparece en otro.",
    "qtrans.part": "Repuesto:", "qtrans.from": "Del almacén:", "qtrans.to": "Al almacén:", "qtrans.qty": "Cantidad:",
    "qtrans.stocks": "Existencias", "qtrans.unknown_part": "Repuesto no encontrado en la base.",
    "qtrans.same_wh": "Elija dos almacenes distintos.",
    "qtrans.not_enough": "Existencias insuficientes en el almacén de origen ({avail} ud.).",
    "qtrans.no_row": "Fila del repuesto no encontrada en Arkusz1.",
    "qtrans.done": "Trasladado {code}: {qty} ud. {frm} -> {to}",
    "qtrans.execute": "Ejecutar traslado",
    "basket.title": "Cesta de documentos",
    "basket.kind": "Tipo:", "basket.issue": "Salida", "basket.receipt": "Entrada",
    "basket.pv": "PV/REP:", "basket.fv": "FV/REP:", "basket.part": "Repuesto:", "basket.wh": "Almacén:",
    "basket.qty": "Cantidad:", "basket.add": "Añadir a la cesta", "basket.remove": "Quitar seleccionados",
    "basket.empty": "La cesta está vacía.", "basket.no_pv": "Falta el número PV/REP, ¿continuar?",
    "basket.applied": "Guardados {n} artículos como documento {doc}", "basket.apply": "Confirmar documento",
    "docsearch.title": "Buscar documento", "docsearch.prompt": "Número PV/REP o FV/REP:",
    "docsearch.searching": "Buscando documento {q}...", "docsearch.results": "Resultados para: {q}",
    "docsearch.tab_issues": "Salidas", "docsearch.tab_receipts": "Entradas", "docsearch.tab_history": "Historial",
    "docsearch.count": "Se encontraron {n} entradas relacionadas.",
    "proforma.settled": "LIQUIDADA", "proforma.pending": "PENDIENTE (PROFORMA)", "proforma.refresh": "Actualizar",
    "proforma.aging_alert": "{n} proformas abiertas más de {days} días!",
    "proforma.aging_ok": "Sin proformas vencidas (umbral: {days} días)",
    "editissue.title": "Editar salida", "editissue.select": "Seleccione una salida en la lista.",
    "editissue.pv": "Nuevo número PV/REP (actual: {cur}):", "editissue.fv": "Nuevo número FV/REP (actual: {cur}):",
    "editissue.saved": "Salida actualizada.", "editissue.not_found": "Salida {doc} no encontrada en la hoja.",
    "remind.title": "Recordatorios al iniciar",
    "remind.summary": "Proformas esperando factura: {proformas}\nProformas vencidas: {old}\nSolicitudes de anulación en ACCIONES: {undo}",
    "remind.open_proformas": "Abrir pestaña Proformas",
    "report.dead": "Stock muerto", "report.movement": "Movimiento: empleado/día",
    "report.shopping": "Lista de compra agrupada", "report.export": "Exportar",
    "report.items": "artículos", "report.frozen": "Valor inmovilizado", "report.nothing": "Nada que exportar.",
    "dead.title": "Stock muerto (sin movimiento desde {months} meses)",
    "dead.col_code": "Código", "dead.col_name": "Nombre", "dead.col_qty": "Existencias",
    "dead.col_last": "Último movimiento", "dead.col_value": "Valor [PLN]", "dead.col_loc": "Ubicación",
    "mov.title": "Movimientos por empleado y día",
    "mov.col_emp": "Empleado", "mov.col_date": "Día", "mov.col_issues": "Salidas [ud.]",
    "mov.col_receipts": "Entradas [ud.]", "mov.col_transfers": "Traslados [ud.]", "mov.col_other": "Otros",
    "shop.title": "Lista de compra, bajo mínimo (todos los almacenes)",
    "shop.col_code": "Código", "shop.col_name": "Nombre", "shop.col_req": "Requerido",
    "shop.col_total": "Total existencias", "shop.col_to_buy": "A pedir", "shop.col_loc": "Ubicación",
    "shop.note": "El déficit se calcula sumando las existencias de TODOS los almacenes.",
    "ctrl.consistency": "Control de coherencia", "ctrl.diagnostics": "Diagnóstico de conexión",
    "ctrl.journal": "Diario de cambios", "ctrl.errors": "Registro de errores",
    "ctrl.queue_conflicts": "Cola y conflictos", "ctrl.export_db": "Exportar toda la base",
    "ctrl.settings": "Ajustes de la aplicación", "ctrl.saved": "Ajustes guardados.", "ctrl.save_settings": "Guardar ajustes",
    "ctrl.set_proforma": "Alerta de proforma [días]:", "ctrl.set_dead": "Stock muerto [meses]:",
    "ctrl.set_cycle": "Rotación de recuento [semanas]:", "ctrl.set_backup_keep": "Copias guardadas:",
    "ctrl.set_backup_min": "Copia cada X min:", "backup.freq": "Frecuencia de copia:",
    "cons.title": "Control de coherencia de datos", "cons.summary": "Se encontraron {n} problemas.",
    "cons.empty_name": "Fila {row}: nombre vacío", "cons.short_name": "Fila {row}: nombre demasiado corto '{name}'",
    "cons.bad_type": "Fila {row}: valor no válido '{val}' en la columna {col}",
    "cons.negative": "Fila {row}: cantidad negativa ({val})",
    "cons.duplicate": "Código duplicado {code} en filas: {rows}",
    "diag.title": "Diagnóstico y prueba de conexión",
    "diag.token_ok": "token.json presente", "diag.token_missing": "Falta token.json — conéctese a Google Sheets",
    "diag.creds_ok": "credentials.json presente", "diag.creds_missing": "Falta credentials.json",
    "diag.sheet_ok": "Hoja de Google abierta", "diag.sheet_missing": "Sin conexión con la hoja",
    "diag.missing_sheets": "Hojas que faltan: {sheets}", "diag.all_sheets": "Todas las hojas requeridas existen",
    "diag.bad_headers": "Faltan encabezados de Arkusz1: {cols}", "diag.headers_ok": "Encabezados de Arkusz1 correctos",
    "diag.sheet_error": "Error al leer la estructura de la hoja", "diag.online": "Red: EN LÍNEA",
    "diag.offline": "Red: SIN CONEXIÓN", "diag.queue": "Cola sin conexión: {n} operaciones",
    "diag.conflicts": "Conflictos por resolver: {n}",
    "gsearch.title": "Búsqueda global de repuestos", "gsearch.prompt": "Buscar (código / nombre / ubicación):",
    "gsearch.kod": "Código", "gsearch.nazwa": "Nombre", "gsearch.lokalizacja": "Ubicación",
    "gsearch.stany": "Existencias", "gsearch.koszt": "Coste", "gsearch.found": "Encontrados: {n}",
    "labels.multi": "Imprimir varias etiquetas", "labels.select": "Seleccione repuestos en la tabla de existencias.",
    "labels.queue_title": "Cola de etiquetas", "labels.pick_wh": "Almacén para la ubicación (columna LOKALIZACJA):",
    "labels.print_all": "Imprimir etiquetas", "labels.done": "Preparadas {n} etiquetas.",
    "clipval.title": "Cotización desde portapapeles", "clipval.empty": "El portapapeles no contiene códigos.",
    "clipval.count": "Códigos pegados: {n}", "clipval.cost": "Coste", "clipval.net": "Neto", "clipval.gross": "Bruto",
    "clipval.not_in_db": "(fuera de la base)",
    "pricehist.title": "Historial de precios", "pricehist.prompt": "Código del repuesto:",
    "pricehist.title2": "Historial de coste y precio de venta — {code}",
    "pricehist.none": "Sin historial de cotizaciones (hoja HISTORIA_WYC).",
    "pricehist.cost": "Coste neto", "pricehist.net": "Precio de venta neto",
    "pricehist.jump": "⚠ ¡Gran salto de precio (>25%) en el historial!",
    "pricehist.no_matplotlib": "Matplotlib no disponible: instálelo para ver el gráfico.",
    "ptpl.title": "Plantillas Panasonic", "ptpl.none": "No hay plantilla.",
    "ptpl.overwrite": "¿Reemplazar el texto actual del mensaje?",
    "ptpl.applied": "Plantilla aplicada: {name}", "ptpl.name_prompt": "Nombre de la plantilla:",
    "ptpl.saved": "Plantilla guardada: {name}", "ptpl.manage": "Gestionar plantillas",
    "ptpl.name": "Nombre", "ptpl.preview": "Vista previa", "ptpl.edit": "Editar", "ptpl.delete": "Eliminar",
    "ptpl.edit_prompt": "Nuevo contenido de la plantilla '{name}':", "ptpl.delete_confirm": "¿Eliminar la plantilla '{name}'?",
    "email.no_password": "Falta la contraseña SMTP en config.json — complete la sección SMTP (password) para enviar informes.",
    "kpi.capital": "Capital inmovilizado",
    "alt.title": "Códigos de barras alternativos",
    "alt.select": "Seleccione una pieza en la tabla de existencias.",
    "alt.prompt": "Pieza: {code} — {name}\nIntroduzca los sustitutos separados por comas:",
    "alt.csv_hint": "Ejemplo: 5901234567890, ABC-123, XYZ999",
    "alt.saved": "Sustitutos guardados para {code}.",
    "res.title": "Reservas de servicio (PV/REP)",
    "res.repair_nr": "N.º de reparación (PV/REP):",
    "res.created": "Reserva creada {pv}: {code} × {qty}",
    "res.warn_msg": "¡ATENCIÓN — pieza reservada para una reparación!\n{code} ({name})\nAlmacén {wh}: existencias {stock}, reservadas {reserved}, disponibles {avail}.\nEstá intentando emitir {qty}.",
    "res.warn_question": "¿Emitir de todos modos?",
    "res.select": "Seleccione una reserva en la lista.",
    "res.release_confirm": "¿Liberar la reserva {pv} de {code}?",
    "res.release_btn": "Liberar seleccionada",
    "res.col_code": "Código", "res.col_name": "Nombre", "res.col_pv": "PV/REP (reparación)", "res.col_qty": "Cant.",
    "res.col_wh": "Almacén", "res.col_date": "Fecha", "res.col_status": "Estado", "res.col_note": "Notas",
    "abc.title": "Análisis de rotación ABC (A = mayor rotación)",
    "abc.cls": "Clase", "abc.value": "Rotación [PLN]", "abc.share": "Cuota", "abc.cumul": "Acumulado", "abc.stok": "STOK",
    "offer.generate": "Generar oferta PDF",
    "offer.title": "Presupuesto para el cliente",
    "offer.client": "Cliente:",
    "offer.repair": "N.º de reparación (opcional):",
    "offer.valid_days": "Validez de la oferta [días]:",
    "offer.no_items": "No hay posiciones de valoración — añada posiciones al presupuesto.",
    "offer.doc_title": "Presupuesto",
    "offer.doc_subtitle": "Oferta de precios",
    "offer.col_name": "Nombre", "offer.col_qty": "Cant.", "offer.col_cost": "Coste neto", "offer.col_net": "Neto", "offer.col_gross": "Bruto",
    "offer.net_total": "TOTAL NETO", "offer.gross_total": "TOTAL BRUTO (23% IVA)",
    "offer.valid_until": "Oferta válida hasta",
    "offer.saved": "Presupuesto PDF guardado",
    "offer.sign_issued": "Emitido por (GHP Eko-Serwis)", "offer.sign_client": "Aceptación del cliente (firma)",
    "issuepdf.title": "PDF de salida (WZ)",
    "issuepdf.select": "Seleccione una salida en la lista.",
    "issuepdf.doc_title": "Nota de salida interna (WZ)",
    "issuepdf.doc_id": "Documento", "issuepdf.date": "Fecha",
    "issuepdf.items": "Posiciones emitidas ({n}):",
    "issuepdf.col_code": "Código", "issuepdf.col_name": "Nombre", "issuepdf.col_wh": "Almacén",
    "issuepdf.col_qty": "Cant.", "issuepdf.col_state": "Estado tras op.",
    "issuepdf.sign_issued_by": "Entregó", "issuepdf.sign_warehouseman": "Almacenista",
    "issuepdf.sign_boss": "Aprobó (jefe)", "issuepdf.sign_receiver": "Recibió",
    "issuepdf.sign_prepared": "Elaborado por",
    "issuepdf.need_fpdf": "Instale el paquete 'fpdf2' (pip install fpdf2).",
    "lowstock.reserved": "⚠ Reservadas para reparaciones: {n} ud. (¡el stock disponible es menor!)",
    "lowstock.alt_codes": "Existencias bajo sustitutos:",
    "gsearch.alt_of": "(alternativo de {code})",
    "report.abc": "Análisis ABC",
    "report.pdf_pro": "Exportar PDF (documento)",
    "common.nolib": "Falta la biblioteca fpdf2",
})


def tr(key: str, **kwargs) -> str:
    txt = I18N.get(_CURRENT_LANG, {}).get(key) or I18N["pl"].get(key) or key
    if kwargs:
        try:
            txt = txt.format(**kwargs)
        except Exception:
            pass
    return txt


# =============================================================================
# BRAMKA GOOGLE SHEETS: ponawianie z wydłużanym odstępem + zapisy wsadowe
# =============================================================================
def _api_error_code(exc: Exception):
    """Wyciaga kod HTTP z gspread.exceptions.APIError (bez zgadywania po tekscie)."""
    code = getattr(exc, "code", None)
    if code is None:
        resp = getattr(exc, "response", None)
        if resp is not None:
            code = getattr(resp, "status_code", None)
    if code is None and hasattr(exc, "args") and exc.args:
        a0 = exc.args[0]
        code = getattr(a0, "code", None) if not isinstance(a0, int) else a0
    try:
        return int(code) if code is not None else None
    except (TypeError, ValueError):
        return None


def _is_quota_error(exc: Exception) -> bool:
    code = _api_error_code(exc)
    if code == 429:
        return True
    return "RESOURCE_EXHAUSTED" in str(exc) or "Quota exceeded" in str(exc)


def _is_retryable_error(exc: Exception) -> bool:
    if isinstance(exc, (socket.error, ConnectionError, TimeoutError, OSError)):
        return True
    if isinstance(exc, (gspread.exceptions.APIError,)):
        code = _api_error_code(exc)
        if code is not None:
            return code in (429, 500, 502, 503, 504)
        msg = str(exc)
        return "RESOURCE_EXHAUSTED" in msg or "UNAVAILABLE" in msg or "DEADLINE_EXCEEDED" in msg
    return False


class CloudConflict(RuntimeError):
    """Rzucony po zarejestrowaniu konfliktu w chmurze — operacja NIE wraca
    do kolejki offline (decyzja nalezy do okna konfliktow)."""


class AppsScriptRejected(RuntimeError):
    """Odrzucenie zapisu przez Google Apps Script (np. BRAK_CZESCI, ZA_MALY_STAN).
    To NIE jest błąd sieci — operację kierujemy do konfliktów do decyzji."""

    def __init__(self, code: str, details: dict):
        super().__init__(code)
        self.code = code
        self.details = details or {}


class AppsScriptClient:
    """ETAP 2: klient jednolitego punktu zapisu Google Apps Script.
    Wysyła DELTĘ stanu + op_id; serwer stosuje zmianę atomowo pod LockService
    i odrzuca tylko przy braku towaru lub ujemnym stanie po zmianie."""

    def __init__(self, url: str, key: str, timeout: float = 30.0):
        self.url = url
        self.key = key
        self.timeout = timeout

    def call(self, action: str, **payload):
        body = {"action": action, "key": self.key}
        body.update(payload)
        data = json.dumps(body, ensure_ascii=False).encode("utf-8")
        req = urllib.request.Request(self.url, data=data,
                                     headers={"Content-Type": "application/json"})
        try:
            with urllib.request.urlopen(req, timeout=self.timeout) as resp:
                raw = resp.read().decode("utf-8")
        except urllib.error.HTTPError as exc:
            raw = exc.read().decode("utf-8", errors="replace")
            raise RuntimeError(f"Apps Script HTTP {exc.code}: {raw[:300]}")
        except Exception as exc:
            raise RuntimeError(f"Apps Script — błąd połączenia: {exc}")
        try:
            result = json.loads(raw)
        except Exception:
            raise RuntimeError(f"Apps Script — nieprawidłowa odpowiedź: {raw[:300]}")
        if not isinstance(result, dict):
            raise RuntimeError("Apps Script — nieprawidłowa odpowiedź")
        if not result.get("ok"):
            error = str(result.get("error") or "NEZNANY_BLAD")
            if error in {"BRAK_CZESCI", "ZA_MALY_STAN"}:
                raise AppsScriptRejected(error, result)
            raise RuntimeError(f"Apps Script — błąd serwera: {error}")
        return result


class SheetsGateway:
    """Owija wywołania gspread: retry z rosnącym odstępem przy limicie API
    oraz bufor wsadowy (batch) dla wielu dopisań do jednego arkusza."""

    def __init__(self, max_retries: int = 5, base_delay: float = 1.2):
        self.max_retries = max_retries
        self.base_delay = base_delay
        self._batch_buffers = {}
        self._batch_lock = threading.RLock()
        self.failed_batches = []
        self._buffers = {}
        self._buffer_seq = 0
        self.db = None
        self.ws_resolver = None

    def retry(self, func, *args, **kwargs):
        last_exc = None
        for attempt in range(self.max_retries):
            try:
                return func(*args, **kwargs)
            except Exception as exc:
                last_exc = exc
                if not _is_retryable_error(exc) or attempt == self.max_retries - 1:
                    raise
                delay = self.base_delay * (2 ** attempt) + random.uniform(0, 0.8)
                if _is_quota_error(exc):
                    delay = max(delay, 15 * (attempt + 1))
                time.sleep(min(delay, 60))
        raise last_exc

    def get_all_values(self, ws):
        return self.retry(ws.get_all_values)

    def get_all_values_batch(self, spreadsheet, worksheets):
        """Jeden odczyt wsadowy dla wskazanych arkuszy; fallback dla starszego gspread."""
        worksheets = [ws for ws in worksheets if ws is not None]
        if not worksheets:
            return {}
        if not hasattr(spreadsheet, "values_batch_get"):
            return {ws.title: self.get_all_values(ws) for ws in worksheets}
        ranges = [f"'{ws.title}'!A:Z" for ws in worksheets]
        result = self.retry(spreadsheet.values_batch_get, ranges)
        items = result.get("valueRanges", []) if isinstance(result, dict) else result
        if not isinstance(items, list) or len(items) != len(worksheets):
            raise RuntimeError("Nieprawidłowa odpowiedź values_batch_get")
        output = {}
        for ws, item in zip(worksheets, items):
            output[ws.title] = item.get("values", []) if isinstance(item, dict) else item
        return output

    def cell(self, ws, row, col):
        return self.retry(ws.cell, row, col)

    def update_cell(self, ws, row, col, value):
        return self.retry(ws.update_cell, row, col, value)

    def append_row(self, ws, row):
        return self.retry(ws.append_row, list(row), value_input_option="USER_ENTERED")

    def append_rows(self, ws, rows):
        return self.retry(ws.append_rows, [list(r) for r in rows], value_input_option="USER_ENTERED")

    def update_ranges(self, ws, batch_data, value_input_option="USER_ENTERED"):
        return self.retry(ws.batch_update, batch_data, value_input_option=value_input_option)

    # --- bufor wsadowy: trwałe bufory z nazwą arkusza i identyfikatorem ---
    def _make_buffer(self, ws, rows=None, buffer_id=None, sheet=None):
        self._buffer_seq += 1
        title = sheet or (ws.title if ws is not None else "")
        return {
            "id": buffer_id or f"BUF-{datetime.now().strftime('%Y%m%d%H%M%S%f')}-{self._buffer_seq}",
            "ws": ws,
            "sheet": title,
            "rows": [list(r) for r in (rows or [])],
        }

    def load_persistent(self, entries):
        with self._batch_lock:
            for entry in entries or []:
                if not isinstance(entry, dict) or not entry.get("sheet"):
                    continue
                buffer_id = str(entry.get("id") or "")
                if buffer_id and buffer_id in self._buffers:
                    continue
                buf = self._make_buffer(
                    None,
                    rows=entry.get("rows", []),
                    buffer_id=buffer_id or None,
                    sheet=entry["sheet"],
                )
                self._buffers[buf["id"]] = buf
                self.failed_batches.append(buf)

    def _persist_locked(self):
        if self.db is None:
            return
        self.db["offline_buffers"] = [
            {"id": buf["id"], "sheet": buf["sheet"], "rows": buf["rows"]}
            for buf in self._buffers.values()
        ]
        save_local_db(self.db, force=True)

    def _resolve_buffer_ws(self, buf):
        if buf.get("ws") is not None:
            return buf["ws"]
        if self.ws_resolver is not None:
            try:
                buf["ws"] = self.ws_resolver(buf["sheet"])
            except Exception as e:
                _app_log_error(f"Przywracanie bufora {buf['sheet']}: {e}")
        return buf.get("ws")

    def _remove_buffer_locked(self, buf):
        self._buffers.pop(buf["id"], None)
        self.failed_batches = [b for b in self.failed_batches if b["id"] != buf["id"]]
        if self._batch_buffers.get(buf["sheet"]) is buf:
            self._batch_buffers.pop(buf["sheet"], None)
        self._persist_locked()

    def discard_buffer(self, buf):
        with self._batch_lock:
            current = self._buffers.get(buf.get("id"))
            if current is not None:
                self._remove_buffer_locked(current)

    def queue_row(self, ws, row):
        key = ws.title
        with self._batch_lock:
            buf = self._batch_buffers.get(key)
            if buf is None:
                buf = self._make_buffer(ws)
                self._buffers[buf["id"]] = buf
                self._batch_buffers[key] = buf
            buf["rows"].append(list(row))
            self._persist_locked()
            if len(buf["rows"]) >= 50:
                self._batch_buffers.pop(key, None)
                self._send_batch(buf)

    def _send_batch(self, buf):
        with self._batch_lock:
            try:
                ws = self._resolve_buffer_ws(buf)
                if ws is None:
                    raise RuntimeError(f"Arkusz bufora {buf['sheet']} jest niedostępny")
                self.append_rows(ws, buf["rows"])
            except Exception as exc:
                if all(b["id"] != buf["id"] for b in self.failed_batches):
                    self.failed_batches.append(buf)
                self._persist_locked()
                _app_log_error(f"Wysylka batcha nieudana ({len(buf['rows'])} wierszy): {exc}")
                raise
            else:
                self._remove_buffer_locked(buf)

    def flush_batches(self):
        """Wysyła bufory FIFO i zwraca niewysłane bufory z nazwą arkusza.
        Trwałe wpisy pozostają zapisane do czasu potwierdzenia wysyłki.
        """
        unsent = []
        with self._batch_lock:
            buffers = list(self._buffers.values())
            for index, buf in enumerate(buffers):
                public = {"id": buf["id"], "sheet": buf["sheet"], "rows": buf["rows"]}
                try:
                    ws = self._resolve_buffer_ws(buf)
                    if ws is None:
                        raise RuntimeError(f"Arkusz {buf['sheet']} jest niedostępny")
                    self.append_rows(ws, buf["rows"])
                except Exception as exc:
                    if all(b["id"] != buf["id"] for b in self.failed_batches):
                        self.failed_batches.append(buf)
                    unsent.append(public)
                    for pending in buffers[index + 1:]:
                        unsent.append({"id": pending["id"], "sheet": pending["sheet"], "rows": pending["rows"]})
                    _app_log_error(f"Flush batcha nieudany ({buf['sheet']}): {exc}")
                    break
                else:
                    self._remove_buffer_locked(buf)
            self._persist_locked()
        return unsent


# =============================================================================
# CACHE SQLITE (tylko offline; zrodlo prawdy = Google Sheets)
# =============================================================================
def init_sqlite_db(db_path: str = CACHE_DB_FILE):
    conn = sqlite3.connect(db_path)
    cur = conn.cursor()
    cur.execute("""
        CREATE TABLE IF NOT EXISTS parts (
            code TEXT PRIMARY KEY,
            name TEXT NOT NULL,
            stok INTEGER DEFAULT 0,
            magazyn INTEGER DEFAULT 0,
            s2i3 INTEGER DEFAULT 0,
            spr INTEGER DEFAULT 0,
            req_stok INTEGER DEFAULT 0,
            locations TEXT DEFAULT '',
            cost REAL DEFAULT 0.0,
            net REAL DEFAULT 0.0,
            gross REAL DEFAULT 0.0,
            updated_at TEXT DEFAULT ''
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS valuations (
            id TEXT PRIMARY KEY,
            date TEXT NOT NULL,
            code TEXT DEFAULT '',
            name TEXT DEFAULT '',
            cost REAL DEFAULT 0.0,
            net REAL DEFAULT 0.0,
            gross REAL DEFAULT 0.0,
            employee TEXT DEFAULT '',
            updated_at TEXT DEFAULT ''
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS history (
            doc_id TEXT PRIMARY KEY,
            timestamp TEXT NOT NULL,
            op_type TEXT NOT NULL,
            part_code TEXT NOT NULL,
            part_name TEXT NOT NULL,
            warehouse TEXT NOT NULL,
            qty_str TEXT NOT NULL,
            stock_after TEXT NOT NULL,
            employee TEXT NOT NULL
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS price_history (
            code TEXT NOT NULL,
            date TEXT NOT NULL,
            price REAL NOT NULL,
            source TEXT DEFAULT '',
            PRIMARY KEY (code, date, price)
        )
    """)
    conn.commit()
    conn.close()


def sqlite_upsert_part(code: str, info: dict, req_stok: int = 0, db_path: str = CACHE_DB_FILE):
    try:
        conn = sqlite3.connect(db_path)
        st = info.get("stocks", {})
        loc_str = json.dumps(info.get("locations", {}), ensure_ascii=False)
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        conn.execute("""
            INSERT INTO parts (code, name, stok, magazyn, s2i3, spr, req_stok, locations, cost, net, gross, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(code) DO UPDATE SET
                name=excluded.name, stok=excluded.stok, magazyn=excluded.magazyn,
                s2i3=excluded.s2i3, spr=excluded.spr, req_stok=excluded.req_stok,
                locations=excluded.locations, cost=excluded.cost, net=excluded.net,
                gross=excluded.gross, updated_at=excluded.updated_at
        """, (
            code, info.get("name", ""),
            int(st.get("ILOŚĆ_STOK", 0)), int(st.get("ILOŚĆ_MAGAZYN", 0)),
            int(st.get("ILOŚĆ_S2I3", 0)), int(st.get("ILOŚĆ_SPR", 0)),
            int(req_stok), loc_str,
            float(info.get("cost", 0.0)), float(info.get("net", 0.0)), float(info.get("gross", 0.0)),
            now_str,
        ))
        conn.commit()
        conn.close()
    except Exception as e:
        _app_log_error(f"Cache SQLite (upsert part): {e}")


def sqlite_delete_part(code: str, db_path: str = CACHE_DB_FILE):
    try:
        conn = sqlite3.connect(db_path)
        conn.execute("DELETE FROM parts WHERE code = ?", (code,))
        conn.commit()
        conn.close()
    except Exception as e:
        _app_log_error(f"Cache SQLite (delete part): {e}")


def sqlite_upsert_valuation(val_obj: dict, db_path: str = CACHE_DB_FILE):
    try:
        conn = sqlite3.connect(db_path)
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        conn.execute("""
            INSERT INTO valuations (id, date, code, name, cost, net, gross, employee, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(id) DO UPDATE SET
                date=excluded.date, code=excluded.code, name=excluded.name, cost=excluded.cost,
                net=excluded.net, gross=excluded.gross, employee=excluded.employee, updated_at=excluded.updated_at
        """, (
            val_obj.get("id", ""), val_obj.get("date", ""), val_obj.get("code", ""),
            val_obj.get("name", ""), float(val_obj.get("cost", 0.0)),
            float(val_obj.get("net", 0.0)), float(val_obj.get("gross", 0.0)),
            val_obj.get("employee", ""), now_str,
        ))
        conn.commit()
        conn.close()
    except Exception as e:
        _app_log_error(f"Cache SQLite (valuation): {e}")


def sqlite_insert_price_history(code: str, price: float, source: str = "", db_path: str = CACHE_DB_FILE):
    try:
        conn = sqlite3.connect(db_path)
        conn.execute(
            "INSERT OR IGNORE INTO price_history (code, date, price, source) VALUES (?, ?, ?, ?)",
            (code, datetime.now().strftime("%Y-%m-%d %H:%M"), float(price), source),
        )
        conn.commit()
        conn.close()
    except Exception as e:
        _app_log_error(f"Cache SQLite (price_history): {e}")


def sqlite_load_price_history(code: str, db_path: str = CACHE_DB_FILE):
    try:
        conn = sqlite3.connect(db_path)
        rows = conn.execute(
            "SELECT date, price, source FROM price_history WHERE code = ? ORDER BY date DESC LIMIT 500",
            (code,),
        ).fetchall()
        conn.close()
        return rows
    except Exception:
        return []


def sqlite_load_all_parts(db_path: str = CACHE_DB_FILE):
    """Snapshot wszystkich części z SQLite (tryb offline) + czas ostatniej synchronizacji."""
    try:
        conn = sqlite3.connect(db_path)
        rows = conn.execute(
            "SELECT code, name, stok, magazyn, s2i3, spr, locations, cost, net, gross, updated_at FROM parts"
        ).fetchall()
        conn.close()
    except Exception:
        return {}, ""
    out = {}
    last_ts = ""
    for code, name, stok, mag, s2i3, spr, loc_json, cost, net, gross, upd in rows:
        try:
            locs = json.loads(loc_json) if loc_json else {w: "" for w in WAREHOUSES.keys()}
        except Exception:
            locs = {w: "" for w in WAREHOUSES.keys()}
        if upd > last_ts:
            last_ts = upd
        out[str(code).strip().upper()] = {
            "name": str(name or ""),
            "stocks": {
                "ILOŚĆ_STOK": int(stok or 0),
                "ILOŚĆ_MAGAZYN": int(mag or 0),
                "ILOŚĆ_S2I3": int(s2i3 or 0),
                "ILOŚĆ_SPR": int(spr or 0),
            },
            "locations": locs,
            "row_index": -1,
            "cost": float(cost or 0.0),
            "net": float(net or 0.0),
            "gross": float(gross or 0.0),
            "alts": [],
            "zamiennik": "",
        }
    return out, last_ts


def sqlite_insert_history(row: list, db_path: str = CACHE_DB_FILE):
    try:
        conn = sqlite3.connect(db_path)
        ts, op_type, doc_id, p_code, p_name, mag, qty_s, st_after, emp = (list(row) + [""] * 9)[:9]
        conn.execute("""
            INSERT OR REPLACE INTO history (doc_id, timestamp, op_type, part_code, part_name, warehouse, qty_str, stock_after, employee)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (doc_id, ts, op_type, p_code, p_name, mag, qty_s, st_after, emp))
        conn.commit()
        conn.close()
    except Exception as e:
        _app_log_error(f"Cache SQLite (history): {e}")


# =============================================================================
# BAZA LOKALNA (JSON = kolejka offline + ustawienia cache)
# =============================================================================
def get_default_db_structure():
    return {
        "proformas": {},
        "cofniecia_requests": {},
        "edit_requests": {},
        "history": {},
        "daily_counters": {},
        "offline_logs": [],
        "offline_queue": [],
        "offline_buffers": [],
        "undo_cloud_progress": {},
        "conflicts": [],
        "settings": {
            "auto_accept_undo": False,
            "multi_high": 1.6,
            "multi_low": 2.0,
            "threshold": 200.0,
            "smtp_sender": "twoj_magazyn@ghpeko-serwis.pl",
            "smtp_recipient": "jakub.morawiec@ghpeko-serwis.pl",
            "language": "pl",
            "proforma_alert_days": 14,
            "dead_stock_months": 6,
            "cycle_count_weeks": 12,
            "backup_enabled": True,
            "backup_freq": "daily",
            "backup_minutes": 60,
            "backup_keep": 1,
            "backup_dir": BACKUP_DIR,
            "panasonic_templates": [],
            "margin_by_group": {},
            "panel_settings_sync": {},
            "admin_password": DEFAULT_ADMIN_PASSWORD,
        },
        "require_admin_approval": True,
        "remanent_sessions": {},
        "deleted_sessions_stack": [],
        "stock_limits": {},
        "limits_history_log": [],
        "valuations": [],
        "part_costs": {},
        "change_journal": [],
        "error_log": [],
        "label_queue": [],
        "orders": [],
        "orders_dirty": False,
        "orders_dirty_ids": [],
        "orders_changes": {},
        "repairs": {},
        "repairs_dirty": False,
        "repairs_dirty_ids": [],
        "repairs_changes": {},
        "users": {},
        "auth": {"user": "", "role": ""},
        "user_hidden_tabs": {},
    }


_DB_LOCK = threading.RLock()
_DB_LAST_SAVE = [0.0]
_DB_PENDING = [False]
_DB_LAST_DB = [None]
_DB_SAVE_MIN_INTERVAL = 1.5  # sekundy; throttling zapisu calego JSON-a


def flush_pending_db():
    """Wymusza zapis odlozonych zmian bazy lokalnej (np. przy zamknieciu).
    Faktycznie zapisuje ostatni stan bazy (pomija throttling) zamiast tylko
    ustawiac flagi."""
    with _DB_LOCK:
        if _DB_LAST_DB[0] is not None:
            save_local_db(_DB_LAST_DB[0], force=True)
        _DB_PENDING[0] = False
        _DB_LAST_SAVE[0] = 0.0


def _recover_local_db_from_backup():
    """Probuje odtworzyc magazyn_local.json z najnowszej kopii ZIP. Zwraca dict lub None."""
    try:
        candidates = sorted(glob.glob(os.path.join(BACKUP_DIR, "*.zip")), key=os.path.getmtime, reverse=True)
        for zp in candidates:
            try:
                with zipfile.ZipFile(zp, 'r') as zipf:
                    if "magazyn_local.json" in zipf.namelist():
                        return json.loads(zipf.read("magazyn_local.json").decode("utf-8"))
            except Exception:
                continue
    except Exception:
        pass
    return None


def init_local_db():
    init_sqlite_db(CACHE_DB_FILE)
    if not os.path.exists(LOCAL_DB_FILE):
        with open(LOCAL_DB_FILE, 'w', encoding='utf-8') as f:
            json.dump(get_default_db_structure(), f, ensure_ascii=False, indent=4)
    return load_local_db()


def load_local_db():
    if not os.path.exists(LOCAL_DB_FILE):
        return get_default_db_structure()
    data = None
    corrupt = False
    with _DB_LOCK:
        try:
            with open(LOCAL_DB_FILE, 'r', encoding='utf-8') as f:
                data = json.load(f)
        except Exception:
            corrupt = True
    if corrupt:
        stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
        try:
            os.replace(LOCAL_DB_FILE, f"{LOCAL_DB_FILE}.corrupt-{stamp}")
        except OSError:
            pass
        data = _recover_local_db_from_backup()
        if data is None:
            data = get_default_db_structure()
            data["_corrupt_recovered"] = (f"Plik {LOCAL_DB_FILE} byl uszkodzony ({stamp}); "
                                          "nie udalo sie odtworzyc kopii zapasowej.")
        else:
            data.setdefault("_corrupt_recovered", "")
            data["_corrupt_recovered"] = (f"Plik {LOCAL_DB_FILE} byl uszkodzony ({stamp}); "
                                          "przywrócono ostatnia kopie zapasowa.")
        print("BLAD KRYTYCZNY:", data["_corrupt_recovered"])

    defaults = get_default_db_structure()
    for k, v in defaults.items():
        if k not in data:
            data[k] = v
    if isinstance(data.get("settings"), dict):
        for sk, sv in defaults["settings"].items():
            if sk not in data["settings"]:
                data["settings"][sk] = sv
    return data


def save_local_db(data, force=False):
    """Atomowy zapis bazy lokalnej: plik tymczasowy + os.replace, pod blokada.
    Zapisy gęstsze niz _DB_SAVE_MIN_INTERVAL sa odlozane (throttling) —
    dane i tak sa w pamieci, a flush_pending_db() domyka zapis przy zamknieciu."""
    now = time.time()
    with _DB_LOCK:
        if not force and (now - _DB_LAST_SAVE[0]) < _DB_SAVE_MIN_INTERVAL:
            _DB_PENDING[0] = True
            return True
        tmp_path = f"{LOCAL_DB_FILE}.tmp-{os.getpid()}-{threading.get_ident()}"
        try:
            with open(tmp_path, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=4)
                f.flush()
                os.fsync(f.fileno())
            os.replace(tmp_path, LOCAL_DB_FILE)
            _DB_LAST_SAVE[0] = time.time()
            _DB_PENDING[0] = False
            _DB_LAST_DB[0] = data
            return True
        except Exception as e:
            _app_log_error(f"Blad zapisu bazy lokalnej: {e}")
            try:
                if os.path.exists(tmp_path):
                    os.remove(tmp_path)
            except OSError:
                pass
            return False


# =============================================================================
# KOPIE ZAPASOWE — JEDEN PLIK, nadpisywanie, wszystkie dane (JSON + cache + XLSX)
# =============================================================================
def export_sheets_to_xlsx_dict(sheets_dump: dict) -> str:
    """Zapisuje pełny zrzut arkuszy do tymczasowego XLSX. sheets_dump = {nazwa: [[...], ...]}."""
    tmp_path = os.path.join(BACKUP_DIR, "_sheets_dump.xlsx")
    if HAS_OPENPYXL:
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        for title, rows in sheets_dump.items():
            ws = wb.create_sheet(title[:31])
            for r in rows:
                ws.append([(c if not isinstance(c, (dict, list)) else json.dumps(c, ensure_ascii=False)) for c in r])
        if not wb.sheetnames:
            # Pusty zrzut (offline / brak danych) — openpyxl wymaga co najmniej jednego arkusza.
            wb.create_sheet("INFO").append(["Brak danych arkuszy do eksportu (tryb offline lub pusty zrzut)."])
        wb.save(tmp_path)
    else:
        with open(tmp_path, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f, delimiter=";")
            for title, rows in sheets_dump.items():
                w.writerow([f"### {title} ###"])
                w.writerows(rows)
                w.writerow([])
    return tmp_path


def create_full_backup(save_as=False, sheets_dump=None, reason=""):
    """Tworzy JEDEN plik kopii (ZIP): JSON, cache SQLite i pełny zrzut arkuszy do XLSX.
    Domyślnie NADPISUJE poprzedni plik; z save_as=True pozwala wybrać inną lokalizację.
    backup_keep > 1 -> dodatkowo trzyma datowane kopie."""
    try:
        db = load_local_db()
        s = db.get("settings", {})
        b_dir = s.get("backup_dir") or BACKUP_DIR
        os.makedirs(b_dir, exist_ok=True)
        target = os.path.join(b_dir, BACKUP_FILE)
        if save_as:
            chosen = filedialog.asksaveasfilename(
                defaultextension=".zip", initialfile=BACKUP_FILE,
                filetypes=[("Kopia zapasowa (ZIP)", "*.zip")], title="Zapisz kopię jako...",
            )
            if not chosen:
                return None
            target = chosen

        tmp_json = os.path.join(b_dir, "_magazyn_local.json")
        if os.path.exists(LOCAL_DB_FILE):
            shutil.copy2(LOCAL_DB_FILE, tmp_json)
        else:
            with open(tmp_json, "w", encoding="utf-8") as _bj:
                json.dump(db, _bj, ensure_ascii=False)

        tmp_xlsx = export_sheets_to_xlsx_dict(sheets_dump or {})

        with zipfile.ZipFile(target, 'w', zipfile.ZIP_DEFLATED) as zipf:
            if os.path.exists(tmp_json):
                zipf.write(tmp_json, "magazyn_local.json")
            if os.path.exists(CACHE_DB_FILE):
                zipf.write(CACHE_DB_FILE, "cache.db")
            if os.path.exists(tmp_xlsx):
                zipf.write(tmp_xlsx, "arkusze.xlsx")
            if os.path.exists(TOKEN_FILE) and s.get("backup_include_token", False):
                # token.json NIE trafia do backupu domyślnie: ZIP + token = pełny dostęp do arkusza
                zipf.write(TOKEN_FILE, "token.json")
            meta = {"created": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "reason": reason, "version": APP_VERSION}
            zipf.writestr("backup_meta.json", json.dumps(meta, ensure_ascii=False))
        # test odtworzenia: weryfikacja integralności świeżo utworzonego archiwum
        with zipfile.ZipFile(target, 'r') as zf:
            bad = zf.testzip()
            if bad is not None:
                raise RuntimeError(f"Kopia uszkodzona (test ZIP nie przeszedł): {bad}")

        for tmp in (tmp_json, tmp_xlsx):
            try:
                os.remove(tmp)
            except OSError:
                pass

        keep = int(s.get("backup_keep", 1) or 1)
        if keep > 1:
            dated = os.path.join(b_dir, f"kopia_{datetime.now().strftime('%Y%m%d_%H%M')}.zip")
            shutil.copy2(target, dated)
            dated_backups = sorted(glob.glob(os.path.join(b_dir, "kopia_????????_????.zip")))
            while len(dated_backups) > keep:
                try:
                    os.remove(dated_backups.pop(0))
                except OSError:
                    pass
        return target
    except Exception as e:
        _app_log_error(f"Blad tworzenia kopii zapasowej: {e}")
        return None


def restore_from_backup(backup_path=None, restore_json=True, restore_cache=True):
    """Przywraca dane z pliku kopii. Zwraca opis wykonanych czynności."""
    if not backup_path:
        backup_path = filedialog.askopenfilename(
            title="Wybierz plik kopii zapasowej",
            filetypes=[("Kopia zapasowa (ZIP)", "*.zip")],
        )
        if not backup_path:
            return "Anulowano."
    if not zipfile.is_zipfile(backup_path):
        return "To nie jest poprawny plik kopii (ZIP)."
    restored = []
    try:
        with zipfile.ZipFile(backup_path, 'r') as zipf:
            names = zipf.namelist()
            if restore_json and "magazyn_local.json" in names:
                zipf.extract("magazyn_local.json", BACKUP_DIR)
                shutil.move(os.path.join(BACKUP_DIR, "magazyn_local.json"), LOCAL_DB_FILE)
                restored.append("Baza lokalna (JSON)")
            if restore_cache and "cache.db" in names:
                zipf.extract("cache.db", BACKUP_DIR)
                shutil.move(os.path.join(BACKUP_DIR, "cache.db"), CACHE_DB_FILE)
                restored.append("Cache SQLite")
        return "Przywrócono: " + (", ".join(restored) if restored else "nic") + f" (z {os.path.basename(backup_path)})"
    except Exception as e:
        return f"Blad przywracania: {e}"


# =============================================================================
# MODUŁ EKSPORTU (spójny XLSX / CSV / PDF z jednego miejsca)
# =============================================================================
class ExportManager:
    @staticmethod
    def export(rows, headers, fmt="xlsx", suggested_name="raport"):
        if not rows:
            return None
        ext = {"xlsx": ".xlsx", "csv": ".csv", "pdf": ".pdf"}.get(fmt, ".csv")
        path = filedialog.asksaveasfilename(
            defaultextension=ext, initialfile=f"{suggested_name}{ext}",
            filetypes=[(fmt.upper(), f"*{ext}")],
        )
        if not path:
            return None
        if fmt == "xlsx" and HAS_OPENPYXL:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = suggested_name[:28] or "Raport"
            ws.append(headers)
            for r in rows:
                ws.append(list(r))
            for cell in ws[1]:
                cell.font = Font(bold=True)
            wb.save(path)
        elif fmt == "pdf" and FPDF:
            pdf = FPDF(orientation="L")
            pdf.add_page()
            pdf.set_font("Helvetica", "B", 9)
            col_w = max(20, (pdf.w - pdf.l_margin - pdf.r_margin) / max(1, len(headers)))
            for h in headers:
                pdf.cell(col_w, 7, str(h)[:col_w // 2], border=1)
            pdf.ln()
            pdf.set_font("Helvetica", "", 8)
            for r in rows:
                for v in list(r):
                    txt = str(v).encode("latin-1", "replace").decode("latin-1")
                    pdf.cell(col_w, 6, txt[:45], border=1)
                pdf.ln()
            pdf.output(path)
        else:
            with open(path, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f, delimiter=";")
                w.writerow(headers)
                w.writerows(rows)
        return path


# =============================================================================
# KLASY POMOCNICZE UI
# =============================================================================
class ScrollableFrame(tb.Frame):
    def __init__(self, container, *args, **kwargs):
        super().__init__(container, *args, **kwargs)
        self.canvas = tk.Canvas(self, highlightthickness=0)
        scrollbar = tb.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.scrollable_frame = tb.Frame(self.canvas)

        self.scrollable_frame.bind(
            "<Configure>",
            lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        )

        self.canvas.create_window((0, 0), window=self.scrollable_frame, anchor="nw")
        self.canvas.configure(yscrollcommand=scrollbar.set)

        self.canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")


class LiveSearchComboboxHelper:
    """Reużywalna klasa pomocnicza do dynamicznego filtrowania Comboboxów na żywo."""
    def __init__(self, combobox: tb.Combobox, items_getter):
        self.combo = combobox
        self.items_getter = items_getter
        self.combo.bind('<KeyRelease>', self._on_key_release)

    def _on_key_release(self, event):
        if event.keysym in (
            'Up', 'Down', 'Left', 'Right', 'Return', 'Escape', 'Tab',
            'Shift_L', 'Shift_R', 'Control_L', 'Control_R'
        ):
            return

        current_text = self.combo.get()
        cursor_pos = self.combo.index(tk.INSERT)
        query = current_text.strip().lower()
        all_items = self.items_getter() or []

        if not query:
            filtered = all_items
        else:
            tokens = [t for t in re.split(r"[\s|,;]+", query) if t]
            if tokens:
                filtered = [item for item in all_items if all(t in item.lower() for t in tokens)]
            else:
                filtered = all_items

        self.combo['values'] = filtered
        self.combo.delete(0, tk.END)
        self.combo.insert(0, current_text)
        try:
            self.combo.icursor(cursor_pos)
        except Exception:
            pass


# =============================================================================
# GŁÓWNA ZINTEGROWANA APLIKACJA (MIX + REMANENT + WYCENIARKA)
# =============================================================================
class ZintegrowanySystemMagazynowyApp(tb.Window):
    def __init__(self):
        global _APP_REF
        _APP_REF = self
        self.current_theme = "darkly"
        super().__init__(themename=self.current_theme)
        set_language(load_local_db().get("settings", {}).get("language", "pl"))
        self.title(f"{tr('app.title')} v{APP_VERSION}")
        self.geometry("1380x880")
        self.minsize(1180, 760)

        # Inicjalizacja bazy lokalnej
        self.db = init_local_db()
        self.auto_refresh_job = None
        self.last_loaded_history_rows = []
        saved_emp = self.db.get("settings", {}).get("active_employee", PRACOWNICY[0])
        if saved_emp not in PRACOWNICY:
            saved_emp = PRACOWNICY[0]
        self.active_employee_var = tk.StringVar(value=saved_emp)
        self.is_online = False

        # Wspólne dane magazynowe (priorytet MIX)
        self.arkusz1_data = []
        self.parts_list = []
        self.stok_wymagane_dict = {}
        self.stok_wymagane_s2i3_dict = {}
        self.products_db = {}  # {barcode: {"name": str, "stocks": dict, "locations": dict, "row_index": int, "cost": float, "net": float, "gross": float}}
        self.activity_feed_items = []
        self.stan_sort_state = {}
        self.stan_sort_column = None
        self.stan_sort_reverse = False

        # Połączenie Google Sheets (gspread)
        set_language(self.db.get("settings", {}).get("language", "pl"))

        # Bramka Google Sheets: ponawianie z wydluzanym odstepem + zapisy wsadowe (batch)
        self.gw = SheetsGateway()
        self.gw.db = self.db
        self.gw.ws_resolver = self._worksheet_by_title
        self.gw.load_persistent(self.db.get("offline_buffers", []))
        self.gsheets_lock = threading.RLock()
        self._sync_lock = threading.Lock()
        self._cloud_wakeup = threading.Event()
        self._cloud_sender_thread = None
        self._cloud_sender_lock = threading.Lock()
        self._cloud_callbacks = {}
        self._pin_attempts = {}

        # Nowe arkusze chmury (wyceny, sesje remanentu, ustawienia, historia wycen)
        self.ws_wyceny = None
        self.ws_hist_wyc = None
        self.ws_hist_rem = None
        self.ws_ustawienia = None
        self.ws_uzytkownicy = None
        self.ws_dziennik_upr = None

        # Kontrola dostępu (RBAC): aktualny użytkownik, rola, tryb liczenia na ślepo
        self.current_user = None
        self.current_role = None
        self.blind_mode = False
        self.users = dict(self.db.get("users", {}))
        if not self.users:
            self.users = self._seed_default_users()
            self.db["users"] = self.users
            save_local_db(self.db)
        self._tab_base_index = {}

        # Stos cofania (Ctrl+Z), tryb skanowania ciaglego, kosz dokumentu
        self.undo_stack = []
        self.continuous_scan_var = tk.BooleanVar(value=False)
        self.doc_basket = []

        # Kontrola zamykania i watkow
        self.closing = False
        self.net_watch_job = None
        self.backup_job = None
        self._drain_ui_job = None

        # Bezpieczny dispatcher UI: watki tla wrzucaja funkcje do kolejki,
        # petla glowna odbiera je w _drain_ui_queue (tkinter nie jest thread-safe).
        self._ui_queue = queue.Queue()
        self._ui_timers = set()
        self._ui_timers_lock = threading.Lock()
        self._drain_ui_job = self.after(200, self._drain_ui_queue)

        self.client = None
        self.spreadsheet = None
        self.ws_demobil_czesci = None
        self.demobil_stock = {}  # {KOD: szt. w DEMOBIL (CZĘŚCI)} — tylko odczyt
        self.ws_zamowienia = None
        self.ws_zwroty = None
        self.ws_naprawy = None
        self.ws_demobil_stan = None
        self.ws_demobil_hist = None
        self.orders = []  # lista zamówień w drodze (cache lokalny; chmura = ZAMOWIENIA)
        self.repairs = {}  # karty napraw REP (chmura = NAPRAWY)
        self.demobil_returns = []  # odczyt DEMOBIL: [{rep, part}] — tylko do podglądu statusów
        self.demobil_read_at = ""  # data ostatniego odczytu DEMOBIL
        self.ws_arkusz1 = None
        self.ws_wydania = None
        self.ws_przyjecia = None
        self.ws_cofniecia = None
        self.ws_akcje = None
        self.ws_stok_wym = None
        self.ws_log_data = None
        self.ws_historia = None
        self.ws_rezerwacje = None

        # Zmienne modułu remanentowego
        self.session_id = None
        self.session_title = ""
        self.selected_warehouses = []
        self.warehouse_scans = {}
        self.remanent_baseline = {}
        self.remanent_session_baseline = {}
        self.alt_barcode_map = {}
        self.consistency_warnings = {"negatives": [], "duplicates": [], "time": ""}
        self.reservations_cache = list(self.db.get("reservations", []))
        self.all_scans_log = []
        self.start_time = 0.0
        self.accumulated_time = 0.0
        self.timer_running = False
        self.current_display_columns = []
        self.inventory_mode = "full"
        self.cycle_filter_text = ""

        # Limity stoku (synchronizowane z STOK_WYMAGANE oraz lokalną bazą)
        self.stock_limits = self.db.get("stock_limits", {})
        self.orders = self.db.get("orders", [])
        self.repairs = self.db.get("repairs", {})
        self.limits_history_log = self.db.get("limits_history_log", [])

        # Zmienne modułu wyceniarki
        self.multi_val_items = []
        self.panasonic_parts_entries = []
        self.calculated_data = None

        # Budowa interfejsu
        self.build_menu()
        self.build_main_ui()
        self._configure_treeview_tags()
        self.bind_shortcuts()

        # Ekran logowania (użytkownik z listy + PIN); bez zalogowania widoczny tylko podgląd
        self.apply_permissions(force_hide_all=True)
        self._ui_after(400, self.show_login_dialog)

        self.protocol("WM_DELETE_WINDOW", self.on_close)

        self.setup_auto_refresh()
        self.setup_backup_scheduler()
        self.start_network_watcher()
        self._batch_flush_loop()  # ETAP 1 pkt 4: regularny flush bufora co 5 s
        self._sync_refresh_loop()  # ETAP 2: auto-ponawianie kolejki i odświeżanie tła co 20 s
        self.update_status(tr("status.syncing"))
        threading.Thread(target=self.connect_google_sheets, daemon=True).start()

    # =========================================================================
    # MENU, MOTYWY, POWIADOMIENIA I SKRÓTY
    # =========================================================================
    def toggle_theme(self):
        self.current_theme = "yeti" if self.current_theme == "darkly" else "darkly"
        self.style.theme_use(self.current_theme)
        btn_txt = "Motyw: Ciemny (Darkly)" if self.current_theme == "yeti" else "Motyw: Jasny (Yeti)"
        if hasattr(self, "btn_theme"):
            self.btn_theme.config(text=btn_txt)
        self._configure_treeview_tags()
        self.refresh_dashboard()
        self.refresh_scan_table()
        self.refresh_required_stock_table()
        self.refresh_reorder_table()

    def _configure_treeview_tags(self):
        is_dark = self.current_theme == "darkly"
        if is_dark:
            colors = {
                "ok": ("#1b3b2b", "#a3e4c1"),
                "deficit": ("#4a1c1c", "#f5a3a3"),
                "surplus": ("#1a334d", "#99ccff"),
                "neutral": ("#2b3035", "#e0e0e0"),
                "brak": ("#7a2021", "#ffffff"),
                "s2i3_deficit": ("#4d3d1a", "#ffd966"),
            }
        else:
            colors = {
                "ok": ("#d4edda", "#155724"),
                "deficit": ("#f8d7da", "#721c24"),
                "surplus": ("#cce5ff", "#004085"),
                "neutral": ("#ffffff", "#212529"),
                "brak": ("#f8d7da", "#721c24"),
                "s2i3_deficit": ("#fff3cd", "#856404"),
            }

        trees = [
            getattr(self, "tree_stan", None),
            getattr(self, "tree_scan", None),
            getattr(self, "tree_req", None),
            getattr(self, "tree_reorder", None),
            getattr(self, "tree_part_hist", None),
            getattr(self, "tree_sessions", None),
            getattr(self, "mv_tree", None),
            getattr(self, "tree_val_hist", None),
        ]
        for tree in trees:
            if tree and tree.winfo_exists():
                for tag_name, (bg, fg) in colors.items():
                    tree.tag_configure(tag_name, background=bg, foreground=fg)

    def show_toast(self, title, message, style='success', duration=2800):
        if ToastNotification:
            try:
                toast = ToastNotification(
                    title=title,
                    message=message,
                    duration=duration,
                    bootstyle=style,
                    position=(25, 45, "se"),
                )
                toast.show_toast()
                return
            except Exception:
                pass
        self.update_status(f"{title}: {message}")

    def notify_conflict(self, title: str, message: str):
        """Jawne powiadomienie o konflikcie synchronizacji — operacja NIE została
        zapisana w chmurze i czeka na decyzję. Pyta, czy otworzyć okno konfliktów."""
        try:
            open_win = messagebox.askyesno(title, message + "\n\nOtworzyć okno konfliktów?",
                                           icon="warning", parent=self)
            if open_win:
                self.open_conflicts_window()
        except Exception:
            self.show_toast(title, message, "warning", duration=8000)

    def build_menu(self):
        menubar = tk.Menu(self)

        settings_menu = tk.Menu(menubar, tearoff=0)
        settings_menu.add_command(label="Ustawienia Wyceniarki (Mnożniki / Próg / E-mail)", command=self.open_pricer_settings)
        settings_menu.add_command(label="Szablony wiadomości Panasonic...", command=self.open_panasonic_templates)
        settings_menu.add_command(label="Marże na grupy części...", command=self.open_margin_groups_editor)
        settings_menu.add_command(label="Drukarka etykiet Brother (bez okna wydruku)...", command=self.open_label_printer_settings)
        settings_menu.add_separator()
        settings_menu.add_command(label="Kopie zapasowe (częstotliwość / folder / przywracanie)...", command=self.open_backup_manager)
        settings_menu.add_separator()
        settings_menu.add_command(label="Włącz / Wyłącz auto-odświeżanie co godzinę", command=self.toggle_auto_refresh)
        settings_menu.add_command(label="Powiadomienia e-mail (auto) / numeracja ciągła WZ-PZ...", command=self.open_email_notify_settings)
        settings_menu.add_command(label="Przełącz motyw (Ciemny/Jasny)", command=self.toggle_theme)

        lang_menu = tk.Menu(settings_menu, tearoff=0)
        for _lc, _ll in (("pl", "Polski"), ("en", "English"), ("es", "Español")):
            lang_menu.add_command(label=_ll, command=lambda cl=_lc: self.switch_language(cl))
        settings_menu.add_cascade(label=tr("menu.lang"), menu=lang_menu)
        menubar.add_cascade(label=tr("menu.settings"), menu=settings_menu)

        db_menu = tk.Menu(menubar, tearoff=0)
        db_menu.add_command(label=tr("btn.backup_now") + " (jeden plik ZIP: JSON + cache + XLSX)", command=self.backup_now)
        db_menu.add_command(label="Zapisz kopię jako (inna lokalizacja)...", command=lambda: self.backup_now(save_as=True))
        db_menu.add_command(label="Przywróć dane z kopii zapasowej...", command=self.restore_backup_dialog)
        db_menu.add_separator()
        db_menu.add_command(label="Test połączenia i diagnostyka...", command=self.run_diagnostics)
        db_menu.add_command(label="Kontrola spójności danych (duplikaty / braki / ujemne)...", command=self.check_data_consistency)
        db_menu.add_command(label="Historia cen części (zapisy zmian)...", command=self.open_price_history_dialog)
        db_menu.add_command(label="Eksportuj całą bazę (wszystkie arkusze)...", command=self.export_database_full)
        db_menu.add_separator()
        db_menu.add_command(label="Eksportuj historię operacji do Excela (.xlsx)", command=self.export_history)
        db_menu.add_command(label="Eksportuj archiwum wycen do Excela (.xlsx)", command=self.export_valuations)
        menubar.add_cascade(label=tr("menu.db"), menu=db_menu)

        account_menu = tk.Menu(menubar, tearoff=0)
        account_menu.add_command(label="Zmień użytkownika / Wyloguj...", command=self.logout_user)
        account_menu.add_command(label="Moje zakładki (pokaż / ukryj)...", command=self.open_my_tabs_dialog)
        account_menu.add_command(label="Panel Administratora...", command=self.open_admin_panel)
        account_menu.add_command(label="Napraw widok zakładek...", command=self.repair_tab_view)
        menubar.add_cascade(label="Konto", menu=account_menu)

        tools_menu = tk.Menu(menubar, tearoff=0)
        tools_menu.add_command(label="Globalna wyszukiwarka części (Ctrl+F)", command=self.open_global_search)
        tools_menu.add_command(label="Log błędów aplikacji...", command=self.open_error_log)
        tools_menu.add_command(label="Co się nie zsynchronizowało (kolejka, suchy przebieg)...", command=self.open_sync_center)
        tools_menu.add_command(label="Kolejka offline i konflikty...", command=self.open_conflicts_window)
        tools_menu.add_command(label="Moje ostatnie operacje (z cofaniem)...", command=self.open_my_operations)
        tools_menu.add_command(label="Eksport pełnego audytu (księga operacji)...", command=self.export_full_audit)
        tools_menu.add_command(label="TRYB SERWISANTA (duże czcionki, skaner)...", command=self.open_service_mode)
        tools_menu.add_separator()
        tools_menu.add_command(label="Okno niezeskanywanych pozycji (aktywna sesja)", command=self.show_unscanned_items)
        tools_menu.add_command(label="Plan remanentów cyklicznych...", command=self.open_cycle_plan)
        tools_menu.add_separator()
        tools_menu.add_command(label="Raport: martwe stany...", command=self.report_dead_stock)
        tools_menu.add_command(label="Raport: ruch na pracownika i dzień...", command=self.report_movement_by_employee)
        tools_menu.add_command(label="Raport: lista zakupowa z grupowaniem...", command=self.report_shopping_grouped)
        tools_menu.add_separator()
        tools_menu.add_command(label="Wycena z listy kodów (schowek)...", command=self.valuation_from_clipboard)
        tools_menu.add_command(label="Historia ceny części (wykres)...", command=self.open_price_history)
        tools_menu.add_command(label="Druk wielu etykiet z zaznaczenia...", command=self.print_labels_from_selection)
        tools_menu.add_command(label="Kreator szablonów etykiet...", command=self.open_label_templates_manager)
        tools_menu.add_command(label="Szybkie przesunięcie między magazynami...", command=self.open_quick_transfer)
        tools_menu.add_command(label="Kosz dokumentu (wiele pozycji naraz)...", command=self.open_doc_basket)
        tools_menu.add_command(label="Rezerwacje serwisowe (PV/REP)...", command=self.open_reservations_window)
        tools_menu.add_command(label="Analiza rotacji ABC...", command=self.report_abc_analysis)
        tools_menu.add_command(label="Oferta PDF dla klienta (Wyceniarka)...", command=self.generate_offer_pdf)
        tools_menu.add_command(label="PDF wydania (WZ z podpisami)...", command=self.generate_issue_pdf)
        tools_menu.add_command(label="Podgląd wydruków WZ/PZ (historia dokumentów)...", command=self.open_print_preview_dialog)
        tools_menu.add_command(label="Raport remanentowy PDF (sekcje A–F)...", command=self.generate_remanent_pdf_report)
        tools_menu.add_command(label="Dziennik uprawnień i zmian ról...", command=self.open_permissions_journal)
        menubar.add_cascade(label="Narzędzia", menu=tools_menu)

        help_menu = tk.Menu(menubar, tearoff=0)
        help_menu.add_command(label=tr("shortcut.title"), command=self.show_shortcuts)
        help_menu.add_separator()
        help_menu.add_command(
            label="O programie",
            command=lambda: messagebox.showinfo(
                "O programie",
                f"Zintegrowany System Magazynowy, Remanentowy & Wyceniarka v{APP_VERSION}\n"
                "• Chmura Google Sheets jako źródło prawdy; SQLite/JSON tylko cache offline\n"
                "• Uwaga: uprawnienia (RBAC) są egzekwowane po stronie klienta — chronią przed pomyłką, nie przed złośliością\n"
                "• Wydania, Przyjęcia, Przesunięcia i Kosz dokumentu (online/offline)\n"
                "• Etykiety Brother QL-600, pełny/częściowy/cykliczny remanent\n"
                "• Proformy ze starzeniem, raporty, kontrola spójności, kopie zapasowe\n"
                "• Wyceniarka + Panasonic, języki: PL / EN / ES",
            )
        )
        menubar.add_cascade(label=tr("menu.help"), menu=help_menu)
        self.config(menu=menubar)

    def show_shortcuts(self):
        msg = (
            f"{tr('shortcut.title')}:\n\n"
            "Ctrl + 1..9 : zakładki | Ctrl + 0 : Proformy | Ctrl + R : Raporty | Ctrl + K : Kontrola\n\n"
            "Ctrl + Z : Cofnij ostatnią operację (wydanie / przyjęcie / przesunięcie / skan)\n"
            "Ctrl + F : Globalna wyszukiwarka części\n"
            "Ctrl + B : Zrób kopię zapasową teraz\n"
            "F2 : Przyjęcia (pole skanowania) | F3 : Wydania (pole skanowania) | F4 : Szybkie przesunięcie\n"
            "F5 : Odśwież dane z Google Sheets\n"
            "Enter (Wydania/Przyjęcia, tryb skanowania ciągłego): zatwierdź i skanuj następny"
        )
        messagebox.showinfo(tr("shortcut.title"), msg)

    def bind_shortcuts(self):
        self.bind_all('<Control-Key-1>', lambda e: self.notebook.select(self.tab_dashboard))
        self.bind_all('<Control-Key-2>', lambda e: self.notebook.select(self.tab_wydania))
        self.bind_all('<Control-Key-3>', lambda e: self.notebook.select(self.tab_przyjecia))
        self.bind_all('<Control-Key-4>', lambda e: self.notebook.select(self.tab_stan))
        self.bind_all('<Control-Key-5>', lambda e: self.notebook.select(self.tab_scanning))
        self.bind_all('<Control-Key-6>', lambda e: self.notebook.select(self.tab_stock))
        self.bind_all('<Control-Key-7>', lambda e: self.notebook.select(self.tab_history))
        self.bind_all('<Control-Key-8>', lambda e: self.notebook.select(self.tab_pricer))
        self.bind_all('<Control-Key-9>', lambda e: self.notebook.select(self.tab_panasonic))
        self.bind_all('<Control-Key-0>', lambda e: self.notebook.select(self.tab_proformy))
        self.bind_all('<Control-Key-r>', lambda e: self.notebook.select(self.tab_reports))
        self.bind_all('<Control-Key-k>', lambda e: self.notebook.select(self.tab_control))
        self.bind_all('<F5>', lambda e: self.start_refresh_data())
        self.bind('<Control-z>', self.handle_global_undo)
        self.bind('<Control-Z>', self.handle_global_undo)
        self.bind('<Control-f>', lambda e: self.open_global_search())
        self.bind('<Control-F>', lambda e: self.open_global_search())
        self.bind('<Control-b>', lambda e: self.backup_now())
        self.bind('<Control-B>', lambda e: self.backup_now())
        self.bind_all('<F2>', lambda e: self._focus_tab_combo(self.tab_przyjecia, "search_combo_prz"))
        self.bind_all('<F3>', lambda e: self._focus_tab_combo(self.tab_wydania, "search_combo_wyd"))
        self.bind_all('<F4>', lambda e: self.open_quick_transfer())

    def setup_auto_refresh(self):
        if self.auto_refresh_job is not None:
            try:
                self.after_cancel(self.auto_refresh_job)
            except Exception:
                pass
            self.auto_refresh_job = None

        if self.db.get("settings", {}).get("auto_refresh_hourly", True) and not self.closing:
            try:
                self.auto_refresh_job = self.after(3600 * 1000, self._hourly_refresh_tick)
            except Exception:
                pass  # okno zniszczone

    def _hourly_refresh_tick(self):
        self.auto_refresh_job = None
        if self.closing:
            return
        if self.is_online:
            self.update_status("Automatyczne odświeżanie godzinowe z Google Sheets...")
            self.start_refresh_data()
        self.setup_auto_refresh()

    def toggle_auto_refresh(self):
        cur = self.db.get("settings", {}).get("auto_refresh_hourly", True)
        new_val = not cur
        self.db["settings"]["auto_refresh_hourly"] = new_val
        save_local_db(self.db)
        self.setup_auto_refresh()
        state_lbl = "WŁĄCZONE (co 60 min)" if new_val else "WYŁĄCZONE"
        self.show_toast("Auto-odświeżanie", f"Automatyczne odświeżanie: {state_lbl}", "info")

    def on_employee_changed(self, event=None):
        """Przełącznik pracownika na górnym pasku = realna zmiana sesji (jak
        logowanie PIN-em): zmienia current_user, rolę i uprawnienia (RBAC),
        a nie tylko etykietę operatora w logach."""
        emp = self.active_employee_var.get()
        user = (self.users or {}).get(emp)
        if not user or not self._account_active(user):
            self.active_employee_var.set(self.current_user or PRACOWNICY[0])
            messagebox.showwarning("Zmiana pracownika",
                                   f"Użytkownik „{emp}” nie istnieje lub konto jest nieaktywne/wygasłe.",
                                   parent=self)
            return
        self.current_user = emp
        self.current_role = user.get("role", "gosc")
        self.blind_mode = bool(get_role_def(self.current_role).get("force_blind"))
        self.db["auth"] = {"user": emp, "role": self.current_role}
        self.db.setdefault("settings", {})["active_employee"] = emp
        save_local_db(self.db)
        self.apply_permissions()
        self.show_toast("Zmiana pracownika", f"Sesja: {emp} — {role_label(self.current_role)}", "info", duration=2500)

    # =========================================================================
    # KONTROLA DOSTĘPU: UŻYTKOWNICY, ROLE, LOGOWANIE PIN, ZAKŁADKI
    # =========================================================================
    def _seed_default_users(self) -> dict:
        users = {}
        for emp in PRACOWNICY:
            users[emp] = {
                "user": emp,
                "pin": "0000",
                "role": "admin" if emp == "Jakub" else "magazynier",
                "hidden_tabs": "",
                "active": "TAK",
                "valid_until": "",
                "changed": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "changed_by": "SYSTEM (inicjalizacja)",
            }
        return users

    def _persist_users_local(self):
        self.db["users"] = self.users
        save_local_db(self.db)

    def load_users_from_cloud(self):
        """Zczytuje użytkowników i role z arkusza UŻYTKOWNICY (Excel/Google Sheets)."""
        try:
            if not (self.is_online and self.ws_uzytkownicy):
                return
            rows = self.gw.get_all_values(self.ws_uzytkownicy)
            if len(rows) <= 1:
                if self.users:
                    self.save_users_to_cloud(reason="inicjalizacja arkusza użytkowników")
                return
            loaded = {}
            for r in rows[1:]:
                if not r or not str(r[0]).strip():
                    continue
                name = str(r[0]).strip()
                loaded[name] = {
                    "user": name,
                    "pin": str(r[1]).strip() if len(r) > 1 else "",
                    "role": str(r[2]).strip().lower() if len(r) > 2 else "gosc",
                    "hidden_tabs": str(r[3]).strip() if len(r) > 3 else "",
                    "active": str(r[4]).strip().upper() if len(r) > 4 else "TAK",
                    "valid_until": str(r[5]).strip() if len(r) > 5 else "",
                    "changed": str(r[6]).strip() if len(r) > 6 else "",
                    "changed_by": str(r[7]).strip() if len(r) > 7 else "",
                }
                if loaded[name]["role"] not in ROLES:
                    loaded[name]["role"] = "gosc"
            if loaded:
                self.users = loaded
                self._persist_users_local()
                self._ui_after(0, self.apply_permissions)
        except Exception as e:
            self.log_error(f"Odczyt UŻYTKOWNICY: {e}")

    def save_users_to_cloud(self, reason=""):
        self._persist_users_local()
        if not (self.is_online and self.ws_uzytkownicy):
            self.db["users_dirty"] = True
            save_local_db(self.db)
            return False
        rows = [SHEET_SCHEMAS["UŻYTKOWNICY"]]
        for u in self.users.values():
            rows.append([
                u.get("user", ""), u.get("pin", ""), u.get("role", "gosc"),
                u.get("hidden_tabs", ""), u.get("active", "TAK"), u.get("valid_until", ""),
                u.get("changed", ""), u.get("changed_by", ""),
            ])
        ws = self.ws_uzytkownicy
        try:
            old_rows = len(self.gw.get_all_values(ws))
            self.gw.retry(ws.update, range_name="A1", values=rows)
            if old_rows > len(rows):
                try:
                    self.gw.retry(ws.delete_rows, len(rows) + 1, old_rows)
                except Exception as e:
                    self.log_error(f"Usuwanie nadmiarowych wierszy UŻYTKOWNICY: {e}")
            self.db["users_dirty"] = False
            save_local_db(self.db)
            if reason:
                self.log_operation("UZYTKOWNICY_ZAPIS", reason)
            return True
        except Exception as e:
            self.db["users_dirty"] = True
            save_local_db(self.db)
            self.log_error(f"Zapis UŻYTKOWNICY: {e}")
            return False

    # =============================================================================
    # ZAMÓWIENIA W DRODZE (brak → zamówione → częściowo dostarczone → przyjęte)
    # =============================================================================
    def _order_status(self, o: dict) -> str:
        ordered = self.get_safe_int(o.get("qty_ordered", 0))
        received = self.get_safe_int(o.get("qty_received", 0))
        if ordered > 0 and received >= ordered:
            return "PRZYJETE"
        if received > 0:
            return "CZESCIOWO"
        return "ZAMOWIONE"

    def _orders_for_code(self, code: str, open_only: bool = True) -> list:
        return [o for o in self.orders
                if str(o.get("code", "")).upper() == code
                and (not open_only or self._order_status(o) != "PRZYJETE")]

    def open_ordered_qty(self, code: str) -> int:
        """Zamówione, lecz nie w pełni przyjęte — odjęte od braku, aby nie zamawiać dwa razy."""
        return sum(max(0, self.get_safe_int(o.get("qty_ordered", 0)) - self.get_safe_int(o.get("qty_received", 0)))
                   for o in self._orders_for_code(code, open_only=True))

    def save_orders_local(self):
        with _DB_LOCK:
            self.db["orders"] = self.orders
            save_local_db(self.db)

    def _dirty_record_ids(self, kind: str) -> set:
        raw = self.db.get(f"{kind}_dirty_ids", [])
        ids = {str(x).strip() for x in raw if x is not None and str(x).strip()} if isinstance(raw, list) else set()
        if not ids:
            changes = self.db.get(f"{kind}_changes", {})
            if isinstance(changes, dict):
                ids = {str(k).strip() for k in changes if str(k).strip()}
        return ids

    def _set_dirty_record_ids(self, kind: str, ids: set):
        values = sorted(str(x) for x in ids if str(x).strip())
        self.db[f"{kind}_dirty_ids"] = values
        self.db[f"{kind}_dirty"] = bool(values)
        save_local_db(self.db)

    def _mark_order_change(self, order: dict, fields, received_delta: int = 0, is_new: bool = False):
        oid = str(order.get("id", "")).strip()
        if not oid:
            return
        changes = self.db.setdefault("orders_changes", {})
        if not isinstance(changes, dict):
            changes = {}
            self.db["orders_changes"] = changes
        item = changes.setdefault(oid, {"fields": [], "received_delta": 0, "is_new": False})
        item["fields"] = sorted(set(item.get("fields", [])) | set(fields))
        item["received_delta"] = self.get_safe_int(item.get("received_delta", 0)) + int(received_delta or 0)
        item["is_new"] = bool(item.get("is_new") or is_new)
        ids = self._dirty_record_ids("orders")
        ids.add(oid)
        self._set_dirty_record_ids("orders", ids)
        save_local_db(self.db)

    def _clear_order_change(self, oid: str):
        changes = self.db.get("orders_changes", {})
        if isinstance(changes, dict):
            changes.pop(str(oid), None)
        ids = self._dirty_record_ids("orders")
        ids.discard(str(oid))
        self._set_dirty_record_ids("orders", ids)

    def _order_from_row(self, row) -> dict:
        r = list(row or [])
        g = lambda i: str(r[i]).strip() if len(r) > i else ""
        return {
            "id": g(0), "date": g(1), "code": norm_code(g(2)), "name": g(3),
            "qty_ordered": self.get_safe_int(g(4)), "qty_received": self.get_safe_int(g(5)),
            "status": g(6), "pv": g(7), "note": g(8), "created_by": g(9),
        }

    def load_orders_from_cloud(self):
        if not (self.is_online and self.ws_zamowienia):
            return
        try:
            rows = self.gw.get_all_values(self.ws_zamowienia)
            remote_orders = [self._order_from_row(r) for r in rows[1:] if r and str(r[0]).strip()]
            dirty_ids = self._dirty_record_ids("orders")
            if not dirty_ids and self.db.get("orders_dirty"):
                dirty_ids = {str(o.get("id", "")) for o in self.orders if str(o.get("id", "")).strip()}
            local_by_id = {str(o.get("id", "")): o for o in self.orders}
            remote_ids = {str(o.get("id", "")) for o in remote_orders}
            orders = [local_by_id.get(str(o.get("id", "")), o) if str(o.get("id", "")) in dirty_ids else o
                      for o in remote_orders]
            orders.extend(o for oid, o in local_by_id.items()
                          if oid in dirty_ids and oid not in remote_ids)
            self.orders = orders
            self.save_orders_local()
            self._ui_after(0, self.refresh_reorder_table)
            self._ui_after(0, self.refresh_orders_dialog_if_open)
        except Exception as e:
            self.log_error(f"Odczyt ZAMOWIENIA: {e}")

    def _orders_row_values(self, o: dict) -> list:
        return [o.get("id", ""), o.get("date", ""), o.get("code", ""), o.get("name", ""),
                o.get("qty_ordered", 0), o.get("qty_received", 0), self._order_status(o),
                o.get("pv", ""), o.get("note", ""), o.get("created_by", "")]

    def _merged_order_values(self, remote_row, order: dict, change: dict) -> list:
        local_vals = self._orders_row_values(order)
        vals = list(remote_row or [])
        vals += [""] * max(0, 10 - len(vals))
        fields = set((change or {}).get("fields", [])) or {
            "id", "date", "code", "name", "qty_ordered", "qty_received", "status", "pv", "note", "created_by"
        }
        columns = {"id": 0, "date": 1, "code": 2, "name": 3, "qty_ordered": 4,
                   "qty_received": 5, "status": 6, "pv": 7, "note": 8, "created_by": 9}
        is_new = bool((change or {}).get("is_new"))
        delta = self.get_safe_int((change or {}).get("received_delta", 0))
        for field, idx in columns.items():
            if field not in fields:
                continue
            if field == "qty_received" and delta and not is_new:
                ordered = self.get_safe_int(vals[4])
                current = self.get_safe_int(vals[5])
                vals[idx] = min(ordered, current + delta) if ordered > 0 else current + delta
            else:
                vals[idx] = local_vals[idx]
        vals[6] = self._order_status(self._order_from_row(vals))
        return vals

    def push_order_to_cloud(self, oid: str) -> bool:
        """Wysyła tylko zmienione pole zamówienia na bieżący wiersz chmury."""
        oid = str(oid).strip()
        if not (self.is_online and self.ws_zamowienia):
            ids = self._dirty_record_ids("orders")
            ids.add(oid)
            self._set_dirty_record_ids("orders", ids)
            return False
        order = next((o for o in self.orders if str(o.get("id", "")) == oid), None)
        if order is None:
            return False
        try:
            with self.gsheets_lock:
                rows = self.gw.get_all_values(self.ws_zamowienia)
                target = next((i for i, r in enumerate(rows, start=1)
                               if i > 1 and r and str(r[0]).strip() == oid), None)
                changes = self.db.get("orders_changes", {})
                change = changes.get(oid, {}) if isinstance(changes, dict) else {}
                vals = (self._merged_order_values(rows[target - 1], order, change) if target
                        else self._orders_row_values(order))
                if target:
                    self.gw.update_ranges(self.ws_zamowienia,
                                          [{"range": f"A{target}:J{target}", "values": [vals]}],
                                          value_input_option="RAW")
                else:
                    self.gw.append_row(self.ws_zamowienia, vals)
                order.clear()
                order.update(self._order_from_row(vals))
                self.save_orders_local()
                self._clear_order_change(oid)
            return True
        except Exception as e:
            ids = self._dirty_record_ids("orders")
            ids.add(oid)
            self._set_dirty_record_ids("orders", ids)
            self.log_error(f"Zapis zamówienia {oid}: {e}")
            return False

    def push_all_orders_to_cloud(self) -> bool:
        ids = self._dirty_record_ids("orders")
        if not ids and self.db.get("orders_dirty"):
            ids = {str(o.get("id", "")) for o in self.orders if str(o.get("id", "")).strip()}
        if not ids:
            self.db["orders_dirty"] = False
            save_local_db(self.db)
            return True
        ok = True
        for oid in sorted(ids):
            ok = self.push_order_to_cloud(oid) and ok
        if not self._dirty_record_ids("orders"):
            self.db["orders_dirty"] = False
            save_local_db(self.db)
        return ok

    def save_orders_to_cloud(self, reason=""):
        """Wysyła wyłącznie zamówienia oznaczone jako niezsynchronizowane."""
        return self.push_all_orders_to_cloud()

    def create_order(self, code: str, name: str, qty: int, pv: str = "", note: str = ""):
        if qty <= 0:
            return None
        order = {
            "id": self.generate_next_id("ZAM"),
            "date": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "code": code, "name": name,
            "qty_ordered": int(qty), "qty_received": 0,
            "pv": pv, "note": note,
            "created_by": self.current_user or self.get_operator_signature(),
        }
        self.orders.append(order)
        self._mark_order_change(order, ["id", "date", "code", "name", "qty_ordered", "qty_received",
                                        "status", "pv", "note", "created_by"], is_new=True)
        self.save_orders_local()
        self.push_order_to_cloud(order["id"])
        self.log_operation("ZAMOWIENIE", f"{order['id']} | {code} x{qty}")
        self.refresh_reorder_table()
        self.show_toast("Zamówienie utworzone", f"{order['id']}: {code} x{qty} (W DRODZE)", "success")
        return order

    def register_delivery(self, order: dict, qty: int, mag_name: str, print_labels=False, label_count=1):
        """Przyjęcie dostawy do zamówienia: dokument PRZYJĘCIA (stan + chmura/kolejka)
        + aktualizacja statusu. Częściowa dostawa → CZĘŚCIOWO, pełna → PRZYJETE."""
        code = order.get("code", "")
        info = self.products_db.get(code)
        if not info:
            messagebox.showwarning("Dostawa", f"Nie znaleziono części {code} w kartotece.", parent=self)
            return False
        left = self.get_safe_int(order.get("qty_ordered", 0)) - self.get_safe_int(order.get("qty_received", 0))
        qty = min(int(qty), left)
        if qty <= 0 or left <= 0:
            return False
        mag_name = mag_name if mag_name in WAREHOUSES else default_receipt_warehouse(info)
        name = info.get("name", order.get("name", ""))
        doc_id = self.generate_next_id("PRZ")
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
        cur_local = self.get_safe_int(info["stocks"].get(mag_name, 0))
        info["stocks"][mag_name] = cur_local + qty
        op = {
            "type": "PRZYJECIE", "row_idx": info.get("row_index", -1),
            "col_idx": WAREHOUSES[mag_name]["sheet_col"], "mag_name": mag_name,
            "qty": qty, "code": code, "issue_data": [doc_id, now_str, code, name, mag_name, qty],
            "stanowisko": self.get_operator_signature(), "expected": cur_local,
        }
        # ETAP 1 pkt 5: najpierw trwała kolejka, potem wysyłka w tle.
        self._run_cloud_op(
            op, self._apply_cloud_receipt,
            on_conflict=lambda: self.notify_conflict(
                "Konflikt stanu — dostawa NIE zapisana w chmurze", f"{doc_id} ({code} +{qty})"),
            on_error=lambda e: self.log_error(f"Dostawa {doc_id}: {e or 'tryb offline'} — operacja w kolejce"),
        )
        order["qty_received"] = self.get_safe_int(order.get("qty_received", 0)) + qty
        order["status"] = self._order_status(order)
        self._mark_order_change(order, ["qty_received", "status"], received_delta=qty)
        self.save_orders_local()
        self.push_order_to_cloud(order["id"])
        self.log_operation("DOSTAWA_ZAMOWIENIA", f"{order['id']} | {code} +{qty} ({order['status']})")
        self.refresh_stan_magazynowy()
        self.refresh_reorder_table()
        self.refresh_required_stock_table()
        self.refresh_dashboard()
        self.refresh_orders_dialog_if_open()
        if print_labels:
            self._print_receipt_labels(code, info, mag_name, label_count)
        self.show_toast("Dostawa przyjęta", f"{order['id']}: +{qty} {code} → {order['status']}", "success")
        return True

    def log_permissions_change(self, action: str, target: str, before, after):
        who = self.current_user or self.get_operator_signature()
        row = [
            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            who, action, target,
            json.dumps(before, ensure_ascii=False, default=str)[:400],
            json.dumps(after, ensure_ascii=False, default=str)[:400],
        ]
        self.db.setdefault("change_journal", []).append({
            "time": row[0], "code": target, "action": f"UPRAWNIENIA/{action}",
            "before": before, "after": after, "employee": who,
        })
        self.db["change_journal"] = self.db["change_journal"][-1000:]
        save_local_db(self.db)
        self.log_operation("DZIENNIK_UPRAWNIEN", f"{action} | {target} | {row[4]} -> {row[5]}")
        if self.is_online and self.ws_dziennik_upr:
            try:
                with self.gsheets_lock:
                    self.gw.queue_row(self.ws_dziennik_upr, row)
            except Exception as e:
                self.log_error(f"Zapis DZIENNIK_UPRAWNIEN: {e}")

    def _account_expired(self, user: dict) -> bool:
        vu = str(user.get("valid_until", "")).strip()
        if not vu:
            return False
        try:
            return datetime.strptime(vu[:10], "%Y-%m-%d").date() < datetime.now().date()
        except Exception:
            return False

    def _account_active(self, user: dict) -> bool:
        if not user:
            return False
        act = str(user.get("active", "TAK")).strip().upper()
        if act in ("NIE", "NO", "FALSE", "0", "BLOKADA"):
            return False
        if self._account_expired(user):
            return False
        return True

    def show_login_dialog(self):
        win = tb.Toplevel(self)
        win.title("Logowanie — system magazynowy")
        win.geometry("380x300")
        win.resizable(False, False)
        win.transient(self)
        try:
            win.wait_visibility()
        except Exception:
            pass
        try:
            win.grab_set()
        except Exception:
            pass

        tb.Label(win, text="Logowanie użytkownika", font=("Segoe UI", 12, "bold"),
                 bootstyle="primary").pack(pady=(16, 4))
        saved = self.db.get("auth", {}).get("user", "")
        tb.Label(win, text="Wybierz użytkownika z listy PRACOWNICY:").pack(anchor="w", padx=24)
        active_names = [u["user"] for u in sorted(self.users.values(), key=lambda x: x["user"])
                        if self._account_active(u)]
        user_var = tk.StringVar(value=saved if saved in active_names else (active_names[0] if active_names else ""))
        combo = tb.Combobox(win, textvariable=user_var, values=active_names, state="readonly", width=28)
        combo.pack(pady=(2, 10), padx=24)

        tb.Label(win, text="PIN:").pack(anchor="w", padx=24)
        pin_var = tk.StringVar()
        pin_ent = tb.Entry(win, textvariable=pin_var, show="*", width=28, font=("Segoe UI", 11))
        pin_ent.pack(pady=(2, 6), padx=24)
        lbl_err = tb.Label(win, text="", bootstyle="danger")
        lbl_err.pack()

        result = {"ok": False}

        def _pin_failed(name):
            fails, until = self._pin_attempts.get(name, [0, 0.0])
            fails += 1
            lock_s = min(60 * (2 ** max(0, fails - 5)), 900) if fails >= 5 else 0
            self._pin_attempts[name] = [fails, time.time() + lock_s]
            self.log_operation("LOGOWANIE_FAILED", f"{name} (nieudana próba PIN nr {fails}" + (f", blokada {lock_s}s" if lock_s else "") + ")")
            return fails, lock_s

        def _pin_locked(name):
            fails, until = self._pin_attempts.get(name, [0, 0.0])
            if until > time.time():
                return int(until - time.time())
            return 0

        def preview_mode():
            self.current_user = None
            self.current_role = "gosc"
            self.blind_mode = False
            self.apply_permissions()
            try:
                self.update_status("Tryb podglądu (tylko odczyt) — aby edytować, zaloguj się: Konto → Zmień użytkownika / Wyloguj")
            except Exception:
                pass
            result["ok"] = False
            win.destroy()

        def try_login(event=None):
            name = user_var.get().strip()
            user = self.users.get(name)
            if not user or not self._account_active(user):
                lbl_err.config(text="Konto nieaktywne lub wygasłe — skontaktuj się z administratorem.")
                return
            lock_s = _pin_locked(name)
            if lock_s > 0:
                lbl_err.config(text=f"Zbyt wiele nieudanych prób. Odczekaj {lock_s}s.")
                return
            if str(pin_var.get()) != str(user.get("pin", "")):
                fails, lock_s2 = _pin_failed(name)
                if lock_s2:
                    lbl_err.config(text=f"Błędny PIN. Konto zablokowane na {lock_s2}s.")
                else:
                    lbl_err.config(text=f"Błędny PIN. (Próba {fails}/5 przed blokadą.)")
                return
            self._pin_attempts.pop(name, None)
            self.current_user = name
            self.current_role = user.get("role", "gosc")
            self.blind_mode = bool(get_role_def(self.current_role).get("force_blind"))
            self.db["auth"] = {"user": name, "role": self.current_role}
            self.db.setdefault("settings", {})["active_employee"] = name
            save_local_db(self.db)
            self.active_employee_var.set(name)
            try:
                values = list(self.emp_combo.cget("values") or [])
                if name not in values:
                    values.append(name)
                    self.emp_combo.config(values=values)
                self.emp_combo.set(name)
            except Exception:
                pass
            self.apply_permissions()
            self.log_operation("LOGOWANIE", f"{name} ({role_label(self.current_role)})")
            self.show_toast("Zalogowano", f"{name} — {role_label(self.current_role)}", "success")
            result["ok"] = True
            win.destroy()

        btns = tb.Frame(win)
        btns.pack(pady=8)
        tb.Button(btns, text="Zaloguj", command=try_login, bootstyle="success", width=12).pack(side=tk.LEFT, padx=6)
        tb.Button(btns, text="Podgląd (tylko odczyt)", command=preview_mode,
                  bootstyle="secondary-outline", width=20).pack(side=tk.LEFT, padx=6)
        tb.Label(win, text="Startowy PIN: 0000 — zmień go w panelu administratora.",
                 bootstyle="secondary", font=("Segoe UI", 8)).pack(pady=(2, 6))
        pin_ent.bind("<Return>", try_login)
        win.protocol("WM_DELETE_WINDOW", preview_mode)
        if saved in active_names:
            pin_ent.focus_set()
        else:
            combo.focus_set()
        win.wait_window()
        return result["ok"]

    def logout_user(self, event=None):
        if self.current_user:
            self.log_operation("WYLOGOWANIE", self.current_user)
        self.current_user = None
        self.current_role = "gosc"
        self.blind_mode = False
        self.apply_permissions()
        self.show_login_dialog()

    def _capture_tab_meta(self):
        self._tab_meta = {
            "magazynier": (self.tab_magazynier, " Magazynier "),
            "zwroty": (self.tab_zwroty, " Zwroty / Rozliczenia "),
            "dashboard": (self.tab_dashboard, " 1. Dashboard "),
            "wydania": (self.tab_wydania, " 2. Wydania "),
            "przyjecia": (self.tab_przyjecia, " 3. Przyjęcia "),
            "stan": (self.tab_stan, " 4. Stan Magazynowy "),
            "scanning": (self.tab_scanning, " 5. Remanent "),
            "stock": (self.tab_stock, " 6. Wymagane & Zakupy "),
            "history": (self.tab_history, " 7. Historia & Sesje "),
            "logi": (self.tab_logi, " 8. Logi Przyjęć & Wydań "),
            "pricer": (self.tab_pricer, " 9. Wyceniarka "),
            "panasonic": (self.tab_panasonic, tr("tab.panasonic")),
            "proformy": (self.tab_proformy, tr("tab.proformy")),
            "reports": (self.tab_reports, tr("tab.reports")),
            "control": (self.tab_control, tr("tab.control")),
            "fgazy": (self.tab_fgazy, " 14. F-Gazy "),
        }
        self._tab_base_index = {str(frame): i for i, (frame, _t) in
                                enumerate(self._tab_meta[k] for k in TAB_KEYS)}

    def apply_permissions(self, force_hide_all=False):
        nb = getattr(self, "notebook", None)
        if nb is None:
            return
        if not getattr(self, "_tab_meta", None):
            self._capture_tab_meta()
        if force_hide_all:
            for frame, _t in self._tab_meta.values():
                try:
                    nb.forget(frame)
                except Exception:
                    pass
            return
        if not self.current_user:
            allowed = set(ROLES["gosc"]["tabs"])
            hidden = set()
        else:
            role = get_role_def(self.current_role)
            allowed = set(role["tabs"])
            user = self.users.get(self.current_user, {})
            hidden = set(role.get("hidden_by_default", []))
            hidden |= set(parse_tab_list(user.get("hidden_tabs", "")))
            if "self_hide_tabs" in role.get("perms", set()):
                own = set(parse_tab_list(self.db.get("user_hidden_tabs", {}).get(self.current_user, "")))
                hidden |= (own & allowed)
        hidden &= set(TAB_KEYS)

        sel_before = None
        try:
            sel_before = str(nb.select()) or None
        except Exception:
            sel_before = None

        for frame, _t in self._tab_meta.values():
            try:
                nb.forget(frame)
            except Exception:
                pass

        added = []
        for key in TAB_KEYS:
            if key not in allowed or key in hidden:
                continue
            frame, text = self._tab_meta[key]
            try:
                nb.add(frame, text=text)
                added.append(key)
            except Exception as e:
                self.log_error(f"apply_permissions add '{key}': {e}")

        if added:
            want = None
            if sel_before:
                for k in added:
                    if str(self._tab_meta[k][0]) == sel_before:
                        want = k
                        break
            try:
                nb.select(str(self._tab_meta[want or added[0]][0]))
            except Exception as e:
                self.log_error(f"apply_permissions select: {e}")

        if self.current_user and not added:
            self.log_error(f"apply_permissions: 0 zakładek dla {self.current_user} — czyszczę preferencje ukrywania i przywracam podgląd")
            try:
                self.db.get("user_hidden_tabs", {}).pop(self.current_user, None)
                u = self.users.get(self.current_user)
                if u is not None:
                    u["hidden_tabs"] = ""
                    threading.Thread(
                        target=lambda: self.save_users_to_cloud(reason="samonaprawa widoczności zakładek"),
                        daemon=True).start()
                role2 = get_role_def(self.current_role)
                for key in TAB_KEYS:
                    if key in set(role2["tabs"]):
                        frame, text = self._tab_meta[key]
                        try:
                            nb.add(frame, text=text)
                            added.append(key)
                        except Exception as e:
                            self.log_error(f"apply_permissions samonaprawa add '{key}': {e}")
            except Exception as e:
                self.log_error(f"apply_permissions samonaprawa: {e}")
            if not added:
                self.current_role = "gosc"
            for key in (ROLES["gosc"]["tabs"] if not added else []):
                frame, text = self._tab_meta[key]
                try:
                    nb.add(frame, text=text)
                except Exception as e:
                    self.log_error(f"apply_permissions fallback '{key}': {e}")

        try:
            self.log_operation(
                "APPLY_PERMS",
                f"user={self.current_user or 'podglad'} rola={self.current_role} "
                f"widoczne={','.join(added) or '-'} ukryte={','.join(sorted(hidden)) or '-'}")
        except Exception:
            pass

    def repair_tab_view(self):
        self.apply_permissions()
        try:
            cnt = len(self.notebook.tabs())
            self.show_toast("Zakładki", f"Przebudowano widok — widocznych zakładek: {cnt}.", "info")
        except Exception:
            pass

    def has_perm(self, perm: str) -> bool:
        if not self.current_user:
            return False
        return perm in get_role_def(self.current_role).get("perms", set())

    def can_write(self, tab_key: str = None) -> bool:
        if not self.current_user:
            return False
        user = self.users.get(self.current_user, {})
        if not self._account_active(user):
            return False
        role = get_role_def(self.current_role)
        if role.get("read_only"):
            return False
        if tab_key and tab_key in role.get("read_only_tabs", []):
            return False
        return True

    def _require_write(self, tab_key: str = None, action: str = "tej operacji") -> bool:
        if self.can_write(tab_key):
            return True
        role_lbl = role_label(self.current_role) if self.current_role else "niezalogowany"
        messagebox.showwarning("Tryb tylko do odczytu",
                               f"Rola '{role_lbl}' nie pozwala na {action}.")
        self.log_operation("BLOKADA_ZAPISU", f"{action} | rola={role_lbl} | user={self.current_user}")
        return False

    def _require_perm(self, perm: str, action: str = "tej operacji", tab_key: str = None) -> bool:
        if self.has_perm(perm) and self.can_write(tab_key):
            return True
        role_lbl = role_label(self.current_role) if self.current_role else "niezalogowany"
        messagebox.showwarning("Brak uprawnień",
                               f"Rola '{role_lbl}' nie pozwala na {action}.\nSkontaktuj się z administratorem.")
        self.log_operation("BLOKADA_UPRAWNIEN", f"{action} | wymagane={perm} | rola={role_lbl}")
        return False

    def open_my_tabs_dialog(self):
        """Użytkownik (np. office worker) sam ukrywa / przywraca zakładki, do których ma dostęp."""
        if not self.has_perm("self_hide_tabs"):
            return messagebox.showinfo("Brak uprawnień", "Twoja rola nie pozwala na zmianę widoczności zakładek.")
        role = get_role_def(self.current_role)
        allowed = set(role["tabs"])
        own = set(parse_tab_list(self.db.get("user_hidden_tabs", {}).get(self.current_user, ""))) & allowed
        win = tb.Toplevel(self)
        win.title(f"Moje zakładki — {self.current_user}")
        win.geometry("360x420")
        tb.Label(win, text="Zaznacz zakładki, które mają być WIDOCZNE:",
                 font=("Segoe UI", 10, "bold")).pack(anchor="w", padx=12, pady=(12, 4))
        vars_map = {}
        body = tb.Frame(win)
        body.pack(fill=tk.BOTH, expand=True, padx=12)
        for key in TAB_KEYS:
            if key not in allowed:
                continue
            var = tk.BooleanVar(value=key not in own)
            vars_map[key] = var
            tb.Checkbutton(body, text=TAB_LABELS.get(key, key), variable=var).pack(anchor="w", pady=1)

        def save():
            new_hidden = [key for key, var in vars_map.items() if not var.get()]
            before = self.db.get("user_hidden_tabs", {}).get(self.current_user, "")
            self.db.setdefault("user_hidden_tabs", {})[self.current_user] = ",".join(new_hidden)
            save_local_db(self.db)
            self.apply_permissions()
            self.log_permissions_change("WIDOCZNOSC_ZAKLADEK", self.current_user, before, ",".join(new_hidden))
            win.destroy()
            self.show_toast("Zapisano", "Widoczność zakładek zaktualizowana.", "success")

        tb.Button(win, text="Zapisz", command=save, bootstyle="success").pack(pady=10)

    def open_permissions_journal(self):
        win = tb.Toplevel(self)
        win.title("Dziennik uprawnień i zmian ról")
        win.geometry("1080x600")
        cols = ("Data", "Kto", "Akcja", "Cel", "Przed", "Po")
        top = tb.Frame(win)
        top.pack(fill=tk.X, padx=10, pady=(10, 4))
        tb.Label(top, text="Filtr — kto:").pack(side=tk.LEFT)
        ent_who = tb.Entry(top, width=16)
        ent_who.pack(side=tk.LEFT, padx=(4, 12))
        tb.Label(top, text="akcja:").pack(side=tk.LEFT)
        ent_act = tb.Entry(top, width=22)
        ent_act.pack(side=tk.LEFT, padx=(4, 12))
        tb.Label(top, text="od:").pack(side=tk.LEFT)
        ent_from = tb.Entry(top, width=11)
        ent_from.pack(side=tk.LEFT, padx=(4, 12))
        tb.Label(top, text="do:").pack(side=tk.LEFT)
        ent_to = tb.Entry(top, width=11)
        ent_to.pack(side=tk.LEFT, padx=(4, 12))

        tree = tb.Treeview(win, columns=cols, show="headings")
        widths = [140, 120, 160, 130, 220, 220]
        for c, w in zip(cols, widths):
            tree.heading(c, text=c)
            tree.column(c, width=w, anchor="w" if c in ("Przed", "Po") else "center")
        tree.pack(fill=tk.BOTH, expand=True, padx=10, pady=6)

        entries = list(reversed(self.db.get("change_journal", [])))
        entries = [e for e in entries if str(e.get("action", "")).startswith("UPRAWNIENIA/")]

        def matches(e):
            f_who = ent_who.get().lower().strip()
            f_act = ent_act.get().lower().strip()
            f_from = ent_from.get().strip()
            f_to = ent_to.get().strip()
            if f_who and f_who not in str(e.get("employee", "")).lower():
                return False
            if f_act and f_act not in str(e.get("action", "")).lower():
                return False
            t = str(e.get("time", ""))
            if f_from and t[:10] < f_from:
                return False
            if f_to and t[:10] > f_to:
                return False
            return True

        def reload_tree():
            tree.delete(*tree.get_children())
            for e in entries:
                if not matches(e):
                    continue
                tree.insert("", tk.END, values=(
                    e.get("time", ""), e.get("employee", ""),
                    str(e.get("action", "")).replace("UPRAWNIENIA/", ""), e.get("code", ""),
                    json.dumps(e.get("before", {}), ensure_ascii=False)[:160],
                    json.dumps(e.get("after", {}), ensure_ascii=False)[:160],
                ))

        for w in (ent_who, ent_act, ent_from, ent_to):
            w.bind("<KeyRelease>", lambda e: reload_tree())
        reload_tree()
        bar = tb.Frame(win)
        bar.pack(fill=tk.X, padx=10, pady=(0, 10))

        def export():
            rows = [tree.item(iid, "values") for iid in tree.get_children()]
            path = ExportManager.export(rows, list(cols), fmt="xlsx", suggested_name="dziennik_uprawnien")
            if path:
                messagebox.showinfo("Eksport", f"Zapisano: {path}", parent=win)

        tb.Button(bar, text="Eksport XLSX", command=export, bootstyle="success").pack(side=tk.LEFT)
        tb.Label(bar, text="(pełna historia w arkuszu DZIENNIK_UPRAWNIEŃ w Excelu)",
                 bootstyle="secondary").pack(side=tk.LEFT, padx=12)

    def build_main_ui(self):
        # Górny pasek stanu chmury i szybkich akcji
        top_bar = tb.Frame(self, padding=(12, 6))
        top_bar.pack(side=tk.TOP, fill=tk.X)

        tb.Label(
            top_bar,
            text="ZINTEGROWANY SYSTEM MAGAZYNOWO-REMANENTOWY & WYCENIARKA",
            font=("Segoe UI", 12, "bold"),
            bootstyle="primary",
        ).pack(side=tk.LEFT)

        self.lbl_cloud_status = tb.Label(
            top_bar,
            text="Łączenie z Google Sheets...",
            font=("Segoe UI", 9, "bold"),
            bootstyle="warning",
        )
        self.lbl_cloud_status.pack(side=tk.LEFT, padx=20)

        emp_frame = tb.Frame(top_bar)
        emp_frame.pack(side=tk.LEFT, padx=10)
        tb.Label(emp_frame, text="Pracownik:", font=("Segoe UI", 9, "bold"), bootstyle="info").pack(side=tk.LEFT, padx=(0, 5))
        self.emp_combo = tb.Combobox(
            emp_frame,
            textvariable=self.active_employee_var,
            values=PRACOWNICY,
            width=12,
            state="readonly",
            font=("Segoe UI", 9, "bold"),
        )
        self.emp_combo.pack(side=tk.LEFT)
        self.emp_combo.bind("<<ComboboxSelected>>", self.on_employee_changed)

        self.btn_theme = tb.Button(
            top_bar,
            text="Motyw: Jasny (Yeti)",
            command=self.toggle_theme,
            bootstyle="secondary-outline",
        )
        self.btn_theme.pack(side=tk.RIGHT, padx=4)

        tb.Button(
            top_bar,
            text="Ustawienia Wyceniarki",
            command=self.open_pricer_settings,
            bootstyle="secondary-outline",
        ).pack(side=tk.RIGHT, padx=4)

        tb.Button(
            top_bar,
            text="Odśwież z chmury (F5)",
            command=self.start_refresh_data,
            bootstyle="info-outline",
        ).pack(side=tk.RIGHT, padx=4)

        # Dolny pasek statusu z wskaźnikiem połączenia i stanem kolejki offline
        self.status_var = tk.StringVar(value="Gotowy")
        status_zone = tb.Frame(self, relief=tk.SUNKEN)
        status_zone.pack(side=tk.BOTTOM, fill=tk.X)
        self.lbl_conn_dot = tb.Label(status_zone, text="●", font=("Segoe UI", 11, "bold"), bootstyle="warning")
        self.lbl_conn_dot.pack(side=tk.LEFT, padx=(6, 2))
        self.lbl_conn_text = tb.Label(status_zone, text=tr("status.syncing"), font=("Segoe UI", 9, "bold"))
        self.lbl_conn_text.pack(side=tk.LEFT)
        self.lbl_offline_queue = tb.Label(status_zone, text="", font=("Segoe UI", 9), bootstyle="warning")
        self.lbl_offline_queue.pack(side=tk.RIGHT, padx=8)
        self.status_bar = tb.Label(status_zone, textvariable=self.status_var, anchor=tk.W, padding=5)
        self.status_bar.pack(side=tk.LEFT, fill=tk.X, expand=True)

        # Główny Notebook łączący wszystkie 9 modułów
        self.notebook = tb.Notebook(self, bootstyle="primary")
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 8))

        self.tab_magazynier = tb.Frame(self.notebook, padding=8)
        self.tab_zwroty = tb.Frame(self.notebook, padding=8)
        self.tab_dashboard = tb.Frame(self.notebook, padding=8)
        self.tab_wydania = tb.Frame(self.notebook, padding=8)
        self.tab_przyjecia = tb.Frame(self.notebook, padding=8)
        self.tab_stan = tb.Frame(self.notebook, padding=8)
        self.tab_scanning = tb.Frame(self.notebook, padding=8)
        self.tab_stock = tb.Frame(self.notebook, padding=8)
        self.tab_history = tb.Frame(self.notebook, padding=8)
        self.tab_logi = tb.Frame(self.notebook, padding=8)
        self.tab_pricer = tb.Frame(self.notebook, padding=8)
        self.tab_panasonic = tb.Frame(self.notebook, padding=8)
        self.tab_proformy = tb.Frame(self.notebook, padding=8)
        self.tab_reports = tb.Frame(self.notebook, padding=8)
        self.tab_control = tb.Frame(self.notebook, padding=8)
        self.tab_fgazy = tb.Frame(self.notebook, padding=8)

        self.notebook.add(self.tab_magazynier, text=" Magazynier ")
        self.notebook.add(self.tab_zwroty, text=" Zwroty / Rozliczenia ")
        self.notebook.add(self.tab_dashboard, text=" 1. Dashboard ")
        self.notebook.add(self.tab_wydania, text=" 2. Wydania ")
        self.notebook.add(self.tab_przyjecia, text=" 3. Przyjęcia ")
        self.notebook.add(self.tab_stan, text=" 4. Stan Magazynowy ")
        self.notebook.add(self.tab_scanning, text=" 5. Remanent ")
        self.notebook.add(self.tab_stock, text=" 6. Wymagane & Zakupy ")
        self.notebook.add(self.tab_history, text=" 7. Historia & Sesje ")
        self.notebook.add(self.tab_logi, text=" 8. Logi Przyjęć & Wydań ")
        self.notebook.add(self.tab_pricer, text=" 9. Wyceniarka ")
        self.notebook.add(self.tab_panasonic, text=tr("tab.panasonic"))
        self.notebook.add(self.tab_proformy, text=tr("tab.proformy"))
        self.notebook.add(self.tab_reports, text=tr("tab.reports"))
        self.notebook.add(self.tab_control, text=tr("tab.control"))
        self.notebook.add(self.tab_fgazy, text=" 14. F-Gazy ")

        self._build_magazynier_tab()
        self._build_zwroty_tab()
        self.build_tab_dashboard()
        self.build_tab_wydania()
        self.build_tab_przyjecia()
        self.build_tab_stan()
        self._build_scanning_tab()
        self._build_stock_tab()
        self._build_history_tab()
        self.build_tab_logi()
        self._build_pricer_tab()
        self._build_panasonic_and_pickup_tab()
        self.build_tab_proformy()
        self.build_tab_reports()
        self.build_tab_control()
        self.build_tab_fgazy()
        self._capture_tab_meta()

    def update_status(self, text):
        self.status_var.set(text)
        self.update_idletasks()

    # =========================================================================
    # NARZĘDZIA POMOCNICZE DANYCH, LOKALIZACJI I GOOGLE SHEETS
    # =========================================================================
    
    def get_operator_signature(self) -> str:
        emp = self.active_employee_var.get().strip() if hasattr(self, "active_employee_var") else PRACOWNICY[0]
        return f"{emp} ({self.get_clean_hostname()})"

    def backup_now(self, save_as=False):
        """Jedna kopia = jeden plik ZIP (JSON + cache SQLite + pelny zrzut arkuszy XLSX).
        Domyslnie NADPISUJE poprzedni plik; save_as=True pozwala wybrac lokalizacje."""
        def _worker():
            sheets_dump = {}
            try:
                if self.is_online and self.spreadsheet:
                    for ws in self.gw.retry(self.spreadsheet.worksheets):
                        try:
                            sheets_dump[ws.title] = self.gw.get_all_values(ws)
                        except Exception as e:
                            self.log_error(f"Backup: pomijam arkusz {ws.title}: {e}")
            except Exception as e:
                self.log_error(f"Backup dump: {e}")
            path = create_full_backup(save_as=save_as, sheets_dump=sheets_dump, reason="reczny")
            def _done():
                if path:
                    self.show_toast("Kopia zapasowa", f"Zapisano: {path}", "success")
                    self.update_status(f"Kopia zapasowa zapisana: {path}")
                else:
                    self.update_status("Kopia zapasowa anulowana lub nieudana.")
            self._ui_after(0, _done)
        threading.Thread(target=_worker, daemon=True).start()

    def restore_backup_dialog(self):
        backup_path = filedialog.askopenfilename(
            title="Wybierz plik kopii zapasowej",
            filetypes=[("Kopia zapasowa (ZIP)", "*.zip")],
        )
        if not backup_path:
            return
        preview_lines = self._preview_backup(backup_path)
        if preview_lines is None:
            messagebox.showerror("Przywracanie kopii", "To nie jest poprawny plik kopii (ZIP).")
            return
        win = tb.Toplevel(self)
        win.title("Przywracanie kopii — podgląd")
        win.geometry("560x420")
        tb.Label(win, text=f"Kopia: {os.path.basename(backup_path)}", font=("Segoe UI", 10, "bold")).pack(anchor="w", padx=12, pady=(12, 4))
        tb.Label(win, text="Zawartość kopii (te dane NADPISZą obecne po przywróceniu):").pack(anchor="w", padx=12)
        txt = tk.Text(win, height=14, wrap="word", font=("Consolas", 9))
        txt.pack(fill=tk.BOTH, expand=True, padx=12, pady=8)
        txt.insert("1.0", "\n".join(preview_lines))
        txt.config(state="disabled")

        def _do_restore():
            win.destroy()
            if not messagebox.askyesno("Przywracanie", "Potwierdź: przywrócić dane?\nObecna baza lokalna zostanie nadpisana."):
                return
            result = restore_from_backup(backup_path=backup_path)
            messagebox.showinfo("Przywracanie kopii", result)
            self.db = load_local_db()
            set_language(self.db.get("settings", {}).get("language", "pl"))
            self.start_refresh_data()

        bar = tb.Frame(win, padding=8); bar.pack(fill=tk.X)
        tb.Button(bar, text="Przywróc", command=_do_restore, bootstyle="danger").pack(side=tk.RIGHT)
        tb.Button(bar, text="Anuluj", command=win.destroy, bootstyle="secondary-outline").pack(side=tk.RIGHT, padx=6)

    def _preview_backup(self, backup_path):
        """Podgląd zawartości kopii ZIP (co zostanie nadpisane) lub None, gdy plik zły."""
        if not zipfile.is_zipfile(backup_path):
            return None
        lines = []
        try:
            with zipfile.ZipFile(backup_path, 'r') as zipf:
                if zipf.testzip() is not None:
                    return None
                meta = {}
                if "backup_meta.json" in zipf.namelist():
                    try:
                        meta = json.loads(zipf.read("backup_meta.json").decode("utf-8"))
                    except Exception:
                        pass
                if meta:
                    lines.append(f"Utworzono: {meta.get('created', '?')}   Powód: {meta.get('reason', '?')}   Wersja: {meta.get('version', '?')}")
                    lines.append("")
                for name in ("magazyn_local.json", "cache.db", "arkusze.xlsx", "token.json"):
                    if name in zipf.namelist():
                        info = zipf.getinfo(name)
                        lines.append(f"  {name}  ({info.file_size / 1024:.1f} KB)")
                if "arkusze.xlsx" in zipf.namelist():
                    lines.append("  -> pełny zrzut arkuszy Google Sheets (z momentu tworzenia kopii)")
                if "token.json" not in zipf.namelist():
                    lines.append("  (bez token.json — token celowo wyłączony z kopii)")
        except Exception as e:
            lines.append(f"Błąd odczytu kopii: {e}")
        return lines

    def open_backup_manager(self):
        win = tb.Toplevel(self)
        win.title("Kopie zapasowe")
        win.geometry("560x440")
        win.grab_set()
        s = self.db.setdefault("settings", {})

        box = tb.Labelframe(win, text=" Częstotliwość automatycznej kopii ", padding=10, bootstyle="primary")
        box.pack(fill="x", padx=12, pady=8)
        freq_var = tk.StringVar(value=s.get("backup_freq", "daily"))
        tb.Label(box, text="Tryb: off / startup / minutes / hourly / daily").pack(anchor="w")
        tb.Combobox(box, textvariable=freq_var, state="readonly", values=["off", "startup", "minutes", "hourly", "daily"]).pack(fill="x")
        row_m = tb.Frame(box); row_m.pack(fill="x", pady=4)
        tb.Label(row_m, text="Co ile minut (tryb 'minutes'):").pack(side="left")
        min_var = tk.IntVar(value=int(s.get("backup_minutes", 60) or 60))
        tb.Spinbox(row_m, from_=5, to=720, increment=5, textvariable=min_var, width=7).pack(side="left", padx=6)

        box2 = tb.Labelframe(win, text=" Przechowywanie i folder ", padding=10, bootstyle="secondary")
        box2.pack(fill="x", padx=12, pady=8)
        row_k = tb.Frame(box2); row_k.pack(fill="x")
        tb.Label(row_k, text="Liczba przechowywanych kopii datowanych:").pack(side="left")
        keep_var = tk.IntVar(value=int(s.get("backup_keep", 1) or 1))
        tb.Spinbox(row_k, from_=1, to=100, textvariable=keep_var, width=6).pack(side="left", padx=6)
        tb.Label(box2, text="(1 = jeden plik 'kopia_magazyn.zip' nadpisywany przy każdym zapisie)").pack(anchor="w")
        dir_var = tk.StringVar(value=s.get("backup_dir", BACKUP_DIR))
        row_d = tb.Frame(box2); row_d.pack(fill="x", pady=4)
        tb.Entry(row_d, textvariable=dir_var).pack(side="left", fill="x", expand=True)
        def pick_dir():
            d = filedialog.askdirectory(title="Folder kopii zapasowych", parent=win)
            if d:
                dir_var.set(d)
        tb.Button(row_d, text="Wybierz...", command=pick_dir, bootstyle="info-outline").pack(side="left", padx=4)

        def save_cfg():
            s["backup_freq"] = freq_var.get()
            s["backup_minutes"] = max(5, _var_int(min_var, 60))
            s["backup_keep"] = max(1, _var_int(keep_var, 1))
            s["backup_dir"] = dir_var.get().strip() or BACKUP_DIR
            save_local_db(self.db)
            self.setup_backup_scheduler()
            self.show_toast("Kopie zapasowe", "Zapisano ustawienia kopii zapasowych.", "success")
            win.destroy()

        btns = tb.Frame(win); btns.pack(fill="x", padx=12, pady=10)
        tb.Button(btns, text=tr("btn.backup_now"), command=lambda: self.backup_now(False), bootstyle="success").pack(side="left", padx=4)
        tb.Button(btns, text="Zrób kopię jako...", command=lambda: self.backup_now(True), bootstyle="success-outline").pack(side="left", padx=4)
        tb.Button(btns, text="Przywróć z kopii...", command=self.restore_backup_dialog, bootstyle="warning-outline").pack(side="left", padx=4)
        tb.Button(btns, text="Zapisz ustawienia", command=save_cfg, bootstyle="primary").pack(side="right", padx=4)

    def get_clean_hostname(self):
        try:
            raw_host = socket.gethostname()
            clean_host = re.sub(r'[^A-Za-z0-9]', '', raw_host).upper()
            return clean_host[:8] if clean_host else "HOST"
        except Exception:
            return "HOST"

    def get_safe_int(self, val):
        try:
            return int(round(float(str(val).strip().replace(',', '.'))))
        except (ValueError, TypeError):
            return 0

    def get_safe_float(self, val):
        try:
            return float(str(val).strip().replace(',', '.'))
        except (ValueError, TypeError):
            return 0.0

    def _cloud_increment_counter(self, key: str):
        """Licznik ciągły przechowywany w arkuszu USTAWIENIA (współdzielony między
        stanowiska, chroniony gsheets_lock). Zwraca nową wartość lub None offline."""
        if not (self.is_online and self.ws_ustawienia):
            return None
        try:
            with self.gsheets_lock:
                rows = self.gw.get_all_values(self.ws_ustawienia)
                for i, r in enumerate(rows):
                    if r and str(r[0]).strip() == key:
                        cur = self.get_safe_int(r[1]) if len(r) > 1 else 0
                        nxt = cur + 1
                        self.gw.update_cell(self.ws_ustawienia, i + 1, 2, nxt)
                        return nxt
                self.gw.append_row(self.ws_ustawienia, [key, 1, f"Licznik numeracji {key}"])
            return 1
        except Exception as e:
            self.log_error(f"Licznik chmurowy {key}: {e}")
            return None

    def generate_next_id(self, prefix):
        counters = self.db.get("daily_counters", {})
        if self.db.get("settings", {}).get("numeracja_ciagla"):
            cloud_val = self._cloud_increment_counter(f"COUNTER-{prefix}")
            if cloud_val is not None:
                return f"{prefix}-{cloud_val:05d}"
            # Offline: numer z sufiksem stanowiska — gwarantuje unikalność
            # (nie koliduje z numerami chmurowymi ani z drugim stanowiskiem),
            # dzięki czemu _sheet_has_doc nie uzna dokumentu za duplikat.
            key = f"{prefix}-CONT-{self.get_clean_hostname()}"
            current_cnt = counters.get(key, 0) + 1
            counters[key] = current_cnt
            self.db["daily_counters"] = counters
            save_local_db(self.db)
            return f"{prefix}-{self.get_clean_hostname()}-C{current_cnt:05d}"
        today_str = datetime.now().strftime("%Y%m%d")
        host = self.get_clean_hostname()
        key = f"{prefix}-{host}-{today_str}"
        current_cnt = counters.get(key, 0) + 1
        counters[key] = current_cnt
        self.db["daily_counters"] = counters
        save_local_db(self.db)
        return f"{prefix}-{host}-{today_str}-{current_cnt:03d}"

    def _parse_locations(self, raw_loc: str) -> dict:
        locs = {wh: "" for wh in WAREHOUSES.keys()}
        if not raw_loc:
            return locs
        raw_loc = str(raw_loc).strip()
        if raw_loc.startswith("{"):
            try:
                parsed = json.loads(raw_loc)
                if isinstance(parsed, dict):
                    for wh in locs:
                        locs[wh] = str(parsed.get(wh, "")).strip()
                    return locs
            except json.JSONDecodeError:
                pass
        if "ILOŚĆ_STOK" in locs:
            locs["ILOŚĆ_STOK"] = raw_loc
        return locs

    def _serialize_locations(self, loc_dict: dict) -> str:
        if not isinstance(loc_dict, dict):
            return str(loc_dict or "").strip()
        cleaned = {wh: str(val).strip() for wh, val in loc_dict.items() if val and str(val).strip()}
        return json.dumps(cleaned, ensure_ascii=False) if cleaned else ""

    def _format_locations_display(self, loc_dict: dict, filter_warehouses=None) -> str:
        if not isinstance(loc_dict, dict):
            return str(loc_dict or "")
        parts = []
        target_whs = filter_warehouses if filter_warehouses else WAREHOUSES.keys()
        for wh in target_whs:
            val = str(loc_dict.get(wh, "")).strip()
            if val:
                label = WAREHOUSES.get(wh, {}).get("short", wh)
                parts.append(f"{label}: {val}")
        return " | ".join(parts)

    def _open_multi_location_dialog(self, barcode: str, on_save_callback=None):
        if barcode not in self.products_db:
            return
        cur_locs = self.products_db[barcode].get("locations", {})
        if not isinstance(cur_locs, dict):
            cur_locs = self._parse_locations(cur_locs)

        win = tb.Toplevel(self)
        win.title(f"Lokalizacje magazynowe — {barcode}")
        win.geometry("460x320")
        win.grab_set()

        tb.Label(
            win,
            text=f"Część: {self.products_db[barcode].get('name', '')}\nOkreśl miejsce składowania w każdym magazynie:",
            font=("Segoe UI", 9, "bold"),
            wraplength=430,
        ).pack(anchor="w", padx=15, pady=(12, 10))

        entries = {}
        for wh in WAREHOUSES.keys():
            row = tb.Frame(win)
            row.pack(fill="x", padx=15, pady=4)
            tb.Label(row, text=f"{wh}:", width=18, font=("Segoe UI", 9, "bold")).pack(side="left")
            ent = tb.Entry(row)
            ent.insert(0, cur_locs.get(wh, ""))
            ent.pack(side="left", fill="x", expand=True)
            entries[wh] = ent

        first_entry = next(iter(entries.values()), None)
        if first_entry:
            first_entry.focus_set()

        def save(event=None):
            new_locs = {wh: ent.get().strip() for wh, ent in entries.items()}
            self.products_db[barcode]["locations"] = new_locs
            serialized = self._serialize_locations(new_locs)
            for r in self.arkusz1_data:
                if r and str(r[0]).strip().replace(" ", "") == barcode:
                    while len(r) < 9:
                        r.append("")
                    r[8] = serialized
                    break

            win.destroy()
            self.refresh_scan_table()
            self.refresh_required_stock_table()
            self.refresh_reorder_table()
            self.show_toast("Zapisano lokalizacje", f"Zaktualizowano miejsca dla {barcode}.", "success")
            if on_save_callback:
                on_save_callback()

        win.bind("<Return>", save)

        btn_row = tb.Frame(win)
        btn_row.pack(pady=15)
        tb.Button(btn_row, text="Zapisz lokalizacje", command=save, bootstyle="success").pack(side="left", padx=6)
        tb.Button(btn_row, text="Anuluj", command=win.destroy, bootstyle="secondary").pack(side="left", padx=6)

    def _set_required_stock_value(self, barcode_val: str, new_qty: int, part_name: str = None, sync_cloud: bool = True, wh_key: str = "ILOŚĆ_STOK"):
        """Centralna metoda zapisująca i synchronizująca 'Wymagane' (STOK lub S2I3) wszędzie w aplikacji."""
        clean_code = norm_code(barcode_val)
        raw_code = str(barcode_val).strip()
        qty = max(0, int(new_qty))
        is_s2 = wh_key == "ILOŚĆ_S2I3"
        target_dict = self.stok_wymagane_s2i3_dict if is_s2 else self.stok_wymagane_dict
        col_req = 4 if is_s2 else 3

        if clean_code not in self.stock_limits:
            self.stock_limits[clean_code] = {}
        self.stock_limits[clean_code][wh_key] = qty
        target_dict[raw_code] = qty
        target_dict[clean_code] = qty

        self.db["stock_limits"] = self.stock_limits
        self.db.setdefault("limits_history_log", []).append({
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "code": clean_code,
            "new_required": qty,
            "warehouse": wh_key,
        })
        save_local_db(self.db)

        if not part_name:
            part_name = self.products_db.get(clean_code, {}).get("name", "CZĘŚĆ")

        if sync_cloud and self.is_online and self.ws_stok_wym:
            def upd_cloud():
                try:
                    with self.gsheets_lock:
                        records = self.gw.get_all_values(self.ws_stok_wym)
                        found_row = None
                        for idx, r in enumerate(records[1:], start=2):
                            if r and norm_code(r[0]) == clean_code:
                                found_row = idx
                                break
                        if found_row:
                            self.gw.retry(self.ws_stok_wym.update_cell, found_row, col_req, qty)
                        else:
                            row_vals = [raw_code, part_name, "", ""]
                            row_vals[col_req - 1] = qty
                            self.gw.queue_row(self.ws_stok_wym, row_vals)
                except Exception as e:
                    self.log_error(f"Blad zapisu STOK_WYMAGANE w chmurze: {e}")

            threading.Thread(target=upd_cloud, daemon=True).start()

        # Odśwież wszystkie widoki zależne od limitów stoku
        self.refresh_stan_magazynowy()
        self.refresh_required_stock_table()
        self.refresh_reorder_table()
        self.refresh_dashboard()
        self.populate_transfers()

    def edit_required_stock_popup(self, barcode_val: str, part_name: str = "", wh_key: str = "ILOŚĆ_STOK"):
        """Okno szybkiej edycji wymaganego minimum (STOK lub S2I3) dla wybranej części."""
        if not self._require_perm("edit_required", "edycji wymaganego stanu"):
            return
        is_s2 = wh_key == "ILOŚĆ_S2I3"
        target_dict = self.stok_wymagane_s2i3_dict if is_s2 else self.stok_wymagane_dict
        wh_label = "S2I3 (Stok 2/3)" if is_s2 else "STOKU"
        clean_code = norm_code(barcode_val)
        raw_code = str(barcode_val).strip()
        cur_req = target_dict.get(
            raw_code,
            target_dict.get(
                clean_code,
                self.stock_limits.get(clean_code, {}).get(wh_key, 0)
            )
        )
        display_name = part_name or self.products_db.get(clean_code, {}).get("name", "")

        new_val = simpledialog.askinteger(
            f"Edycja wymaganego minimum {wh_label}",
            f"Część: {display_name}\nKod: {raw_code}\n\nPodaj nową wymaganą ilość {wh_label} (0 = brak limitu):",
            initialvalue=cur_req,
            minvalue=0,
        )
        if new_val is not None:
            self._set_required_stock_value(raw_code, new_val, part_name=display_name, sync_cloud=True, wh_key=wh_key)
            self.log_operation("EDYCJA_STOK_WYMAGANE", f"[{wh_key}] {raw_code}: ustawiono wymagane na {new_val} szt.")
            self.show_toast("Zaktualizowano limit", f"Wymagane {wh_label} dla {raw_code}: {new_val} szt.", "success")

    def log_operation(self, action_type, details):
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        log_entry = [timestamp, action_type, details]

        if self.is_online and self.ws_log_data:
            def _worker():
                try:
                    with self.gsheets_lock:
                        self.gw.queue_row(self.ws_log_data, log_entry)
                except Exception:
                    self._queue_offline_log(log_entry)
                    save_local_db(self.db)
            threading.Thread(target=_worker, daemon=True).start()
        else:
            self._queue_offline_log(log_entry)
            save_local_db(self.db)

    def record_historia_operacji(self, typ_operacji, doc_id, part_code, part_name, mag_name, ilosc_str, stan_po):
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        stanowisko = self.get_operator_signature()
        row = [
            timestamp,
            typ_operacji,
            str(doc_id),
            str(part_code),
            str(part_name),
            str(mag_name),
            str(ilosc_str),
            str(stan_po),
            stanowisko
        ]
        sqlite_insert_history(row)

        if self.is_online and self.ws_historia:
            def _hist_cloud():
                try:
                    with self.gsheets_lock:
                        self.gw.queue_row(self.ws_historia, row)
                except Exception as e:
                    self.log_error(f"Blad zapisu do HISTORIA_OPERACJI, dodalem do kolejki offline: {e}")
                    self._queue_offline({
                        "type": "HISTORIA",
                        "historia_row": row
                    })
                    save_local_db(self.db)
            threading.Thread(target=_hist_cloud, daemon=True).start()
            return

        self._queue_offline({
            "type": "HISTORIA",
            "historia_row": row
        })
        save_local_db(self.db)

    def _queue_op_id(self, op: dict) -> str:
        """Zwraca stabilne ID operacji kolejki (tworzy je przy pierwszym uzyciu)."""
        if not op.get("op_id"):
            op["op_id"] = f"OP-{datetime.now().strftime('%Y%m%d%H%M%S%f')}-{random.randint(100, 999)}"
        return op["op_id"]

    def sync_offline_data(self, dry_run=False):
        """Uruchamia jedyny wątek wysyłki kolejki; dry_run pozostaje odczytem."""
        if dry_run:
            return self._dry_run_offline_queue()
        if self.closing or not self.is_online:
            return None
        self._ensure_cloud_sender()
        self._cloud_wakeup.set()
        return None

    def _ensure_cloud_sender(self):
        with self._cloud_sender_lock:
            if self._cloud_sender_thread and self._cloud_sender_thread.is_alive():
                return
            self._cloud_sender_thread = threading.Thread(
                target=self._cloud_sender_loop,
                name="magazyn-cloud-fifo",
                daemon=True,
            )
            self._cloud_sender_thread.start()

    def _cloud_sender_loop(self):
        """Jeden stały wątek FIFO; nowe operacje są obsługiwane w tej samej pętli."""
        while not getattr(self, "closing", False):
            self._cloud_wakeup.wait(3.0)
            self._cloud_wakeup.clear()
            if getattr(self, "closing", False) or not self.is_online:
                continue
            try:
                if not self._sync_lock.acquire(blocking=False):
                    continue
                try:
                    processed = self._sync_offline_data_locked()
                    if processed and not self.db.get("offline_queue"):
                        self._ui_after(0, lambda: self.show_toast(
                            "Zsynchronizowano",
                            "Wszystkie oczekujące operacje zostały zapisane w chmurze.",
                            "success",
                        ))
                finally:
                    self._sync_lock.release()
            except Exception as e:
                self.log_error(f"Wątek wysyłki kolejki: {e}")

    def _dry_run_offline_queue(self):
        report = []
        for op in self.db.get("offline_queue", []):
            doc = (op.get("issue_data") or ["-"])[0] if op.get("issue_data") else op.get("session_id", "-")
            err = op.get("error", "")
            status = "KONFLIKT/BŁĄD" if err else "OCZEKUJE"
            report.append((op, status, f"{op.get('type', '?')} | {doc} | {err}"))
        for c in self.db.get("conflicts", []):
            report.append((c.get("op", {}), "KONFLIKT", f"{c.get('type', '?')} | {c.get('doc', '-')} | oczekiwano {c.get('expected')} vs {c.get('actual')}"))
        return report

    def _sync_offline_data_locked(self):
        """Przetwarza kolejny element FIFO i zatrzymuje się przy pierwszym błędzie.
        Po każdej potwierdzonej operacji czyta kolejkę ponownie, więc operacje
        dodane w trakcie wysyłki również zostaną obsłużone we właściwej kolejności.
        """
        processed = False
        conflicts_before = len(self.db.get("conflicts", []))
        while not getattr(self, "closing", False):
            with _DB_LOCK:
                queue = self.db.get("offline_queue", [])
                cancelled = [q for q in queue if q.get("_cancelled")]
                if cancelled:
                    cancelled_ids = {id(q) for q in cancelled}
                    self.db["offline_queue"] = [q for q in queue if id(q) not in cancelled_ids]
                    save_local_db(self.db, force=True)
                    queue = self.db["offline_queue"]
                op = queue[0] if queue else None
            if op is None:
                break
            self._queue_op_id(op)
            op_id = op["op_id"]
            handler = self._cloud_callbacks.get(op_id, {})
            try:
                if op.get("_cancelled"):
                    self._dequeue_op(op_id)
                    continue
                op.setdefault("_cloud", {})["sending"] = True
                with _DB_LOCK:
                    save_local_db(self.db, force=True)
                op_type = op.get("type")
                if op_type == "UNDO":
                    self._apply_offline_undo(op)
                    ok = True
                elif self._as_enabled() and op_type in {"WYDANIE", "PRZYJECIE", "ZWROT", "PRZESUNIECIE", "KOREKTA"}:
                    ok = self._apply_cloud_via_apps_script(op)
                elif handler.get("apply_fn") is not None:
                    ok = handler["apply_fn"](op)
                elif op_type == "WYDANIE":
                    ok = self._apply_cloud_issue(op)
                elif op_type == "PRZYJECIE":
                    ok = self._apply_cloud_receipt(op)
                elif op_type == "ZWROT":
                    ok = self._apply_cloud_return(op)
                elif op_type == "PRZESUNIECIE":
                    ok = self._apply_cloud_transfer(op)
                elif op_type == "KOREKTA":
                    ok = self._apply_cloud_korekta(op)
                elif op_type == "REMANENT":
                    ok = self._apply_cloud_remanent(op)
                elif op_type == "HISTORIA":
                    if self.ws_historia and "historia_row" in op:
                        with self.gsheets_lock:
                            self.gw.append_row(self.ws_historia, op["historia_row"])
                    ok = True
                elif op_type == "PART_UPDATE":
                    ok = self._apply_cloud_part_update(op)
                elif op_type == "PART_APPEND":
                    ok = self._apply_cloud_part_append(op)
                elif op_type == "CELL_UPDATE":
                    ok = self._apply_cloud_cell_update(op)
                elif op_type == "REZERWACJA":
                    if self.ws_rezerwacje:
                        with self.gsheets_lock:
                            self.gw.append_row(self.ws_rezerwacje, op.get("row", []))
                    ok = True
                else:
                    ok = True
                if not ok:
                    previous_error = op.get("error")
                    error_text = str(previous_error or "operacja odrzucona przez chmurę")
                    op["error"] = error_text
                    op.setdefault("_cloud", {})["sending"] = False
                    permanent = not previous_error or self._is_permanent_operation_error(RuntimeError(error_text))
                    if permanent:
                        self._store_conflict(op, op.get("expected"), error_text)
                        self._dequeue_op(op_id)
                        processed = True
                        self._cloud_callbacks.pop(op_id, None)
                        if handler.get("on_conflict"):
                            self._ui_after(0, handler["on_conflict"])
                        continue
                    with _DB_LOCK:
                        save_local_db(self.db, force=True)
                    if handler.get("on_error"):
                        self._ui_after(0, lambda h=handler: h["on_error"](None))
                    break
                op.setdefault("_cloud", {})["sending"] = False
                op.setdefault("_cloud", {})["done"] = True
                self._dequeue_op(op_id)
                processed = True
                self._cloud_callbacks.pop(op_id, None)
                if handler.get("on_success"):
                    self._ui_after(0, handler["on_success"])
            except CloudConflict as e:
                op.setdefault("_cloud", {})["sending"] = False
                if not any(c.get("op", {}).get("op_id") == op_id for c in self.db.get("conflicts", [])):
                    self._store_conflict(op, op.get("expected"), str(e))
                self._dequeue_op(op_id)
                processed = True
                self._cloud_callbacks.pop(op_id, None)
                if handler.get("on_conflict"):
                    self._ui_after(0, handler["on_conflict"])
            except Exception as e:
                op["error"] = str(e)
                op.setdefault("_cloud", {})["sending"] = False
                if self._is_permanent_operation_error(e):
                    self._store_conflict(op, op.get("expected"), str(e))
                    self._dequeue_op(op_id)
                    processed = True
                    self._cloud_callbacks.pop(op_id, None)
                    if handler.get("on_conflict"):
                        self._ui_after(0, handler["on_conflict"])
                    continue
                with _DB_LOCK:
                    save_local_db(self.db, force=True)
                self.log_error(f"Kolejka offline - blad operacji {op.get('type')}: {e}")
                if handler.get("on_error"):
                    self._ui_after(0, lambda h=handler, e=e: h["on_error"](e))
                break

        logs_to_sync = list(self.db.get("offline_logs", []))
        if logs_to_sync and self.ws_log_data:
            try:
                with self.gsheets_lock:
                    self.gw.append_rows(self.ws_log_data, logs_to_sync)
                with _DB_LOCK:
                    remaining = list(self.db.get("offline_logs", []))
                    for row in logs_to_sync:
                        if remaining and remaining[0] == row:
                            remaining.pop(0)
                    self.db["offline_logs"] = remaining
                    save_local_db(self.db, force=True)
            except Exception as e:
                self.log_error(f"Blad synchronizacji logow: {e}")

        try:
            unsent = self.gw.flush_batches()
            self._handle_unsent_buffers(unsent)
        except Exception as e:
            self.log_error(f"Blad zapisu wsadowego: {e}")

        self._ui_after(0, self._update_offline_queue_label)
        if len(self.db.get("conflicts", [])) > conflicts_before:
            self._ui_after(0, lambda: self.show_toast(
                "Konflikty synchronizacji",
                "Wykryto zmiany równoczesne - Narzędzia > Kolejka offline i konflikty.",
                "warning", duration=6000,
            ))
        if processed:
            self._ui_after(0, self._post_sync_consistency_check)
        return processed

    def build_tab_fgazy(self):
        """Zakładka F-Gazy: pełna aplikacja fgaz (butle, operacje terenowe,
        księga F-Gaz) na tym samym arkuszu Google Sheets; brakujące arkusze
        i kolumny są tworzone automatycznie przy synchronizacji."""
        try:
            self.fgaz_panel = FGazPanel(self, self.tab_fgazy)
        except Exception as e:
            self.log_error(f"Nie udało się uruchomić modułu F-GAZ: {e}")
            tb.Label(self.tab_fgazy, text=f"Moduł F-GAZ niedostępny: {e}", bootstyle="danger").pack(pady=20)

    def _post_sync_consistency_check(self):
        """Automatyczny test spójności po synchronizacji: negatywy, duplikaty,
        bilans historia (przyjęcia - wydania) vs stan w Arkusz1. Wynik jako toast."""
        try:
            issues, bilans_issues = self._quick_consistency_check()
            total = len(issues) + len(bilans_issues)
            if total:
                self.show_toast(
                    "Spójność po synchronizacji",
                    f"{total} rozbieżności (negatywy/duplikaty: {len(issues)}, bilans historia vs stan: {len(bilans_issues)}). "
                    "Szczegóły: Kontrola & Dane > Sprawdź spójność danych.",
                    "warning", duration=8000)
                self.log_error(f"UWAGA (nie awaria) Spójność po sync: {total} rozbieżności — szczegóły w oknie kontroli spójności")
        except Exception as e:
            self.log_error(f"post_sync_consistency: {e}")

    def _quick_consistency_check(self):
        """Wariant danych check_data_consistency (bez okna). Zwraca (issues, bilans_issues)."""
        issues = []
        bilans_issues = []
        rows = self.arkusz1_data[1:] if self.arkusz1_data else []
        codes_count = {}
        for i, r in enumerate(rows, start=2):
            code = norm_code(r[0]) if r else ""
            clean = norm_code(code)
            if not clean:
                continue
            codes_count.setdefault(clean, []).append(i)
            for wh in WAREHOUSES.values():
                raw = str(r[wh["col_idx"]]).strip() if len(r) > wh["col_idx"] else "0"
                if raw.startswith("-") and self.get_safe_int(raw) < 0:
                    issues.append(("NEGATIVE", i, clean, f"{wh['short']} = {raw}"))
        for clean, sheet_rows in codes_count.items():
            if len(sheet_rows) > 1:
                issues.append(("DUPLICATE", 0, clean, f"wiersze: {sheet_rows}"))

        hist = {}
        for n in self._collect_history():
            try:
                code = norm_code(n[3])
                qty = self._hist_qty_int(n[6])
                typ = str(n[1]).upper()
                if not code:
                    continue
                hist[code] = hist.get(code, 0) + (qty if "PRZYJ" in typ else -qty)
            except Exception:
                continue
        for clean, delta in hist.items():
            info = self.products_db.get(clean)
            if not info:
                continue
            total = sum(self.get_safe_int(q) for q in info.get("stocks", {}).values())
            if abs(total - delta) > 2:
                bilans_issues.append((clean, delta, total))
        return issues, bilans_issues

    def _batch_flush_loop(self):
        """Okresowy flush; niewysłane bufory pozostają trwałe i wracają do arkusza."""
        if getattr(self, "closing", False):
            return
        try:
            self._handle_unsent_buffers(self.gw.flush_batches())
        except Exception as e:
            self.log_error(f"Okresowy flush buforów: {e}")
        timer = threading.Timer(5.0, self._batch_flush_loop)
        timer.daemon = True
        timer.start()

    def _reapply_pending_ops(self):
        """ETAP 2: po odświeżeniu z chmury dolicza do widoku operacje wciąż
        oczekujące w kolejce offline — inaczej odświeżenie zgubiłoby ich
        lokalne stany. NIEWPISANE nie zmienia żadnego stanu."""
        col_to_wh = {meta["sheet_col"]: wh for wh, meta in WAREHOUSES.items()}
        for op in self.db.get("offline_queue", []):
            op_type = op.get("type")
            code = norm_code(op.get("code", ""))
            if op_type == "PART_APPEND":
                row = op.get("row") or []
                if code and row and code not in self.products_db:
                    self.products_db[code] = {
                        "name": str(row[1]) if len(row) > 1 else "",
                        "stocks": {
                            wh: self.get_safe_int(row[meta["col_idx"]])
                            for wh, meta in WAREHOUSES.items()
                            if len(row) > meta["col_idx"]
                        },
                        "locations": self._parse_locations(str(row[8]) if len(row) > 8 else ""),
                        "row_index": -1,
                        "cost": self.get_safe_float(row[10]) if len(row) > 10 else 0.0,
                        "net": self.get_safe_float(row[11]) if len(row) > 11 else 0.0,
                        "gross": self.get_safe_float(row[12]) if len(row) > 12 else 0.0,
                        "alts": [], "zamiennik": norm_code(row[9]) if len(row) > 9 else "",
                    }
                    self.parts_list.append(f"{row[0]} | {self.products_db[code]['name']}")
                continue
            info = self.products_db.get(code)
            if not info:
                continue
            stocks = info.setdefault("stocks", {})
            qty = self.get_safe_int(op.get("qty", 0))
            if op_type == "WYDANIE":
                if is_unwritten_warehouse(op.get("mag_name")) or bool(op.get("niewpisane")):
                    continue
                wh = op.get("mag_name")
                stocks[wh] = self.get_safe_int(stocks.get(wh, 0)) - qty
            elif op_type in ("PRZYJECIE", "ZWROT", "KOREKTA"):
                if op_type == "ZWROT" and (is_unwritten_warehouse(op.get("mag_name")) or bool(op.get("niewpisane"))):
                    continue
                wh = op.get("mag_name")
                stocks[wh] = self.get_safe_int(stocks.get(wh, 0)) + qty
            elif op_type == "PRZESUNIECIE":
                src = col_to_wh.get(op.get("col_from"))
                dst = col_to_wh.get(op.get("col_to"))
                if src:
                    stocks[src] = self.get_safe_int(stocks.get(src, 0)) - qty
                if dst:
                    stocks[dst] = self.get_safe_int(stocks.get(dst, 0)) + qty

    def _sync_refresh_loop(self):
        """ETAP 2: automatyczne ponawianie kolejki offline i odświeżanie tła
        co 20 s. Po zsynchronizowaniu ostatniej oczekującej operacji pokazuje
        „Zsynchronizowano” (zapis w chmurze potwierdzony)."""
        if getattr(self, "closing", False):
            return
        try:
            if self.is_online:
                self.sync_offline_data()
                self.start_refresh_data(quiet=True)
                self._ui_after(0, self._update_offline_queue_label)
        except Exception as e:
            self.log_error(f"Cykl synchronizacji/odświeżania: {e}")
        timer = threading.Timer(20.0, self._sync_refresh_loop)
        timer.daemon = True
        timer.start()

    def _update_offline_queue_label(self):
        n_q = len(self.db.get("offline_queue", []))
        n_l = len(self.db.get("offline_logs", []))
        n_c = len(self.db.get("conflicts", []))
        txt = []
        if n_q:
            txt.append(f"kolejka: {n_q}")
        if n_l:
            txt.append(f"logi: {n_l}")
        if n_c:
            txt.append(f"konflikty: {n_c}")
        if hasattr(self, "lbl_offline_queue"):
            if txt:
                self.lbl_offline_queue.config(text="  |  ".join(txt))
                self.lbl_offline_queue.pack(side=tk.RIGHT, padx=8)
            else:
                self.lbl_offline_queue.pack_forget()

    def connect_google_sheets(self):
        try:
            creds = Credentials.from_authorized_user_file(TOKEN_FILE, SCOPES)
            self.client = gspread.authorize(creds)
            self.spreadsheet = self.gw.retry(self.client.open_by_key, SHEET_ID)

            self.ws_arkusz1 = self.gw.retry(self.spreadsheet.worksheet, 'Arkusz1')
            self.ensure_schema()

            try:
                demobil_ss = self.gw.retry(self.client.open_by_key, DEMOBIL_SHEET_ID)
            except Exception as e:
                demobil_ss = None
                self.log_error(f"Arkusz DEMOBIL niedostępny — podgląd wyłączony: {e}")
            for attr, title in (("ws_demobil_czesci", DEMOBIL_CZESCI_SHEET),
                                ("ws_demobil_stan", "AKTUALNY STAN"),
                                ("ws_demobil_hist", "HISTORIE UTYLIZACJI")):
                if demobil_ss is None:
                    continue
                try:
                    setattr(self, attr, self.gw.retry(demobil_ss.worksheet, title))
                except Exception as e:
                    setattr(self, attr, None)
                    self.log_error(f"Arkusz DEMOBIL/{title} niedostępny: {e}")

            self.is_online = True
            self._ui_after(0, self.post_connect_setup)
        except Exception as e:
            self.is_online = False
            self.log_error(f"Polaczenie z Google Sheets nieudane: {e}")
            self._ui_after(0, lambda e=e: self._set_connection_status("offline", str(e)))
            self._ui_after(0, lambda: self.update_status(tr("status.offline")))
            self._ui_after(0, self.post_connect_setup)

    def post_connect_setup(self):
        if self.is_online:
            self._set_connection_status("online")
            self.update_status(tr("status.online"))
            threading.Thread(target=self.sync_offline_data, daemon=True).start()
            threading.Thread(target=self.load_cofniecia_from_sheet, daemon=True).start()
            threading.Thread(target=self._cloud_load_valuations_and_settings, daemon=True).start()
            threading.Thread(target=self.load_users_from_cloud, daemon=True).start()
            if self.db.get("users_dirty"):
                threading.Thread(target=lambda: self.save_users_to_cloud(reason="synchronizacja zaległych zmian użytkowników"), daemon=True).start()

            def _sync_orders():
                if self.db.get("orders_dirty"):
                    self.push_all_orders_to_cloud()
                self.load_orders_from_cloud()

            def _sync_repairs():
                if self.db.get("repairs_dirty"):
                    self.push_all_repairs_to_cloud()
                self.load_repairs_from_cloud()

            threading.Thread(target=_sync_orders, daemon=True).start()
            threading.Thread(target=_sync_repairs, daemon=True).start()
        else:
            self._set_connection_status("offline")
            if not os.path.exists(TOKEN_FILE):
                self.show_toast("Brak token.json",
                                "Brak pliku token.json — program działa offline i nie może zapisywać do chmury. "
                                "Zaloguj się ponownie do konta Google.", "danger", duration=10000)
            corrupt_note = self.db.get("_corrupt_recovered")
            if corrupt_note:
                self.show_toast("Baza lokalna uszkodzona", corrupt_note, "danger", duration=12000)
                self.log_error(corrupt_note)
            self.show_toast("Tryb Offline", tr("offline.info"), "warning", duration=5000)
            self._load_offline_snapshot()
        self.check_proforma_notifications()
        threading.Thread(target=self.startup_reminders, daemon=True).start()
        threading.Thread(target=self._auto_notify_loop, daemon=True).start()
        self.start_refresh_data()

    def start_refresh_data(self, quiet: bool = False):
        if getattr(self, "_refresh_in_progress", False):
            if not quiet:
                self._ui_after(0, lambda: self.update_status("Odświeżanie już trwa — poczekaj na zakończenie."))
            return
        self._refresh_in_progress = True
        if not quiet:
            def _set_busy():
                self.update_status("Pobieranie danych z Google Sheets...")
                self.lbl_cloud_status.config(text="Synchronizacja z Google Sheets...", bootstyle="warning")
                if hasattr(self, "btn_refresh_wyd"):
                    self.btn_refresh_wyd.config(state=tk.DISABLED)
                if hasattr(self, "btn_refresh_prz"):
                    self.btn_refresh_prz.config(state=tk.DISABLED)
            self._ui_after(0, _set_busy)

        def _refresh_worker():
            try:
                self.refresh_data_thread(background=quiet)
            finally:
                self._refresh_in_progress = False

        threading.Thread(target=_refresh_worker, daemon=True).start()

    def _load_demobil_stock(self) -> dict:
        """TYLKO ODCZYT: liczy sztuki części w arkuszu DEMOBIL → CZĘŚCI
        (kolumna CZĘŚĆ; 1 wiersz = 1 sztuka). Zwraca {KOD: ilość}.
        Brak dostępu do arkusza lub błąd = pusty słownik (kolumna pokaże '-').
        Nic w arkuszu DEMOBIL nie jest modyfikowane — wydania robi aplikacja DEMOBIL."""
        counts = {}
        if not (self.is_online and self.ws_demobil_czesci):
            return counts
        try:
            with self.gsheets_lock:
                rows = self.gw.get_all_values(self.ws_demobil_czesci)
            for r in rows[1:]:
                if len(r) > DEMOBIL_PART_COL and str(r[DEMOBIL_PART_COL]).strip():
                    key = norm_code(r[DEMOBIL_PART_COL])
                    counts[key] = counts.get(key, 0) + 1
        except Exception as e:
            self.log_error(f"Odczyt DEMOBIL/{DEMOBIL_CZESCI_SHEET}: {e}")
            return {}
        return counts

    # =============================================================================
    # NAPRAWY REP — karty napraw, odczyt zwrotów z DEMOBIL, statusy rozliczeń
    # REP = numer zaczynający się od "REP" (inne PV/REP to zwykła sprzedaż).
    # DEMOBIL jest czytany TYLKO do odczytu; rozliczenie zapisuje się w NAPRAWY,
    # więc późniejsza utylizacja w DEMOBIL nie może cofnąć statusu ✅.
    # =============================================================================
    def save_repairs_local(self):
        with _DB_LOCK:
            self.db["repairs"] = self.repairs
            save_local_db(self.db)

    def _repair_from_row(self, row) -> dict:
        r = list(row or [])
        g = lambda i: str(r[i]).strip() if len(r) > i else ""
        try:
            positions = json.loads(g(3)) if g(3) else []
        except Exception:
            positions = []
        if not isinstance(positions, list):
            positions = []
        return {"rep": g(0).upper(), "date": g(1), "employee": g(2), "positions": positions,
                "settled": g(4).upper() in ("TAK", "TRUE", "1", "YES"), "settled_by": g(5),
                "settled_at": g(6), "note": g(7)}

    def _mark_repair_change(self, rep: str, fields, position_delta: dict = None,
                            settlement: dict = None, is_new: bool = False):
        rep = str(rep or "").strip().upper()
        if not rep:
            return
        changes = self.db.setdefault("repairs_changes", {})
        if not isinstance(changes, dict):
            changes = {}
            self.db["repairs_changes"] = changes
        item = changes.setdefault(rep, {"fields": [], "position_deltas": [], "is_new": False})
        item["fields"] = sorted(set(item.get("fields", [])) | set(fields))
        if position_delta:
            item.setdefault("position_deltas", []).append(dict(position_delta))
        if settlement:
            item.update(dict(settlement))
        item["is_new"] = bool(item.get("is_new") or is_new)
        ids = self._dirty_record_ids("repairs")
        ids.add(rep)
        self._set_dirty_record_ids("repairs", ids)
        save_local_db(self.db)

    def _clear_repair_change(self, rep: str):
        changes = self.db.get("repairs_changes", {})
        if isinstance(changes, dict):
            changes.pop(str(rep).upper(), None)
        ids = self._dirty_record_ids("repairs")
        ids.discard(str(rep).upper())
        self._set_dirty_record_ids("repairs", ids)

    def _merged_repair_card(self, remote_card: dict, local_card: dict, change: dict) -> dict:
        change = change or {}
        if not remote_card:
            return local_card
        merged = dict(remote_card)
        merged["positions"] = [dict(p) for p in remote_card.get("positions", [])]
        fields = set((change or {}).get("fields", []))
        deltas = list((change or {}).get("position_deltas", []))
        if deltas:
            for delta in deltas:
                code = norm_code(delta.get("code", ""))
                delta_qty = self.get_safe_int(delta.get("qty", 0))
                match = next((p for p in merged["positions"]
                              if norm_code(p.get("code", "")) == code), None)
                if match is None:
                    if delta_qty > 0:
                        merged["positions"].append({
                            "code": code, "name": delta.get("name", ""), "qty": delta_qty,
                            "return": bool(delta.get("return")), "cost": self.get_safe_float(delta.get("cost", 0.0)),
                        })
                    continue
                new_qty = self.get_safe_int(match.get("qty", 0)) + delta_qty
                if new_qty <= 0:
                    merged["positions"].remove(match)
                else:
                    match["qty"] = new_qty
                    if delta_qty > 0:
                        match["name"] = delta.get("name", match.get("name", ""))
                        match["return"] = bool(match.get("return")) or bool(delta.get("return"))
                        match["cost"] = self.get_safe_float(delta.get("cost", match.get("cost", 0.0)))
        elif "positions" in fields:
            merged["positions"] = [dict(p) for p in local_card.get("positions", [])]
        for field in ("date", "employee", "note"):
            if field in fields:
                merged[field] = local_card.get(field, "")
        if "settled" in fields or "settled" in change:
            merged["settled"] = bool(change.get("settled", local_card.get("settled", False)))
            merged["settled_by"] = change.get("settled_by", local_card.get("settled_by", ""))
            merged["settled_at"] = change.get("settled_at", local_card.get("settled_at", ""))
        return merged

    def load_repairs_from_cloud(self):
        if not (self.is_online and self.ws_naprawy):
            return
        try:
            rows = self.gw.get_all_values(self.ws_naprawy)
            remote_cards = [self._repair_from_row(r) for r in rows[1:] if r and str(r[0]).strip()]
            dirty_ids = self._dirty_record_ids("repairs")
            if not dirty_ids and self.db.get("repairs_dirty"):
                dirty_ids = {str(r).upper() for r in self.repairs if str(r).strip()}
            dirty_norms = {self._norm_rep(rep) for rep in dirty_ids}
            local_by_norm = {self._norm_rep(rep): (rep, card) for rep, card in self.repairs.items()}
            remote_norms = {self._norm_rep(c["rep"]) for c in remote_cards}
            repairs = {}
            for card in remote_cards:
                norm = self._norm_rep(card["rep"])
                local_entry = local_by_norm.get(norm)
                repairs[card["rep"]] = local_entry[1] if norm in dirty_norms and local_entry else card
            for norm, (key, card) in local_by_norm.items():
                if norm in dirty_norms and norm not in remote_norms:
                    repairs[key] = card
            self.repairs = repairs
            self.save_repairs_local()
            self._ui_after(0, self.refresh_zwroty_tab)
        except Exception as e:
            self.log_error(f"Odczyt NAPRAWY: {e}")

    def _repairs_row_values(self, c: dict) -> list:
        return [c.get("rep", ""), c.get("date", ""), c.get("employee", ""),
                json.dumps(c.get("positions", []), ensure_ascii=False),
                "TAK" if c.get("settled") else "NIE", c.get("settled_by", ""),
                c.get("settled_at", ""), c.get("note", "")]

    def push_repair_to_cloud(self, rep: str) -> bool:
        """Scala zmiany karty z bieżącym wierszem NAPRAWY zamiast nadpisywać cache."""
        rep = str(rep or "").strip().upper()
        if not (self.is_online and self.ws_naprawy):
            ids = self._dirty_record_ids("repairs")
            ids.add(rep)
            self._set_dirty_record_ids("repairs", ids)
            return False
        card_key = next((key for key in self.repairs if self._norm_rep(key) == self._norm_rep(rep)), rep)
        card = self.repairs.get(card_key)
        if card is None:
            return False
        rep = str(card.get("rep", rep)).strip().upper()
        try:
            with self.gsheets_lock:
                rows = self.gw.get_all_values(self.ws_naprawy)
                target = next((i for i, r in enumerate(rows, start=1)
                               if i > 1 and r and self._norm_rep(r[0]) == self._norm_rep(rep)), None)
                remote_card = self._repair_from_row(rows[target - 1]) if target else None
                changes = self.db.get("repairs_changes", {})
                change = changes.get(rep, {}) if isinstance(changes, dict) else {}
                if not change:
                    change = {"fields": ["date", "employee", "positions", "settled", "settled_by", "settled_at", "note"]}
                merged = self._merged_repair_card(remote_card, card, change) if remote_card else card
                vals = self._repairs_row_values(merged)
                if target:
                    self.gw.update_ranges(self.ws_naprawy,
                                          [{"range": f"A{target}:H{target}", "values": [vals]}],
                                          value_input_option="RAW")
                else:
                    self.gw.append_row(self.ws_naprawy, vals)
                self.repairs[card_key] = merged
                self.save_repairs_local()
                self._clear_repair_change(rep)
            return True
        except Exception as e:
            ids = self._dirty_record_ids("repairs")
            ids.add(rep)
            self._set_dirty_record_ids("repairs", ids)
            self.log_error(f"Zapis karty NAPRAWY {rep}: {e}")
            return False

    def push_all_repairs_to_cloud(self) -> bool:
        ids = self._dirty_record_ids("repairs")
        if not ids and self.db.get("repairs_dirty"):
            ids = {str(r).upper() for r in self.repairs if str(r).strip()}
        if not ids:
            self.db["repairs_dirty"] = False
            save_local_db(self.db)
            return True
        ok = True
        for rep in sorted(ids):
            ok = self.push_repair_to_cloud(rep) and ok
        if not self._dirty_record_ids("repairs"):
            self.db["repairs_dirty"] = False
            save_local_db(self.db)
        return ok

    def save_repairs_to_cloud(self, reason=""):
        """Wysyła wyłącznie karty oznaczone jako niezsynchronizowane."""
        return self.push_all_repairs_to_cloud()

    def _upsert_repair_position(self, rep: str, code: str, name: str, qty: int,
                                req_return: bool, cost: float, date: str):
        """Dopisuje/łączy pozycję wydanej części w karcie naprawy REP."""
        rep = str(rep or "").strip().upper()
        card = self._find_repair_card(rep)
        is_new = card is None
        reopened = False
        if card is None:
            card = {"rep": rep, "date": date, "employee": self.current_user or "",
                    "positions": [], "settled": False, "settled_by": "", "settled_at": "", "note": ""}
            self.repairs[rep] = card
        elif card.get("settled") and req_return:
            reopened = True
            card["settled"] = False
            card["settled_by"] = ""
            card["settled_at"] = ""
            self.log_operation("NAPRAWA_REOTWARCIE", f"{rep} — nowa pozycja po rozliczeniu")
        clean_code = norm_code(code or "")
        for p in card["positions"]:
            if norm_code(p.get("code", "")) == clean_code:
                p["qty"] = self.get_safe_int(p.get("qty", 0)) + qty
                p["return"] = bool(p.get("return")) or req_return
                p["cost"] = cost
                break
        else:
            card["positions"].append({"code": clean_code, "name": name, "qty": qty,
                                      "return": bool(req_return), "cost": cost})
        fields = ["positions"]
        settlement = None
        if reopened:
            fields += ["settled", "settled_by", "settled_at"]
            settlement = {"settled": False, "settled_by": "", "settled_at": ""}
        self._mark_repair_change(
            card["rep"], fields,
            position_delta={"code": clean_code, "name": name, "qty": qty,
                            "return": bool(req_return), "cost": cost},
            settlement=settlement, is_new=is_new,
        )
        self.save_repairs_local()
        if self.is_online and self.ws_naprawy:
            threading.Thread(target=self.push_repair_to_cloud, args=(card["rep"],), daemon=True).start()

    @staticmethod
    def _norm_rep(value) -> str:
        """Normalizuje numer REP do porównań: wielkie litery, bez spacji i
        opcjonalnego przedrostka REP (np. 'REP-700 937' i '700937' → '700937')."""
        s = re.sub(r"\s+", "", str(value or "")).upper()
        s = re.sub(r"^REP[-_/:\s]*", "", s)
        return s

    def _find_repair_card(self, rep: str):
        """Znajduje kartę naprawy po REP — najpierw dokładnie, potem po znormalizowanym numerze."""
        rep = str(rep or "").strip()
        if rep in self.repairs:
            return self.repairs[rep]
        norm = self._norm_rep(rep)
        for r, c in self.repairs.items():
            if self._norm_rep(r) == norm:
                return c
        return None

    def _undo_repair_position(self, pv_val: str, code: str, qty: int):
        """Cofnięcie wydania REP: koryguje/usuwa pozycję w karcie naprawy, żeby
        naprawa nie czekała na zwrot po cofniętym wydaniu."""
        rep = re.split(r"\s+\[PONAD STAN:", str(pv_val or ""), maxsplit=1)[0].strip()
        if not rep:
            return
        card = self._find_repair_card(rep)
        if not card:
            return
        clean_code = norm_code(code or "")
        qty = max(1, self.get_safe_int(qty) or 1)
        for p in list(card.get("positions", [])):
            if norm_code(p.get("code", "")) == clean_code:
                p["qty"] = self.get_safe_int(p.get("qty", 0)) - qty
                if p["qty"] <= 0:
                    card["positions"].remove(p)
                break
        card["positions"] = list(card.get("positions", []))
        self._mark_repair_change(card["rep"], ["positions"],
                                 position_delta={"code": clean_code, "qty": -qty})
        self.save_repairs_local()
        if self.is_online and self.ws_naprawy:
            threading.Thread(target=self.push_repair_to_cloud, args=(card["rep"],), daemon=True).start()
        self.refresh_zwroty_tab()

    def _load_demobil_returns(self) -> list:
        """TYLKO ODCZYT DEMOBIL: zwroty części po REP z AKTUALNY STAN + CZĘŚCI +
        HISTORIE UTYLIZACJI (przywrócone pozycje pomijane). Każdy wiersz = 1 sztuka.
        Zwraca [{rep, part}]."""
        entries = []

        def rows_of(ws):
            if ws is None:
                return []
            with self.gsheets_lock:
                return self.gw.get_all_values(ws)

        try:  # AKTUALNY STAN: A=NAPRAWA(REP), B=NUMER CZĘŚCI
            for r in rows_of(self.ws_demobil_stan)[1:]:
                if len(r) > 1:
                    rep, part = str(r[0]).strip().upper(), str(r[1]).strip().upper()
                    if rep and part:
                        entries.append({"rep": rep, "part": part})
        except Exception as e:
            self.log_error(f"DEMOBIL AKTUALNY STAN: {e}")
        try:  # CZĘŚCI: A=NUMER REP/SERyjny, C=CZĘŚĆ.
            # Liczymy tylko zwroty od instalatora: wymagane pole POCHODZENIE
            # (ZWROT/SERWIS/INSTALATOR/NAPRAWA). Bez niego pomijamy arkusz,
            # żeby części zamówione nie dawały fałszywego statusu 🟢.
            rows = rows_of(self.ws_demobil_czesci)
            return_origins = {"ZWROT", "SERWIS", "INSTALATOR", "NAPRAWA", "ZWROT OD SERWISANTA"}
            if rows:
                header = [str(h).strip().upper() for h in rows[0]]
                orig_i = next((i for i, h in enumerate(header) if "POCHODZENIE" in h or h == "ORIGIN"), None)
                for r in rows[1:]:
                    if len(r) <= DEMOBIL_PART_COL or orig_i is None:
                        continue
                    origin = str(r[orig_i]).strip().upper() if len(r) > orig_i else ""
                    if origin not in return_origins:
                        continue
                    rep = str(r[0]).strip().upper()
                    part = str(r[DEMOBIL_PART_COL]).strip().upper()
                    if rep and part:
                        entries.append({"rep": rep, "part": part})
        except Exception as e:
            self.log_error(f"DEMOBIL CZĘŚCI: {e}")
        try:  # HISTORIE UTYLIZACJI — sekcja szczegółów od kolumny "ID SZCZEGÓŁU"
            rows = rows_of(self.ws_demobil_hist)
            if rows:
                header = rows[0]
                base = next((i for i, h in enumerate(header)
                             if str(h).strip().upper() == "ID SZCZEGÓŁU"), 11)
                rep_i, part_i, rest_i = base + 4, base + 5, base + 13
                for r in rows[1:]:
                    if len(r) <= max(rep_i, part_i):
                        continue
                    if len(r) > rest_i and self.get_safe_int(r[rest_i]):
                        continue  # przywrócona pozycja — pomijamy
                    rep, part = str(r[rep_i]).strip().upper(), str(r[part_i]).strip().upper()
                    if rep and part:
                        entries.append({"rep": rep, "part": part})
        except Exception as e:
            self.log_error(f"DEMOBIL HISTORIE UTYLIZACJI: {e}")
        return entries

    def refresh_demobil_returns(self):
        self.demobil_returns = self._load_demobil_returns() if self.is_online else []
        self.demobil_read_at = datetime.now().strftime("%Y-%m-%d %H:%M") if self.is_online else ""

    def _rep_substitutes(self, code: str) -> set:
        info = self.products_db.get(code, {})
        subs = {norm_code(a) for a in info.get("alts", []) if str(a).strip()}
        zam = norm_code(info.get("zamiennik", "") or "")
        if zam:
            subs.add(zam)
        subs.discard(code)
        return subs

    def eval_rep_card(self, card: dict):
        """Status karty: SETTLED (✅) | READY (🟢) | CHECK (🟡) | WAITING (🔴) | NO_RETURN.
        Dopasowanie REP + numer części + ilość, z zamiennikami; każdy wiersz DEMOBIL
        może pokryć tylko jedną wymaganą sztukę (bez podwójnego liczenia)."""
        if card.get("settled"):
            return "SETTLED", {}
        required = [p for p in card.get("positions", [])
                    if p.get("return") and self.get_safe_int(p.get("qty", 0)) > 0]
        if not required:
            return "NO_RETURN", {}
        norm = self._norm_rep(card["rep"])
        entries = [e for e in self.demobil_returns if self._norm_rep(e["rep"]) == norm]
        pool = list(entries)
        details, all_ok = [], True
        for p in required:
            code = norm_code(p.get("code", ""))
            acceptable = {code} | self._rep_substitutes(code)
            need = self.get_safe_int(p.get("qty", 0))
            matched, remaining = 0, []
            for e in pool:
                if e["part"] in acceptable and matched < need:
                    matched += 1
                else:
                    remaining.append(e)
            pool = remaining
            details.append({"code": code, "need": need, "got": matched})
            if matched < need:
                all_ok = False
        if all_ok:
            return "READY", {"positions": details}
        if entries:
            return "CHECK", {"positions": details}
        return "WAITING", {"positions": details}

    def refresh_data_thread(self, background: bool = False):
        if not self.is_online:
            self._ui_after(0, lambda: self.update_status("Tryb offline - odświeżanie z pamięci lokalnej"))
            self._ui_after(0, self.update_gui_after_refresh)
            return

        try:
            previous_signature = getattr(self, "_last_refresh_signature", None)
            now = time.time()
            aux_due = not background or now - getattr(self, "_aux_read_at", 0) >= 300
            demobil_due = not background or now - getattr(self, "_demobil_read_at", 0) >= 300
            main_sheets = [self.ws_arkusz1, self.ws_stok_wym]
            if aux_due:
                main_sheets.extend([
                    self.ws_historia, self.ws_log_data, self.ws_wydania, self.ws_przyjecia,
                ])
            rows_by_title = self.gw.get_all_values_batch(self.spreadsheet, main_sheets)
            self.arkusz1_data = rows_by_title.get(self.ws_arkusz1.title, [])
            stok_wym_data = rows_by_title.get(self.ws_stok_wym.title, [])
            if aux_due:
                self._aux_rows = {
                    title: rows_by_title.get(title, [])
                    for title in (
                        getattr(self.ws_historia, "title", None),
                        getattr(self.ws_log_data, "title", None),
                        getattr(self.ws_wydania, "title", None),
                        getattr(self.ws_przyjecia, "title", None),
                    )
                    if title
                }
                self._aux_read_at = now
                if self.ws_historia:
                    self._historia_rows_cache = rows_by_title.get(self.ws_historia.title, [])[1:]
                    self._historia_rows_time = now
            if demobil_due:
                self.demobil_stock = self._load_demobil_stock()
                self.refresh_demobil_returns()
                self._demobil_read_at = now

            self.parts_list = []
            new_products_db = {}

            # Rozpoznanie opcjonalnych kolumn cenowych w Arkusz1 (dla Wyceniarki)
            header_upper = [str(h).strip().upper() for h in self.arkusz1_data[0]] if self.arkusz1_data else []
            col_kupno = header_upper.index("CENA_KUPNA") if "CENA_KUPNA" in header_upper else -1
            col_sprzedaz = header_upper.index("CENA_SPRZEDAZY") if "CENA_SPRZEDAZY" in header_upper else -1
            col_vat = header_upper.index("CENA_VAT") if "CENA_VAT" in header_upper else -1

            if self.arkusz1_data:
                start_idx = 1 if self.arkusz1_data[0][0].upper() in ['KOD', 'KOD CZĘŚCI', 'KOD KRESKOWY'] else 0
                for idx, r in enumerate(self.arkusz1_data[start_idx:], start=start_idx + 1):
                    if len(r) >= 1 and (r[0].strip() or (len(r) > 1 and r[1].strip())):
                        raw_code = str(r[0]).strip()
                        clean_code = norm_code(raw_code)
                        name = str(r[1]).strip() if len(r) > 1 else "Brak nazwy"
                        if raw_code or name:
                            self.parts_list.append(f"{raw_code} | {name}")

                        raw_loc = str(r[8]).strip() if len(r) > 8 else ""
                        locations = self._parse_locations(raw_loc)

                        alt_list = []
                        if len(r) > 13 and str(r[13]).strip():
                            alt_list = [norm_code(a)
                                        for a in str(r[13]).split(",") if a.strip()]
                        zam_val = norm_code(r[9]) if len(r) > 9 else ""
                        if zam_val and zam_val != clean_code and zam_val not in alt_list:
                            alt_list.append(zam_val)
                        if not zam_val and alt_list:
                            zam_val = alt_list[0]

                        stocks = {}
                        for wh_name, wh_info in WAREHOUSES.items():
                            c_idx = wh_info["col_idx"]
                            raw_v = r[c_idx] if len(r) > c_idx else "0"
                            stocks[wh_name] = self.get_safe_int(raw_v)

                        cost_val = self.get_safe_float(r[col_kupno]) if (col_kupno >= 0 and len(r) > col_kupno) else self.db.get("part_costs", {}).get(clean_code, 0.0)
                        net_val = self.get_safe_float(r[col_sprzedaz]) if (col_sprzedaz >= 0 and len(r) > col_sprzedaz) else 0.0
                        gross_val = self.get_safe_float(r[col_vat]) if (col_vat >= 0 and len(r) > col_vat) else 0.0

                        if clean_code:
                            new_products_db[clean_code] = {
                                "name": name,
                                "stocks": stocks,
                                "locations": locations,
                                "row_index": idx,
                                "cost": cost_val,
                                "net": net_val,
                                "gross": gross_val,
                                "alts": alt_list,
                                "zamiennik": zam_val,
                            }
            # Połączenie STOK_WYMAGANE z lokalnymi limitami (PRZED upsertami,
            # aby cache SQLite dostawał świeże minima, nie z poprzedniego odświeżenia)
            self.stok_wymagane_dict = {}
            self.stok_wymagane_s2i3_dict = {}
            if stok_wym_data:
                for r in stok_wym_data[1:]:
                    if len(r) >= 3 and r[0].strip():
                        c_code = r[0].strip()
                        clean_c = norm_code(c_code)
                        req_val = self.get_safe_int(r[2])
                        self.stok_wymagane_dict[c_code] = req_val
                        self.stok_wymagane_dict[clean_c] = req_val
                        req_s2 = self.get_safe_int(r[3]) if len(r) > 3 else 0
                        self.stok_wymagane_s2i3_dict[c_code] = req_s2
                        self.stok_wymagane_s2i3_dict[clean_c] = req_s2
                        if clean_c not in self.stock_limits:
                            self.stock_limits[clean_c] = {}
                        self.stock_limits[clean_c]["ILOŚĆ_STOK"] = req_val
                        self.stock_limits[clean_c]["ILOŚĆ_S2I3"] = req_s2

            for b_code, lim_obj in self.stock_limits.items():
                val = lim_obj.get("ILOŚĆ_STOK", 0)
                if val > 0 and b_code not in self.stok_wymagane_dict:
                    self.stok_wymagane_dict[b_code] = val
                val_s2 = lim_obj.get("ILOŚĆ_S2I3", 0)
                if val_s2 > 0 and b_code not in self.stok_wymagane_s2i3_dict:
                    self.stok_wymagane_s2i3_dict[b_code] = val_s2

            for c_code, p_info in new_products_db.items():
                sqlite_upsert_part(c_code, p_info, req_stok=self.stok_wymagane_dict.get(c_code, 0))
            old_db = self.products_db or {}
            try:
                for _c, _new in new_products_db.items():
                    _new_cost = self.get_safe_float(_new.get("cost", 0))
                    _old_cost = self.get_safe_float(old_db.get(_c, {}).get("cost", 0))
                    if _old_cost > 0 and _new_cost > 0 and abs(_new_cost - _old_cost) > 0.005:
                        sqlite_insert_price_history(
                            _c, _new_cost,
                            f"zmiana {_old_cost:.2f} -> {_new_cost:.2f}",
                        )
            except Exception as _pe:
                self.log_error(f"Historia cen (zapis zmiany): {_pe}")
            self.products_db = new_products_db
            self._reapply_pending_ops()  # ETAP 2: dolicz oczekujące operacje do widoku
            self._rebuild_alt_map()
            try:
                self.consistency_warnings = self._compute_consistency_warnings()
            except Exception as _ce:
                self.log_error(f"Kontrola spójności (auto): {_ce}")

            self.db["stock_limits"] = self.stock_limits
            save_local_db(self.db)

            if aux_due:
                self.activity_feed_items = self._fetch_recent_activity_feed_gspread(self._aux_rows)
            signature = (
                self.arkusz1_data,
                stok_wym_data,
                self.db.get("offline_queue", []),
                self._aux_read_at if aux_due else getattr(self, "_aux_read_at", 0),
                self._demobil_read_at if demobil_due else getattr(self, "_demobil_read_at", 0),
            )
            changed = signature != previous_signature
            self._last_refresh_signature = signature
            self._ui_after(0, self._update_offline_queue_label)
            self._ui_after(0, lambda: self._finish_refresh_ui(changed))
        except Exception as e:
            self.log_error(f"Blad pobierania danych z Google Sheets: {e}")
            self._ui_after(0, lambda: self._set_connection_status("error"))
            self._ui_after(0, lambda e=e: self.update_status(f"Błąd pobierania danych: {e}"))

    def _fetch_recent_activity_feed_gspread(self, rows_by_title=None) -> list:
        items = []
        try:
            for ws_obj, tab, op_label in [
                (self.ws_historia, "HISTORIA", "OPERACJA"),
                (self.ws_log_data, "log_data", "KOREKTA"),
                (self.ws_wydania, "WYDANIA", "WYDANIE"),
                (self.ws_przyjecia, "PRZYJĘCIA", "PRZYJĘCIE"),
            ]:
                if not ws_obj:
                    continue
                if rows_by_title is None:
                    with self.gsheets_lock:
                        rows = self.gw.get_all_values(ws_obj)[1:]
                else:
                    rows = rows_by_title.get(ws_obj.title, [])[1:]
                for r in rows[-20:]:
                    if not r:
                        continue
                    dt = str(r[0]) if len(r) > 0 else ""
                    if tab == "HISTORIA":
                        op = str(r[1]) if len(r) > 1 else op_label
                        code = str(r[3]) if len(r) > 3 else ""
                        details = f"{r[4] if len(r) > 4 else ''} ({r[5] if len(r) > 5 else ''}: {r[6] if len(r) > 6 else ''})"
                    elif tab == "log_data":
                        op = str(r[1]) if len(r) > 1 else op_label
                        code = str(r[2]) if len(r) > 2 else ""
                        details = " | ".join(str(x) for x in r[3:6] if x)
                    elif tab == "WYDANIA":
                        dt = str(r[1]) if len(r) > 1 else dt
                        op = "WYDANIE"
                        code = str(r[2]) if len(r) > 2 else ""
                        details = f"{r[3] if len(r) > 3 else ''} (Dok: {r[4] if len(r) > 4 else ''})"
                    else:
                        dt = str(r[1]) if len(r) > 1 else dt
                        op = "PRZYJĘCIE"
                        code = str(r[2]) if len(r) > 2 else ""
                        details = f"{r[3] if len(r) > 3 else ''} -> {r[4] if len(r) > 4 else ''}"
                    items.append({"time": dt, "type": op, "code": code, "details": details})
            items.sort(key=lambda x: x["time"], reverse=True)
        except Exception:
            pass
        return items[:30]

    def _finish_refresh_ui(self, rebuilt: bool):
        if rebuilt:
            self.update_gui_after_refresh()
            return
        if hasattr(self, "btn_refresh_wyd"):
            self.btn_refresh_wyd.config(state=tk.NORMAL)
        if hasattr(self, "btn_refresh_prz"):
            self.btn_refresh_prz.config(state=tk.NORMAL)
        if self.is_online:
            self.lbl_cloud_status.config(
                text=f"Google Sheets: Połączono ({len(self.products_db)} poz.)", bootstyle="success"
            )
            self.update_status("Dane zaktualizowane i gotowe")

    def update_gui_after_refresh(self):
        selections = []
        for value in list(self.__dict__.values()):
            if not (hasattr(value, "selection") and hasattr(value, "get_children")):
                continue
            try:
                selected = value.selection()
            except Exception:
                continue
            if selected:
                selections.append((value, selected))

        self.search_combo_wyd['values'] = self.parts_list
        self.search_combo_prz['values'] = self.parts_list
        if hasattr(self, "pricer_barcode_combo"):
            self.pricer_barcode_combo['values'] = self.parts_list
        if hasattr(self, "mv_barcode_combo"):
            self.mv_barcode_combo['values'] = self.parts_list

        self.populate_transfers()
        self.refresh_stan_magazynowy()
        self.refresh_dashboard()
        self.refresh_required_stock_table()
        self.refresh_reorder_table()
        self.refresh_sessions_table()
        self.refresh_valuations_history_tree()

        if hasattr(self, "btn_refresh_wyd"):
            self.btn_refresh_wyd.config(state=tk.NORMAL)
        if hasattr(self, "btn_refresh_prz"):
            self.btn_refresh_prz.config(state=tk.NORMAL)

        if self.is_online:
            self.lbl_cloud_status.config(
                text=f"Google Sheets: Połączono ({len(self.products_db)} poz.)", bootstyle="success"
            )
            self.update_status("Dane zaktualizowane i gotowe")

        for tree, selected in selections:
            try:
                existing = set(tree.get_children())
                restored = [iid for iid in selected if iid in existing]
                if restored:
                    tree.selection_set(restored)
            except Exception:
                pass

    # =========================================================================
    # ZAKŁADKA 1: DASHBOARD & ACTIVITY FEED & REMANENT QUICK START & RAPORT EMAIL
    # =========================================================================
    # =============================================================================
    # ZAKŁADKA: MAGAZYNIER — jedno pole skanowania + akcje + sprawy na dziś
    # =============================================================================
    def _build_magazynier_tab(self):
        top = tb.Frame(self.tab_magazynier)
        top.pack(fill=tk.X, pady=(4, 8))
        tb.Label(top, text="ZESKANUJ KOD CZĘŚCI", font=("Segoe UI", 12, "bold"), bootstyle="info").pack(anchor="w")
        self.mag_scan_var = tk.StringVar()
        scan_ent = tb.Entry(top, textvariable=self.mag_scan_var, font=("Segoe UI", 18), width=42)
        scan_ent.pack(fill=tk.X, pady=4, ipady=8)
        scan_ent.bind("<Return>", self._mag_on_scan)
        scan_ent.focus_set()
        self.mag_scan_ent = scan_ent
        self.mag_info_lbl = tb.Label(top, text="Zeskanuj lub wpisz kod części i naciśnij Enter.",
                                     font=("Segoe UI", 10), bootstyle="secondary")
        self.mag_info_lbl.pack(anchor="w", pady=(2, 6))

        ctrl = tb.Frame(top)
        ctrl.pack(fill=tk.X, pady=4)
        tb.Label(ctrl, text="Ilość:").pack(side=tk.LEFT, padx=(0, 4))
        self.mag_qty_var = tk.IntVar(value=1)
        tb.Spinbox(ctrl, from_=1, to=9999, textvariable=self.mag_qty_var, width=7).pack(side=tk.LEFT, padx=(0, 14))
        tb.Label(ctrl, text="Magazyn:").pack(side=tk.LEFT, padx=(0, 4))
        self.mag_wh_var = tk.StringVar(value="ILOŚĆ_STOK")
        tb.Combobox(ctrl, textvariable=self.mag_wh_var, values=list(WAREHOUSES.keys()) + ["niewpisana"], state="readonly", width=16).pack(side=tk.LEFT, padx=(0, 14))
        tb.Label(ctrl, text="Przesuń do:").pack(side=tk.LEFT, padx=(0, 4))
        self.mag_to_var = tk.StringVar(value="ILOŚĆ_MAGAZYN")
        tb.Combobox(ctrl, textvariable=self.mag_to_var, values=list(WAREHOUSES.keys()), state="readonly", width=16).pack(side=tk.LEFT)

        pv_row = tb.Frame(top)
        pv_row.pack(fill=tk.X, pady=4)
        tb.Label(pv_row, text="PV/REP:").pack(side=tk.LEFT, padx=(0, 4))
        self.mag_pv_var = tk.StringVar()
        mag_pv_ent = tb.Entry(pv_row, textvariable=self.mag_pv_var, width=22)
        mag_pv_ent.pack(side=tk.LEFT, padx=(0, 10))
        self.mag_is_rep_var = tk.BooleanVar(value=False)
        tb.Checkbutton(pv_row, text="Naprawa REP", variable=self.mag_is_rep_var,
                       bootstyle="info-round-toggle").pack(side=tk.LEFT, padx=4)
        self.mag_return_var = tk.BooleanVar(value=False)
        tb.Checkbutton(pv_row, text="Wymaga zwrotu", variable=self.mag_return_var,
                       bootstyle="info-round-toggle").pack(side=tk.LEFT, padx=4)
        mag_pv_ent.bind("<KeyRelease>", self._mag_on_pv_changed)

        label_row = tb.Frame(top)
        label_row.pack(fill=tk.X, pady=4)
        self.mag_print_label_var = tk.BooleanVar(value=False)
        tb.Checkbutton(label_row, text="Drukuj etykietę po przyjęciu", variable=self.mag_print_label_var,
                       bootstyle="info-round-toggle").pack(side=tk.LEFT, padx=4)
        self.mag_label_qty_var = tk.IntVar(value=1)
        tb.Label(label_row, text="Liczba etykiet:").pack(side=tk.LEFT, padx=(8, 4))
        tb.Spinbox(label_row, from_=1, to=999, textvariable=self.mag_label_qty_var, width=6).pack(side=tk.LEFT)

        actions = tb.Frame(top)
        actions.pack(fill=tk.X, pady=8)
        tb.Button(actions, text="WYDAJ", command=self.mag_action_issue, bootstyle="danger", padding=(18, 10)).pack(side=tk.LEFT, padx=4)
        tb.Button(actions, text="PRZYJMIJ", command=self.mag_action_receive, bootstyle="success", padding=(18, 10)).pack(side=tk.LEFT, padx=4)
        tb.Button(actions, text="ZWROT", command=self.mag_action_return, bootstyle="info", padding=(18, 10)).pack(side=tk.LEFT, padx=4)
        tb.Button(actions, text="PRZESUŃ", command=self.mag_action_transfer, bootstyle="warning", padding=(18, 10)).pack(side=tk.LEFT, padx=4)

        bottom = tb.Frame(self.tab_magazynier)
        bottom.pack(fill=tk.BOTH, expand=True, pady=(6, 0))
        tasks_f = tb.Labelframe(bottom, text=" Sprawy na dziś ", padding=8)
        tasks_f.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 6))
        tb.Button(tasks_f, text="Odśwież sprawy", command=self.refresh_mag_tasks, bootstyle="secondary-outline").pack(anchor="e", pady=(0, 4))
        cols = ("Sprawa", "Liczba", "Szczegóły")
        self.mag_tasks_tree = tb.Treeview(tasks_f, columns=cols, show="headings", height=12)
        for c, w in zip(cols, [190, 70, 520]):
            self.mag_tasks_tree.heading(c, text=c)
            self.mag_tasks_tree.column(c, width=w, anchor="w" if c != "Liczba" else "center")
        self.mag_tasks_tree.pack(fill=tk.BOTH, expand=True)
        self.mag_tasks_tree.bind("<Double-1>", lambda e: self._mag_tasks_open())
        self.refresh_mag_tasks()

    def _mag_on_pv_changed(self, event=None):
        is_rep = self.mag_pv_var.get().strip().upper().startswith("REP")
        self.mag_is_rep_var.set(is_rep)
        self.mag_return_var.set(is_rep)

    def _mag_on_scan(self, event=None):
        raw = self.mag_scan_var.get().strip()
        if not raw:
            return
        try:
            _found, clean, _alt = self.resolve_barcode(raw)
        except Exception:
            clean = norm_code(raw)
        self.mag_scan_var.set(clean)
        code, info = self._mag_part()
        if not info:
            self.mag_info_lbl.config(text=f"{clean}: nie znaleziono w kartotece — sprawdź kod.", bootstyle="danger")
            return
        self.mag_wh_var.set(default_receipt_warehouse(info))
        st = info.get("stocks", {})
        summ = " | ".join(f"{WAREHOUSES[w]['short']}: {self.get_safe_int(st.get(w, 0))}" for w in WAREHOUSES)
        self.mag_info_lbl.config(text=f"{code} — {info.get('name', '')}   [{summ}]", bootstyle="success")

    def _mag_part(self):
        code = norm_code(self.mag_scan_var.get())
        if not code:
            messagebox.showinfo("Magazynier", "Najpierw zeskanuj kod części.", parent=self)
            return None, None
        _raw, code, info = self.resolve_barcode(code)
        if not info:
            messagebox.showwarning("Magazynier", f"Część {code} nie istnieje w kartotece.", parent=self)
            return None, None
        return code, info

    def _validate_issue_stock(self, part_info, mag_name, qty: int, show_warning: bool = True) -> bool:
        error = ""
        try:
            qty = int(qty)
        except (TypeError, ValueError):
            error = "Ilość musi być liczbą całkowitą."
        else:
            if qty < 1:
                error = "Ilość musi być większa od zera."
        if not error and not is_unwritten_warehouse(mag_name):
            if not part_info or mag_name not in WAREHOUSES:
                error = "Wybierz część i prawidłowy magazyn źródłowy."
            else:
                cur = self.get_safe_int(part_info.get("stocks", {}).get(mag_name, 0))
                if cur <= 0:
                    error = f"Na magazynie {mag_name} nie ma towaru (stan: {cur})."
                elif qty > cur:
                    error = f"Za mały stan na {mag_name}: {cur} szt., próba wydania {qty}."
        if error and show_warning:
            messagebox.showwarning("Wydaj", error, parent=self)
        return not error

    def _mag_after_action(self, code: str):
        self.mag_scan_var.set("")
        self.mag_pv_var.set("")
        self.mag_is_rep_var.set(False)
        self.mag_return_var.set(False)
        self.mag_info_lbl.config(text="Zeskanuj lub wpisz kod części i naciśnij Enter.", bootstyle="secondary")
        self.refresh_mag_tasks()
        try:
            self.mag_scan_ent.focus_set()
        except Exception:
            pass

    def _print_receipt_labels(self, code: str, info: dict, wh: str, count: int = 1):
        try:
            count = max(1, int(count or 1))
            if Image is None:
                raise RuntimeError("Brak Pillow — nie można wygenerować etykiety.")
            templates = self.get_label_templates()
            template = dict(templates[0]) if templates else _default_label_templates()[0]
            mag_txt = "MAGAZYN" if wh == "ILOŚĆ_MAGAZYN" else WAREHOUSES.get(wh, {}).get("short", str(wh))
            loc_txt = self._format_locations_display(info.get("locations", {}))
            image = self._render_label_image(
                code, info.get("name", ""), mag_txt, loc_txt,
                template=template, zamiennik=info.get("zamiennik", ""),
            )
            if image is None:
                raise RuntimeError("Nie udało się wyrenderować etykiety.")
            self.print_label_images_direct([image for _ in range(count)])
            self.show_toast("Drukowanie etykiet", f"Wysłano {count} szt. dla {code}.", "success")
        except Exception as exc:
            self.log_error(f"Druk etykiety po przyjęciu {code}: {exc}")
            messagebox.showerror("Drukowanie etykiet", str(exc), parent=self)

    def _mag_execute(self, op: dict, done_msg: str):
        fn_map = {"WYDANIE": self._apply_cloud_issue, "PRZYJECIE": self._apply_cloud_receipt,
                  "PRZESUNIECIE": self._apply_cloud_transfer, "ZWROT": self._apply_cloud_return}
        # ETAP 1 pkt 5: najpierw trwała kolejka, potem wysyłka w tle;
        # „Zapisane w chmurze” dopiero po potwierdzeniu.
        self._run_cloud_op(
            op, fn_map[op["type"]],
            on_success=lambda: self.show_toast("Zapisane w chmurze", done_msg, "success"),
            on_conflict=lambda: self.notify_conflict(
                "Konflikt stanu — operacja NIE zapisana w chmurze", done_msg),
            on_error=lambda e: self.show_toast(
                "Oczekuje na synchronizację", done_msg + (" — " + str(e) if e else " — tryb offline"),
                "warning", duration=4000),
        )
        self.refresh_stan_magazynowy()
        self.refresh_dashboard()
        self.refresh_reorder_table()

    def mag_action_issue(self):
        if not self._require_perm("issue", "wydania części (Magazynier)", tab_key="wydania"):
            return
        code, info = self._mag_part()
        if not info:
            return
        qty = _var_int(self.mag_qty_var, 1)
        mag = self.mag_wh_var.get()
        unwritten = is_unwritten_warehouse(mag)
        if not unwritten and not self._confirm_reservation_availability(code, info.get("name", ""), mag, qty):
            return
        if not self._validate_issue_stock(info, mag, qty):
            return
        cur = 0 if unwritten else self.get_safe_int(info["stocks"].get(mag, 0))
        if not unwritten and not self._confirm_large_qty("Wydanie", code, qty, cur):
            return
        stocks_before = dict(info["stocks"])
        pv_val = self.mag_pv_var.get().strip()
        is_rep = pv_val.upper().startswith("REP") or self.mag_is_rep_var.get()
        req_return = bool(self.mag_return_var.get()) if is_rep else False
        if not unwritten:
            info["stocks"][mag] = cur - qty
        doc_id = self.generate_next_id("WYD")
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
        op = {"type": "WYDANIE", "row_idx": info.get("row_index", -1), "col_idx": WAREHOUSES.get(mag, {}).get("sheet_col", -1),
              "mag_name": mag, "qty": qty, "code": code, "niewpisane": unwritten,
              "issue_data": [doc_id, now_str, code, info.get("name", ""), pv_val, "", qty, mag],
              "stanowisko": self.get_operator_signature(), "expected": None if unwritten else cur}
        self._queue_op_id(op)
        self.push_undo({"type": "WYDANIE", "op": dict(op), "local": stocks_before, "code": code, "pv": pv_val})
        if is_rep:
            cost = self.get_safe_float(info.get("cost", 0.0))
            self._upsert_repair_position(pv_val.upper(), code, info.get("name", ""), qty, req_return, cost, now_str)
        self._mag_execute(op, f"{doc_id}: {code} x{qty} z {mag}")
        self._mag_after_action(code)

    def mag_action_receive(self):
        if not self._require_perm("receive", "przyjęcia części (Magazynier)", tab_key="przyjecia"):
            return
        code, info = self._mag_part()
        if not info:
            return
        qty = _var_int(self.mag_qty_var, 1)
        mag = self.mag_wh_var.get()
        if mag not in WAREHOUSES:
            return messagebox.showwarning("Przyjmij", "Wybierz prawidłowy magazyn docelowy.", parent=self)
        if qty <= 0:
            return
        cur = self.get_safe_int(info["stocks"].get(mag, 0))
        stocks_before = dict(info["stocks"])
        info["stocks"][mag] = cur + qty
        doc_id = self.generate_next_id("PRZ")
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
        op = {"type": "PRZYJECIE", "row_idx": info.get("row_index", -1), "col_idx": WAREHOUSES[mag]["sheet_col"],
              "mag_name": mag, "qty": qty, "code": code,
              "issue_data": [doc_id, now_str, code, info.get("name", ""), mag, qty],
              "stanowisko": self.get_operator_signature(), "expected": cur}
        self._queue_op_id(op)
        self.push_undo({"type": "PRZYJECIE", "op": dict(op), "local": stocks_before, "code": code})
        self._mag_execute(op, f"{doc_id}: {code} +{qty} na {mag}")
        if self.mag_print_label_var.get():
            self._print_receipt_labels(code, info, mag, _var_int(self.mag_label_qty_var, 1))
        self._mag_after_action(code)

    def mag_action_transfer(self):
        if not self._require_perm("issue", "przesunięcia między magazynami (Magazynier)", tab_key="wydania"):
            return
        if not self._require_perm("receive", "przyjęcie przesunięcia (Magazynier)", tab_key="przyjecia"):
            return
        code, info = self._mag_part()
        if not info:
            return
        qty = _var_int(self.mag_qty_var, 1)
        src, dst = self.mag_wh_var.get(), self.mag_to_var.get()
        if src not in WAREHOUSES or dst not in WAREHOUSES:
            return messagebox.showwarning("Przesuń", "Wybierz prawidłowe magazyny źródłowy i docelowy.", parent=self)
        if src == dst:
            return messagebox.showwarning("Przesuń", "Magazyn źródłowy i docelowy muszą się różnić.", parent=self)
        if not self._confirm_reservation_availability(code, info.get("name", ""), src, qty):
            return
        cur_src = self.get_safe_int(info["stocks"].get(src, 0))
        cur_dst = self.get_safe_int(info["stocks"].get(dst, 0))
        if qty <= 0 or cur_src < qty:
            return messagebox.showwarning("Przesuń", f"Za mały stan na {src}: {cur_src} szt., przesunięcie {qty}.", parent=self)
        stocks_before = dict(info["stocks"])
        info["stocks"][src] = cur_src - qty
        info["stocks"][dst] = cur_dst + qty
        doc_id = self.generate_next_id("PRS")
        op = {"type": "PRZESUNIECIE", "row_idx": info.get("row_index", -1),
              "col_from": WAREHOUSES[src]["sheet_col"], "col_to": WAREHOUSES[dst]["sheet_col"],
              "qty": qty, "code": code, "name": info.get("name", ""), "doc_id": doc_id,
              "from_wh": src, "to_wh": dst, "expected": cur_src + cur_dst,
              "stanowisko": self.get_operator_signature()}
        self._queue_op_id(op)
        self.push_undo({"type": "PRZESUNIECIE", "op": op, "code": code, "local": stocks_before})
        self._mag_execute(op, f"{doc_id}: {code} x{qty} {src} → {dst}")
        self._mag_after_action(code)

    def mag_action_return(self):
        if not self._require_perm("receive", "zwroty części (Magazynier)", tab_key="wydania"):
            return
        code, info = self._mag_part()
        if not info:
            return
        self.open_return_dialog(prefill={"code": code, "qty": _var_int(self.mag_qty_var, 1), "mag": self.mag_wh_var.get()})

    def refresh_mag_tasks(self):
        if not hasattr(self, "mag_tasks_tree"):
            return
        braki = []
        for code, info in self.products_db.items():
            req = self.stok_wymagane_dict.get(code, self.stock_limits.get(code, {}).get("ILOŚĆ_STOK", 0))
            if req <= 0:
                continue
            comb = sum(self.get_safe_int(q) for q in info.get("stocks", {}).values())
            if comb < req and self.open_ordered_qty(code) <= 0:
                braki.append(code)
        closed = {"ZWOLNIONA", "ZAMKNIĘTA", "REALIZOWANA"}
        rez = [r for r in (self.reservations_cache or [])
               if str(r.get("status", "")).strip().upper() not in closed] if self.reservations_cache else []
        prof = [p for p in self.db.get("proformas", {}).values() if str(p.get("status", "")).upper() == "OCZEKUJE_NA_FV"]
        q_err = [o for o in self.db.get("offline_queue", []) if o.get("error")]
        conf = self.db.get("conflicts", [])
        rows = [
            ("Braki do zamówienia", len(braki), ", ".join(braki[:10]) or "—", "stock"),
            ("Rezerwacje aktywne (PV/REP)", len(rez), ", ".join(str(r.get("pv", "")) for r in rez[:6]) or "—", "res"),
            ("Proformy oczekujące na FV", len(prof), ", ".join(str(p.get("id", "")) for p in prof[:6]) or "—", "prof"),
            ("Błędy synchronizacji / konflikty", len(q_err) + len(conf),
             (str(q_err[0].get("error", "")) if q_err else (f"konflikty: {len(conf)}" if conf else "—")), "sync"),
        ]
        for it in self.mag_tasks_tree.get_children():
            self.mag_tasks_tree.delete(it)
        for title, n, details, key in rows:
            self.mag_tasks_tree.insert("", tk.END, values=(title, n, details), tags=(key,))

    def _mag_tasks_open(self):
        sel = self.mag_tasks_tree.selection()
        if not sel:
            return
        tag = self.mag_tasks_tree.item(sel[0], "tags")
        key = tag[0] if tag else ""
        if key == "stock":
            self.notebook.select(self.tab_stock)
        elif key == "res":
            self.open_reservations_window()
        elif key == "prof":
            self.notebook.select(self.tab_proformy)
        elif key == "sync":
            self.open_conflicts_window()

    # =============================================================================
    # ZAKŁADKA: ZWROTY / ROZLICZENIA (karty napraw REP)
    # 🔴 Czekamy | 🟡 Do sprawdzenia | 🟢 Można rozliczyć | ✅ Rozliczone
    # =============================================================================
    _REP_STATUS = {"WAITING": "🔴 Czekamy", "CHECK": "🟡 Do sprawdzenia",
                   "READY": "🟢 Można rozliczyć", "SETTLED": "✅ Rozliczone"}

    def _build_zwroty_tab(self):
        top = tb.Frame(self.tab_zwroty)
        top.pack(fill=tk.X, pady=(4, 6))
        tb.Button(top, text="Odśwież odczyt DEMOBIL", command=self._zwroty_refresh,
                  bootstyle="primary").pack(side=tk.LEFT)
        tb.Button(top, text="Karta zlecenia PV/REP...", command=self.open_rep_card_dialog,
                  bootstyle="info-outline").pack(side=tk.LEFT, padx=6)
        tb.Button(top, text="Rozlicz zaznaczoną naprawę", command=self._settle_selected_rep,
                  bootstyle="success").pack(side=tk.LEFT, padx=6)
        self.zw_rot_info = tb.Label(top, text="", bootstyle="secondary")
        self.zw_rot_info.pack(side=tk.LEFT, padx=12)

        cols = ("Status", "REP", "Data wydania", "Dni", "Pozycje wymagane", "Zwrócone / wymagane", "Koszt naprawy", "Rozliczono")
        self.tree_zwroty = tb.Treeview(self.tab_zwroty, columns=cols, show="headings")
        self._zwroty_map = {}
        for c, w in zip(cols, [190, 150, 120, 50, 300, 140, 110, 220]):
            self.tree_zwroty.heading(c, text=c)
            self.tree_zwroty.column(c, width=w, anchor="w" if c in ("Pozycje wymagane", "Rozliczono") else "center")
        self.tree_zwroty.pack(fill=tk.BOTH, expand=True, padx=4, pady=4)
        self.tree_zwroty.bind("<Double-1>", lambda e: self.open_rep_card_dialog(prefill_rep=self._zwroty_map.get(self.tree_zwroty.selection()[0]) if self.tree_zwroty.selection() else None))
        self.refresh_zwroty_tab()

    def _zwroty_refresh(self):
        if self.is_online:
            threading.Thread(target=self._zwroty_refresh_worker, daemon=True).start()
        else:
            self.refresh_zwroty_tab()

    def _zwroty_refresh_worker(self):
        try:
            self.refresh_demobil_returns()
        except Exception as e:
            self.log_error(f"Odśwież zwroty/DEMOBIL: {e}")
        self._ui_after(0, self.refresh_zwroty_tab)

    def refresh_zwroty_tab(self):
        if not hasattr(self, "tree_zwroty"):
            return
        offline = not self.is_online
        self.zw_rot_info.config(
            text=(f"Ostatni odczyt DEMOBIL: {self.demobil_read_at or 'brak'}"
                  + ("  |  OFFLINE — podgląd, rozliczanie zablokowane" if offline else "")),
            bootstyle="warning" if offline else "secondary")
        for it in self.tree_zwroty.get_children():
            self.tree_zwroty.delete(it)
        self._zwroty_map = {}
        today = datetime.now().date()
        for rep, card in sorted(self.repairs.items()):
            status, info = self.eval_rep_card(card)
            if status == "NO_RETURN":
                continue  # same pozycje bez zwrotu — nie wiszą jako zaległe
            try:
                days = (today - datetime.strptime(card.get("date", "")[:10], "%Y-%m-%d").date()).days
            except Exception:
                days = "-"
            req = [p for p in card.get("positions", []) if p.get("return")]
            pos_txt = ", ".join(f"{p.get('code','')} x{p.get('qty',0)}" for p in req) or "—"
            det = info.get("positions", [])
            got = sum(d.get("got", 0) for d in det)
            need = sum(d.get("need", 0) for d in det)
            cost = sum(self.get_safe_float(p.get("cost", 0.0)) * self.get_safe_int(p.get("qty", 0))
                       for p in card.get("positions", []))
            settled_txt = f"{card.get('settled_by','')} {card.get('settled_at','')}".strip() if card.get("settled") else "—"
            iid = self.tree_zwroty.insert("", tk.END, values=(
                self._REP_STATUS.get(status, status), rep, card.get("date", ""), days, pos_txt,
                f"{got} / {need}", f"{cost:.2f} zł", settled_txt))
            self._zwroty_map[iid] = rep

    def _settle_selected_rep(self):
        sel = self.tree_zwroty.selection()
        if not sel:
            return messagebox.showinfo("Rozliczenie", "Zaznacz naprawę na liście.", parent=self)
        rep = self._zwroty_map.get(sel[0])
        card = self.repairs.get(rep)
        if not card:
            return
        status, _info = self.eval_rep_card(card)
        if status == "SETTLED":
            return messagebox.showinfo("Rozliczenie", f"{rep} jest już rozliczona.", parent=self)
        if status != "READY":
            return messagebox.showwarning("Rozliczenie",
                                          f"{rep}: status {self._REP_STATUS.get(status, status)}. "
                                          "Rozliczyć można dopiero gdy wszystkie wymagane zwroty się zgadzają (🟢).",
                                          parent=self)
        if not self.is_online or not self.demobil_read_at:
            return messagebox.showwarning("Tryb offline",
                                          "Rozliczanie wymaga aktualnego odczytu DEMOBIL (połączenie online). "
                                          "Offline pokazujemy tylko ostatni odczyt z datą.", parent=self)
        if not messagebox.askyesno("Rozlicz naprawę", f"Rozliczyć naprawę {rep}?\nZostanie zapisane: kto i kiedy.", parent=self):
            return
        who = self.current_user or self.get_operator_signature()
        settled_at = datetime.now().strftime("%Y-%m-%d %H:%M")
        card["settled"] = True
        card["settled_by"] = who
        card["settled_at"] = settled_at
        self._mark_repair_change(card["rep"], ["settled", "settled_by", "settled_at"],
                                 settlement={"settled": True, "settled_by": who, "settled_at": settled_at})
        self.save_repairs_local()
        if not self.push_repair_to_cloud(rep):
            self.show_toast("Zapis lokalny", f"{rep}: rozliczenie zostanie zsynchronizowane po połączeniu.", "warning")
        self.log_operation("ROZLICZENIE_NAPRAWY", f"{rep} | {who}")
        self.refresh_zwroty_tab()
        self.show_toast("Naprawa rozliczona", f"{rep} — {who}", "success")

    # -------------------------------------------------------------------------
    # Karta zlecenia PV/REP: wydane części, rezerwacje, zwroty, koszt naprawy
    # -------------------------------------------------------------------------
    def open_rep_card_dialog(self, prefill_rep: str = None):
        win = tb.Toplevel(self)
        win.title("Karta zlecenia PV/REP")
        win.geometry("720x560")
        top = tb.Frame(win)
        top.pack(fill=tk.X, padx=10, pady=10)
        tb.Label(top, text="Numer REP:").pack(side=tk.LEFT)
        rep_var = tk.StringVar(value=prefill_rep or "")
        ent = tb.Entry(top, textvariable=rep_var, width=24, font=("Segoe UI", 11))
        ent.pack(side=tk.LEFT, padx=6)
        txt = tk.Text(win, wrap=tk.WORD, font=("Segoe UI", 10))
        txt.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))

        def _show(*_a):
            rep = rep_var.get().strip().upper()
            txt.delete("1.0", tk.END)
            if not rep:
                return
            card = self._find_repair_card(rep)
            if not card:
                if not rep.startswith("REP"):
                    txt.insert(tk.END, "To nie jest numer REP (musi zaczynać się od „REP” lub być zaznaczone jako naprawa).\n")
                else:
                    txt.insert(tk.END, f"Brak karty naprawy dla {rep} w arkuszu NAPRAWY.\n")
                return
            status, info = self.eval_rep_card(card)
            txt.insert(tk.END, f"NAPRAWA {rep}\nStatus: {self._REP_STATUS.get(status, status)}\n"
                               f"Data wydania: {card.get('date','')}  |  Pracownik: {card.get('employee','')}\n\n")
            txt.insert(tk.END, "WYDANE CZĘŚCI:\n")
            total = 0.0
            for p in card.get("positions", []):
                qty = self.get_safe_int(p.get("qty", 0))
                cost = self.get_safe_float(p.get("cost", 0.0))
                total += qty * cost
                txt.insert(tk.END, f"  • {p.get('code','')} — {p.get('name','')}  x{qty}  "
                                   f"({cost:.2f} zł/szt.)  zwrot: {'TAK' if p.get('return') else 'NIE'}\n")
            txt.insert(tk.END, f"\nŁĄCZNY KOSZT NAPRAWY: {total:.2f} zł\n\n")
            det = info.get("positions", [])
            if det:
                txt.insert(tk.END, "ZWROTY (dopasowanie z DEMOBIL):\n")
                for d in det:
                    txt.insert(tk.END, f"  • {d['code']}: zwrócono {d['got']} z {d['need']} szt.\n")
                txt.insert(tk.END, "\n")
            rez = [r for r in (self.reservations_cache or []) if str(r[2]).strip().upper() == rep] if self.reservations_cache else []
            txt.insert(tk.END, f"REZERWACJE: {len(rez)}\n")
            for r in rez:
                txt.insert(tk.END, f"  • {r[0]} x{r[3]} | {r[4]} | {r[6]}\n")
            if card.get("settled"):
                txt.insert(tk.END, f"\nROZLICZONO: {card.get('settled_by','')} — {card.get('settled_at','')}\n")

        tb.Button(top, text="Pokaż", command=_show, bootstyle="primary").pack(side=tk.LEFT, padx=4)
        ent.bind("<Return>", _show)
        if prefill_rep:
            _show()

    # -------------------------------------------------------------------------
    # Karta części — jedno okno: stany, lokalizacje, zamienniki, rezerwacje,
    # ruchy i historia cen. Otwierana dwuklikiem z list.
    # -------------------------------------------------------------------------
    def open_part_card(self, code: str):
        code = norm_code(code or "")
        info = self.products_db.get(code)
        if not info:
            return messagebox.showinfo("Karta części", f"Nie znaleziono części {code}.", parent=self)
        win = tb.Toplevel(self)
        win.title(f"Karta części — {code}")
        win.geometry("640x620")
        txt = tk.Text(win, wrap=tk.WORD, font=("Segoe UI", 10))
        txt.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        st = info.get("stocks", {})
        txt.insert(tk.END, f"{code} — {info.get('name','')}\n\nSTANY:\n")
        for w in WAREHOUSES:
            txt.insert(tk.END, f"  {WAREHOUSES[w]['short']}: {self.get_safe_int(st.get(w, 0))}\n")
        txt.insert(tk.END, f"\nLOKALIZACJE: {self._format_locations_display(info.get('locations', {})) or '—'}\n")
        alts = info.get("alts", [])
        txt.insert(tk.END, f"ZAMIENNIKI: {', '.join(alts) if alts else '—'}\n")
        rez = [r for r in (self.reservations_cache or []) if str(r[0]).strip().upper() == code] if self.reservations_cache else []
        txt.insert(tk.END, f"\nREZERWACJE: {len(rez)}\n")
        for r in rez:
            txt.insert(tk.END, f"  • PV {r[2]} | x{r[3]} | {r[4]} | {r[6]}\n")
        moves = []
        if self.is_online and getattr(self, "ws_historia", None):
            try:
                with self.gsheets_lock:
                    rows = self.gw.get_all_values(self.ws_historia)
                moves = [r for r in rows[1:] if len(r) > 3 and str(r[3]).strip().upper() == code][-15:]
            except Exception as e:
                self.log_error(f"Karta części — ruchy: {e}")
        txt.insert(tk.END, "\nRUCHY (ostatnie):\n")
        for r in moves:
            txt.insert(tk.END, f"  • {r[0]} | {r[1]} | doc {r[2]} | {r[5]} | {r[6]}\n")
        if not moves:
            txt.insert(tk.END, "  (brak — wymagane połączenie online)\n")
        txt.insert(tk.END, "\nHISTORIA CEN:\n")
        for date, price, source in sqlite_load_price_history(code)[-10:]:
            txt.insert(tk.END, f"  • {date} | {float(price):.2f} zł | {source}\n")

    def build_tab_dashboard(self):
        # 1. Karty KPI
        kpi_frame = tb.Frame(self.tab_dashboard)
        kpi_frame.pack(fill=tk.X, pady=(0, 8))

        self.kpi_total_parts = self._create_kpi_card(kpi_frame, "Pozycje w bazie", "0", "info")
        self.kpi_deficits = self._create_kpi_card(kpi_frame, "Braki poniżej minimum", "0", "danger")
        self.kpi_critical = self._create_kpi_card(kpi_frame, "Braki krytyczne (Stan 0)", "0", "warning")
        self.kpi_finished_sessions = self._create_kpi_card(kpi_frame, "Zakończone remanenty", "0", "success")
        self.kpi_capital = self._create_kpi_card(kpi_frame, tr("kpi.capital"), "0 PLN", "secondary")
        self.lbl_capital_detail = tb.Label(self.tab_dashboard, text="", bootstyle="secondary")
        self.lbl_capital_detail.pack(anchor="w", padx=10)

        for _kpi in (self.kpi_deficits, self.kpi_critical):
            try:
                _kpi.bind("<Button-1>", lambda e: self.show_deficit_details())
            except Exception:
                pass

        # 2. Pasek ostrzeżenia, zamówienia i raportu e-mail
        alert_bar = tb.Frame(self.tab_dashboard, padding=(5, 4))
        alert_bar.pack(fill=tk.X, pady=(0, 6))

        self.lbl_braki = tb.Label(
            alert_bar, text="Trwa analiza braków...", font=("Segoe UI", 11, "bold"), bootstyle="danger"
        )
        self.lbl_braki.pack(side=tk.LEFT, padx=5)

        self.lbl_consistency = tb.Label(
            alert_bar, text="Kontrola spójności...", font=("Segoe UI", 9), bootstyle="secondary"
        )
        self.lbl_consistency.pack(side=tk.LEFT, padx=12)
        self.lbl_consistency.bind("<Button-1>", lambda e: self.show_consistency_details())
        try:
            self.lbl_braki.bind("<Button-1>", lambda e: self.show_deficit_details())
        except Exception:
            pass

        tb.Button(
            alert_bar,
            text="Generuj zamówienie (PDF / CSV)",
            command=self.generate_shopping_list_dialog,
            bootstyle="warning",
            width=26
        ).pack(side=tk.RIGHT, padx=4)

        tb.Button(
            alert_bar,
            text="Wyślij raport tyg. e-mail",
            command=self.send_weekly_report_email,
            bootstyle="info-outline",
            width=22
        ).pack(side=tk.RIGHT, padx=4)

        # 3. Główny podział: Lewy (Start Remanentu) | Środkowy (Wykres Top 5) | Prawy (Activity Feed)
        split_pane = tb.Frame(self.tab_dashboard)
        split_pane.pack(fill=tk.BOTH, expand=True)

        left_panel = tb.Labelframe(
            split_pane, text=" Szybki start sesji remanentowej ", padding=10, bootstyle="primary"
        )
        left_panel.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 5))

        tb.Label(left_panel, text="Wybierz magazyny objęte spisem:", font=("Segoe UI", 9, "bold")).pack(
            anchor="w", pady=(0, 4)
        )
        self.wh_vars = {}
        wh_box = tb.Frame(left_panel)
        wh_box.pack(fill=tk.X, pady=(0, 8))
        for wh_name in WAREHOUSES.keys():
            var = tk.BooleanVar(value=True)
            self.wh_vars[wh_name] = var
            tb.Checkbutton(
                wh_box, text=wh_name, variable=var, bootstyle="round-toggle"
            ).pack(anchor="w", pady=2, padx=8)

        tb.Separator(left_panel).pack(fill=tk.X, pady=6)

        tb.Label(left_panel, text="Tryb remanentu:", font=("Segoe UI", 9, "bold")).pack(anchor="w", pady=(0, 4))
        self.var_inv_mode = tk.StringVar(value="full")
        tb.Radiobutton(
            left_panel,
            text="Pełny remanent (wszystkie pozycje)",
            variable=self.var_inv_mode,
            value="full",
            command=self._toggle_cycle_filter_entry,
        ).pack(anchor="w", padx=8, pady=2)

        tb.Radiobutton(
            left_panel,
            text="Remanent wyrywkowy (filtr regału/kodu)",
            variable=self.var_inv_mode,
            value="cycle",
            command=self._toggle_cycle_filter_entry,
        ).pack(anchor="w", padx=8, pady=2)

        filter_row = tb.Frame(left_panel)
        filter_row.pack(fill=tk.X, padx=16, pady=4)
        tb.Label(filter_row, text="Filtr:").pack(side=tk.LEFT, padx=(0, 5))
        self.ent_cycle_filter = tb.Entry(filter_row, state="disabled")
        self.ent_cycle_filter.pack(side=tk.LEFT, fill=tk.X, expand=True)

        tb.Button(
            left_panel,
            text="Rozpocznij Nowy Remanent",
            command=self.start_new_inventory,
            bootstyle="success",
            padding=(10, 7),
        ).pack(fill=tk.X, pady=(10, 5))

        tb.Button(
            left_panel,
            text="Wznów niedokończoną sesję roboczą",
            command=self.prompt_resume_session,
            bootstyle="info-outline",
        ).pack(fill=tk.X, pady=3)

        mid_panel = tb.Labelframe(
            split_pane, text=" Statystyki wydań (Top 5) ", padding=8, bootstyle="secondary"
        )
        mid_panel.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=5)
        self.chart_frame = tb.Frame(mid_panel)
        self.chart_frame.pack(fill=tk.BOTH, expand=True)

        right_panel = tb.Labelframe(
            split_pane, text=" Activity Feed (Ostatnie zdarzenia) ", padding=8, bootstyle="info"
        )
        right_panel.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=(5, 0))

        feed_cols = ("time", "type", "code", "details")
        self.tree_feed = tb.Treeview(right_panel, columns=feed_cols, show="headings", height=16)
        self.tree_feed.heading("time", text="Data / Czas")
        self.tree_feed.heading("type", text="Operacja")
        self.tree_feed.heading("code", text="Kod")
        self.tree_feed.heading("details", text="Szczegóły")

        self.tree_feed.column("time", width=115, anchor="center")
        self.tree_feed.column("type", width=95, anchor="center")
        self.tree_feed.column("code", width=95, anchor="center")
        self.tree_feed.column("details", width=180, anchor="w")

        sb_feed = tb.Scrollbar(right_panel, orient="vertical", command=self.tree_feed.yview)
        self.tree_feed.configure(yscrollcommand=sb_feed.set)
        self.tree_feed.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_feed.pack(side=tk.RIGHT, fill=tk.Y)

    def _create_kpi_card(self, parent, title: str, value: str, bootstyle: str) -> tb.Label:
        card = tb.Labelframe(parent, text=f" {title} ", padding=8, bootstyle=bootstyle)
        card.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=4)
        lbl_val = tb.Label(card, text=value, font=("Segoe UI", 16, "bold"), bootstyle=bootstyle)
        lbl_val.pack(anchor="center")
        return lbl_val

    def _toggle_cycle_filter_entry(self):
        if self.var_inv_mode.get() == "cycle":
            self.ent_cycle_filter.config(state="normal")
            self.ent_cycle_filter.focus_set()
        else:
            self.ent_cycle_filter.config(state="disabled")

    def export_valuations(self):
        if not HAS_OPENPYXL:
            return messagebox.showwarning("Brak biblioteki", "Zainstaluj pakiet 'openpyxl' (pip install openpyxl).")

        valuations = self.db.get("valuations", [])
        if not valuations:
            return messagebox.showinfo("Brak danych", "Archiwum wycen jest obecnie puste.")

        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile=f"Archiwum_wycen_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
        )
        if not path:
            return

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Archiwum Wycen"
        headers = ["ID Wyceny", "Data", "Opis / Pozycje", "Suma Netto (PLN)", "Suma Brutto (PLN)", "Pracownik"]
        ws.append(headers)
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color="0055A4", end_color="0055A4", fill_type="solid")
            cell.alignment = Alignment(horizontal="center")

        for v in valuations:
            ws.append([
                v.get("id", ""),
                v.get("date", ""),
                v.get("desc", ""),
                float(v.get("net", 0.0)),
                float(v.get("gross", 0.0)),
                v.get("employee", ""),
            ])

        for col_cells in ws.columns:
            max_len = max(len(str(c.value or "")) for c in col_cells)
            ws.column_dimensions[col_cells[0].column_letter].width = max_len + 4

        wb.save(path)
        messagebox.showinfo("Eksport zakończony", f"Wyeksportowano {len(valuations)} wycen do:\n{path}")

    def refresh_dashboard(self):
        total_parts = len(self.products_db)
        deficits = 0
        deficits_s2 = 0
        critical = 0

        for barcode, info in self.products_db.items():
            req_qty = self.stok_wymagane_dict.get(barcode, self.stock_limits.get(barcode, {}).get("ILOŚĆ_STOK", 0))
            if req_qty > 0:
                cur_stock = info.get("stocks", {}).get("ILOŚĆ_STOK", 0)
                if cur_stock < req_qty:
                    deficits += 1
                    if cur_stock == 0:
                        critical += 1
            req_s2 = self.stok_wymagane_s2i3_dict.get(barcode, self.stock_limits.get(barcode, {}).get("ILOŚĆ_S2I3", 0))
            if req_s2 > 0:
                cur_s2 = info.get("stocks", {}).get("ILOŚĆ_S2I3", 0)
                if cur_s2 < req_s2:
                    deficits_s2 += 1

        finished_cnt = len(self.get_finished_sessions())

        self.kpi_total_parts.config(text=str(total_parts))
        self.kpi_deficits.config(text=str(deficits))
        self.kpi_critical.config(text=str(critical))
        self.kpi_finished_sessions.config(text=str(finished_cnt))

        capital_by_wh = {w: 0.0 for w in WAREHOUSES.keys()}
        for info in self.products_db.values():
            cost_v = self.get_safe_float(info.get("cost", 0))
            if cost_v <= 0:
                continue
            for w, q in info.get("stocks", {}).items():
                if w in capital_by_wh:
                    capital_by_wh[w] += self.get_safe_int(q) * cost_v
        total_capital = sum(capital_by_wh.values())
        self.kpi_capital.config(text=f"{total_capital:,.0f} PLN")
        if hasattr(self, "lbl_capital_detail"):
            detail = " | ".join(f"{WAREHOUSES[w]['short']}: {v:,.0f} PLN" for w, v in capital_by_wh.items())
            self.lbl_capital_detail.config(text=detail)

        if deficits > 0 or deficits_s2 > 0:
            warn_txt = f"⚠ UWAGA: Posiadasz {deficits} pozycji poniżej minimum magazynowego (STOK)"
            if deficits_s2 > 0:
                warn_txt += f" oraz {deficits_s2} poniżej minimum (S2I3 — Stok 2/3)"
            warn_txt += "! (kliknij, aby zobaczyć listę)"
            self.lbl_braki.config(text=warn_txt, bootstyle="danger")
        else:
            self.lbl_braki.config(text="✔ Wszystkie stany magazynowe (STOK, S2I3) w normie.", bootstyle="success")

        if hasattr(self, "lbl_consistency"):
            cw = getattr(self, "consistency_warnings", None) or {}
            negs = cw.get("negatives", [])
            dups = cw.get("duplicates", [])
            if negs or dups:
                self.lbl_consistency.config(
                    text=(f"⚠ Kontrola spójności: {len(negs)} stanów ujemnych, "
                          f"{len(dups)} zduplikowanych kodów zamiennych "
                          f"(spr. {cw.get('time', '')}) — kliknij, aby zobaczyć"),
                    bootstyle="warning",
                )
            else:
                self.lbl_consistency.config(
                    text="✔ Kontrola spójności: brak problemów.", bootstyle="success"
                )

        for item in self.tree_feed.get_children():
            self.tree_feed.delete(item)
        for entry in self.activity_feed_items[:30]:
            self.tree_feed.insert(
                "",
                tk.END,
                values=(
                    entry.get("time", ""),
                    entry.get("type", ""),
                    entry.get("code", ""),
                    entry.get("details", ""),
                ),
            )

        if self.is_online and self.ws_wydania:
            threading.Thread(target=self.draw_top_chart, daemon=True).start()

    def draw_top_chart(self):
        try:
            with self.gsheets_lock:
                records = self.gw.get_all_values(self.ws_wydania)[1:]
            if not records:
                return
            part_names = [r[3] for r in records if len(r) > 3 and r[3].strip()]
            top_5 = Counter(part_names).most_common(5)
            if not top_5:
                return

            names = [item[0][:14] + '...' if len(item[0]) > 14 else item[0] for item in top_5]
            counts = [item[1] for item in top_5]
            self._ui_after(0, lambda: self.render_matplotlib(names, counts))
        except Exception:
            pass

    def render_matplotlib(self, names, counts):
        for widget in self.chart_frame.winfo_children():
            widget.destroy()

        fig, ax = plt.subplots(figsize=(4.5, 3.6), dpi=95)
        is_dark = self.current_theme == "darkly"
        bg_color = '#222222' if is_dark else '#f8f9fa'
        fg_color = 'white' if is_dark else '#212529'

        fig.patch.set_facecolor(bg_color)
        ax.set_facecolor(bg_color)
        ax.tick_params(colors=fg_color)
        ax.xaxis.label.set_color(fg_color)
        ax.yaxis.label.set_color(fg_color)
        ax.title.set_color(fg_color)

        ax.bar(names, counts, color='#375a7f')
        ax.set_title('Top 5 najczęściej wydawanych części', fontsize=10)
        ax.set_ylabel('Ilość wydań', fontsize=9)
        plt.xticks(rotation=20, ha='right', fontsize=8)
        plt.tight_layout()

        canvas = FigureCanvasTkAgg(fig, master=self.chart_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)

    def send_weekly_report_email(self):
        """Funkcja z wyceniarka.py przeniesiona do wspólnej architektury Google Sheets / local_db."""
        def _worker():
            try:
                one_week_ago = (datetime.now() - timedelta(days=7)).strftime("%Y-%m-%d")
                rows = []
                if self.is_online and self.ws_historia:
                    with self.gsheets_lock:
                        all_rows = self.gw.get_all_values(self.ws_historia)[1:]
                    for r in all_rows:
                        if len(r) >= 8 and str(r[0])[:10] >= one_week_ago:
                            rows.append(r[:9])

                settings = self.db.get("settings", {})
                sender_email = settings.get("smtp_sender", "twoj_magazyn@ghpeko-serwis.pl")
                recipient_email = settings.get("smtp_recipient", "jakub.morawiec@ghpeko-serwis.pl")

                msg = MIMEMultipart()
                msg['From'] = sender_email
                msg['To'] = recipient_email
                msg['Subject'] = f"Automatyczny Raport Magazynowy - {datetime.now().strftime('%d.%m.%Y')}"

                html_table = "".join([
                    f"<tr><td>{r[0]}</td><td>{r[1]}</td><td>{r[2]}</td><td>{r[3]}</td><td>{r[5]}</td><td>{r[6]}</td><td>{r[8] if len(r) > 8 else '-'}</td></tr>"
                    for r in rows
                ])

                body = f"""
                <html>
                <body style="font-family: Arial, sans-serif;">
                    <h2 style="color: #0055A4;">Tygodniowe zestawienie ruchów magazynowych</h2>
                    <table border="1" cellpadding="5" cellspacing="0" style="border-collapse: collapse; min-width: 650px;">
                        <tr style="background-color: #f2f2f2;">
                            <th>Data</th><th>Typ</th><th>ID Dok.</th><th>Kod części</th><th>Magazyn</th><th>Ilość</th><th>Stanowisko</th>
                        </tr>
                        {html_table if html_table else "<tr><td colspan='7' style='text-align:center;'>Brak operacji w wybranym okresie.</td></tr>"}
                    </table>
                    <br>
                    <p style="font-size: 11px; color: grey;">Wiadomość automatyczna wygenerowana przez Zintegrowany System Magazynowy GHP Eko-Serwis.</p>
                </body>
                </html>
                """
                msg.attach(MIMEText(body, 'html'))

                smtp_host = str(APP_CONFIG["SMTP"].get("host") or SMTP_HOST)
                smtp_port = int(APP_CONFIG["SMTP"].get("port") or SMTP_PORT)
                smtp_user = str(APP_CONFIG["SMTP"].get("user") or SMTP_USER or sender_email)
                smtp_pass = str(APP_CONFIG["SMTP"].get("password") or SMTP_PASSWORD or "")
                if not smtp_pass:
                    raise RuntimeError(tr("email.no_password"))
                if smtp_port == 465:
                    server = smtplib.SMTP_SSL(smtp_host, smtp_port)
                else:
                    server = smtplib.SMTP(smtp_host, smtp_port)
                    server.starttls()
                with server:
                    server.login(smtp_user, smtp_pass)
                    server.sendmail(sender_email, [recipient_email], msg.as_string())

                self._ui_after(0, lambda: messagebox.showinfo("Raport E-mail", f"Raport ({len(rows)} operacji) został wysłany do {recipient_email}!"))
            except Exception as e:
                self._ui_after(0, lambda e=e: messagebox.showerror("Błąd E-mail", f"Nie udało się połączyć z serwerem SMTP:\n{e}"))

        threading.Thread(target=_worker, daemon=True).start()

    def generate_shopping_list_dialog(self):
        if not self.arkusz1_data:
            return messagebox.showwarning("Brak danych", "Brak załadowanych danych magazynowych.")

        shopping_items = []
        start_idx = 1 if self.arkusz1_data[0][0].upper() in ['KOD', 'KOD CZĘŚCI', 'KOD KRESKOWY'] else 0

        for row in self.arkusz1_data[start_idx:]:
            if not row or len(row) < 2:
                continue
            kod = str(row[0]).strip()
            clean_kod = norm_code(kod)
            nazwa = str(row[1]).strip()
            info_p = self.products_db.get(clean_kod, {})
            st = info_p.get("stocks", {})
            stok = self.get_safe_int(st.get("ILOŚĆ_STOK", 0))
            mag_glowny = self.get_safe_int(st.get("ILOŚĆ_MAGAZYN", 0))
            inne = sum(self.get_safe_int(q) for w, q in st.items()
                       if w not in ("ILOŚĆ_STOK", "ILOŚĆ_MAGAZYN"))
            wymagane = self.stok_wymagane_dict.get(kod, self.stok_wymagane_dict.get(clean_kod, 0))

            if wymagane > 0 and (stok + mag_glowny + inne) < wymagane:
                do_zamowienia = wymagane - (stok + mag_glowny + inne)
                shopping_items.append({
                    "lp": len(shopping_items) + 1,
                    "kod": kod,
                    "nazwa": nazwa,
                    "stok": stok,
                    "mag_glowny": mag_glowny,
                    "inne": inne,
                    "wymagane": wymagane,
                    "do_zamowienia": do_zamowienia,
                    "kody": ", ".join(info_p.get("alts", [])),
                })

        if not shopping_items:
            return messagebox.showinfo("Brak braków", "Wszystkie pozycje (Stok + Magazyn Główny) pokrywają wymagane stany!")

        win = tb.Toplevel(self)
        win.title("Lista zakupowa - Podgląd i Eksport")
        win.geometry("880x550")

        tb.Label(win, text=f"Pozycje do zamówienia ({len(shopping_items)} szt.):", font=("Arial", 13, "bold")).pack(pady=10)

        cols = ("Lp.", "Kod części", "Nazwa części", "Stok", "Mag. Główny", "Inne magazyny", "Wymagane", "Do zamówienia", "Zamienniki")
        tree = tb.Treeview(win, columns=cols, show="headings", height=16)
        widths = [40, 125, 270, 55, 80, 85, 80, 95, 135]
        for c, w in zip(cols, widths):
            tree.heading(c, text=c)
            tree.column(c, width=w, anchor="w" if c == "Nazwa części" else "center")

        for item in shopping_items:
            tree.insert(
                "",
                tk.END,
                values=(
                    item["lp"],
                    item["kod"],
                    item["nazwa"],
                    item["stok"],
                    item["mag_glowny"],
                    item["inne"],
                    item["wymagane"],
                    item["do_zamowienia"],
                    item["kody"],
                ),
            )

        sb = tb.Scrollbar(win, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(12, 0), pady=5)
        sb.pack(side=tk.LEFT, fill=tk.Y, pady=5)

        btn_frame = tb.Frame(win, padding=10)
        btn_frame.pack(side=tk.RIGHT, fill=tk.Y)

        def export_csv():
            path = filedialog.asksaveasfilename(
                defaultextension=".csv",
                filetypes=[("CSV", "*.csv")],
                initialfile=f"Lista_zakupowa_{datetime.now().strftime('%Y%m%d')}.csv",
            )
            if not path:
                return
            with open(path, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.writer(f, delimiter=";")
                writer.writerow(cols)
                for it in shopping_items:
                    writer.writerow([it["lp"], it["kod"], it["nazwa"], it["stok"], it["mag_glowny"],
                                     it["inne"], it["wymagane"], it["do_zamowienia"], it["kody"]])
            messagebox.showinfo("Eksport CSV", f"Zapisano plik:\n{path}")

        def export_xlsx():
            if not HAS_OPENPYXL:
                return messagebox.showwarning("Brak biblioteki", "Zainstaluj pakiet 'openpyxl' (pip install openpyxl).")
            path = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel", "*.xlsx")],
                initialfile=f"Lista_zakupowa_{datetime.now().strftime('%Y%m%d')}.xlsx",
            )
            if not path:
                return
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Lista Zakupowa"
            ws.append(list(cols))
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill(start_color="0055A4", end_color="0055A4", fill_type="solid")
                cell.alignment = Alignment(horizontal="center")
            for it in shopping_items:
                ws.append([it["lp"], it["kod"], it["nazwa"], it["stok"], it["mag_glowny"],
                           it["inne"], it["wymagane"], it["do_zamowienia"], it["kody"]])
            for col_cells in ws.columns:
                max_len = max(len(str(c.value or "")) for c in col_cells)
                ws.column_dimensions[col_cells[0].column_letter].width = max_len + 4
            wb.save(path)
            messagebox.showinfo("Eksport XLSX", f"Zapisano plik Excel:\n{path}")

        def export_pdf():
            if not FPDF:
                return messagebox.showwarning("Brak biblioteki", "Zainstaluj pakiet 'fpdf2' (pip install fpdf2).")
            path = filedialog.asksaveasfilename(
                defaultextension=".pdf",
                filetypes=[("PDF", "*.pdf")],
                initialfile=f"Lista_zakupowa_{datetime.now().strftime('%Y%m%d')}.pdf",
            )
            if not path:
                return
            doc = self._pdf_setup_doc("Lista zakupowa", f"{datetime.now().strftime('%d.%m.%Y %H:%M')} — {len(shopping_items)} poz.")
            if doc is None:
                return messagebox.showwarning("Brak biblioteki", "Zainstaluj pakiet 'fpdf2' (pip install fpdf2).")
            doc.set_font_size(8)
            w_cols = [9, 29, 55, 12, 16, 17, 14, 19, 19]
            for h, w in zip(cols, w_cols):
                doc.cell(w, 7, self._pdf_txt(doc, h), border=1, align="C")
            doc.ln()
            for it in shopping_items:
                row_vals = [it["lp"], it["kod"], it["nazwa"][:34], it["stok"], it["mag_glowny"],
                            it["inne"], it["wymagane"], it["do_zamowienia"], it["kody"][:18]]
                for val, w in zip(row_vals, w_cols):
                    doc.cell(w, 7, self._pdf_txt(doc, str(val)), border=1, align="C" if w < 30 else "L")
                doc.ln()
            self._pdf_signatures(doc, ["Sporządził (magazynier)", "Zatwierdził (kierownik)"])
            doc.output(path)
            messagebox.showinfo("Eksport PDF", f"Zapisano raport PDF:\n{path}")

        tb.Button(btn_frame, text="Eksportuj PDF", command=export_pdf, bootstyle="danger", width=18).pack(pady=6)
        tb.Button(btn_frame, text="Eksportuj Excel (.xlsx)", command=export_xlsx, bootstyle="success", width=18).pack(pady=6)
        tb.Button(btn_frame, text="Eksportuj CSV", command=export_csv, bootstyle="info", width=18).pack(pady=6)
        tb.Button(btn_frame, text="Zamknij", command=win.destroy, bootstyle="secondary", width=18).pack(side=tk.BOTTOM, pady=6)

    # =========================================================================
    # ZAKŁADKA 2: WYDANIA (ONLINE / OFFLINE + PROFORMY + COFNIĘCIA)
    # =========================================================================
    def open_return_dialog(self, prefill: dict = None):
        """Zwrot od serwisanta — OSOBNY dokument (ZWROTY), powiązany z wydaniem (ID)
        i numerem PV/REP. To nie jest cofnięcie wydania: zwracana sztuka wraca na stan."""
        if not self._require_perm("receive", "zwroty części", tab_key="wydania"):
            return
        prefill = prefill or {}
        win = tb.Toplevel(self)
        win.title("Zwrot od serwisanta")
        win.geometry("520x430")
        win.grab_set()

        tb.Label(win, text="Zwrot niewykorzystanej części po naprawie (PV/REP)",
                 font=("Segoe UI", 11, "bold")).pack(pady=(12, 8))

        code_var = tk.StringVar(value=prefill.get("code", ""))
        qty_var = tk.IntVar(value=int(prefill.get("qty", 1) or 1))
        mag_var = tk.StringVar(value=prefill.get("mag", "ILOŚĆ_STOK"))
        issue_var = tk.StringVar(value=prefill.get("issue", ""))
        pv_var = tk.StringVar(value=prefill.get("pv", ""))
        cond_var = tk.StringVar(value="SPRAWNA / NIEWYKORZYSTANA")
        loc_var = tk.StringVar(value="")
        note_var = tk.StringVar(value="")
        info_lbl = tb.Label(win, text=" ", font=("Segoe UI", 9, "italic"))
        info_lbl.pack()

        def _fill_info(*_a):
            code = norm_code(code_var.get())
            info = self.products_db.get(code)
            info_lbl.config(text=f"{info.get('name', '') if info else '(nie znaleziono w kartotece)'}")

        grid = tb.Frame(win)
        grid.pack(fill=tk.X, padx=20, pady=4)

        def row(r, label, widget):
            tb.Label(grid, text=label).grid(row=r, column=0, sticky="w", pady=3)
            widget.grid(row=r, column=1, sticky="we", pady=3, padx=(8, 0))
        grid.columnconfigure(1, weight=1)

        row(0, "Kod części:", tb.Entry(grid, textvariable=code_var, width=28))
        row(1, "Ilość:", tb.Spinbox(grid, from_=1, to=999, textvariable=qty_var, width=8))
        row(2, "Magazyn przyjęcia zwrotu:", tb.Combobox(grid, textvariable=mag_var, values=list(WAREHOUSES.keys()) + ["niewpisana"], state="readonly", width=20))
        row(3, "Wydanie (ID, opcjonalnie):", tb.Entry(grid, textvariable=issue_var, width=28))
        row(4, "PV/REP (naprawa):", tb.Entry(grid, textvariable=pv_var, width=28))
        row(5, "Stan części:", tb.Combobox(grid, textvariable=cond_var,
                                           values=["SPRAWNA / NIEWYKORZYSTANA", "USZKODZONA", "DO OCENY"], state="readonly", width=20))
        row(6, "Lokalizacja zwrotu:", tb.Entry(grid, textvariable=loc_var, width=28))
        row(7, "Notatka:", tb.Entry(grid, textvariable=note_var, width=28))
        code_var.trace_add("write", _fill_info)
        _fill_info()

        def _save():
            code = norm_code(code_var.get())
            if not code:
                return messagebox.showwarning("Zwrot", "Podaj kod części.", parent=win)
            qty = _var_int(qty_var, 1)
            if qty <= 0:
                return messagebox.showwarning("Zwrot", "Ilość musi być większa od 0.", parent=win)
            info = self.products_db.get(code)
            name = info.get("name", "") if info else code
            doc_id = self.generate_next_id("ZWR")
            now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
            mag = mag_var.get()
            unwritten = is_unwritten_warehouse(mag) or is_unwritten_warehouse(prefill.get("mag"))
            if mag not in WAREHOUSES and not is_unwritten_warehouse(mag):
                return messagebox.showwarning("Zwrot", "Wybierz prawidłowy magazyn zwrotu.", parent=win)
            ret_row = [doc_id, now_str, code, name, qty, mag, issue_var.get().strip(), pv_var.get().strip(),
                       cond_var.get(), loc_var.get().strip(), self.current_user or self.get_operator_signature(), note_var.get().strip()]
            cur_local = self.get_safe_int(info["stocks"].get(mag, 0)) if info and mag in WAREHOUSES else 0
            if info and not unwritten and mag in WAREHOUSES:
                info["stocks"][mag] = cur_local + qty
            op = {
                "type": "ZWROT", "row_idx": info.get("row_index", -1) if info else -1,
                "col_idx": WAREHOUSES.get(mag, {}).get("sheet_col", -1), "mag_name": mag,
                "qty": qty, "code": code, "issue_data": ret_row, "niewpisane": unwritten,
                "stanowisko": self.get_operator_signature(),
                "expected": None if unwritten or not info else cur_local,
            }
            # ETAP 1 pkt 5: najpierw trwała kolejka, potem wysyłka w tle.
            self._run_cloud_op(
                op, self._apply_cloud_return,
                on_success=lambda: self.show_toast("Zwrot zapisany", f"{doc_id}: {code} x{qty} → {mag}", "success"),
                on_conflict=lambda: self.notify_conflict(
                    "Konflikt stanu — zwrot NIE zapisany w chmurze", f"{doc_id} ({code} x{qty})"),
                on_error=lambda e: self.show_toast(
                    "Oczekuje na synchronizację", f"{doc_id}: zwrot {code} x{qty} zapisany lokalnie.", "warning", duration=4000),
            )
            self.log_operation("ZWROT_SERWISANTA", f"{doc_id} | {code} x{qty} | wydanie {issue_var.get().strip() or '-'} | PV {pv_var.get().strip() or '-'}")
            self.refresh_stan_magazynowy()
            self.refresh_dashboard()
            win.destroy()

        tb.Button(win, text="Zarejestruj zwrot", command=_save, bootstyle="success", padding=(12, 6)).pack(pady=12)

    def build_tab_wydania(self):
        top_box = tb.Labelframe(self.tab_wydania, text=" Rejestracja Wydania Części ", padding=12, bootstyle="primary")
        top_box.pack(fill=tk.X, pady=(0, 8))

        row1 = tb.Frame(top_box)
        row1.pack(fill=tk.X, pady=4)

        tb.Label(row1, text="Szukaj części (Kod / Nazwa):", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(0, 6))
        self.search_combo_wyd = tb.Combobox(row1, width=48, font=("Segoe UI", 10))
        self.search_combo_wyd.pack(side=tk.LEFT, padx=(0, 10))
        LiveSearchComboboxHelper(self.search_combo_wyd, lambda: self.parts_list)
        self.search_combo_wyd.bind("<<ComboboxSelected>>", self.on_wyd_part_selected)
        self.search_combo_wyd.bind("<Return>", self._wyd_enter_scan)

        tb.Label(row1, text="Magazyn źródłowy:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(5, 6))
        self.wyd_mag_var = tk.StringVar(value="ILOŚĆ_STOK")
        self.wyd_mag_combo = tb.Combobox(
            row1, textvariable=self.wyd_mag_var, values=list(WAREHOUSES.keys()) + ["niewpisana"], width=18, state="readonly"
        )
        self.wyd_mag_combo.pack(side=tk.LEFT, padx=(0, 10))

        tb.Label(row1, text="Ilość:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(5, 4))
        self.wyd_qty_var = tk.IntVar(value=1)
        tb.Spinbox(row1, from_=1, to=999, textvariable=self.wyd_qty_var, width=6).pack(side=tk.LEFT)

        row2 = tb.Frame(top_box)
        row2.pack(fill=tk.X, pady=6)

        tb.Label(row2, text="Dokument PV/REP:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(0, 6))
        self.wyd_pv_ent = tb.Entry(row2, width=22)
        self.wyd_pv_ent.pack(side=tk.LEFT, padx=(0, 12))
        self.wyd_pv_ent.bind("<KeyRelease>", self._on_wyd_pv_changed)
        self.wyd_is_rep_var = tk.BooleanVar(value=False)
        tb.Checkbutton(row2, text="Naprawa REP", variable=self.wyd_is_rep_var,
                       bootstyle="info-round-toggle").pack(side=tk.LEFT, padx=4)
        self.wyd_return_var = tk.BooleanVar(value=True)
        tb.Checkbutton(row2, text="Wymaga zwrotu starej części (REP)", variable=self.wyd_return_var,
                       bootstyle="info-round-toggle").pack(side=tk.LEFT, padx=8)

        tb.Label(row2, text="Dokument FV/REP:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(0, 6))
        self.wyd_fv_ent = tb.Entry(row2, width=22)
        self.wyd_fv_ent.pack(side=tk.LEFT, padx=(0, 12))

        self.wyd_proforma_var = tk.BooleanVar(value=False)
        tb.Checkbutton(
            row2, text="Oznacz jako PROFORMA (do rozliczenia)", variable=self.wyd_proforma_var, bootstyle="warning-round-toggle"
        ).pack(side=tk.LEFT, padx=8)

        self.btn_refresh_wyd = tb.Button(row2, text="Odśwież", command=self.start_refresh_data, bootstyle="secondary-outline")
        self.btn_refresh_wyd.pack(side=tk.RIGHT, padx=4)

        tb.Button(
            row2, text="Zatwierdź Wydanie", command=self.submit_wydanie, bootstyle="success", padding=(14, 6)
        ).pack(side=tk.RIGHT, padx=6)

        self.lbl_wyd_stock_info = tb.Label(
            top_box, text="Wybierz lub zeskanuj część, aby sprawdzić aktualne stany na magazynach.", font=("Segoe UI", 9, "italic")
        )
        self.lbl_wyd_stock_info.pack(anchor="w", pady=(2, 0))

        row3 = tb.Frame(top_box)
        row3.pack(fill=tk.X, pady=(4, 0))
        tb.Checkbutton(
            row3, text="Tryb skanowania ciągłego (skan → Enter → następny kod)",
            variable=self.continuous_scan_var, bootstyle="info-round-toggle",
        ).pack(side=tk.LEFT)
        tb.Button(row3, text="Kosz dokumentu (wiele pozycji, jeden PV/REP)", command=self.open_doc_basket, bootstyle="warning-outline").pack(side=tk.LEFT, padx=10)
        tb.Button(row3, text="Wyszukaj dokument (PV/REP lub FV/REP)", command=self.search_document_number, bootstyle="info-outline").pack(side=tk.LEFT)
        tb.Button(row3, text="PDF wydania (WZ z podpisami)", command=self.generate_issue_pdf, bootstyle="secondary-outline").pack(side=tk.LEFT, padx=10)
        tb.Button(row3, text="Rezerwacje serwisowe (PV/REP)", command=self.open_reservations_window, bootstyle="warning-outline").pack(side=tk.LEFT)
        tb.Button(row3, text="Zwrot od serwisanta...", command=self.open_return_dialog, bootstyle="info").pack(side=tk.LEFT, padx=10)

        # Lista ostatnich wydań + cofnięcia
        hist_box = tb.Labelframe(self.tab_wydania, text=" Ostatnie Wydania & Proformy ", padding=8, bootstyle="secondary")
        hist_box.pack(fill=tk.BOTH, expand=True)

        cols = ("ID", "Data", "Kod", "Nazwa", "PV/REP", "FV/REP", "Ilość", "Magazyn", "Status")
        self.tree_wydania = tb.Treeview(hist_box, columns=cols, show="headings", height=15)
        widths = [160, 125, 120, 260, 110, 110, 60, 90, 110]
        for c, w in zip(cols, widths):
            self.tree_wydania.heading(c, text=c)
            self.tree_wydania.column(c, width=w, anchor="w" if c == "Nazwa" else "center")

        sb = tb.Scrollbar(hist_box, orient="vertical", command=self.tree_wydania.yview)
        self.tree_wydania.configure(yscrollcommand=sb.set)
        self.tree_wydania.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree_wydania.bind("<Double-1>", lambda e: self.open_part_card(
            self.tree_wydania.item(self.tree_wydania.selection()[0], "values")[2]) if self.tree_wydania.selection() else None)

        act_bar = tb.Frame(self.tab_wydania, padding=(0, 6))
        act_bar.pack(fill=tk.X)
        tb.Button(act_bar, text="Zgłoś cofnięcie zaznaczonego", command=self.request_undo_wydanie, bootstyle="danger-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(act_bar, text="Zwrot do zaznaczonego wydania...", command=self._return_to_selected_issue, bootstyle="info-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(act_bar, text="Rozlicz Proformę (FV w chmurze)", command=self.settle_selected_proforma, bootstyle="warning-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(act_bar, text="Uzupełnienia FV (po ID)", command=self.open_uzupelnienia, bootstyle="info-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(act_bar, text="Pełny Podgląd Wydań (Filtry/CSV)", command=self.open_podglad_wydan, bootstyle="info").pack(side=tk.LEFT, padx=4)
        tb.Button(act_bar, text="Kreator wydania (wybór magazynu)", command=self.open_wyd_kreator, bootstyle="success-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(act_bar, text="Panel Admina", command=self.open_admin_panel, bootstyle="danger").pack(side=tk.RIGHT, padx=4)
        tb.Button(act_bar, text="Wczytaj ostatnie wydania", command=self.load_recent_wydania_tree, bootstyle="secondary-outline").pack(side=tk.RIGHT, padx=4)
        
    def _return_to_selected_issue(self):
        sel = self.tree_wydania.selection()
        if not sel:
            return messagebox.showinfo("Zwrot", "Zaznacz wydanie na liście, do którego ma być zwrot.", parent=self)
        v = self.tree_wydania.item(sel[0], "values")
        # ID, Data, Kod, Nazwa, PV/REP, FV/REP, Ilość, Magazyn, Status
        self.open_return_dialog(prefill={"issue": str(v[0]), "code": norm_code(v[2]),
                                         "pv": str(v[4]), "qty": 1, "mag": str(v[7])})

    def on_wyd_part_selected(self, event=None):
        val = self.search_combo_wyd.get().strip()
        if not val:
            return
        _raw, code, info = self.resolve_barcode(val)
        if info:
            st = info.get("stocks", {})
            locs = self._format_locations_display(info.get("locations", {}))
            self.lbl_wyd_stock_info.config(
                text=(
                    f"Wybrano: {info['name']} | STOK: {st.get('ILOŚĆ_STOK', 0)} | "
                    f"MAG: {st.get('ILOŚĆ_MAGAZYN', 0)} | S2I3: {st.get('ILOŚĆ_S2I3', 0)} | "
                    f"SPR: {st.get('ILOŚĆ_SPR', 0)} | Lokalizacja: {locs or 'brak'}"
                ),
                bootstyle="info",
            )
            if st.get("ILOŚĆ_STOK", 0) > 0:
                self.wyd_mag_var.set("ILOŚĆ_STOK")
            elif st.get("ILOŚĆ_MAGAZYN", 0) > 0:
                self.wyd_mag_var.set("ILOŚĆ_MAGAZYN")

            # Sprawdzenie zamiennika (kolumna J w Arkusz1) gdy brak stanu
            total_st = sum(st.values())
            zamiennik_code = ""
            for r in self.arkusz1_data:
                if len(r) > 9 and norm_code(r[0]) == code:
                    zamiennik_code = norm_code(r[9])
                    break

            if total_st == 0 and zamiennik_code and zamiennik_code in self.products_db:
                sub_info = self.products_db[zamiennik_code]
                sub_tot = sum(sub_info.get("stocks", {}).values())
                if sub_tot > 0:
                    if messagebox.askyesno(
                        "Brak na stanie — Dostępny zamiennik",
                        f"Część {code} ma stan 0 we wszystkich magazynach.\n\n"
                        f"Dostępny zamiennik:\n{zamiennik_code} — {sub_info['name']} (Stan: {sub_tot} szt.)\n\n"
                        f"Czy przełączyć wydanie na zamiennik?",
                    ):
                        self.search_combo_wyd.set(f"{zamiennik_code} | {sub_info['name']}")
                        self.on_wyd_part_selected()

    def settle_selected_proforma(self):
        if not self._require_perm("settle_proforma", "rozliczania proform"):
            return
        sel = self.tree_wydania.selection()
        if not sel:
            return messagebox.showinfo("Wybór", "Zaznacz wydanie oznaczone jako PROFORMA.")
        vals = list(self.tree_wydania.item(sel[0], "values"))
        doc_id = vals[0]
        fv_num = simpledialog.askstring("Rozliczenie Proformy", f"Podaj docelowy numer FV dla dokumentu {doc_id}:", parent=self)
        if not fv_num:
            return

        if doc_id in self.db.get("proformas", {}):
            self.db["proformas"][doc_id]["status"] = "ROZLICZONA"
            self.db["proformas"][doc_id]["fv"] = fv_num
            save_local_db(self.db)

        if self.is_online and self.ws_wydania:
            def _cloud_fv():
                try:
                    records = self.gw.get_all_values(self.ws_wydania)
                    for i, r in enumerate(records):
                        if r and r[0] == doc_id:
                            self.gw.update_cell(self.ws_wydania, i + 1, 6, fv_num)
                            break
                except Exception as e:
                    self.log_error(f"Blad zapisu FV w chmurze: {e}")
            threading.Thread(target=_cloud_fv, daemon=True).start()

        vals[5] = fv_num
        vals[8] = "ROZLICZONA"
        self.tree_wydania.item(sel[0], values=vals)
        self.log_operation("ROZLICZENIE_PROFORMY", f"{doc_id} -> {fv_num}")
        self.show_toast("Rozliczono Proformę", f"Przypisano FV: {fv_num} (zaktualizowano w Google Sheets)", "success")

    def _on_wyd_pv_changed(self, event=None):
        """Prefiks REP auto-zaznacza naprawę i wymóg zwrotu; ręcznie można włączyć
        naprawę także dla numeru bez przedrostka."""
        is_rep = self.wyd_pv_ent.get().strip().upper().startswith("REP")
        self.wyd_is_rep_var.set(is_rep)
        self.wyd_return_var.set(is_rep)

    def submit_wydanie(self):
        raw_sel = self.search_combo_wyd.get().strip()
        if not raw_sel:
            return messagebox.showwarning("Brak części", "Wybierz lub zeskanuj część do wydania.")

        raw_code, clean_code, part_info = self.resolve_barcode(raw_sel)
        part_name = part_info["name"] if part_info else (raw_sel.split("|")[1].strip() if "|" in raw_sel else "CZĘŚĆ SPOZA BAZY")

        self._execute_issue(
            raw_code, clean_code, part_info, part_name,
            self.wyd_mag_var.get(), _var_int(self.wyd_qty_var, 1),
            self.wyd_pv_ent.get().strip(), self.wyd_fv_ent.get().strip(),
            self.wyd_proforma_var.get(),
            return_required=self.wyd_return_var.get(),
            is_rep_override=self.wyd_is_rep_var.get(),
        )

    def _confirm_large_qty(self, kind: str, code: str, qty: int, stock: int, parent=None) -> bool:
        """Potwierdzenie przy dużych ilościach (np. >10 szt. albo więcej niż stan)."""
        if qty <= 10 and (stock < 0 or qty <= max(stock, 0)):
            return True
        if qty > 10:
            msg = f"{kind}: {code} — ilość {qty} szt. jest duża. Kontynuować?"
        else:
            msg = f"{kind}: {code} — ilość ({qty}) przekracza stan ({stock}). Wydać mimo to?"
        return messagebox.askyesno("Potwierdzenie ilości", msg, parent=parent)

    def _remanent_in_progress(self) -> bool:
        return bool(self.db.get("settings", {}).get("remanent_w_toku"))

    def _execute_issue(self, raw_code, clean_code, part_info, part_name, mag_name, qty, pv_val, fv_val, is_proforma, return_required=None, is_rep_override=False):
        if not self._require_perm("issue", "wydania części", tab_key="wydania"):
            return False
        if self._remanent_in_progress():
            if not messagebox.askyesno("Remanent w toku",
                    "Trwa remanent pełny (blokada „sesja remanentu w toku”).\n"
                    "Wydanie w trakcie remanentu może dać błędne różnice.\nCzy na pewno wykonać wydanie?"):
                return False
        try:
            qty = int(qty)
        except (TypeError, ValueError):
            return messagebox.showwarning("Błędna ilość", "Ilość musi być liczbą całkowitą większą od zera.")
        if qty < 1:
            return messagebox.showwarning("Błędna ilość", "Ilość musi być liczbą całkowitą większą od zera.")
        unwritten = is_unwritten_warehouse(mag_name)
        if not self._validate_issue_stock(part_info, mag_name, qty):
            return False
        if not unwritten and not self._confirm_reservation_availability(clean_code, part_name, mag_name, qty):
            return False

        cur_local = 0 if unwritten or not part_info else self.get_safe_int(part_info.get("stocks", {}).get(mag_name, 0))
        if not unwritten and not self._confirm_large_qty("Wydanie", clean_code, qty, cur_local):
            return False

        if is_proforma and not fv_val:
            fv_val = "PROFORMA"

        expected_before = None if unwritten or not part_info or mag_name not in part_info.get("stocks", {}) else cur_local
        stocks_before = dict(part_info["stocks"]) if part_info else None

        doc_id = self.generate_next_id("WYD")
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
        issue_row = [doc_id, now_str, raw_code, part_name, pv_val, fv_val, qty, mag_name]

        if is_proforma:
            self.db.setdefault("proformas", {})[doc_id] = {
                "id": doc_id,
                "date": now_str,
                "code": raw_code,
                "name": part_name,
                "pv": pv_val,
                "status": "OCZEKUJE_NA_FV",
            }
            save_local_db(self.db)

        if str(pv_val or "").strip().upper().startswith("REP") or is_rep_override:
            req_return = True if return_required is None else bool(return_required)
            cost = self.get_safe_float(part_info.get("cost", 0.0)) if part_info else 0.0
            self._upsert_repair_position(str(pv_val).strip().upper(), clean_code, part_name,
                                         qty, req_return, cost, now_str)

        row_idx = part_info["row_index"] if part_info else -1
        col_idx = WAREHOUSES.get(mag_name, {}).get("sheet_col", -1)

        if part_info and not unwritten and mag_name in part_info["stocks"]:
            part_info["stocks"][mag_name] = cur_local - qty

        op = {
            "type": "WYDANIE",
            "row_idx": row_idx,
            "col_idx": col_idx,
            "mag_name": mag_name,
            "qty": qty,
            "code": clean_code,
            "niewpisane": unwritten,
            "issue_data": issue_row,
            "stanowisko": self.get_operator_signature(),
            "expected": expected_before,
        }
        self._queue_op_id(op)
        self.push_undo({"type": "WYDANIE", "op": dict(op), "local": stocks_before, "code": clean_code, "pv": pv_val})

        self._run_cloud_op(
            op, self._apply_cloud_issue,
            on_success=lambda: (self.load_recent_wydania_tree(), self.show_toast(
                "Wydanie zapisane", f"Dokument {doc_id} ({raw_code} x{qty})", "success")),
            on_conflict=lambda: self.notify_conflict(
                "Konflikt stanu — wydanie NIE zapisane w chmurze",
                f"Dokument {doc_id} ({raw_code} x{qty}): stan w chmurze różni się od oczekiwanego. "
                "Lokalna zmiana pozostała, operacja czeka na decyzję w konfliktach."),
            on_error=lambda e: self.show_toast(
                "Oczekuje na synchronizację", f"{doc_id} zapisane lokalnie; wysyłka do chmury w tle.",
                "warning", duration=4000),
        )

        self.tree_wydania.insert("", 0, values=(doc_id, now_str, raw_code, part_name, pv_val, fv_val, qty, mag_name, "PROFORMA" if is_proforma else "ZATWIERDZONE"))
        self.search_combo_wyd.set("")
        self.wyd_pv_ent.delete(0, tk.END)
        self.wyd_fv_ent.delete(0, tk.END)
        self.wyd_qty_var.set(1)
        self.wyd_proforma_var.set(False)
        self.refresh_stan_magazynowy()
        self.refresh_dashboard()

        if self.continuous_scan_var.get():
            self._ui_after(50, lambda: (self.search_combo_wyd.focus_set(), self.search_combo_wyd.set("")))
        return True

    def _wyd_enter_scan(self, event=None):
        if self.continuous_scan_var.get():
            self.submit_wydanie()
            return
        raw_sel = self.search_combo_wyd.get().strip()
        if not raw_sel:
            self.on_wyd_part_selected()
            return
        raw_code, clean_code, part_info = self.resolve_barcode(raw_sel)
        if part_info is None:
            self.on_wyd_part_selected()
            return
        self.show_warehouse_selection_wyd(raw_code, clean_code, part_info, part_info["name"])

    def open_wyd_kreator(self):
        raw_sel = self.search_combo_wyd.get().strip()
        if not raw_sel:
            return messagebox.showwarning("Brak części", "Wybierz lub zeskanuj część do wydania.")
        raw_code, clean_code, part_info = self.resolve_barcode(raw_sel)
        part_name = part_info["name"] if part_info else (raw_sel.split("|")[1].strip() if "|" in raw_sel else "CZĘŚĆ SPOZA BAZY")
        self.show_warehouse_selection_wyd(raw_code, clean_code, part_info, part_name)

    def show_warehouse_selection_wyd(self, raw_code, clean_code, part_info, part_name):
        if not self._require_write("wydania", "wydania części"):
            return
        stocks = part_info.get("stocks", {}) if part_info else {}
        total = sum(self.get_safe_int(q) for q in stocks.values())
        win = tb.Toplevel(title="Wydanie — Wybór Magazynu")
        win.geometry("490x470+260+150")
        win.grab_set()
        tb.Label(win, text=f"Wydanie: {clean_code}", font=("Segoe UI", 12, "bold"), bootstyle="primary").pack(pady=(12, 2))
        tb.Label(win, text=part_name or "", font=("Segoe UI", 9), wraplength=460).pack(pady=(0, 8))

        def _switch_to(sub_code):
            win.destroy()
            sub_info = self.products_db.get(sub_code)
            if sub_info:
                self.show_warehouse_selection_wyd(sub_code, sub_code, sub_info, sub_info.get("name", ""))

        if total <= 0:
            subs_ok = [s for s in self._get_substitutes(clean_code)
                       if sum(self.get_safe_int(q) for q in s["stocks"].values()) > 0]
            if subs_ok:
                warn = tb.Labelframe(win, text=" Brak stanu — dostępny zamiennik ", padding=8, bootstyle="danger")
                warn.pack(fill=tk.X, padx=12, pady=4)
                for s in subs_ok[:3]:
                    s_tot = sum(self.get_safe_int(q) for q in s["stocks"].values())
                    tb.Button(
                        warn,
                        text=f"Przełącz na zamiennik: {s['code']} ({s['name'] or '-'}) — {s_tot} szt.",
                        command=lambda sc=s["code"]: _switch_to(sc),
                        bootstyle="danger-outline",
                    ).pack(fill=tk.X, pady=2)
            else:
                tb.Label(win, text="Brak stanu we wszystkich magazynach.", bootstyle="danger",
                         font=("Segoe UI", 9, "bold")).pack(pady=4)

        box = tb.Labelframe(win, text=" Wybierz magazyn źródłowy ", padding=8, bootstyle="info")
        box.pack(fill=tk.BOTH, expand=True, padx=12, pady=6)
        for wh_key, wh_meta in WAREHOUSES.items():
            cur = self.get_safe_int(stocks.get(wh_key, 0))
            btn = tb.Button(
                box,
                text=f"{wh_meta['short']} | Stan: {cur}",
                command=lambda wk=wh_key: self._after_wh_choice_wyd(win, raw_code, clean_code, part_info, part_name, wk),
                bootstyle="info-outline",
            )
            btn.pack(fill=tk.X, pady=3)
            if cur <= 0:
                btn.configure(state="disabled")

        tb.Button(
            win,
            text="Wydaj bez pobierania (niewpisana)",
            command=lambda: self._after_wh_choice_wyd(win, raw_code, clean_code, part_info, part_name, "niewpisana"),
            bootstyle="secondary-outline",
        ).pack(pady=(2, 10))

    def _after_wh_choice_wyd(self, win, raw_code, clean_code, part_info, part_name, mag_name):
        win.destroy()
        self.show_action_selection_wyd(raw_code, clean_code, part_info, part_name, mag_name)

    def show_action_selection_wyd(self, raw_code, clean_code, part_info, part_name, mag_name):
        win = tb.Toplevel(title="Wydanie — Wybór Operacji")
        win.geometry("420x380+280+180")
        win.grab_set()
        tb.Label(win, text=f"{clean_code} — {part_name or ''}", font=("Segoe UI", 10, "bold"),
                 bootstyle="primary", wraplength=380).pack(pady=(12, 2))
        tb.Label(win, text=f"Magazyn źródłowy: {WAREHOUSES.get(mag_name, {}).get('short', mag_name)}",
                 font=("Segoe UI", 9)).pack(pady=(0, 6))

        op_var = tk.StringVar(value="sprzedaz")
        doc_var = tk.StringVar(value="")
        qty_var = tk.IntVar(value=1)

        box = tb.Labelframe(win, text=" Typ operacji ", padding=8, bootstyle="info")
        box.pack(fill=tk.X, padx=12)
        tb.Radiobutton(box, text="Sprzedaż (bez dokumentu)", variable=op_var, value="sprzedaz",
                       bootstyle="info").pack(anchor="w")
        tb.Radiobutton(box, text="Sprzedaż — Proforma / Faktura nr:", variable=op_var, value="proforma",
                       bootstyle="info").pack(anchor="w", pady=(4, 0))
        tb.Entry(box, textvariable=doc_var, width=22).pack(anchor="w", padx=18, pady=2)
        tb.Radiobutton(box, text="Naprawa (numer REP):", variable=op_var, value="naprawa",
                       bootstyle="info").pack(anchor="w", pady=(4, 0))

        qbox = tb.Labelframe(win, text=" Ilość ", padding=8, bootstyle="secondary")
        qbox.pack(fill=tk.X, padx=12, pady=8)
        tb.Spinbox(qbox, from_=1, to=9999, textvariable=qty_var, width=8).pack(anchor="w")

        def _confirm():
            d = doc_var.get().strip()
            pv_val, fv_val, is_proforma = "", "", False
            if op_var.get() == "proforma":
                is_proforma = True
                pv_val = d
            elif op_var.get() == "naprawa":
                pv_val = d
            win.destroy()
            self._execute_issue(raw_code, clean_code, part_info, part_name, mag_name,
                                _var_int(qty_var, 1), pv_val, fv_val, is_proforma)

        tb.Button(win, text="Potwierdź wydanie", command=_confirm, bootstyle="success",
                  padding=(14, 6)).pack(pady=(2, 12))

    def load_recent_wydania_tree(self):
        if not self.is_online or not self.ws_wydania:
            return
        def _worker():
            try:
                with self.gsheets_lock:
                    rows = self.gw.get_all_values(self.ws_wydania)[1:]
                proformas = self.db.get("proformas", {})
                changed = False
                for r in rows:
                    if len(r) > 5:
                        fv = str(r[5]).strip()
                        doc_id_r = str(r[0]).strip() if r else ""
                        if fv and fv.upper() != "PROFORMA":
                            p = proformas.get(doc_id_r)
                            if p and p.get("status") == "OCZEKUJE_NA_FV":
                                p["status"] = "ROZLICZONA"
                                p["fv"] = fv
                                changed = True
                if changed:
                    with _DB_LOCK:
                        save_local_db(self.db)
                recent = rows[-40:][::-1]
                def _fill():
                    for item in self.tree_wydania.get_children():
                        self.tree_wydania.delete(item)
                    proformas = self.db.get("proformas", {})
                    for r in recent:
                        doc_id = r[0] if len(r) > 0 else ""
                        st = "PROFORMA" if doc_id in proformas and proformas[doc_id].get("status") == "OCZEKUJE_NA_FV" else "OK"
                        self.tree_wydania.insert("", tk.END, values=(
                            doc_id,
                            r[1] if len(r) > 1 else "",
                            r[2] if len(r) > 2 else "",
                            r[3] if len(r) > 3 else "",
                            r[4] if len(r) > 4 else "",
                            r[5] if len(r) > 5 else "",
                            r[6] if len(r) > 6 else "",
                            r[7] if len(r) > 7 else "",
                            st,
                        ))
                self._ui_after(0, _fill)
            except Exception as e:
                self.log_error(f"Blad pobierania wydan: {e}")
        threading.Thread(target=_worker, daemon=True).start()

    def request_undo_wydanie(self):
        sel = self.tree_wydania.selection()
        if not sel:
            return messagebox.showinfo("Wybór", "Zaznacz wydanie na liście powyżej.")
        vals = self.tree_wydania.item(sel[0], "values")
        doc_id, _, code, name, _, _, _ = vals
        reason = simpledialog.askstring("Cofnięcie wydania", f"Podaj powód cofnięcia dokumentu {doc_id} ({code}):")
        if not reason:
            return

        if self.is_online and self.ws_cofniecia:
            threading.Thread(
                target=lambda: self.ws_cofniecia.append_row([doc_id, code, "ILOŚĆ_STOK", 3, "WNIOSEK_O_COFNIECIE", reason]),
                daemon=True,
            ).start()
        self.log_operation("WNIOSEK_COFNIECIA", f"{doc_id} | {code} | Powód: {reason}")
        self.show_toast("Zgłoszono cofnięcie", f"Wniosek dla {doc_id} został zarejestrowany.", "warning")

    def load_cofniecia_from_sheet(self):
        if not self.is_online or not self.ws_cofniecia:
            return
        try:
            with self.gsheets_lock:
                rows = self.gw.get_all_values(self.ws_cofniecia)[1:]
            with _DB_LOCK:
                self.db["cofniecia_requests"] = {r[0]: r for r in rows if r}
                save_local_db(self.db)
        except Exception as e:
            self.log_error(f"Odczyt wnioskow o cofniecie: {e}")

    def check_proforma_notifications(self):
        pending = [k for k, v in self.db.get("proformas", {}).items() if v.get("status") == "OCZEKUJE_NA_FV"]
        if pending:
            self.show_toast("Nierozliczone Proformy", f"Masz {len(pending)} proform oczekujących na numer FV.", "warning", duration=4500)
    def open_uzupelnienia(self):
        win = tb.Toplevel(self)
        win.title("Uzupełnienia FV")
        win.geometry("400x230")

        tb.Label(win, text="Wpisz ID wydania do dopisania FV:", font=("Arial", 11)).pack(pady=12)
        entry_id = tb.Entry(win, width=30)
        entry_id.pack(pady=5)

        def load_for_edit():
            t_id = entry_id.get().strip()
            if not self.is_online or not self.ws_wydania:
                return messagebox.showerror("Offline", "Wymagane połączenie z chmurą.", parent=win)
            records = self.ws_wydania.get_all_values()
            found_idx = next((i + 1 for i, r in enumerate(records) if r and r[0] == t_id), None)
            if found_idx:
                new_fv = simpledialog.askstring("Edycja FV", f"Podaj numer FV/REP dla ID {t_id}:", parent=win)
                if new_fv:
                    self.ws_wydania.update_cell(found_idx, 6, new_fv)
                    if t_id in self.db.get("proformas", {}):
                        del self.db["proformas"][t_id]
                        save_local_db(self.db)
                    self.log_operation("EDYCJA_FV", f"Zmieniono FV dla {t_id} na {new_fv}")
                    messagebox.showinfo("Sukces", "Zaktualizowano wpis w Google Sheets!", parent=win)
                    self.load_recent_wydania_tree()
            else:
                messagebox.showerror("Błąd", "Nie znaleziono takiego ID.", parent=win)

        tb.Button(win, text="Zapisz FV po ID", command=load_for_edit, bootstyle="primary", width=22).pack(pady=15)

    def _undo_issue_document(self, doc_id: str, part_code: str, part_name: str, parent=None, on_done=None):
        """Cofnięcie wydania jako wpis korygujący (storno): przywraca WŁAŚCIWĄ ilość
        na WŁAŚCIWY magazyn (z kolumn ILOŚĆ/MAGAZYN arkusza WYDANIA), dopisuje ślad
        audytowy w COFNIĘCIA i NIE kasuje wiersza wydania. Idempotentne (jeden storno
        na dokument). Sieć działa w wątku roboczym przez gateway."""
        if not self.is_online or not self.ws_wydania:
            messagebox.showwarning("Offline", "Cofanie wydań wymaga połączenia z Google Sheets.", parent=parent)
            return
        clean_c = norm_code(part_code)
        state = {"msg": ""}

        def _worker():
            try:
                with self.gsheets_lock:
                    if self._sheet_has_doc(self.ws_cofniecia, doc_id):
                        state["msg"] = f"Wydanie {doc_id} było już cofnięte (storno istnieje) — nic nie zmieniono."
                        return
                    qty = 1
                    mag_name = "ILOŚĆ_STOK"
                    pv_val = ""
                    with self.gsheets_lock:
                        rows = self.gw.get_all_values(self.ws_wydania)
                    for r in rows[1:]:
                        if r and str(r[0]).strip() == str(doc_id).strip():
                            qty = self.get_safe_int(r[6]) if len(r) > 6 and str(r[6]).strip() else 1
                            if qty <= 0:
                                qty = 1
                            mag_name = str(r[7]).strip() if len(r) > 7 and str(r[7]).strip() else "ILOŚĆ_STOK"
                            pv_val = str(r[4]).strip() if len(r) > 4 else ""
                            break
                    unwritten = is_unwritten_warehouse(mag_name)
                    col_idx = WAREHOUSES.get(mag_name, {}).get("sheet_col", -1)
                    row_idx = -1 if unwritten else self._find_row_by_code(clean_c)
                    new_val = "niewpisana" if unwritten else "-"
                    if unwritten:
                        state["msg"] = f"Wydanie {doc_id} było NIEWPISANE — storno nie zmienia stanu."
                    elif row_idx > 0:
                        cur = self.get_safe_int(self.gw.cell(self.ws_arkusz1, row_idx, col_idx).value)
                        new_val = cur + qty
                        self.gw.update_cell(self.ws_arkusz1, row_idx, col_idx, new_val)
                    else:
                        state["msg"] = f"UWAGA: nie znaleziono części {clean_c} w Arkusz1 — przywrócono tylko wpis audytowy."
                    stamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    self.gw.append_row(self.ws_cofniecia, [
                        doc_id, clean_c, mag_name, col_idx, "STORNO_WYDANIA",
                        f"+{qty} przez {self.get_operator_signature()} {stamp}",
                    ])
                history_qty = f"+{qty} (storno bez zmiany stanu)" if unwritten else f"+{qty} (storno)"
                self.record_historia_operacji("COFNIĘCIE", doc_id, clean_c, part_name, mag_name, history_qty, str(new_val))
                if pv_val:
                    self._ui_after(0, lambda: self._undo_repair_position(pv_val, clean_c, qty))
                if not state["msg"]:
                    state["msg"] = f"Cofnięto wydanie {doc_id}: +{qty} szt. na {mag_name}."
            except Exception as e:
                state["msg"] = f"Błąd cofania wydania: {e}"
                self.log_error(f"_undo_issue_document({doc_id}): {e}")

        def _done():
            if state["msg"]:
                self.show_toast("Cofanie wydania", state["msg"],
                                "warning" if state["msg"].startswith(("UWAGA", "Błąd")) else "success",
                                duration=6000)
                if parent:
                    messagebox.showinfo("Cofanie wydania", state["msg"], parent=parent)
            if on_done:
                on_done()

        def _run():
            _worker()
            self._ui_after(0, _done)

        threading.Thread(target=_run, daemon=True).start()

    def open_podglad_wydan(self):
        win = tb.Toplevel(self)
        win.title("Pełny Podgląd Wydań (Filtry dat, Eksport CSV, Cofanie)")
        win.geometry("940x560")

        filter_frame = tb.Frame(win, padding=10)
        filter_frame.pack(fill=tk.X)

        tb.Label(filter_frame, text="Od (RRRR-MM-DD):").pack(side=tk.LEFT, padx=(0, 3))
        entry_from = tb.Entry(filter_frame, width=13)
        entry_from.insert(0, (datetime.now() - timedelta(days=30)).strftime("%Y-%m-%d"))
        entry_from.pack(side=tk.LEFT, padx=5)

        tb.Label(filter_frame, text="Do (RRRR-MM-DD):").pack(side=tk.LEFT, padx=(10, 3))
        entry_to = tb.Entry(filter_frame, width=13)
        entry_to.insert(0, datetime.now().strftime("%Y-%m-%d"))
        entry_to.pack(side=tk.LEFT, padx=5)

        tree = tb.Treeview(win, columns=("ID", "Data", "Kod", "Nazwa", "PV", "FV"), show="headings", bootstyle="info")
        for c, w in zip(("ID", "Data", "Kod", "Nazwa", "PV", "FV"), [160, 130, 130, 280, 100, 100]):
            tree.heading(c, text=c)
            tree.column(c, width=w, anchor="w" if c == "Nazwa" else "center")
        tree.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        def refresh_list():
            for item in tree.get_children():
                tree.delete(item)
            try:
                dt_from = datetime.strptime(entry_from.get().strip(), "%Y-%m-%d").date() if entry_from.get().strip() else None
                dt_to = datetime.strptime(entry_to.get().strip(), "%Y-%m-%d").date() if entry_to.get().strip() else None
            except ValueError:
                return messagebox.showwarning("Błąd daty", "Format daty: RRRR-MM-DD", parent=win)

            if not self.is_online or not self.ws_wydania:
                return
            for row in self.ws_wydania.get_all_values()[1:]:
                if len(row) >= 2:
                    try:
                        r_dt = datetime.strptime(str(row[1]).strip()[:10], "%Y-%m-%d").date()
                        if (dt_from and r_dt < dt_from) or (dt_to and r_dt > dt_to):
                            continue
                    except ValueError:
                        pass
                    tree.insert("", tk.END, values=(row + [""] * 6)[:6])

        tb.Button(filter_frame, text="Filtruj", command=refresh_list, bootstyle="secondary").pack(side=tk.LEFT, padx=8)

        def export_to_csv():
            if not tree.get_children():
                return
            path = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV", "*.csv")], parent=win)
            if not path:
                return
            with open(path, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f, delimiter=";")
                w.writerow(["ID", "Data", "Kod", "Nazwa", "PV", "FV"])
                for ch in tree.get_children():
                    w.writerow(tree.item(ch)["values"])
            messagebox.showinfo("Eksport", "Zapisano plik CSV.", parent=win)

        def direct_undo_issue():
            sel = tree.selection()
            if not sel:
                return
            issue_id, _, part_code, part_name, _, _ = tree.item(sel[0], "values")[:6]
            if not messagebox.askyesno("Potwierdzenie", f"Cofnąć wydanie {issue_id}?\nPrzywrócona zostanie WŁAŚCIWA ilość na właściwy magazyn (z arkusza WYDANIA), a w COFNIĘCIA powstanie wpis korygujący (storno). Wiersz wydania zostaje w arkuszu jako ślad audytowy.", parent=win):
                return
            self._undo_issue_document(issue_id, part_code, part_name, parent=win,
                                      on_done=lambda: (refresh_list(), self.start_refresh_data()))

        tb.Button(filter_frame, text="Eksportuj CSV", command=export_to_csv, bootstyle="success").pack(side=tk.RIGHT, padx=5)
        btn_bot = tb.Frame(win, padding=10)
        btn_bot.pack(fill=tk.X)
        tb.Button(btn_bot, text="Cofnij wybrane wydanie (Usuń i przywróć stan)", command=direct_undo_issue, bootstyle="danger").pack(side=tk.RIGHT, padx=5)
        refresh_list()

    def _get_admin_password(self) -> str:
        return str(self.db.get("settings", {}).get("admin_password", DEFAULT_ADMIN_PASSWORD)) or DEFAULT_ADMIN_PASSWORD

    def _count_active_admins(self) -> int:
        return sum(1 for u in self.users.values()
                   if u.get("role") == "admin" and self._account_active(u))

    def _change_admin_password(self, parent=None):
        old_pw = simpledialog.askstring("Zmiana hasła", "Podaj aktualne hasło administratora:", show="*", parent=parent)
        if old_pw is None:
            return
        if old_pw != self._get_admin_password():
            return messagebox.showerror("Zmiana hasła", "Aktualne hasło jest nieprawidłowe.", parent=parent)
        new_pw = simpledialog.askstring("Zmiana hasła", "Podaj NOWE hasło administratora (min. 6 znaków):", show="*", parent=parent)
        if not new_pw or len(new_pw) < 6:
            return messagebox.showwarning("Zmiana hasła", "Hasło musi mieć co najmniej 6 znaków.", parent=parent)
        new_pw2 = simpledialog.askstring("Zmiana hasła", "Powtórz nowe hasło:", show="*", parent=parent)
        if new_pw != new_pw2:
            return messagebox.showerror("Zmiana hasła", "Nowe hasła nie są identyczne.", parent=parent)
        self.db.setdefault("settings", {})["admin_password"] = new_pw
        save_local_db(self.db)
        self.sync_settings_to_cloud()
        self.log_permissions_change("ZMIANA_HASLA_ADMINA", "admin", "***", "***")
        self.log_operation("ZMIANA_HASLA_ADMINA", "hasło administratora zmienione")
        messagebox.showinfo("Zmiana hasła", "Hasło administratora zostało zmienione i zsynchronizowane.", parent=parent)

    def open_admin_panel(self):
        entered = simpledialog.askstring("Autoryzacja", "Podaj hasło administratora:", show="*")
        if entered is None:
            return
        if entered != self._get_admin_password():
            self.log_operation("BLOKADA_PANELU_ADMINA", f"nieudana próba wejścia ({self.current_user or 'niezalogowany'})")
            return messagebox.showerror("Autoryzacja", "Nieprawidłowe hasło administratora.")
        if self.current_user and not self.has_perm("manage_users"):
            self.log_permissions_change("DOSTEP_PANELU_ADMINA", self.current_user, "brak roli admin", "dostep przez haslo")
            self.log_operation("DOSTEP_PANELU_ADMINA", f"{self.current_user} wszedł do panelu przez hasło (rola bez manage_users)")
        win = tb.Toplevel(self)
        win.title("Panel Administratora")
        win.geometry("1020x680")

        nb = tb.Notebook(win, bootstyle="danger")
        nb.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        try:
            self._build_admin_users_tab(nb, win)
        except Exception as e:
            self.log_error(f"Błąd budowy zakładki Użytkownicy w panelu admina: {e}")
            try:
                tab_fallback = tb.Frame(nb, padding=12)
                nb.add(tab_fallback, text="Użytkownicy i Role")
                tb.Label(tab_fallback, text=f"Nie udało się wczytać zakładki użytkowników:\n{e}\n\nPozostałe zakładki panelu działają normalnie.", bootstyle="warning").pack(pady=10)
            except Exception:
                pass

        # 1. Wnioski o cofnięcie
        tab_reqs = tb.Frame(nb, padding=8)
        nb.add(tab_reqs, text="Wnioski o Cofnięcie")
        tree_reqs = tb.Treeview(tab_reqs, columns=("ID", "Kod", "Magazyn", "Komentarz"), show="headings")
        for c in ("ID", "Kod", "Magazyn", "Komentarz"):
            tree_reqs.heading(c, text=c)
        tree_reqs.pack(fill=tk.BOTH, expand=True, pady=6)

        def reload_reqs():
            for i in tree_reqs.get_children():
                tree_reqs.delete(i)
            for r_id, d in self.db.get("cofniecia_requests", {}).items():
                if isinstance(d, list):
                    tree_reqs.insert("", tk.END, values=(d[0], d[1] if len(d) > 1 else "", d[2] if len(d) > 2 else "", d[5] if len(d) > 5 else ""))
                elif isinstance(d, dict):
                    tree_reqs.insert("", tk.END, values=(r_id, d.get("part_code", ""), d.get("mag_name", ""), ""))

        reload_reqs()

        def process_req(accept=True):
            sel = tree_reqs.selection()
            if not sel:
                return
            req_id, p_code, mag_n, _ = tree_reqs.item(sel[0], "values")
            if accept and self.is_online:
                self._undo_issue_document(req_id, p_code, "", parent=win,
                                          on_done=lambda: (reload_reqs(), self.start_refresh_data()))
                return
            self.db.get("cofniecia_requests", {}).pop(req_id, None)
            save_local_db(self.db)
            reload_reqs()
            self.start_refresh_data()

        r_btns = tb.Frame(tab_reqs)
        r_btns.pack(pady=6)
        tb.Button(r_btns, text="Zaakceptuj i przywróć stan", command=lambda: process_req(True), bootstyle="success").pack(side=tk.LEFT, padx=8)
        tb.Button(r_btns, text="Odrzuć wniosek", command=lambda: process_req(False), bootstyle="danger").pack(side=tk.LEFT, padx=8)

        # 2. Baza Zamienników (kolumna J)
        tab_cat = tb.Frame(nb, padding=8)
        nb.add(tab_cat, text="Katalog Zamienników (Kolumna J)")
        tree_cat = tb.Treeview(tab_cat, columns=("Kod", "Nazwa", "Zamiennik"), show="headings")
        for c in ("Kod", "Nazwa", "Zamiennik"):
            tree_cat.heading(c, text=c)
        tree_cat.pack(fill=tk.BOTH, expand=True, pady=6)

        for r in self.arkusz1_data[1:]:
            if len(r) >= 2:
                tree_cat.insert("", tk.END, values=(r[0], r[1], r[9] if len(r) > 9 else ""))

        def edit_zam():
            sel = tree_cat.selection()
            if not sel:
                return
            vals = tree_cat.item(sel[0], "values")
            new_z = simpledialog.askstring("Zamiennik", f"Kod zamiennika dla {vals[0]}:", initialvalue=vals[2], parent=win)
            if new_z is not None:
                for i, r in enumerate(self.arkusz1_data):
                    if r and r[0] == vals[0]:
                        if self.is_online and self.ws_arkusz1:
                            self.ws_arkusz1.update_cell(i + 1, 10, new_z.strip())
                        while len(r) < 10:
                            r.append("")
                        r[9] = new_z.strip()
                        break
                tree_cat.item(sel[0], values=(vals[0], vals[1], new_z.strip()))

        tb.Button(tab_cat, text="Edytuj kod zamiennika", command=edit_zam, bootstyle="info").pack(pady=6)

        # 3. Konserwacja
        tab_cfg = tb.Frame(nb, padding=15)
        nb.add(tab_cfg, text="Konserwacja i Backup")
        tb.Button(tab_cfg, text="Wymuś synchronizację kolejki Offline", command=lambda: threading.Thread(target=self.sync_offline_data, daemon=True).start(), bootstyle="primary").pack(pady=10)
        tb.Button(tab_cfg, text="Eksportuj kopię bazy (.json)", command=lambda: shutil.copyfile(LOCAL_DB_FILE, filedialog.asksaveasfilename(defaultextension=".json") or LOCAL_DB_FILE), bootstyle="success").pack(pady=10)
    
        tb.Button(tab_cfg, text="Dziennik uprawnień i zmian ról (z filtrami)...", command=self.open_permissions_journal, bootstyle="info").pack(pady=4)
        tb.Button(tab_cfg, text="Zmień hasło administratora...", command=lambda: self._change_admin_password(parent=win), bootstyle="warning").pack(pady=4)

    def _build_admin_users_tab(self, nb, win):
        tab_users = tb.Frame(nb, padding=8)
        nb.add(tab_users, text="Użytkownicy i Role")

        cols = ("Użytkownik", "Rola", "PIN", "Aktywny", "Ważne do", "Ukryte zakładki (admin)")
        tree = tb.Treeview(tab_users, columns=cols, show="headings")
        for c, w in zip(cols, [140, 220, 80, 80, 110, 240]):
            tree.heading(c, text=c)
            tree.column(c, width=w, anchor="w" if c == "Ukryte zakładki (admin)" else "center")
        sb = tb.Scrollbar(tab_users, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.LEFT, fill=tk.Y)

        def reload_users():
            tree.delete(*tree.get_children())
            for name in sorted(self.users):
                u = self.users[name]
                tree.insert("", tk.END, iid=name, values=(
                    name, role_label(u.get("role", "gosc")), u.get("pin", ""),
                    u.get("active", "TAK"), u.get("valid_until", "") or "-",
                    u.get("hidden_tabs", "") or "-"))

        def selected_user():
            sel = tree.selection()
            return sel[0] if sel else None

        def add_user():
            name = simpledialog.askstring("Nowy użytkownik", "Nazwa użytkownika (z listy PRACOWNICY):", parent=win)
            if not name or not name.strip():
                return
            name = name.strip()
            if name in self.users:
                return messagebox.showwarning("Istnieje", f"Użytkownik '{name}' już istnieje.", parent=win)
            role = self._ask_role(win, "magazynier")
            if role is None:
                return
            pin = simpledialog.askstring("Nowy użytkownik", f"PIN dla {name}:", show="*", parent=win) or ""
            self.users[name] = {
                "user": name, "pin": pin, "role": role, "hidden_tabs": "",
                "active": "TAK", "valid_until": "",
                "changed": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "changed_by": self.current_user or "?",
            }
            self.save_users_to_cloud(reason=f"dodano użytkownika {name} ({role})")
            self.log_permissions_change("DODANIE_UZYTKOWNIKA", name, None, {"role": role, "pin": pin})
            reload_users()

        def remove_user():
            name = selected_user()
            if not name:
                return messagebox.showinfo("Usuwanie", "Zaznacz użytkownika na liście.", parent=win)
            u = self.users.get(name, {})
            if u.get("role") == "admin" and self._count_active_admins() <= 1:
                return messagebox.showerror("Blokada", "Nie można usunąć ostatniego administratora.\nNajpierw nadaj rolę admin innemu użytkownikowi.", parent=win)
            if not messagebox.askyesno("Usuwanie", f"Usunąć użytkownika '{name}'?", parent=win):
                return
            before = dict(u)
            self.users.pop(name, None)
            self.db.get("user_hidden_tabs", {}).pop(name, None)
            self.save_users_to_cloud(reason=f"usunięto użytkownika {name}")
            self.log_permissions_change("USUNIECIE_UZYTKOWNIKA", name, before, None)
            reload_users()

        def change_role():
            name = selected_user()
            if not name:
                return messagebox.showinfo("Rola", "Zaznacz użytkownika na liście.", parent=win)
            u = self.users.get(name, {})
            new_role = self._ask_role(win, u.get("role", "gosc"))
            if new_role is None or new_role == u.get("role"):
                return
            if u.get("role") == "admin" and new_role != "admin" and self._count_active_admins() <= 1:
                return messagebox.showerror("Blokada", "Nie można zdegradować ostatniego administratora.", parent=win)
            before = dict(u)
            u["role"] = new_role
            u["changed"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            u["changed_by"] = self.current_user or "?"
            self.save_users_to_cloud(reason=f"zmiana roli {name}: {before.get('role')} -> {new_role}")
            self.log_permissions_change("ZMIANA_ROLI", name, {"role": before.get("role")}, {"role": new_role})
            reload_users()

        def change_pin():
            name = selected_user()
            if not name:
                return messagebox.showinfo("PIN", "Zaznacz użytkownika na liście.", parent=win)
            pin = simpledialog.askstring("PIN", f"Nowy PIN dla {name}:", show="*", parent=win)
            if pin is None:
                return
            before = {"pin": self.users[name].get("pin", "")}
            self.users[name]["pin"] = pin.strip()
            self.users[name]["changed"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            self.users[name]["changed_by"] = self.current_user or "?"
            self.save_users_to_cloud(reason=f"zmiana PIN-u {name}")
            self.log_permissions_change("ZMIANA_PINU", name, before, {"pin": "***"})
            reload_users()

        def toggle_active():
            name = selected_user()
            if not name:
                return messagebox.showinfo("Aktywność", "Zaznacz użytkownika na liście.", parent=win)
            u = self.users.get(name, {})
            if u.get("role") == "admin" and str(u.get("active", "TAK")).upper() in ("TAK", "TRUE", "1", "") and self._count_active_admins() <= 1:
                return messagebox.showerror("Blokada", "Nie można zablokować ostatniego administratora.", parent=win)
            before = dict(u)
            u["active"] = "NIE" if str(u.get("active", "TAK")).upper() in ("TAK", "TRUE", "1", "") else "TAK"
            u["changed"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            u["changed_by"] = self.current_user or "?"
            self.save_users_to_cloud(reason=f"aktywność {name}: {u['active']}")
            self.log_permissions_change("AKTYWNOSC_KONTA", name, {"active": before.get("active")}, {"active": u["active"]})
            reload_users()

        def set_expiry():
            name = selected_user()
            if not name:
                return messagebox.showinfo("Ważność", "Zaznacz użytkownika na liście.", parent=win)
            vu = simpledialog.askstring(
                "Ważność konta",
                f"Data wygaśnięcia konta {name} (RRRR-MM-DD, puste = bez terminu):",
                parent=win)
            if vu is None:
                return
            vu = vu.strip()
            if vu:
                try:
                    datetime.strptime(vu[:10], "%Y-%m-%d")
                except Exception:
                    return messagebox.showerror("Ważność", "Nieprawidłowy format daty (użyj RRRR-MM-DD).", parent=win)
            before = dict(self.users[name])
            self.users[name]["valid_until"] = vu
            self.users[name]["changed"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            self.users[name]["changed_by"] = self.current_user or "?"
            self.save_users_to_cloud(reason=f"ważność konta {name}: {vu or 'bezterminowo'}")
            self.log_permissions_change("WAZNOSC_KONTA", name, {"valid_until": before.get("valid_until")}, {"valid_until": vu})
            reload_users()

        def edit_hidden_tabs():
            name = selected_user()
            if not name:
                return messagebox.showinfo("Zakładki", "Zaznacz użytkownika na liście.", parent=win)
            u = self.users.get(name, {})
            current = set(parse_tab_list(u.get("hidden_tabs", "")))
            dlg = tb.Toplevel(win)
            dlg.title(f"Ukryte zakładki — {name}")
            dlg.geometry("380x460")
            tb.Label(dlg, text="Zaznacz zakładki UKRYTE dla tego użytkownika (admin może je później przywrócić):",
                     wraplength=340, font=("Segoe UI", 9)).pack(anchor="w", padx=12, pady=(12, 4))
            vars_map = {}
            body = tb.Frame(dlg)
            body.pack(fill=tk.BOTH, expand=True, padx=12)
            for key in TAB_KEYS:
                var = tk.BooleanVar(value=key in current)
                vars_map[key] = var
                tb.Checkbutton(body, text=TAB_LABELS.get(key, key), variable=var).pack(anchor="w", pady=1)

            def save():
                before = u.get("hidden_tabs", "")
                new_hidden = [k for k, v in vars_map.items() if v.get()]
                u["hidden_tabs"] = ",".join(new_hidden)
                u["changed"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                u["changed_by"] = self.current_user or "?"
                self.save_users_to_cloud(reason=f"ukryte zakładki {name}: {u['hidden_tabs'] or 'brak'}")
                self.log_permissions_change("UKRYTE_ZAKLADKI", name, before, u["hidden_tabs"])
                reload_users()
                dlg.destroy()

            tb.Button(dlg, text="Zapisz", command=save, bootstyle="success").pack(pady=10)

        btns = tb.Frame(tab_users)
        btns.pack(side=tk.BOTTOM, fill=tk.X, pady=(6, 0))
        for label, cmd, style in (
            ("Dodaj użytkownika", add_user, "success"),
            ("Usuń użytkownika", remove_user, "danger-outline"),
            ("Zmień rolę", change_role, "primary"),
            ("Zmień PIN", change_pin, "secondary"),
            ("Zablokuj / odblokuj", toggle_active, "warning-outline"),
            ("Ważność konta (tymczasowe)", set_expiry, "secondary-outline"),
            ("Ukryj / przywróć zakładki", edit_hidden_tabs, "info-outline"),
            ("Odśwież z arkusza", lambda: (self.load_users_from_cloud(), reload_users()), "secondary-outline"),
        ):
            tb.Button(btns, text=label, command=cmd, bootstyle=style).pack(side=tk.LEFT, padx=3)
        reload_users()

    def _ask_role(self, parent, default_role):
        dlg = tb.Toplevel(parent)
        dlg.title("Wybór roli")
        dlg.geometry("460x400")
        dlg.transient(parent)
        dlg.grab_set()
        tb.Label(dlg, text="Wybierz rolę użytkownika:", font=("Segoe UI", 10, "bold")).pack(pady=(12, 4))
        var = tk.StringVar(value=default_role if default_role in ROLES else "gosc")
        role_desc = {
            "admin": "wszystkie uprawnienia, zarządzanie użytkownikami",
            "office_worker": "biuro: bez Remanentu, Wymaganych i Historii; ma Cofnij; bez edycji/usuwania części",
            "magazynier": "wydania, przyjęcia, stany, remanent, zakupy, raporty",
            "serwisant": "przyjęcia i wydania + stan tylko do odczytu, rezerwacje",
            "szef": "podgląd wszystkiego + generowanie dokumentów, zero zapisu",
            "kierownik_magazynu": "zatwierdza cofnięcia, konflikty, różnice; edycja i usuwanie części",
            "ksiegowosc": "Proformy & Dokumenty, rozliczanie FV, raporty odczyt",
            "wycenowiec": "wyceniarka, oferty PDF, mail Panasonic, historia cen",
            "zakupiec": "Wymagane & Zakupy, ceny kupna, stan tylko do odczytu",
            "audytor": "tylko odczyt: historia, raporty, kontrola, dziennik",
            "liczacy_remanent": "tylko skanowanie w Remanencie, tryb na ślepo, konto tymczasowe",
            "gosc": "Dashboard i stan tylko do odczytu",
        }
        for key in ROLE_ORDER:
            desc = role_desc.get(key, "")
            rb = tb.Radiobutton(dlg, text=f"{ROLES[key]['label']} — {desc}" if desc else ROLES[key]["label"],
                                value=key, variable=var, bootstyle="info")
            rb.pack(anchor="w", padx=16, pady=1)
        result = {"role": None}

        def ok():
            result["role"] = var.get()
            dlg.destroy()

        tb.Button(dlg, text="OK", command=ok, bootstyle="success").pack(pady=8)
        dlg.wait_window()
        return result["role"]

    # =========================================================================
    # ZAKŁADKA 3: PRZYJĘCIA, NOWE CZĘŚCI & PRZESUNIĘCIA MIĘDZYMAGAZYNOWE
    # =========================================================================
    def build_tab_przyjecia(self):
        top_box = tb.Labelframe(self.tab_przyjecia, text=" Przyjęcie Towaru na Magazyn ", padding=12, bootstyle="success")
        top_box.pack(fill=tk.X, pady=(0, 8))

        r1 = tb.Frame(top_box)
        r1.pack(fill=tk.X, pady=4)

        tb.Label(r1, text="Część (Kod / Nazwa):", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(0, 6))
        self.search_combo_prz = tb.Combobox(r1, width=48, font=("Segoe UI", 10))
        self.search_combo_prz.pack(side=tk.LEFT, padx=(0, 10))
        LiveSearchComboboxHelper(self.search_combo_prz, lambda: self.parts_list)
        self.search_combo_prz.bind("<Return>", self._prz_enter_scan)

        tb.Label(r1, text="Magazyn docelowy:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(5, 6))
        self.prz_mag_var = tk.StringVar(value="ILOŚĆ_MAGAZYN")
        self._prz_auto_code = None
        self.prz_mag_combo = tb.Combobox(
            r1, textvariable=self.prz_mag_var, values=list(WAREHOUSES.keys()), width=18, state="readonly"
        )
        self.prz_mag_combo.pack(side=tk.LEFT, padx=(0, 10))
        self.search_combo_prz.bind("<<ComboboxSelected>>", self.on_prz_part_selected)

        tb.Label(r1, text="Ilość (+):", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(5, 4))
        self.prz_qty_var = tk.IntVar(value=1)
        tb.Spinbox(r1, from_=1, to=9999, textvariable=self.prz_qty_var, width=7).pack(side=tk.LEFT)

        tb.Label(r1, text=tr("res.repair_nr"), font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(12, 4))
        self.prz_repair_var = tk.StringVar(value="")
        tb.Entry(r1, textvariable=self.prz_repair_var, width=14).pack(side=tk.LEFT)

        r2 = tb.Frame(top_box)
        r2.pack(fill=tk.X, pady=6)

        tb.Button(r2, text="+ Dodaj zupełnie nową kartotekę części do Arkusz1", command=self.open_add_new_part_dialog, bootstyle="info-outline").pack(side=tk.LEFT)
        self.prz_print_label_var = tk.BooleanVar(value=False)
        tb.Checkbutton(r2, text="Drukuj etykietę", variable=self.prz_print_label_var,
                       bootstyle="info-round-toggle").pack(side=tk.LEFT, padx=(12, 4))
        self.prz_label_qty_var = tk.IntVar(value=1)
        tb.Label(r2, text="Liczba:").pack(side=tk.LEFT, padx=(0, 4))
        tb.Spinbox(r2, from_=1, to=999, textvariable=self.prz_label_qty_var, width=5).pack(side=tk.LEFT)

        self.btn_refresh_prz = tb.Button(r2, text="Odśwież", command=self.start_refresh_data, bootstyle="secondary-outline")
        self.btn_refresh_prz.pack(side=tk.RIGHT, padx=4)

        tb.Button(r2, text="Zatwierdź Przyjęcie", command=self.submit_przyjecie, bootstyle="success", padding=(14, 6)).pack(side=tk.RIGHT, padx=6)

        r3 = tb.Frame(top_box)
        r3.pack(fill=tk.X, pady=(4, 0))
        tb.Checkbutton(
            r3, text="Tryb skanowania ciągłego (skan → Enter → następny kod)",
            variable=self.continuous_scan_var, bootstyle="info-round-toggle",
        ).pack(side=tk.LEFT)
        tb.Button(r3, text="Kosz dokumentu (wiele pozycji naraz)", command=self.open_doc_basket, bootstyle="warning-outline").pack(side=tk.LEFT, padx=10)
        tb.Button(r3, text="Kreator przyjęcia (podpowiedź STOK/MAGAZYN)", command=self.open_prz_kreator, bootstyle="success-outline").pack(side=tk.LEFT)
        tb.Button(r3, text="Szybkie przesunięcie X → Y", command=self.open_quick_transfer, bootstyle="success-outline").pack(side=tk.LEFT, padx=10)

        # Sugerowane przesunięcia z Magazynu Głównego na STOK
        trans_box = tb.Labelframe(
            self.tab_przyjecia,
            text=" Sugerowane Przesunięcia (Uzupełnienie STOKU z Magazynu Głównego / S2I3 / SPR) ",
            padding=10,
            bootstyle="warning",
        )
        trans_box.pack(fill=tk.BOTH, expand=True)

        t_cols = ("Kod", "Nazwa części", "STOK akt.", "Wymagane", "Brak na STOK", "Dostępne MAG", "Dostępne S2I3", "Sugerowane przesunięcie")
        self.tree_transfers = tb.Treeview(trans_box, columns=t_cols, show="headings", height=13)
        t_widths = [130, 310, 80, 85, 95, 95, 95, 160]
        for c, w in zip(t_cols, t_widths):
            self.tree_transfers.heading(c, text=c)
            self.tree_transfers.column(c, width=w, anchor="w" if c == "Nazwa części" else "center")

        sb_t = tb.Scrollbar(trans_box, orient="vertical", command=self.tree_transfers.yview)
        self.tree_transfers.configure(yscrollcommand=sb_t.set)
        self.tree_transfers.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_t.pack(side=tk.RIGHT, fill=tk.Y)

        t_btn_bar = tb.Frame(self.tab_przyjecia, padding=(0, 6))
        t_btn_bar.pack(fill=tk.X)
        tb.Button(
            t_btn_bar,
            text="Wykonaj zaznaczone przesunięcie na STOK",
            command=self.execute_selected_transfer,
            bootstyle="warning",
        ).pack(side=tk.LEFT, padx=4)
        tb.Button(t_btn_bar, text="Szybkie przesunięcie między magazynami (X → Y)", command=self.open_quick_transfer, bootstyle="success-outline").pack(side=tk.LEFT, padx=10)

    def _sync_prz_warehouse_auto(self, clean_code: str, info: dict):
        if not hasattr(self, "prz_mag_var") or not info:
            return
        if getattr(self, "_prz_auto_code", None) == clean_code:
            return
        self.prz_mag_var.set(default_receipt_warehouse(info))
        self._prz_auto_code = clean_code

    def on_prz_part_selected(self, event=None):
        raw = (self.search_combo_prz.get() or "").strip()
        if not raw:
            return
        _raw, clean, info = self.resolve_barcode(raw)
        if info:
            self._prz_auto_code = None
            self._sync_prz_warehouse_auto(clean, info)

    def submit_przyjecie(self):
        if not self._require_write("przyjecia", "przyjęcia towaru"):
            return
        raw_sel = self.search_combo_prz.get().strip()
        if not raw_sel:
            return messagebox.showwarning("Brak części", "Wybierz część do przyjęcia.")

        raw_code, clean_code, part_info = self.resolve_barcode(raw_sel)
        if not part_info:
            return messagebox.showwarning("Nieznana część", "Część nie istnieje w bazie. Dodaj ją najpierw przyciskiem '+ Dodaj nową kartotekę'.")

        self._sync_prz_warehouse_auto(clean_code, part_info)
        mag_name = self.prz_mag_var.get()
        if mag_name not in WAREHOUSES:
            return messagebox.showwarning("Przyjęcie", "Wybierz prawidłowy magazyn docelowy.")
        qty = max(1, _var_int(self.prz_qty_var, 1))
        doc_id = self.generate_next_id("PRZ")
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
        row_idx = part_info["row_index"]
        col_idx = WAREHOUSES[mag_name]["sheet_col"]
        issue_row = [doc_id, now_str, raw_code, part_info["name"], mag_name, qty]

        stocks_before = dict(part_info.get("stocks", {}))
        expected_before = stocks_before.get(mag_name, 0)
        part_info.setdefault("stocks", {})[mag_name] = expected_before + qty

        op = {
            "type": "PRZYJECIE",
            "row_idx": row_idx,
            "col_idx": col_idx,
            "mag_name": mag_name,
            "qty": qty,
            "code": clean_code,
            "issue_data": issue_row,
            "stanowisko": self.get_operator_signature(),
            "expected": expected_before,
            "stocks_before": stocks_before,
        }
        self._queue_op_id(op)
        self.push_undo({"type": "PRZYJECIE", "op": dict(op), "local": dict(stocks_before), "code": clean_code})

        # ETAP 1 pkt 5: najpierw trwała kolejka, potem wysyłka w tle;
        # „Przyjęcie zapisane” dopiero po potwierdzeniu z chmury.
        self._run_cloud_op(
            op, self._apply_cloud_receipt,
            on_success=lambda: self.show_toast(
                "Przyjęcie zapisane", f"{doc_id}: +{qty} szt. na {mag_name}", "success"),
            on_conflict=lambda: self.notify_conflict(
                "Konflikt stanu — przyjęcie NIE zapisane w chmurze",
                f"Dokument {doc_id} ({clean_code} +{qty}): stan w chmurze różni się od oczekiwanego. "
                "Lokalna zmiana pozostała, operacja czeka na decyzję w konfliktach."),
            on_error=lambda e: self.show_toast(
                "Oczekuje na synchronizację", f"{doc_id} zapisane lokalnie; wysyłka do chmury w tle.",
                "warning", duration=4000),
        )

        if self.prz_print_label_var.get():
            self._print_receipt_labels(clean_code, part_info, mag_name, _var_int(self.prz_label_qty_var, 1))

        pv_repair = (self.prz_repair_var.get() or "").strip() if hasattr(self, "prz_repair_var") else ""
        if pv_repair:
            self._create_reservation(clean_code, part_info["name"], pv_repair, qty, mag_name)
            self.prz_repair_var.set("")

        self.search_combo_prz.set("")
        self.prz_qty_var.set(1)
        self.refresh_stan_magazynowy()
        self.populate_transfers()
        self.refresh_dashboard()

        if self.continuous_scan_var.get():
            self._ui_after(50, lambda: (self.search_combo_prz.focus_set(), self.search_combo_prz.set("")))

    def open_add_new_part_dialog(self):
        if not self._require_perm("edit_part", "dodawania nowych części", "stan"):
            return
        win = tb.Toplevel(self)
        win.title("Nowa kartoteka części w Arkusz1")
        win.geometry("460x360")
        win.grab_set()

        fields = {}
        labels = [
            ("code", "Kod kreskowy / katalogowy *:"),
            ("name", "Nazwa części *:"),
            ("stok", "Ilość początkowa STOK:"),
            ("mag", "Ilość początkowa MAGAZYN:"),
            ("loc", "Lokalizacja (regał/półka):"),
            ("req", "Wymagane minimum na STOK:"),
            ("req_s2", "Wymagane minimum na S2I3 (Stok 2/3):"),
        ]
        for key, lbl in labels:
            row = tb.Frame(win)
            row.pack(fill="x", padx=15, pady=5)
            tb.Label(row, text=lbl, width=25).pack(side="left")
            ent = tb.Entry(row)
            ent.pack(side="left", fill="x", expand=True)
            fields[key] = ent

        def save_new():
            code = fields["code"].get().strip()
            name = fields["name"].get().strip()
            if not code or not name:
                return messagebox.showwarning("Brak danych", "Kod oraz nazwa części są wymagane.")
            clean_code = norm_code(code)
            if clean_code in self.products_db:
                return messagebox.showerror("Duplikat", "Część o takim kodzie już istnieje w bazie!")

            stok_q = self.get_safe_int(fields["stok"].get())
            mag_q = self.get_safe_int(fields["mag"].get())
            loc_str = fields["loc"].get().strip()
            req_q = self.get_safe_int(fields["req"].get())
            req_s2_q = self.get_safe_int(fields["req_s2"].get())
            now_str = datetime.now().strftime("%Y-%m-%d %H:%M")

            loc_json = json.dumps({"ILOŚĆ_STOK": loc_str}, ensure_ascii=False) if loc_str else ""
            new_row = [code, name, stok_q, mag_q, 0, 0, "", now_str, loc_json, ""]

            # ETAP 1 pkt 4+5: nowa część NIE czeka w buforze — operacja PART_APPEND
            # trafia do trwałej kolejki i jest wysyłana od razu (append_row w tle,
            # bez buforowania); przy braku sieci czeka w kolejce do synchronizacji.
            self._run_cloud_op(
                {
                    "type": "PART_APPEND",
                    "row": list(new_row),
                    "code": clean_code,
                    "name": name,
                    "stanowisko": self.get_operator_signature(),
                },
                self._apply_cloud_part_append,
                on_error=lambda e: self.log_error(f"Nowa część {clean_code}: {e or 'tryb offline'} — operacja w kolejce"),
            )

            stocks_local = {"ILOŚĆ_STOK": stok_q, "ILOŚĆ_MAGAZYN": mag_q, "ILOŚĆ_S2I3": 0, "ILOŚĆ_SPR": 0}
            self.products_db[clean_code] = {
                "name": name,
                "stocks": stocks_local,
                "locations": self._parse_locations(loc_json),
                "row_index": -1,
                "cost": 0.0,
                "net": 0.0,
                "gross": 0.0,
                "alts": [],
                "zamiennik": "",
            }
            self.parts_list.append(f"{code} | {name}")
            self.arkusz1_data.append(list(new_row))
            sqlite_upsert_part(clean_code, self.products_db[clean_code], req_stok=req_q)

            self._set_required_stock_value(code, req_q, part_name=name, sync_cloud=True)
            self._set_required_stock_value(code, req_s2_q, part_name=name, sync_cloud=True, wh_key="ILOŚĆ_S2I3")

            win.destroy()
            self.start_refresh_data()
            self.show_toast("Dodano część", f"Utworzono kartotekę: {code}", "success")
            if messagebox.askyesno("Etykieta", f"Wydrukować etykietę dla nowej części {code}?"):
                self._ui_after(600, lambda: self.open_brother_label_dialog(prefill_code=code))

        tb.Button(win, text="Zapisz w bazie", command=save_new, bootstyle="success").pack(pady=15)

    def populate_transfers(self):
        if not hasattr(self, "tree_transfers"):
            return
        rows = []
        for code, info in self.products_db.items():
            req = self.stok_wymagane_dict.get(code, self.stock_limits.get(code, {}).get("ILOŚĆ_STOK", 0))
            if req <= 0:
                continue
            st = info.get("stocks", {})
            stok_cur = st.get("ILOŚĆ_STOK", 0)
            if stok_cur < req:
                deficit = req - stok_cur
                mag_av = st.get("ILOŚĆ_MAGAZYN", 0)
                s2_av = st.get("ILOŚĆ_S2I3", 0)
                if mag_av > 0:
                    sug = f"Z MAGAZYN: {min(deficit, mag_av)} szt."
                elif s2_av > 0:
                    sug = f"Z S2I3: {min(deficit, s2_av)} szt."
                else:
                    sug = "BRAK ZAPASU (Zamów)"
                rows.append((code, (code, info["name"], stok_cur, req, deficit, mag_av, s2_av, sug), ()))
        self._sync_tree_rows(self.tree_transfers, rows)

    def execute_selected_transfer(self):
        sel = self.tree_transfers.selection()
        if not sel:
            return messagebox.showinfo("Wybór", "Zaznacz pozycję na liście sugerowanych przesunięć.")
        vals = self.tree_transfers.item(sel[0], "values")
        code, name, stok_cur, req, deficit, mag_av, s2_av, _ = vals
        stok_cur, req, deficit, mag_av, s2_av = int(stok_cur), int(req), int(deficit), int(mag_av), int(s2_av)

        src_wh = "ILOŚĆ_MAGAZYN" if mag_av > 0 else ("ILOŚĆ_S2I3" if s2_av > 0 else None)
        if not src_wh:
            return messagebox.showwarning("Brak towaru", "Brak wolnego zapasu na MAGAZYN i S2I3 do przesunięcia.")

        av = mag_av if src_wh == "ILOŚĆ_MAGAZYN" else s2_av
        move_qty = simpledialog.askinteger(
            "Przesunięcie na STOK",
            f"Część: {name} ({code})\nŹródło: {src_wh} (dostępne: {av} szt.)\nIle sztuk przenieść na ILOŚĆ_STOK?",
            initialvalue=min(deficit, av),
            minvalue=1,
            maxvalue=av,
        )
        if not move_qty:
            return

        info = self.products_db.get(code)
        if not info:
            return
        current_av = self.get_safe_int(info.get("stocks", {}).get(src_wh, 0))
        if move_qty > current_av:
            return messagebox.showwarning("Brak towaru", f"Na {src_wh} jest tylko {current_av} szt.", parent=self)
        info["stocks"][src_wh] -= move_qty
        info["stocks"]["ILOŚĆ_STOK"] += move_qty

        doc_id = self.generate_next_id("PRZES")
        op = {
            "type": "PRZESUNIECIE",
            "row_idx": info.get("row_index", -1),
            "col_from": WAREHOUSES[src_wh]["sheet_col"],
            "col_to": WAREHOUSES["ILOŚĆ_STOK"]["sheet_col"],
            "qty": move_qty,
            "code": code,
            "name": name,
            "doc_id": doc_id,
            "from_wh": src_wh,
            "to_wh": "ILOŚĆ_STOK",
            "expected": (mag_av if src_wh == "ILOŚĆ_MAGAZYN" else s2_av) + self.get_safe_int(info["stocks"].get("ILOŚĆ_STOK", 0)) - move_qty,
            "stanowisko": self.get_operator_signature(),
        }
        self._queue_op_id(op)
        self.push_undo({"type": "PRZESUNIECIE", "op": op, "code": code})

        # ETAP 1 pkt 5: najpierw trwała kolejka, potem wysyłka w tle
        # (wpis historii zapisuje się przy potwierdzeniu w _apply_cloud_transfer).
        self._run_cloud_op(
            op, self._apply_cloud_transfer,
            on_error=lambda e: self.log_error(f"Przesunięcie STOK {doc_id}: {e or 'tryb offline'} — operacja w kolejce"),
        )

        self.populate_transfers()
        self.refresh_stan_magazynowy()
        self.refresh_dashboard()
        self.show_toast("Przesunięto towar", f"{code}: +{move_qty} szt. na STOK", "success")

    # =========================================================================
    # ZAKŁADKA 4: STAN MAGAZYNOWY & ETYKIETY BROTHER QL-600 (DK-22212)
    # =========================================================================
    def build_tab_stan(self):
        top_bar = tb.Frame(self.tab_stan, padding=(0, 4))
        top_bar.pack(fill=tk.X, pady=(0, 6))

        tb.Label(top_bar, text="Filtruj (Kod / Nazwa / Lokalizacja):", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(0, 6))
        self.stan_search_var = tk.StringVar()
        self.stan_search_var.trace_add("write", lambda *_: self.refresh_stan_magazynowy())
        tb.Entry(top_bar, textvariable=self.stan_search_var, width=36).pack(side=tk.LEFT, padx=(0, 10))

        self.stan_only_deficits_var = tk.BooleanVar(value=False)
        tb.Checkbutton(
            top_bar,
            text="Tylko braki poniżej minimum STOK",
            variable=self.stan_only_deficits_var,
            command=self.refresh_stan_magazynowy,
            bootstyle="danger-round-toggle",
        ).pack(side=tk.LEFT, padx=8)
        
        self.stan_hide_zero_var = tk.BooleanVar(value=False)
        tb.Checkbutton(
            top_bar,
            text="Schowaj produkty ze stanem 0",
            variable=self.stan_hide_zero_var,
            command=self.refresh_stan_magazynowy,
            bootstyle="secondary-round-toggle",
        ).pack(side=tk.LEFT, padx=8)

        tb.Button(
            top_bar,
            text="Drukuj etykietę Brother QL-600 (DK-22212)",
            command=self.open_brother_label_dialog,
            bootstyle="primary",
        ).pack(side=tk.RIGHT, padx=4)
        
        tb.Button(
            top_bar,
            text="Usuń część",
            command=self.delete_part,
            bootstyle="danger-outline",
        ).pack(side=tk.RIGHT, padx=4)

        tb.Button(
            top_bar,
            text="Edytuj część",
            command=self.edit_part,
            bootstyle="success-outline",
        ).pack(side=tk.RIGHT, padx=4)
        
        tb.Button(
            top_bar,
            text="Edytuj Lokalizacje",
            command=self.edit_selected_stan_locations,
            bootstyle="info-outline",
        ).pack(side=tk.RIGHT, padx=4)

        tb.Button(
            top_bar,
            text="Zamienniki",
            command=self.edit_selected_stan_alt_codes,
            bootstyle="secondary-outline",
        ).pack(side=tk.RIGHT, padx=4)

        tb.Button(
            top_bar,
            text="Edytuj Minimum STOK",
            command=self.edit_selected_stan_required,
            bootstyle="warning-outline",
        ).pack(side=tk.RIGHT, padx=4)

        tb.Button(
            top_bar,
            text="Edytuj Minimum S2I3",
            command=self.edit_selected_stan_required_s2i3,
            bootstyle="warning-outline",
        ).pack(side=tk.RIGHT, padx=4)

        cols = ("Kod", "Nazwa części", "STOK", "MAGAZYN", "S2I3", "SPR", "SUMA", "Wym. STOK", "Lokalizacje", "Zamienniki", "Wym. S2I3", "DEMOBIL")
        self.tree_stan = tb.Treeview(self.tab_stan, columns=cols, show="headings", height=22)
        widths = [130, 300, 70, 85, 70, 70, 75, 85, 210, 150, 80, 80]
        for c, w in zip(cols, widths):
            self.tree_stan.heading(c, text=c, command=lambda col=c: self.sort_stan_column(col))
            self.tree_stan.column(c, width=w, anchor="w" if c in ("Nazwa części", "Lokalizacje", "Zamienniki") else "center")

        sb = tb.Scrollbar(self.tab_stan, orient="vertical", command=self.tree_stan.yview)
        self.tree_stan.configure(yscrollcommand=sb.set)
        self.tree_stan.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree_stan.bind("<Double-1>", lambda e: self.open_part_card(
            self.tree_stan.item(self.tree_stan.selection()[0], "values")[0]) if self.tree_stan.selection() else None)

    def sort_stan_column(self, col):
        reverse = self.stan_sort_state.get(col, False)
        items = [(self.tree_stan.set(k, col), k) for k in self.tree_stan.get_children("")]
        try:
            items.sort(key=lambda t: float(t[0]), reverse=reverse)
        except (ValueError, TypeError):
            items.sort(key=lambda t: str(t[0]).lower(), reverse=reverse)
        for idx, (_, k) in enumerate(items):
            self.tree_stan.move(k, "", idx)
        self.stan_sort_state[col] = not reverse
        self.stan_sort_column = col
        self.stan_sort_reverse = reverse

    def _sync_tree_rows(self, tree, rows):
        existing = {str(iid) for iid in tree.get_children()}
        desired = []
        for iid, values, tags in rows:
            iid = str(iid)
            desired.append(iid)
            if iid in existing:
                tree.item(iid, values=values, tags=tags)
                existing.discard(iid)
            else:
                tree.insert("", tk.END, iid=iid, values=values, tags=tags)
        for iid in existing:
            tree.delete(iid)

        sort_col = getattr(self, "stan_sort_column", None)
        if tree is getattr(self, "tree_stan", None) and sort_col:
            reverse = getattr(self, "stan_sort_reverse", False)
            try:
                desired.sort(key=lambda iid: float(tree.set(iid, sort_col)), reverse=reverse)
            except (ValueError, TypeError):
                desired.sort(key=lambda iid: str(tree.set(iid, sort_col)).lower(), reverse=reverse)
        move = getattr(tree, "move", None)
        if move:
            for idx, iid in enumerate(desired):
                move(iid, "", idx)

    def refresh_stan_magazynowy(self):
        if not hasattr(self, "tree_stan"):
            return
        query = self.stan_search_var.get().strip().lower() if hasattr(self, "stan_search_var") else ""
        only_def = self.stan_only_deficits_var.get() if hasattr(self, "stan_only_deficits_var") else False
        hide_zero = self.stan_hide_zero_var.get() if hasattr(self, "stan_hide_zero_var") else False
        
        rows = []
        for code, info in self.products_db.items():
            name = info.get("name", "")
            st = info.get("stocks", {})
            stok = st.get("ILOŚĆ_STOK", 0)
            mag = st.get("ILOŚĆ_MAGAZYN", 0)
            s2 = st.get("ILOŚĆ_S2I3", 0)
            spr = st.get("ILOŚĆ_SPR", 0)
            total = stok + mag + s2 + spr
            if hide_zero and total == 0:
                continue
            req = self.stok_wymagane_dict.get(code, self.stock_limits.get(code, {}).get("ILOŚĆ_STOK", 0))
            req_s2 = self.stok_wymagane_s2i3_dict.get(code, self.stock_limits.get(code, {}).get("ILOŚĆ_S2I3", 0))
            loc_disp = self._format_locations_display(info.get("locations", {}))

            if query:
                alt_hay = " ".join(info.get("alts", [])).lower()
                hay = f"{code} {name} {loc_disp} {alt_hay}".lower()
                if not all(t in hay for t in query.split()):
                    continue
            s2_deficit = req_s2 > 0 and self.get_safe_int(s2) < req_s2
            if only_def and not ((req > 0 and stok < req) or s2_deficit):
                continue

            tag = "neutral"
            if req > 0:
                if stok == 0:
                    tag = "brak"
                elif stok < req:
                    tag = "deficit"
                else:
                    tag = "ok"
            if s2_deficit and tag in ("neutral", "ok"):
                tag = "s2i3_deficit"

            dem = self.demobil_stock.get(code)
            dem_txt = (str(dem) if dem else "0") if self.ws_demobil_czesci else "-"
            rows.append((code, (code, name, stok, mag, s2, spr, total, req if req > 0 else "-", loc_disp, ", ".join(info.get("alts", [])), req_s2 if req_s2 > 0 else "-", dem_txt), (tag,)))
        self._sync_tree_rows(self.tree_stan, rows)

    def edit_selected_stan_required(self):
        sel = self.tree_stan.selection()
        if not sel:
            return messagebox.showinfo("Wybór", "Zaznacz część w tabeli stanu magazynowego.")
        vals = self.tree_stan.item(sel[0], "values")
        self.edit_required_stock_popup(vals[0], vals[1])

    def edit_selected_stan_required_s2i3(self):
        sel = self.tree_stan.selection()
        if not sel:
            return messagebox.showinfo("Wybór", "Zaznacz część w tabeli stanu magazynowego.")
        vals = self.tree_stan.item(sel[0], "values")
        self.edit_required_stock_popup(vals[0], vals[1], wh_key="ILOŚĆ_S2I3")

    def edit_selected_stan_locations(self):
        if not self._require_write("stan", "edycji lokalizacji"):
            return
        sel = self.tree_stan.selection()
        if not sel:
            return messagebox.showinfo("Wybór", "Zaznacz część w tabeli stanu magazynowego.")
        vals = self.tree_stan.item(sel[0], "values")
        self._open_multi_location_dialog(vals[0], on_save_callback=self.refresh_stan_magazynowy)

    def open_korekta_dialog(self, code: str):
        """ETAP 2: korekta ilości DOKUMENTEM KOREKTA z powodem — zamiast
        nadpisywania stanu przy edycji kartoteki."""
        code = norm_code(code)
        info = self.products_db.get(code)
        if not info:
            return messagebox.showwarning("Korekta", "Nie znaleziono części w kartotece.")
        win = tb.Toplevel(self)
        win.title(f"Korekta ilości — {code}")
        win.geometry("480x320")
        win.grab_set()
        tb.Label(win, text=f"{code} — {info.get('name', '')}", font=("Segoe UI", 10, "bold")).pack(pady=(12, 6))
        wh_var = tk.StringVar(value=list(WAREHOUSES.keys())[0])
        tb.Label(win, text="Magazyn:").pack(anchor="w", padx=14)
        tb.Combobox(win, textvariable=wh_var, values=list(WAREHOUSES.keys()),
                    state="readonly", width=22).pack(anchor="w", padx=14, pady=4)
        new_var = tk.StringVar(value="")
        tb.Label(win, text="Nowy stan (szt.):").pack(anchor="w", padx=14)
        tb.Entry(win, textvariable=new_var, width=12).pack(anchor="w", padx=14, pady=4)
        reason_var = tk.StringVar(value="")
        tb.Label(win, text="Powód korekty *:").pack(anchor="w", padx=14)
        tb.Entry(win, textvariable=reason_var, width=42).pack(anchor="w", padx=14, pady=4)

        def _save():
            reason = reason_var.get().strip()
            if not reason:
                return messagebox.showwarning("Korekta", "Podaj powód korekty.", parent=win)
            try:
                new_val = int(new_var.get().strip())
            except ValueError:
                return messagebox.showwarning("Korekta", "Nowy stan musi być liczbą całkowitą.", parent=win)
            wh = wh_var.get()
            cur = self.get_safe_int(info.get("stocks", {}).get(wh, 0))
            delta = new_val - cur
            if delta == 0:
                return messagebox.showinfo("Korekta", "Nowy stan jest taki sam jak obecny — nic do korekty.", parent=win)
            doc_id = self.generate_next_id("KOR")
            now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
            historia_row = [now_str, f"KOREKTA: {reason}", doc_id, code, info.get("name", ""),
                            wh, str(delta), str(new_val), self.get_operator_signature()]
            op = {
                "type": "KOREKTA", "code": code, "name": info.get("name", ""),
                "mag_name": wh, "qty": delta, "expected": cur, "doc_id": doc_id,
                "historia_row": historia_row, "stanowisko": self.get_operator_signature(),
            }
            info.setdefault("stocks", {})[wh] = new_val
            # ETAP 2: gdy Apps Script jest skonfigurowany, _run_cloud_op sam
            # przełączy zapis na _apply_cloud_via_apps_script (delta + op_id).
            self._run_cloud_op(
                op, self._apply_cloud_korekta,
                on_success=lambda: self.show_toast("Korekta zapisana", f"{code} {wh}: {cur} → {new_val} ({reason})", "success"),
                on_error=lambda e: self.show_toast("Oczekuje na synchronizację", f"Korekta {doc_id} zapisana lokalnie.", "warning"),
            )
            self.refresh_stan_magazynowy()
            win.destroy()

        tb.Button(win, text="Zapisz dokument KOREKTA", command=_save, bootstyle="success").pack(pady=14)

    def edit_part(self):
        if not self._require_perm("edit_part", "edycji części", "stan"):
            return
        sel = self.tree_stan.selection()
        if not sel:
            return messagebox.showinfo("Wybór", "Zaznacz część w tabeli stanu magazynowego, którą chcesz edytować.")
        vals = self.tree_stan.item(sel[0], "values")
        old_code = norm_code(vals[0])
        info = self.products_db.get(old_code)
        if not info:
            return

        win = tb.Toplevel(self)
        win.title(f"Edycja kartoteki części — {old_code}")
        win.geometry("490x480")
        win.grab_set()

        st = info.get("stocks", {})
        cur_req = self.stok_wymagane_dict.get(old_code, self.stock_limits.get(old_code, {}).get("ILOŚĆ_STOK", 0))
        cur_req_s2 = self.stok_wymagane_s2i3_dict.get(old_code, self.stock_limits.get(old_code, {}).get("ILOŚĆ_S2I3", 0))
        cur_loc = self._serialize_locations(info.get("locations", {}))

        fields = {}
        specs = [
            ("code", "Kod części *:", old_code),
            ("name", "Nazwa części *:", info.get("name", "")),
            ("stok", "Stan STOK (odczyt):", str(st.get("ILOŚĆ_STOK", 0))),
            ("mag", "Stan MAGAZYN (odczyt):", str(st.get("ILOŚĆ_MAGAZYN", 0))),
            ("s2i3", "Stan S2I3 (odczyt):", str(st.get("ILOŚĆ_S2I3", 0))),
            ("spr", "Stan SPR (odczyt):", str(st.get("ILOŚĆ_SPR", 0))),
            ("req", "Wymagane minimum STOK:", str(cur_req)),
            ("req_s2", "Wymagane minimum S2I3 (Stok 2/3):", str(cur_req_s2)),
            ("loc", "Lokalizacja (JSON / tekst):", cur_loc),
        ]
        for key, lbl, init_val in specs:
            r = tb.Frame(win)
            r.pack(fill="x", padx=15, pady=4)
            tb.Label(r, text=lbl, width=25).pack(side="left")
            ent = tb.Entry(r)
            ent.insert(0, init_val)
            if key in ("stok", "mag", "s2i3", "spr"):
                # ETAP 2: stany NIE są edytowane w kartotece — korekta tylko
                # dokumentem KOREKTA z powodem (przycisk poniżej).
                ent.config(state="readonly")
            ent.pack(side="left", fill="x", expand=True)
            fields[key] = ent
        tb.Label(win, text="Stany magazynowe zmienia się dokumentem KOREKTA z powodem (przycisk poniżej).",
                 bootstyle="secondary", wraplength=440, justify=tk.LEFT).pack(anchor="w", padx=15, pady=(4, 0))

        def save_edited():
            new_code = norm_code(fields["code"].get())
            new_name = fields["name"].get().strip()
            if not new_code or not new_name:
                return messagebox.showwarning("Błąd", "Kod oraz nazwa części nie mogą być puste.")
            if new_code != old_code and new_code in self.products_db:
                return messagebox.showerror("Duplikat", f"Kod '{new_code}' już istnieje w bazie!")

            # ETAP 2: edycja kartoteki NIE nadpisuje stanów — stany pozostają
            # bez zmian; ilości koryguje się osobnym dokumentem KOREKTA z powodem.
            new_stocks = dict(info.get("stocks", {}))
            new_req = self.get_safe_int(fields["req"].get())
            new_req_s2 = self.get_safe_int(fields["req_s2"].get())
            raw_loc_in = fields["loc"].get().strip()
            new_locs = self._parse_locations(raw_loc_in)
            serialized_loc = self._serialize_locations(new_locs)

            row_idx = info.get("row_index", -1)

            if self.is_online and self.ws_arkusz1 and row_idx > 0:
                try:
                    remote = self.gw.cell(self.ws_arkusz1, row_idx, 1)
                    remote_name = self.gw.cell(self.ws_arkusz1, row_idx, 2)
                    if norm_code(remote.value or "") == old_code and \
                       str(remote_name.value or "").strip() != str(info.get("name", "")).strip():
                        if not messagebox.askyesno(
                            "Zmiana równoczesna",
                            "Ta część została w międzyczasie zmieniona w chmurze przez inną osobę.\nNadpisać zmiany mimo to?",
                        ):
                            self.start_refresh_data()
                            return
                except Exception as e:
                    self.log_error(f"Ochrona równoczesnej edycji: {e}")

            journal_before = {
                "name": info.get("name", ""),
                "stocks": dict(info.get("stocks", {})),
                "locations": self._serialize_locations(info.get("locations", {})),
                "req": self.stok_wymagane_dict.get(old_code, 0),
            }
            updated_info = {
                "name": new_name,
                "stocks": new_stocks,
                "locations": new_locs,
                "row_index": row_idx,
                "cost": info.get("cost", 0.0),
                "net": info.get("net", 0.0),
                "gross": info.get("gross", 0.0),
            }

            if new_code != old_code:
                self.products_db.pop(old_code, None)
                sqlite_delete_part(old_code)
            self.products_db[new_code] = updated_info
            sqlite_upsert_part(new_code, updated_info, req_stok=new_req)
            self._set_required_stock_value(new_code, new_req, part_name=new_name, sync_cloud=True)
            self._set_required_stock_value(new_code, new_req_s2, part_name=new_name, sync_cloud=True, wh_key="ILOŚĆ_S2I3")

            if self.is_online and self.ws_arkusz1 and row_idx > 0:
                def _cloud_edit():
                    try:
                        with self.gsheets_lock:
                            # ETAP 2: kartoteka aktualizuje TYLKO kod i nazwę (A:B);
                            # kolumny stanów C:F nie są nadpisywane.
                            self.gw.retry(
                                self.ws_arkusz1.update,
                                values=[[new_code, new_name]],
                                range_name=f"A{row_idx}:B{row_idx}",
                            )
                            self.gw.retry(self.ws_arkusz1.update_cell, row_idx, 9, serialized_loc)
                    except Exception as e:
                        self.log_error(f"Blad edycji wiersza w Arkusz1: {e}")
                threading.Thread(target=_cloud_edit, daemon=True).start()

            self.add_journal_entry(old_code, "EDYCJA_CZESCI", journal_before, {
                "name": new_name, "stocks": new_stocks, "locations": serialized_loc, "req": new_req,
            })
            self.parts_list = [f"{c} | {inf['name']}" for c, inf in self.products_db.items()]
            self.log_operation("EDYCJA_CZESCI", f"{old_code} -> {new_code} ({new_name})")
            win.destroy()
            self.update_gui_after_refresh()
            self.show_toast("Zapisano zmiany", f"Zaktualizowano część {new_code}.", "success")

        tb.Button(win, text="Korekta ilości z powodem...", command=lambda: self.open_korekta_dialog(old_code),
                  bootstyle="warning-outline").pack(pady=(10, 2))
        tb.Button(win, text="Zapisz zmiany w kartotece", command=save_edited, bootstyle="success").pack(pady=14)

    def delete_part(self):
        if not self._require_perm("delete_part", "usuwania części", "stan"):
            return
        sel = self.tree_stan.selection()
        if not sel:
            return messagebox.showinfo("Wybór", "Zaznacz część w tabeli stanu magazynowego, którą chcesz usunąć.")
        vals = self.tree_stan.item(sel[0], "values")
        code = norm_code(vals[0])
        name = str(vals[1]).strip()

        if not messagebox.askyesno(
            "Potwierdzenie usunięcia",
            f"Czy na pewno trwale usunąć część z bazy?\n\nKod: {code}\nNazwa: {name}\n\nOperacja usunie wiersz z Arkusz1 oraz z lokalnej bazy SQLite.",
        ):
            return

        info = self.products_db.pop(code, None)
        self.stok_wymagane_dict.pop(code, None)
        self.stock_limits.pop(code, None)
        self.db["stock_limits"] = self.stock_limits
        save_local_db(self.db)
        sqlite_delete_part(code)

        if self.is_online and self.ws_arkusz1 and info and info.get("row_index", -1) > 0:
            def _cloud_del():
                try:
                    with self.gsheets_lock:
                        live_idx = self._find_row_by_code(code)
                        if not live_idx:
                            self.log_error(f"Usuwanie: kod {code} juz nie istnieje w Arkusz1 (usuniety przez kogos innego)")
                            self._ui_after(0, self.start_refresh_data)
                            return
                        remote = self.gw.cell(self.ws_arkusz1, live_idx, 1)
                        if norm_code(remote.value or "") != code:
                            self.log_error(f"Usuwanie: niezgodnosc kodu w wierszu {live_idx} ({remote.value} != {code})")
                            self._ui_after(0, self.start_refresh_data)
                            return
                        self.gw.retry(self.ws_arkusz1.delete_rows, live_idx)
                    self._ui_after(0, self.start_refresh_data)
                except Exception as e:
                    self.log_error(f"Blad usuwania wiersza z Arkusz1: {e}")
            threading.Thread(target=_cloud_del, daemon=True).start()

        self.parts_list = [f"{c} | {inf['name']}" for c, inf in self.products_db.items()]
        self.log_operation("USUNIECIE_CZESCI", f"Usunięto {code} ({name})")
        self.update_gui_after_refresh()
        self.show_toast("Usunięto część", f"Część {code} została usunięta z bazy.", "warning")

    def open_brother_label_dialog(self, prefill_code: str = ""):
        sel = self.tree_stan.selection()
        if sel:
            vals = self.tree_stan.item(sel[0], "values")
            kod, nazwa, loc_disp = str(vals[0]).strip(), str(vals[1]).strip(), str(vals[8]).strip()
        elif prefill_code:
            clean = norm_code(prefill_code)
            info = self.products_db.get(clean, {})
            kod = prefill_code
            nazwa = info.get("name", prefill_code)
            loc_disp = self._format_locations_display(info.get("locations", {}))
        else:
            return messagebox.showinfo("Wybór", "Zaznacz część w tabeli, aby wygenerować etykietę Brother QL-600 (62mm DK-22212).")

        if Image is None or ImageTk is None:
            return messagebox.showerror("Brak bibliotek", "Zainstaluj Pillow oraz python-barcode:\npip install Pillow python-barcode")

        templates = self.get_label_templates()
        clean = norm_code(kod)
        info = self.products_db.get(clean, {})
        zam = info.get("zamiennik", "")

        win = tb.Toplevel(self)
        win.title(f"Drukowanie etykiety Brother QL-600 (DK-22212) - {kod}")
        win.geometry("1060x800")

        var_tmpl = tk.StringVar(value=(templates[0].get("name", "") if templates else ""))
        var_mode = tk.StringVar(value=(templates[0].get("number_mode", "numer") if templates else "numer"))
        initial_template = dict(_default_label_layout())
        if templates:
            initial_template.update(templates[0])

        def _layout_int(template, key, default=0):
            try:
                return int(float(template.get(key, default) or default))
            except Exception:
                return default

        var_content_rotation = tk.IntVar(value=_layout_int(initial_template, "content_rotation"))
        var_center_h = tk.BooleanVar(value=bool(initial_template.get("center_h", False)))
        var_center_v = tk.BooleanVar(value=bool(initial_template.get("center_v", False)))
        var_line_spacing = tk.IntVar(value=_layout_int(initial_template, "line_spacing"))
        var_manual_length = tk.IntVar(value=_layout_int(initial_template, "manual_length_mm"))

        var_mag = tk.StringVar(value="MAGAZYN")
        var_part = tk.StringVar(value=nazwa)
        var_loc = tk.StringVar(value=loc_disp)

        offsets = {
            "mag_x": tk.IntVar(value=0), "mag_y": tk.IntVar(value=0),
            "part_x": tk.IntVar(value=0), "part_y": tk.IntVar(value=0),
            "loc_x": tk.IntVar(value=0), "loc_y": tk.IntVar(value=0),
            "bc_x": tk.IntVar(value=0), "bc_y": tk.IntVar(value=0),
            "qr_x": tk.IntVar(value=0), "qr_y": tk.IntVar(value=0),
        }
        state = {"pil_image": None, "tk_image": None}

        top_bar = tb.Frame(win)
        top_bar.pack(fill=tk.X, padx=15, pady=(10, 0))
        tb.Label(top_bar, text="Szablon:").pack(side=tk.LEFT)
        combo_tmpl = tb.Combobox(top_bar, textvariable=var_tmpl,
                                 values=[t.get("name", "?") for t in templates],
                                 state="readonly", width=30)
        combo_tmpl.pack(side=tk.LEFT, padx=6)

        def open_kreator():
            self.open_label_templates_manager()
            new_names = [t.get("name", "?") for t in self.get_label_templates()]
            combo_tmpl.config(values=new_names)
            if var_tmpl.get() not in new_names and new_names:
                var_tmpl.set(new_names[0])
            current = next((x for x in self.get_label_templates()
                            if x.get("name") == var_tmpl.get()), None)
            if current:
                load_layout_vars(current)
            update_preview()
        tb.Button(top_bar, text="Kreator szablonów...", command=open_kreator,
                  bootstyle="secondary-outline").pack(side=tk.LEFT, padx=6)
        tb.Button(top_bar, text="Drukarka...", command=self.open_label_printer_settings,
                  bootstyle="secondary-outline").pack(side=tk.LEFT, padx=6)
        tb.Label(top_bar, text="Treść:").pack(side=tk.LEFT, padx=(16, 0))
        for txt, val in (("Numer części", "numer"), ("Zamiennik", "zamienny"), ("Oba", "oba")):
            tb.Radiobutton(top_bar, text=txt, value=val, variable=var_mode).pack(side=tk.LEFT, padx=4)

        preview_frame = tb.LabelFrame(win, text="Podgląd wydruku na żywo (Taśma DK-22212 62 mm)", padding=8)
        preview_frame.pack(fill=tk.X, padx=15, pady=8)
        canvas = tk.Canvas(preview_frame, width=860, height=320, bg="#333333", highlightthickness=1)
        canvas.pack()

        def load_layout_vars(template):
            var_content_rotation.set(_label_content_rotation(template.get("content_rotation", 0)))
            var_center_h.set(bool(template.get("center_h", False)))
            var_center_v.set(bool(template.get("center_v", False)))
            var_line_spacing.set(max(0, _layout_int(template, "line_spacing")))
            var_manual_length.set(max(0, _layout_int(template, "manual_length_mm")))

        def _build_template():
            t = next((x for x in self.get_label_templates() if x.get("name") == var_tmpl.get()), None) or {}
            t = dict(t)
            mode = var_mode.get()
            t["number_mode"] = mode
            if mode == "zamienny":
                t["barcode_mode"] = "zamienny"
            elif mode == "numer":
                t["barcode_mode"] = "numer"
            base_pos = t.get("pos") or {}
            slider_map = {"badge": ("mag_x", "mag_y"), "part": ("part_x", "part_y"),
                          "loc": ("loc_x", "loc_y"), "barcode": ("bc_x", "bc_y"),
                          "qr": ("qr_x", "qr_y")}
            pos = {}
            for key in ("badge", "part", "zam", "name", "loc", "barcode", "barcode2", "qr"):
                b = list(base_pos.get(key) or [0, 0])
                try:
                    bx, by_ = int(b[0]), int(b[1])
                except Exception:
                    bx, by_ = 0, 0
                kx, ky = slider_map.get(key, (None, None))
                if kx:
                    try:
                        bx += int(offsets[kx].get())
                        by_ += int(offsets[ky].get())
                    except Exception:
                        pass
                pos[key] = [bx, by_]
            t["pos"] = pos
            t["content_rotation"] = _label_content_rotation(var_content_rotation.get())
            t["center_h"] = bool(var_center_h.get())
            t["center_v"] = bool(var_center_v.get())
            t["line_spacing"] = max(0, _var_int(var_line_spacing, 0))
            t["manual_length_mm"] = max(0, _var_int(var_manual_length, 0))
            if var_part.get().strip():
                t["show_name"] = True
            if var_loc.get().strip():
                t["show_location"] = True
            return t

        def _render_img():
            t = _build_template()
            return self._render_label_image(kod, var_part.get(), var_mag.get(), var_loc.get(),
                                            template=t, zamiennik=zam)

        def update_preview(*_):
            try:
                pil_img = _render_img()
                if pil_img is None:
                    canvas.delete("all")
                    canvas.create_text(430, 160, text="Brak Pillow — podgląd niedostępny", fill="white")
                    return
                state["pil_image"] = pil_img
                scale = min(840 / pil_img.width, 300 / pil_img.height)
                tk_img = ImageTk.PhotoImage(
                    pil_img.resize((max(1, int(pil_img.width * scale)), max(1, int(pil_img.height * scale)))))
                state["tk_image"] = tk_img
                canvas.delete("all")
                canvas.create_image(430, 160, image=tk_img, anchor="center")
            except Exception as exc:
                self.log_error(f"Podgląd etykiety: {exc}")
                canvas.delete("all")
                canvas.create_text(430, 160, text=f"Podgląd niedostępny: {exc}", fill="white", width=800)

        layout_bar = tb.Frame(win)
        layout_bar.pack(fill=tk.X, padx=15, pady=(0, 6))
        tb.Label(layout_bar, text="Obrót treści:").pack(side=tk.LEFT)
        rotation_combo = tb.Combobox(layout_bar, textvariable=var_content_rotation,
                                     values=[0, 90, 180, 270], state="readonly", width=6)
        rotation_combo.pack(side=tk.LEFT, padx=4)
        rotation_combo.bind("<<ComboboxSelected>>", update_preview)
        tb.Label(layout_bar, text="Odstęp wierszy [px]:").pack(side=tk.LEFT, padx=(10, 4))
        tb.Spinbox(layout_bar, from_=0, to=500, increment=5, textvariable=var_line_spacing,
                   width=6, command=update_preview).pack(side=tk.LEFT, padx=4)
        tb.Label(layout_bar, text="Długość [mm] (0=auto):").pack(side=tk.LEFT, padx=(10, 4))
        tb.Spinbox(layout_bar, from_=0, to=1000, increment=5, textvariable=var_manual_length,
                   width=7, command=update_preview).pack(side=tk.LEFT, padx=4)
        tb.Checkbutton(layout_bar, text="Wyśrodkuj w poziomie", variable=var_center_h,
                       command=update_preview).pack(side=tk.LEFT, padx=4)
        tb.Checkbutton(layout_bar, text="Wyśrodkuj w pionie", variable=var_center_v,
                       command=update_preview).pack(side=tk.LEFT, padx=4)

        ctrl = tb.Frame(win, padding=10)
        ctrl.pack(fill=tk.BOTH, expand=True, padx=15)

        left_c = tb.LabelFrame(ctrl, text="Teksty na etykiecie", padding=8)
        left_c.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 8))
        tb.Label(left_c, text="Magazyn:").pack(anchor="w")
        tb.Combobox(left_c, textvariable=var_mag, values=["MAGAZYN", "STOK", "S2I3", "SPR"]).pack(fill=tk.X, pady=3)
        tb.Label(left_c, text="Nazwa (pod numerem):").pack(anchor="w")
        tb.Entry(left_c, textvariable=var_part).pack(fill=tk.X, pady=3)
        tb.Label(left_c, text="Lokalizacja:").pack(anchor="w")
        tb.Entry(left_c, textvariable=var_loc).pack(fill=tk.X, pady=3)
        for v in (var_mag, var_part, var_loc, var_mode, var_manual_length):
            v.trace_add("write", update_preview)

        def on_tmpl(evt=None):
            t = next((x for x in self.get_label_templates() if x.get("name") == var_tmpl.get()), None)
            if t:
                var_mode.set(t.get("number_mode", "numer"))
                load_layout_vars(t)
                update_preview()
        combo_tmpl.bind("<<ComboboxSelected>>", on_tmpl)

        right_c = tb.LabelFrame(ctrl, text="Pozycjonowanie X / Y (px)", padding=8)
        right_c.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)
        for idx, (lbl, kx, ky) in enumerate([("Magazyn:", "mag_x", "mag_y"), ("Nazwa:", "part_x", "part_y"), ("Lokalizacja:", "loc_x", "loc_y"), ("Kod kresk.:", "bc_x", "bc_y"), ("Kod QR:", "qr_x", "qr_y")]):
            tb.Label(right_c, text=lbl).grid(row=idx, column=0, sticky="w", pady=3)
            tk.Scale(right_c, from_=-250, to=250, orient=tk.HORIZONTAL, variable=offsets[kx], length=110, command=update_preview).grid(row=idx, column=1, padx=4)
            tk.Scale(right_c, from_=-150, to=150, orient=tk.HORIZONTAL, variable=offsets[ky], length=110, command=update_preview).grid(row=idx, column=2, padx=4)

        def save_and_print():
            out_dir = os.path.join(os.getcwd(), "etykiety")
            out_path = os.path.join(out_dir, f"etykieta_{re.sub(r'[^A-Za-z0-9_-]', '_', kod)}.png")
            try:
                os.makedirs(out_dir, exist_ok=True)
                pil_img = _render_img()
                if pil_img is None:
                    return messagebox.showwarning("Drukowanie", "Brak Pillow — nie można wygenerować etykiety.", parent=win)
                state["pil_image"] = pil_img
                pil_img.save(out_path, dpi=(300, 300))
                self.print_label_images_direct([pil_img])
                self.show_toast("Drukowanie", f"Wysłano etykietę {kod} bezpośrednio do drukarki.", "success")
            except Exception as exc:
                self.log_error(f"Bezpośredni druk etykiety {kod}: {exc}")
                messagebox.showerror(
                    "Bezpośredni druk",
                    f"Nie udało się przygotować lub wysłać etykiety:\n{exc}\n\nPNG: {out_path}",
                    parent=win)

        tb.Button(win, text="Drukuj bezpośrednio na Brother QL-600 / Zapisz PNG (./etykiety/)", command=save_and_print, bootstyle="success").pack(pady=10)
        update_preview()

    # =========================================================================
    # ZAKŁADKA 5: REMANENT / SKANOWANIE & RAPORT RÓŻNIC
    # =========================================================================
    def _build_scanning_tab(self):
        status_bar = tb.Frame(self.tab_scanning)
        status_bar.pack(fill="x", pady=(0, 6))

        self.lbl_session_info = tb.Label(status_bar, text="Brak aktywnej sesji — uruchom remanent z Dashboardu lub poniższym przyciskiem", font=("Segoe UI", 10, "bold"), bootstyle="warning")
        self.lbl_session_info.pack(side=tk.LEFT)

        self.lbl_timer = tb.Label(status_bar, text="Czas: 00:00:00", font=("Segoe UI", 10, "bold"))
        self.lbl_timer.pack(side=tk.RIGHT, padx=10)

        self.lbl_counter = tb.Label(status_bar, text="Zeskanowano: 0 szt.", font=("Segoe UI", 10, "bold"), bootstyle="info")
        self.lbl_counter.pack(side=tk.RIGHT, padx=15)

        self.scan_inputs_container = tb.Labelframe(self.tab_scanning, text=" Skaner kodów kreskowych (Enter zatwierdza skan) ", padding=8, bootstyle="success")
        self.scan_inputs_container.pack(fill="x", pady=4)
        self.scan_entries = {}

        filter_bar = tb.Frame(self.tab_scanning)
        filter_bar.pack(fill="x", pady=4)

        tb.Label(filter_bar, text="Filtruj tabelę (kod / nazwa / lokalizacja):").pack(side=tk.LEFT, padx=(0, 6))
        self.entry_scan_search = tb.Entry(filter_bar, width=35)
        self.entry_scan_search.pack(side=tk.LEFT, padx=4)
        self.entry_scan_search.bind("<KeyRelease>", lambda e: self.refresh_scan_table())

        self.var_show_only_scanned = tk.BooleanVar(value=True)
        tb.Checkbutton(filter_bar, text="Pokaż tylko zeskanowane pozycje", variable=self.var_show_only_scanned, command=self.refresh_scan_table, bootstyle="round-toggle").pack(side=tk.LEFT, padx=15)

        self.var_hide_zero = tk.BooleanVar(value=False)
        tb.Checkbutton(filter_bar, text="Ukryj pozycje ze stanem 0", variable=self.var_hide_zero, command=self.refresh_scan_table, bootstyle="round-toggle").pack(side=tk.LEFT, padx=8)

        tb.Button(filter_bar, text="Edytuj lokalizacje magazynowe zaznaczonej pozycji", command=self.edit_selected_scan_location, bootstyle="secondary-outline").pack(side=tk.RIGHT, padx=4)

        table_frame = tb.Frame(self.tab_scanning)
        table_frame.pack(fill="both", expand=True, pady=4)

        self.tree_scan = tb.Treeview(table_frame, show="headings")
        sb_scan = tb.Scrollbar(table_frame, orient="vertical", command=self.tree_scan.yview)
        self.tree_scan.configure(yscrollcommand=sb_scan.set)
        self.tree_scan.pack(side=tk.LEFT, fill="both", expand=True)
        sb_scan.pack(side=tk.RIGHT, fill="y")
        self.tree_scan.bind("<Double-1>", lambda e: self.edit_selected_scan_location())

        self.adjust_bar = tb.Frame(self.tab_scanning)
        self.adjust_bar.pack(fill="x", pady=4)

        actions_bar = tb.Frame(self.tab_scanning)
        actions_bar.pack(fill="x", pady=(6, 0))

        self.btn_pause = tb.Button(actions_bar, text="Wstrzymaj", command=self.toggle_pause, bootstyle="warning-outline")
        self.btn_pause.pack(side=tk.LEFT, padx=3)

        tb.Button(actions_bar, text="Cofnij skan (Ctrl+Z)", command=self.undo_last_scan, bootstyle="secondary").pack(side=tk.LEFT, padx=3)

        tb.Button(actions_bar, text="Import Excel/CSV", command=self.import_excel_to_remanent, bootstyle="info-outline").pack(side=tk.LEFT, padx=3)

        tb.Button(actions_bar, text="Eksport JSON (Offline)", command=self.export_remanent_json, bootstyle="secondary-outline").pack(side=tk.LEFT, padx=3)

        tb.Button(actions_bar, text="Import JSON (Offline)", command=self.import_remanent_json, bootstyle="secondary-outline").pack(side=tk.LEFT, padx=3)

        tb.Button(actions_bar, text="Zapisz roboczo", command=self.pause_inventory_session, bootstyle="warning").pack(side=tk.LEFT, padx=3)

        tb.Button(actions_bar, text="Zakończ i synchronizuj z chmurą", command=self.finish_inventory_session, bootstyle="success", padding=(12, 6)).pack(side=tk.RIGHT, padx=3)

        self._scan_sort = {"col": None, "desc": False}

    def start_new_inventory(self):
        selected = [wh for wh, v in self.wh_vars.items() if v.get()]
        if not selected:
            return messagebox.showwarning("Brak magazynu", "Zaznacz co najmniej jeden magazyn do remanentu.")

        self.inventory_mode = self.var_inv_mode.get()
        if getattr(self, "blind_mode", False) or self.current_role == "liczacy_remanent":
            self.inventory_mode = "blind"
        self.cycle_filter_text = self.ent_cycle_filter.get().strip().lower() if self.inventory_mode == "cycle" else ""
        if self.inventory_mode == "cycle" and not self.cycle_filter_text:
            return messagebox.showwarning("Brak filtra", "Podaj fragment kodu lub lokalizacji dla remanentu wyrywkowego.")

        self.selected_warehouses = selected
        self._rebuild_scanning_controls()

        self.session_id = self.generate_next_id("REM")
        mode_lbl = {"full": "Pełny", "blind": "Na ślepo (bez stanów systemowych)"}.get(
            self.inventory_mode, f"Wyrywkowy ({self.cycle_filter_text})")
        self.session_title = f"Remanent {mode_lbl} [{', '.join(WAREHOUSES[w]['short'] for w in selected)}]"
        self.warehouse_scans = {wh: {} for wh in selected}
        self.remanent_session_baseline = {
            code: dict(info.get("stocks", {}))
            for code, info in self.products_db.items()
        }
        self.remanent_baseline = {}
        self.all_scans_log = []
        self.accumulated_time = 0.0
        self.start_time = time.time()
        self.timer_running = True

        self.lbl_session_info.config(text=f"Sesja: {self.session_id} — {self.session_title}", bootstyle="success")
        self._set_remanent_lock(True)
        self._save_current_session_state(status="IN_PROGRESS")
        self.refresh_scan_table()
        self.notebook.select(self.tab_scanning)
        if self.scan_entries:
            self.scan_entries[self.selected_warehouses[0]].focus_set()
        self._update_timer_loop()

    def _update_timer_loop(self):
        if not self.timer_running:
            return
        elapsed = int(self.accumulated_time + (time.time() - self.start_time))
        hrs, rem = divmod(elapsed, 3600)
        mins, secs = divmod(rem, 60)
        self.lbl_timer.config(text=f"Czas: {hrs:02d}:{mins:02d}:{secs:02d}")
        self._ui_after(1000, self._update_timer_loop)

    def _capture_remanent_item_baseline(self, code: str, warehouse: str):
        if warehouse in self.remanent_baseline.get(code, {}):
            return
        info = self.products_db.get(code, {})
        current = self.get_safe_int(info.get("stocks", {}).get(warehouse, 0))
        self.remanent_baseline.setdefault(code, {})[warehouse] = current

    def handle_barcode_scan(self, event, target_warehouse: str):
        if not self.session_id:
            self.show_toast("Brak sesji", "Uruchom remanent, aby skanować kody.", "warning")
            return
        if not self.timer_running:
            self.show_toast("Sesja wstrzymana", "Wznów remanent, aby skanować kody.", "warning")
            return

        entry = self.scan_entries[target_warehouse]
        barcode = entry.get().strip().replace(" ", "")
        entry.delete(0, tk.END)
        if not barcode:
            return
        _, clean_code, _alt_info = self.resolve_barcode(barcode)

        if clean_code not in self.products_db:
            add_new = messagebox.askyesno(
                "Nowy kod kreskowy",
                f"Kod {clean_code} nie istnieje w bazie.\nCzy dodać go jako nową część?",
            )
            if not add_new:
                return
            part_name = simpledialog.askstring("Nazwa części", f"Podaj nazwę dla kodu {clean_code}:") or "NOWA CZĘŚĆ (BEZ NAZWY)"
            self.products_db[clean_code] = {
                "name": part_name.strip(),
                "stocks": {wh: 0 for wh in WAREHOUSES.keys()},
                "locations": {wh: "" for wh in WAREHOUSES.keys()},
                "row_index": -1,
                "cost": 0.0, "net": 0.0, "gross": 0.0,
            }
            now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
            new_row = [clean_code, part_name.strip(), 0, 0, 0, 0, "", now_str, "", ""]
            self.arkusz1_data.append(list(new_row))
            self.parts_list.append(f"{clean_code} | {part_name.strip()}")
            sqlite_upsert_part(clean_code, self.products_db[clean_code], req_stok=0)
            part_op = {
                "type": "PART_APPEND",
                "row": list(new_row),
                "code": clean_code,
                "name": part_name.strip(),
                "stanowisko": self.get_operator_signature(),
            }

            self._run_cloud_op(
                part_op,
                self._apply_cloud_part_append,
                on_error=lambda e: self.log_error(
                    f"Nowa część ze skanu {clean_code}: {e or 'tryb offline'} — operacja w kolejce"
                ),
            )

        try:
            import winsound
            winsound.Beep(1200, 90)
        except Exception:
            self.bell()

        self._capture_remanent_item_baseline(clean_code, target_warehouse)
        self.warehouse_scans.setdefault(target_warehouse, {})
        self.warehouse_scans[target_warehouse][clean_code] = self.warehouse_scans[target_warehouse].get(clean_code, 0) + 1
        self.all_scans_log.append((target_warehouse, clean_code, 1, datetime.now().strftime("%H:%M:%S")))

        part_title = self.products_db[clean_code].get("name", "")
        wh_loc = self.products_db[clean_code].get("locations", {}).get(target_warehouse, "")
        loc_info = f" [{wh_loc}]" if wh_loc else ""
        self.show_toast(
            f"+1 [{WAREHOUSES[target_warehouse]['short']}]{loc_info}",
            f"{clean_code} — {part_title}",
            "success", duration=1500,
        )

        self._save_current_session_state(status="IN_PROGRESS")
        self.refresh_scan_table()

    def toggle_pause(self):
        if not self.session_id:
            return
        if self.timer_running:
            self.accumulated_time += time.time() - self.start_time
            self.timer_running = False
            self.btn_pause.config(text="Wznów", bootstyle="success-outline")
            self.show_toast("Wstrzymano", "Sesja wstrzymana — skanowanie zablokowane.", "warning")
        else:
            self.start_time = time.time()
            self.timer_running = True
            self.btn_pause.config(text="Wstrzymaj", bootstyle="warning-outline")
            self.show_toast("Wznowiono", "Sesja wznowiona — możesz skanować.", "success")
            first_wh = self.selected_warehouses[0] if self.selected_warehouses else (next(iter(self.scan_entries), None) if self.scan_entries else None)
            if first_wh and first_wh in self.scan_entries:
                self.scan_entries[first_wh].focus_set()
        self._update_timer_loop()

    def adjust_quantity(self, warehouse: str, delta: int):
        if not self._require_write("scanning", "korekty ilości w remanencie"):
            return
        if not self.session_id:
            return
        sel = self.tree_scan.selection()
        if not sel:
            return self.show_toast("Korekta", "Zaznacz pozycję w tabeli.", "warning")
        code = str(self.tree_scan.item(sel[0], "values")[0]).strip()
        wh_dict = self.warehouse_scans.setdefault(warehouse, {})
        new_val = max(0, wh_dict.get(code, 0) + delta)
        if new_val == wh_dict.get(code, 0):
            return
        wh_dict[code] = new_val
        sign = "+" if delta > 0 else "-"
        self.all_scans_log.append((warehouse, code, delta, datetime.now().strftime("%H:%M:%S")))
        self._save_current_session_state(status="IN_PROGRESS")
        self.refresh_scan_table()
        self.show_toast("Korekta", f"{code} [{WAREHOUSES[warehouse]['short']}]: {sign}{abs(delta)} -> {new_val} szt.", "info", duration=1200)

    def _ask_scan_warehouse(self):
        whs = self.selected_warehouses or list(WAREHOUSES.keys())
        if len(whs) == 1:
            return whs[0]
        pick = simpledialog.askstring("Magazyn", f"Dla którego magazynu?\nDostępne: {', '.join(whs)}", parent=self)
        pick = (pick or "").strip()
        for w in whs:
            if pick and (pick == w or pick.lower() in w.lower() or pick.upper() == WAREHOUSES[w]["short"].upper()):
                return w
        return whs[0]

    def edit_selected_scan_location(self):
        if not self._require_write("scanning", "edycji lokalizacji w remanencie"):
            return
        sel = self.tree_scan.selection()
        if not sel:
            return self.show_toast("Lokalizacje", "Zaznacz pozycję w tabeli.", "warning")
        code = str(self.tree_scan.item(sel[0], "values")[0]).strip()
        clean = norm_code(code)
        info = self.products_db.get(clean)
        if not info:
            return self.show_toast("Lokalizacje", f"Kod {code} poza bazą.", "warning")
        whs = self.selected_warehouses or list(WAREHOUSES.keys())
        win = tb.Toplevel(title=f"Lokalizacje — {code}")
        win.geometry("+280+200")
        tb.Label(win, text=f"Lokalizacje dla {code} ({info.get('name', '')})", font=("Segoe UI", 10, "bold")).pack(padx=12, pady=(12, 6))
        vars_by_wh = {}
        for w in whs:
            row = tb.Frame(win)
            row.pack(fill=tk.X, padx=12, pady=3)
            tb.Label(row, text=w, width=16).pack(side=tk.LEFT)
            var = tk.StringVar(value=str(info.get("locations", {}).get(w, "")))
            vars_by_wh[w] = var
            tb.Entry(row, textvariable=var, width=24).pack(side=tk.LEFT, padx=6)

        def _save():
            locs = info.setdefault("locations", {})
            before = dict(locs)
            for w, var in vars_by_wh.items():
                locs[w] = var.get().strip()
            row_idx = info.get("row_index", -1)
            if row_idx and row_idx > 0 and self.is_online and self.ws_arkusz1:
                def _work():
                    try:
                        with self.gsheets_lock:
                            raw = self.gw.cell(self.ws_arkusz1, row_idx, 9).value or ""
                            parsed = raw if raw.strip().startswith("{") else json.dumps({}, ensure_ascii=False)
                            try:
                                cur = json.loads(parsed)
                            except Exception:
                                cur = {}
                            cur.update(locs)
                            self.gw.update_cell(self.ws_arkusz1, row_idx, 9, json.dumps(cur, ensure_ascii=False))
                        self.add_journal_entry(clean, "ZMIANA_LOKALIZACJI", before, locs)
                    except Exception as e:
                        self.log_error(f"Lokalizacja zapis: {e}")
                threading.Thread(target=_work, daemon=True).start()
            else:
                self.add_journal_entry(clean, "ZMIANA_LOKALIZACJI", before, locs)
            self.refresh_scan_table()
            self.show_toast("Lokalizacje", "Zapisano lokalizacje.", "success")
            win.destroy()

        btns = tb.Frame(win)
        btns.pack(pady=10)
        tb.Button(btns, text="Zapisz", command=_save, bootstyle="success").pack(side=tk.LEFT, padx=6)
        tb.Button(btns, text="Anuluj", command=win.destroy, bootstyle="secondary-outline").pack(side=tk.LEFT, padx=6)

    def undo_last_scan(self):
        if not self.all_scans_log:
            return
        wh, clean_code, qty, _ = self.all_scans_log.pop()
        wh_dict = self.warehouse_scans.get(wh, {})
        if clean_code in wh_dict:
            wh_dict[clean_code] = max(0, wh_dict[clean_code] - qty)
        self._save_current_session_state(status="IN_PROGRESS")
        self.refresh_scan_table()
        self.show_toast("Cofnięto skan", f"Cofnięto {clean_code} ({qty} szt.)", "warning")

    def handle_global_undo(self, event=None):
        current_tab = self.notebook.select()
        if current_tab == str(self.tab_scanning):
            self.undo_last_scan()
            return
        if current_tab == str(self.tab_history):
            self.restore_deleted_session()
            return
        self.undo_last_operation()

    def refresh_scan_table(self):
        if not hasattr(self, "tree_scan"):
            return
        if not self.selected_warehouses:
            self.tree_scan.delete(*self.tree_scan.get_children())
            return

        total_scans = sum(sum(m.values()) for m in self.warehouse_scans.values())
        if hasattr(self, "lbl_counter"):
            self.lbl_counter.config(text=f"Zeskanowano: {total_scans} szt.")

        query = (self.entry_scan_search.get() or "").lower().strip() if hasattr(self, "entry_scan_search") else ""
        only_scanned = self.var_show_only_scanned.get() if hasattr(self, "var_show_only_scanned") else False
        hide_zero = self.var_hide_zero.get() if hasattr(self, "var_hide_zero") else False

        rows = []
        all_codes = set(self.products_db.keys())
        for wh_map in self.warehouse_scans.values():
            all_codes.update(wh_map.keys())

        for code in all_codes:
            info = self.products_db.get(code, {"name": "[POZA BAZĄ]", "stocks": {}, "locations": {}})
            name = info.get("name", "")
            locs = info.get("locations", {})
            loc_disp = self._format_locations_display(locs, self.selected_warehouses)
            loc_search = " ".join(str(v) for v in locs.values()).lower() if isinstance(locs, dict) else str(locs).lower()
            has_scan = any(self.warehouse_scans.get(wh, {}).get(code, 0) > 0 for wh in self.selected_warehouses)
            sys_total = sum(self.get_safe_int(info.get("stocks", {}).get(wh, 0)) for wh in self.selected_warehouses)

            if self.inventory_mode == "cycle" and self.cycle_filter_text and not has_scan:
                cf = self.cycle_filter_text.lower()
                if cf not in code.lower() and cf not in name.lower() and cf not in loc_search:
                    continue
            if only_scanned and not has_scan and not query:
                continue
            if query and query not in code.lower() and query not in name.lower() and query not in loc_search:
                continue
            if hide_zero and (sys_total == 0 or self.blind_mode) and not has_scan:
                continue

            req_qty = self.get_safe_int(self.stok_wymagane_dict.get(code, self.stock_limits.get(code, {}).get("ILOŚĆ_STOK", 0)))
            req_disp = req_qty if (req_qty > 0 and not self.blind_mode) else ""
            vals = [code, name, loc_disp, req_disp]
            for wh in self.selected_warehouses:
                vals.append(self.warehouse_scans.get(wh, {}).get(code, 0))

            tag = "neutral"
            if has_scan and self.blind_mode:
                tag = "neutral"
            elif has_scan:
                primary = "ILOŚĆ_STOK" if "ILOŚĆ_STOK" in self.selected_warehouses else self.selected_warehouses[0]
                scanned_val = self.warehouse_scans.get(primary, {}).get(code, 0)
                base_val = self.get_safe_int(info.get("stocks", {}).get(primary, 0))
                target_val = req_qty if req_qty > 0 else base_val
                if scanned_val < target_val:
                    tag = "deficit"
                elif scanned_val > target_val:
                    tag = "surplus"
                else:
                    tag = "ok"
            rows.append((code, vals, tag))

        sort = getattr(self, "_scan_sort", {"col": None, "desc": False})
        if sort["col"]:
            cols = ["barcode", "name", "location", "req"] + list(self.selected_warehouses)
            idx = cols.index(sort["col"]) if sort["col"] in cols else None
            if idx is not None:
                numeric = idx >= 3
                rows.sort(key=lambda r: (self.get_safe_int(r[1][idx]) if numeric else str(r[1][idx]).lower()), reverse=sort["desc"])

        existing = set(self.tree_scan.get_children())
        for code, vals, tag in rows:
            iid = str(code)
            if iid in existing:
                self.tree_scan.item(iid, values=vals, tags=(tag,))
                existing.discard(iid)
            else:
                self.tree_scan.insert("", tk.END, iid=iid, values=vals, tags=(tag,))
        for iid in existing:
            self.tree_scan.delete(iid)

    def _sort_scan_table(self, col):
        sort = self._scan_sort
        if sort["col"] == col:
            sort["desc"] = not sort["desc"]
        else:
            sort["col"] = col
            sort["desc"] = False
        self.refresh_scan_table()

    def _rebuild_scanning_controls(self):
        for w in self.scan_inputs_container.winfo_children():
            w.destroy()
        self.scan_entries.clear()

        if not self.selected_warehouses:
            tb.Label(self.scan_inputs_container, text="Rozpocznij nowy remanent na zakładce Dashboard, aby aktywować czytnik kodów.").pack(pady=8)
            return

        for wh in self.selected_warehouses:
            box = tb.Frame(self.scan_inputs_container)
            box.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
            tb.Label(box, text=f"Magazyn: {wh}", font=("Segoe UI", 9, "bold")).pack(anchor="w")
            ent = tb.Entry(box, font=("Segoe UI", 11))
            ent.pack(fill=tk.X, pady=2)
            ent.bind("<Return>", lambda event, w=wh: self.handle_barcode_scan(event, w))
            self.scan_entries[wh] = ent

        cols = ["barcode", "name", "location", "req"] + list(self.selected_warehouses)
        self.tree_scan["columns"] = cols

        heads = {"barcode": "Kod kreskowy", "name": "Nazwa części", "location": "Lokalizacje (Regał/Półka)", "req": "Wymagane"}
        widths = {"barcode": 130, "name": 260, "location": 200, "req": 80}
        for col in cols:
            anchor = "w" if col in ("name", "location") else "center"
            self.tree_scan.heading(col, text=heads.get(col, WAREHOUSES.get(col, {}).get("short", col)),
                                   command=lambda c=col: self._sort_scan_table(c))
            self.tree_scan.column(col, width=widths.get(col, 105), anchor=anchor)

        for w in self.adjust_bar.winfo_children():
            w.destroy()
        tb.Label(self.adjust_bar, text="Korekta zaznaczonej pozycji:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(0, 8))
        for wh in self.selected_warehouses:
            tb.Button(self.adjust_bar, text=f"- {WAREHOUSES[wh]['short']}", command=lambda w=wh: self.adjust_quantity(w, -1), bootstyle="danger-outline", width=10).pack(side=tk.LEFT, padx=2)
            tb.Button(self.adjust_bar, text=f"+ {WAREHOUSES[wh]['short']}", command=lambda w=wh: self.adjust_quantity(w, 1), bootstyle="success-outline", width=10).pack(side=tk.LEFT, padx=2)

        mode_label = {"full": "PEŁNY", "blind": "NA ŚLEPO (bez stanów systemowych)"}.get(
            self.inventory_mode, f"WYRYWKOWY (filtr: '{self.cycle_filter_text}')")
        self.lbl_session_info.config(text=f"Sesja: {self.session_id} | Tryb: {mode_label}", bootstyle="success")
        self.scan_entries[self.selected_warehouses[0]].focus_set()

    def _save_current_session_state(self, status="IN_PROGRESS"):
        if not self.session_id:
            return
        elapsed = self.accumulated_time + (time.time() - self.start_time if self.timer_running else 0)
        self.db.setdefault("remanent_sessions", {})[self.session_id] = {
            "id": self.session_id,
            "title": self.session_title,
            "status": status,
            "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "elapsed_sec": int(elapsed),
            "warehouses": self.selected_warehouses,
            "mode": self.inventory_mode,
            "filter": self.cycle_filter_text,
            "scans": self.warehouse_scans,
            "baseline": self.remanent_baseline,
            "session_baseline": self.remanent_session_baseline,
            "log": self.all_scans_log,
        }
        save_local_db(self.db)

    def pause_inventory_session(self):
        if not self.session_id:
            return
        if self.timer_running:
            self.accumulated_time += time.time() - self.start_time
            self.timer_running = False
        self._save_current_session_state(status="IN_PROGRESS")
        self.refresh_sessions_table()
        self.show_toast("Zapisano sesję", f"Sesja {self.session_id} zapisana jako robocza.", "info")

    def prompt_resume_session(self):
        sessions = [s for s in self.db.get("remanent_sessions", {}).values() if s.get("status") == "IN_PROGRESS"]
        if not sessions:
            return messagebox.showinfo("Brak sesji", "Nie znaleziono niedokończonych sesji roboczych.")
        last_s = sorted(sessions, key=lambda x: x.get("updated_at", ""), reverse=True)[0]
        self.load_session_into_scanner(last_s["id"])

    def load_session_into_scanner(self, sess_id: str):
        sess = self.db.get("remanent_sessions", {}).get(sess_id)
        if not sess:
            return
        self.session_id = sess["id"]
        self.session_title = sess["title"]
        self.selected_warehouses = sess.get("warehouses", list(WAREHOUSES.keys()))
        self.inventory_mode = sess.get("mode", "full")
        self.cycle_filter_text = sess.get("filter", "")
        self.warehouse_scans = sess.get("scans", {})
        self.remanent_baseline = sess.get("baseline") or {}
        self.remanent_session_baseline = sess.get("session_baseline") or sess.get("baseline") or {
            code: dict(info.get("stocks", {}))
            for code, info in self.products_db.items()
        }
        self.all_scans_log = sess.get("log", [])
        self.accumulated_time = float(sess.get("elapsed_sec", 0))
        self.start_time = time.time()
        self.timer_running = True

        self._rebuild_scanning_controls()
        self.lbl_session_info.config(text=f"Sesja: {self.session_id} — {self.session_title}", bootstyle="success")
        self.refresh_scan_table()
        self.notebook.select(self.tab_scanning)
        self._update_timer_loop()

    def import_excel_to_remanent(self):
        if not self.session_id or not self.selected_warehouses:
            return messagebox.showwarning("Brak sesji", "Najpierw rozpocznij sesję remanentu.")
        path = filedialog.askopenfilename(filetypes=[("Excel / CSV", "*.xlsx *.csv")])
        if not path:
            return
        wh = self._ask_scan_warehouse()
        rows = []
        if path.endswith(".xlsx") and HAS_OPENPYXL:
            wb = openpyxl.load_workbook(path, data_only=True)
            rows = [list(r) for r in wb.active.iter_rows(values_only=True) if r and r[0]]
        else:
            with open(path, "r", encoding="utf-8-sig") as f:
                rows = [r for r in csv.reader(f, delimiter=";") if r and r[0]]
        added = 0
        for r in rows:
            code = norm_code(r[0])
            if not code or code.startswith("KOD"):
                continue
            qty = max(1, self.get_safe_int(r[1])) if len(r) > 1 and r[1] is not None else 1
            self._capture_remanent_item_baseline(code, wh)
            wh_dict = self.warehouse_scans.setdefault(wh, {})
            wh_dict[code] = wh_dict.get(code, 0) + qty
            self.all_scans_log.append((wh, code, qty, datetime.now().strftime("%H:%M:%S")))
            added += qty
        self._save_current_session_state(status="IN_PROGRESS")
        self.refresh_scan_table()
        self.show_toast("Import zakończony", f"Zaimportowano {added} szt. do {wh}.", "success")

    def export_remanent_json(self):
        if not self.session_id:
            return
        path = filedialog.asksaveasfilename(defaultextension=".json", filetypes=[("JSON", "*.json")], initialfile=f"Remanent_{self.session_id}.json")
        if path:
            with open(path, "w", encoding="utf-8") as f:
                json.dump(self.db["remanent_sessions"].get(self.session_id, {}), f, indent=4, ensure_ascii=False)
            self.show_toast("Eksport JSON", "Zapisano kopię roboczą sesji.", "success")

    def import_remanent_json(self):
        path = filedialog.askopenfilename(filetypes=[("JSON", "*.json")])
        if not path:
            return
        with open(path, "r", encoding="utf-8") as f:
            sess = json.load(f)
        sid = sess.get("id", self.generate_next_id("REM"))
        self.db.setdefault("remanent_sessions", {})[sid] = sess
        save_local_db(self.db)
        self.load_session_into_scanner(sid)
        self.show_toast("Import JSON", f"Wczytano sesję {sid}.", "success")

    def finish_inventory_session(self):
        if not self.session_id:
            return
        if not self._require_write("scanning", "zakończenia sesji remanentowej"):
            return
        policy = messagebox.askyesnocancel(
            "Aktualizacja stanów i raport różnic",
            "Czy zaktualizować stany w Arkusz1 (Google Sheets) na podstawie zeskanowanych ilości?\n\n"
            "• Remanent PEŁNY: pozycje NIEzeskane dostają stan 0 (nie znaleziono towaru)\n"
            "• Remanent CYKLICZNY: aktualizowane są tylko pozycje zeskanowane\n\n"
            "• TAK = Podgląd raportu różnic, potem aktualizacja i zapis\n"
            "• NIE = Zakończ sesję tylko lokalnie (bez zmiany stanów)\n"
            "• ANULUJ = Wróć do skanowania",
        )
        if policy is None:
            return
        if self.timer_running:
            self.accumulated_time += time.time() - self.start_time
            self.timer_running = False

        diffs = self._compute_session_diffs()

        if policy:
            if not self._show_diff_preview(diffs):
                return

            _rem_warehouses = [w for w in self.selected_warehouses if w]
            _rem_scans = {
                wh: {norm_code(c): q for c, q in sc.items()}
                for wh, sc in self.warehouse_scans.items()
            }
            _rem_session_id = self.session_id
            _rem_mode = self.inventory_mode
            _rem_baseline = getattr(self, "remanent_baseline", {})
            _rem_session_baseline = getattr(self, "remanent_session_baseline", {}) or {
                code: dict(info.get("stocks", {}))
                for code, info in self.products_db.items()
            }
            _rem_elapsed = int(self.accumulated_time)
            _rem_started = (
                datetime.now() - timedelta(seconds=_rem_elapsed)
            ).strftime("%Y-%m-%d %H:%M") if _rem_elapsed else datetime.now().strftime("%Y-%m-%d %H:%M")
            _rem_diff_value = sum(
                abs(d[5]) * float(self.products_db.get(d[0], {}).get("cost", 0.0) or 0.0)
                for d in diffs
            )
            rem_op = {
                "type": "REMANENT",
                "session_id": _rem_session_id,
                "warehouses": list(_rem_warehouses),
                "mode": _rem_mode,
                "scans": {wh: dict(sc) for wh, sc in _rem_scans.items()},
                "baseline": _rem_baseline,
                "session_baseline": _rem_session_baseline,
                "diffs": diffs,
                "title": self.session_title,
                "started": _rem_started,
                "elapsed": _rem_elapsed,
                "diff_value": _rem_diff_value,
                "stanowisko": self.get_operator_signature(),
            }
            try:
                self._backup_arkusz1_csv("remanent")
            except Exception as e:
                self.log_error(f"Kopia przed remanentem: {e}")

            def _remanent_success():
                self._apply_remanent_local_updates(rem_op.get("changed_pairs", []))
                self.show_toast("Remanent zapisany", "Stany i historia remanentu zostały zapisane.", "success")

            def _remanent_pending(e=None):
                self._finalize_remanent_session()
                self.show_toast(
                    "Remanent oczekuje",
                    "Sesja zakończona lokalnie; operacja i historia czekają w kolejce.",
                    "warning",
                )

            self._run_cloud_op(
                rem_op,
                self._apply_cloud_remanent,
                on_success=_remanent_success,
                on_conflict=_remanent_pending,
                on_error=_remanent_pending,
            )

        else:
            # ETAP 1 pkt 2: „NIE” = zakończ sesję lokalnie bez zmiany stanów
            # (zdjęcie blokady i status FINISHED — wcześniej ten scenariusz nic nie robił).
            self._finalize_remanent_session()
            self.show_toast("Sesja zakończona", "Sesja zakończona lokalnie — stany nie zostały zmienione.", "info")

    def _apply_remanent_local_updates(self, pairs):
        """Aplikuje w głównym wątku poprawki stanów z remanentu (po sukcesie w chmurze)
        i ZAWSZE finalizuje sesję — także gdy różnic nie było (pusta lista par)."""
        for code, wh, new_val in pairs:
            info = self.products_db.get(code)
            if not info:
                continue
            info.setdefault("stocks", {})[wh] = new_val
            sqlite_upsert_part(code, info, req_stok=self.stok_wymagane_dict.get(code, 0))
        self.refresh_stan_magazynowy()
        self.refresh_dashboard()
        self._finalize_remanent_session()

    def _finalize_remanent_session(self):
        """Zamyka sesję remanentu i zdejmuje blokadę REMANENT_W_TOKU (wątek UI).
        ETAP 1 pkt 2: wywoływana po sukcesie chmury, przy odpowiedzi „NIE”
        oraz przy błędzie chmury/offline — sesja ma się kończyć w każdym scenariuszu."""
        if not self.session_id:
            return
        self._set_remanent_lock(False)
        self._save_current_session_state(status="FINISHED")
        finished_id = self.session_id
        self.session_id = None
        self.lbl_session_info.config(text="Brak aktywnej sesji", bootstyle="warning")
        self.refresh_sessions_table()
        self.refresh_stan_magazynowy()
        self.refresh_dashboard()
        self.export_session_diff_report(finished_id)
        if messagebox.askyesno(
                "Raport remanentowy PDF",
                "Wygenerować pełny raport remanentowy PDF (sekcje A–F: stok, magazyn, S2I3, SPR, podsumowanie, podpisy)?"):
            self.generate_remanent_pdf_report(finished_id)

    def get_finished_sessions(self):
        return [
            s for s in self.db.get("remanent_sessions", {}).values()
            if s.get("status") == "FINISHED" or s.get("is_finished", False)
        ]

    def export_session_diff_report(self, sess_id: str):
        sess = self.db.get("remanent_sessions", {}).get(sess_id)
        if not sess:
            return
        diffs = self._compute_session_diffs(sess)
        if not diffs:
            messagebox.showinfo("Raport różnic", "Brak pozycji do raportu.")
            return
        rows = []
        for d in diffs:
            code, name, wh, sys_q, scn_q, delta, loc_disp = d
            info = self.products_db.get(code, {})
            cost = float(info.get("cost", 0.0) or 0.0)
            value = abs(delta) * cost
            suspicious = self._is_suspicious_diff(sys_q, scn_q, cost)
            rows.append((code, name, wh, sys_q, scn_q, delta, f"{value:.2f}", "TAK" if suspicious else "", loc_disp))
        headers = ["Kod", "Nazwa części", "Magazyn", "Stan Systemowy", "Zeskanowano", "Różnica", "Wartość różnicy [PLN]", "Podejrzana", "Lokalizacja"]
        path = ExportManager.export(rows, headers, fmt="xlsx", suggested_name=f"Raport_Remanent_{sess_id}")
        if path:
            messagebox.showinfo("Raport zapisany", f"Raport różnic zapisano w pliku:\n{path}")

    def _build_stock_tab(self):
        pane = tb.Panedwindow(self.tab_stock, orient=tk.HORIZONTAL)
        pane.pack(fill=tk.BOTH, expand=True)

        left_f = tb.Labelframe(pane, text=" Minima Magazynowe (STOK_WYMAGANE) ", padding=8, bootstyle="primary")
        right_f = tb.Labelframe(pane, text=" Pozycje do Zamówienia (Braki) ", padding=8, bootstyle="danger")
        pane.add(left_f, weight=1)
        pane.add(right_f, weight=1)

        l_bar = tb.Frame(left_f)
        l_bar.pack(fill=tk.X, pady=(0, 6))
        tb.Button(l_bar, text="Edytuj minimum STOK", command=lambda: self._edit_req_from_tree("ILOŚĆ_STOK"), bootstyle="warning").pack(side=tk.LEFT)
        tb.Button(l_bar, text="Edytuj minimum S2I3", command=lambda: self._edit_req_from_tree("ILOŚĆ_S2I3"), bootstyle="warning-outline").pack(side=tk.LEFT, padx=6)

        cols_req = ("Kod", "Nazwa części", "Dostępne STOK", "Wymagane STOK", "Dost. S2I3", "Wym. S2I3", "Status", "Zamienniki")
        self.tree_req = tb.Treeview(left_f, columns=cols_req, show="headings", height=20)
        for c, w in zip(cols_req, [115, 195, 80, 90, 70, 70, 95, 130]):
            self.tree_req.heading(c, text=c)
            self.tree_req.column(c, width=w, anchor="w" if c == "Nazwa części" else "center")
        self.tree_req.pack(fill=tk.BOTH, expand=True)
        self.tree_req.bind("<Double-1>", lambda e: self.open_part_card(
            self.tree_req.item(self.tree_req.selection()[0], "values")[0]) if self.tree_req.selection() else None)

        r_bar = tb.Frame(right_f)
        r_bar.pack(fill=tk.X, pady=(0, 6))
        tb.Button(r_bar, text="Eksportuj Listę Zakupową (PDF / XLSX / CSV)", command=self.generate_shopping_list_dialog, bootstyle="danger").pack(side=tk.RIGHT)
        tb.Button(r_bar, text="Zamówienia w drodze...", command=self.open_orders_dialog, bootstyle="info-outline").pack(side=tk.LEFT)
        tb.Button(r_bar, text="Zamów zaznaczoną", command=self._order_selected_reorder, bootstyle="warning").pack(side=tk.LEFT, padx=6)

        cols_re = ("Kod", "Nazwa części", "Stan łącznie", "Wymagane", "Do zamówienia", "W drodze", "Wym. S2I3", "Do zam. S2I3", "Zamienniki")
        self.tree_reorder = tb.Treeview(right_f, columns=cols_re, show="headings", height=20)
        for c, w in zip(cols_re, [120, 185, 75, 75, 90, 70, 70, 85, 120]):
            self.tree_reorder.heading(c, text=c)
            self.tree_reorder.column(c, width=w, anchor="w" if c == "Nazwa części" else "center")
        self.tree_reorder.pack(fill=tk.BOTH, expand=True)
        self.tree_reorder.bind("<Double-1>", lambda e: self.open_part_card(
            self.tree_reorder.item(self.tree_reorder.selection()[0], "values")[0]) if self.tree_reorder.selection() else None)

    def _order_selected_reorder(self):
        sel = self.tree_reorder.selection()
        if not sel:
            return messagebox.showinfo("Zamówienie", "Zaznacz pozycję z braków do zamówienia.", parent=self)
        vals = self.tree_reorder.item(sel[0], "values")
        code, name = str(vals[0]), str(vals[1])
        try:
            qty = int(float(str(vals[4]).replace(",", ".")))
        except (ValueError, TypeError):
            qty = 0
        if qty <= 0:
            return messagebox.showinfo("Zamówienie", f"{code}: brak do zamówienia (może być już w drodze).", parent=self)
        self.create_order(code, name, qty)

    def refresh_orders_dialog_if_open(self):
        win = getattr(self, "_orders_win", None)
        if win is not None:
            try:
                if win.winfo_exists():
                    self._fill_orders_tree()
            except Exception:
                self._orders_win = None
                self._orders_tree = None

    def _close_orders_dialog(self):
        win = getattr(self, "_orders_win", None)
        self._orders_win = None
        self._orders_tree = None
        if win is not None:
            try:
                win.destroy()
            except Exception:
                pass

    def open_orders_dialog(self):
        if getattr(self, "_orders_win", None) is not None:
            self._orders_win.lift()
            return
        win = tb.Toplevel(self)
        self._orders_win = win
        win.title("Zamówienia w drodze")
        win.geometry("920x480")
        cols = ("ID", "Data", "Kod", "Nazwa", "Zamówiono", "Przyjęto", "Pozostało", "Status", "PV/REP")
        tree = tb.Treeview(win, columns=cols, show="headings")
        self._orders_tree = tree
        for c, w in zip(cols, [160, 120, 120, 220, 85, 80, 85, 115, 120]):
            tree.heading(c, text=c)
            tree.column(c, width=w, anchor="w" if c == "Nazwa" else "center")
        tree.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        bar = tb.Frame(win)
        bar.pack(fill=tk.X, padx=10, pady=(0, 10))
        tb.Button(bar, text="Zarejestruj dostawę...", command=self._delivery_dialog, bootstyle="success").pack(side=tk.LEFT)
        tb.Button(bar, text="Odśwież z chmury", command=self.load_orders_from_cloud).pack(side=tk.LEFT, padx=6)
        tb.Button(bar, text="Zamknij", command=self._close_orders_dialog).pack(side=tk.RIGHT)
        win.protocol("WM_DELETE_WINDOW", self._close_orders_dialog)
        self._fill_orders_tree()

    def _fill_orders_tree(self):
        tree = getattr(self, "_orders_tree", None)
        if not tree:
            return
        for it in tree.get_children():
            tree.delete(it)
        for o in sorted(self.orders, key=lambda x: x.get("date", ""), reverse=True):
            ordered = self.get_safe_int(o.get("qty_ordered", 0))
            received = self.get_safe_int(o.get("qty_received", 0))
            st = self._order_status(o)
            tree.insert("", tk.END, values=(o.get("id", ""), o.get("date", ""), o.get("code", ""), o.get("name", ""),
                                            ordered, received, max(0, ordered - received), st, o.get("pv", "")),
                        tags=("ok" if st == "PRZYJETE" else "deficit",))

    def _delivery_dialog(self):
        tree = getattr(self, "_orders_tree", None)
        sel = tree.selection() if tree else []
        if not sel:
            return messagebox.showinfo("Dostawa", "Zaznacz zamówienie na liście.", parent=self)
        oid = tree.item(sel[0], "values")[0]
        order = next((o for o in self.orders if o.get("id") == oid), None)
        if not order:
            return
        left = self.get_safe_int(order.get("qty_ordered", 0)) - self.get_safe_int(order.get("qty_received", 0))
        if left <= 0:
            return messagebox.showinfo("Dostawa", "To zamówienie jest już w pełni przyjęte.", parent=self)
        win = tb.Toplevel(self)
        win.title(f"Dostawa do {order['id']}")
        win.geometry("560x340")
        win.grab_set()
        tb.Label(win, text=f"{order['code']} — {order.get('name', '')}", font=("Segoe UI", 10, "bold")).pack(pady=(12, 2))
        tb.Label(win, text=f"Do przyjęcia: {left} szt. (zamówiono {order['qty_ordered']}, już przyjęto {order['qty_received']})").pack()
        order_info = self.products_db.get(norm_code(order.get("code", "")), {})
        wh_var = tk.StringVar(value=default_receipt_warehouse(order_info))
        qty_var = tk.IntVar(value=left)
        row = tb.Frame(win)
        row.pack(pady=8)
        tb.Label(row, text="Magazyn:").pack(side=tk.LEFT)
        tb.Combobox(row, textvariable=wh_var, values=list(WAREHOUSES.keys()), state="readonly", width=16).pack(side=tk.LEFT, padx=4)
        row2 = tb.Frame(win)
        row2.pack(pady=4)
        tb.Label(row2, text="Ilość dostawy:").pack(side=tk.LEFT)
        tb.Spinbox(row2, from_=1, to=max(1, left), textvariable=qty_var, width=8).pack(side=tk.LEFT, padx=4)
        print_var = tk.BooleanVar(value=False)
        tb.Checkbutton(row2, text="Drukuj etykietę", variable=print_var, bootstyle="info-round-toggle").pack(side=tk.LEFT, padx=(12, 4))
        label_qty_var = tk.IntVar(value=1)
        tb.Label(row2, text="Liczba:").pack(side=tk.LEFT)
        tb.Spinbox(row2, from_=1, to=999, textvariable=label_qty_var, width=5).pack(side=tk.LEFT, padx=4)

        def _ok():
            if self.register_delivery(order, _var_int(qty_var, left), wh_var.get(),
                                      print_labels=print_var.get(), label_count=_var_int(label_qty_var, 1)):
                win.destroy()
        tb.Button(win, text="Przyjmij dostawę", command=_ok, bootstyle="success").pack(pady=8)

    def _edit_req_from_tree(self, wh_key: str = "ILOŚĆ_STOK"):
        sel = self.tree_req.selection()
        if not sel:
            return
        vals = self.tree_req.item(sel[0], "values")
        self.edit_required_stock_popup(vals[0], vals[1], wh_key=wh_key)

    def refresh_required_stock_table(self):
        if not hasattr(self, "tree_req"):
            return
        rows = []
        for code, info in self.products_db.items():
            req = self.stok_wymagane_dict.get(code, self.stock_limits.get(code, {}).get("ILOŚĆ_STOK", 0))
            req_s2 = self.stok_wymagane_s2i3_dict.get(code, self.stock_limits.get(code, {}).get("ILOŚĆ_S2I3", 0))
            stok = info.get("stocks", {}).get("ILOŚĆ_STOK", 0)
            s2_cur = info.get("stocks", {}).get("ILOŚĆ_S2I3", 0)
            if req <= 0 and req_s2 <= 0:
                continue
            avail = max(0, stok - self.get_reserved_qty(code))
            if req > 0:
                status = "BRAK (0)" if avail == 0 else ("PONIŻEJ MIN" if avail < req else "OK")
                tag = "brak" if avail == 0 else ("deficit" if avail < req else "ok")
            else:
                status = "BRAK (0)" if s2_cur == 0 else ("PONIŻEJ MIN S2I3" if s2_cur < req_s2 else "OK")
                tag = "brak" if s2_cur == 0 else ("deficit" if s2_cur < req_s2 else "ok")
            rows.append((code, (code, info.get("name", ""), avail, req if req > 0 else "-", s2_cur,
                                req_s2 if req_s2 > 0 else "-", status,
                                ", ".join(info.get("alts", []))), (tag,)))
        self._sync_tree_rows(self.tree_req, rows)

    def refresh_reorder_table(self):
        if not hasattr(self, "tree_reorder"):
            return
        rows = []
        for code, info in self.products_db.items():
            req = self.stok_wymagane_dict.get(code, self.stock_limits.get(code, {}).get("ILOŚĆ_STOK", 0))
            req_s2 = self.stok_wymagane_s2i3_dict.get(code, self.stock_limits.get(code, {}).get("ILOŚĆ_S2I3", 0))
            st = info.get("stocks", {})
            comb = sum(self.get_safe_int(q) for q in st.values())
            s2_cur = self.get_safe_int(st.get("ILOŚĆ_S2I3", 0))
            on_way = self.open_ordered_qty(code)
            to_order = max(0, req - comb - on_way) if req > 0 else 0
            if (req > 0 and (comb < req or on_way > 0)) or (req_s2 > 0 and s2_cur < req_s2):
                rows.append((code, (code, info.get("name", ""), comb,
                                    req if req > 0 else "-", to_order if req > 0 else "-",
                                    on_way if on_way > 0 else "-",
                                    req_s2 if req_s2 > 0 else "-", (req_s2 - s2_cur) if req_s2 > 0 else "-",
                                    ", ".join(info.get("alts", []))), ("deficit",)))
        self._sync_tree_rows(self.tree_reorder, rows)

    # =========================================================================
    # ZAKŁADKA 7: HISTORIA CZĘŚCI & ARCHIWUM SESJI REMANENTOWYCH
    # =========================================================================
    def _build_history_tab(self):
        sub_nb = tb.Notebook(self.tab_history)
        sub_nb.pack(fill=tk.BOTH, expand=True)

        tab_s = tb.Frame(sub_nb, padding=8)
        tab_p = tb.Frame(sub_nb, padding=8)
        sub_nb.add(tab_s, text=" Sesje Remanentowe ")
        sub_nb.add(tab_p, text=" Historia Operacji Części ")

        s_bar = tb.Frame(tab_s)
        s_bar.pack(fill=tk.X, pady=(0, 6))
        tb.Button(s_bar, text="Wznów / Otwórz sesję", command=self._resume_selected_session, bootstyle="success").pack(side=tk.LEFT, padx=4)
        tb.Button(s_bar, text="Eksportuj Raport Różnic (.xlsx)", command=self._export_selected_session, bootstyle="info").pack(side=tk.LEFT, padx=4)
        tb.Button(s_bar, text="Raport PDF (sekcje A–F)", command=self._report_selected_session_pdf, bootstyle="danger-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(s_bar, text="Usuń sesję", command=self._delete_selected_session, bootstyle="danger-outline").pack(side=tk.RIGHT, padx=4)
        tb.Button(s_bar, text="Przywróć usuniętą (Ctrl+Z)", command=self.restore_deleted_session, bootstyle="secondary-outline").pack(side=tk.RIGHT, padx=4)

        s_cols = ("ID Sesji", "Tytuł", "Status", "Ostatnia zmiana", "Czas (s)")
        self.tree_sessions = tb.Treeview(tab_s, columns=s_cols, show="headings", height=18)
        for c, w in zip(s_cols, [180, 380, 130, 160, 90]):
            self.tree_sessions.heading(c, text=c)
            self.tree_sessions.column(c, width=w, anchor="w" if c == "Tytuł" else "center")
        self.tree_sessions.pack(fill=tk.BOTH, expand=True)

        p_bar = tb.Frame(tab_p)
        p_bar.pack(fill=tk.X, pady=(0, 6))
        tb.Label(p_bar, text="Filtruj kod / dokument:").pack(side=tk.LEFT, padx=(0, 6))
        self.hist_filter_ent = tb.Entry(p_bar, width=30)
        self.hist_filter_ent.pack(side=tk.LEFT, padx=(0, 8))
        tb.Button(p_bar, text="Pobierz historię z Google Sheets", command=self.load_full_part_history, bootstyle="primary").pack(side=tk.LEFT)
        tb.Button(p_bar, text="Eksportuj historię do Excela (.xlsx)", command=self.export_history, bootstyle="success").pack(side=tk.RIGHT, padx=4)

        p_cols = ("Data", "Typ", "ID Dok.", "Kod", "Nazwa", "Magazyn", "Ilość", "Stan po", "Stanowisko")
        self.tree_part_hist = tb.Treeview(tab_p, columns=p_cols, show="headings", height=18)
        for c, w in zip(p_cols, [135, 100, 150, 120, 240, 115, 70, 75, 95]):
            self.tree_part_hist.heading(c, text=c)
            self.tree_part_hist.column(c, width=w, anchor="w" if c == "Nazwa" else "center")
        self.tree_part_hist.pack(fill=tk.BOTH, expand=True)

    def refresh_sessions_table(self):
        if not hasattr(self, "tree_sessions"):
            return
        for item in self.tree_sessions.get_children():
            self.tree_sessions.delete(item)
        sessions = sorted(self.db.get("remanent_sessions", {}).values(), key=lambda x: x.get("updated_at", ""), reverse=True)
        for s in sessions:
            tag = "ok" if s.get("status") == "FINISHED" else "surplus"
            self.tree_sessions.insert(
                "", tk.END, values=(s["id"], s["title"], s["status"], s.get("updated_at", ""), s.get("elapsed_sec", 0)), tags=(tag,)
            )

    def _resume_selected_session(self):
        sel = self.tree_sessions.selection()
        if not sel:
            return
        sess_id = self.tree_sessions.item(sel[0], "values")[0]
        self.load_session_into_scanner(sess_id)

    def _export_selected_session(self):
        sel = self.tree_sessions.selection()
        if not sel:
            return
        sess_id = self.tree_sessions.item(sel[0], "values")[0]
        self.export_session_diff_report(sess_id)

    def _report_selected_session_pdf(self):
        sel = self.tree_sessions.selection()
        if not sel:
            return messagebox.showinfo("Raport PDF", "Zaznacz zakończoną sesję remanentową na liście.")
        sess_id = self.tree_sessions.item(sel[0], "values")[0]
        self.generate_remanent_pdf_report(sess_id)

    def _delete_selected_session(self):
        sel = self.tree_sessions.selection()
        if not sel:
            return
        sess_id = self.tree_sessions.item(sel[0], "values")[0]
        sess = self.db.get("remanent_sessions", {}).pop(sess_id, None)
        if sess:
            self.db.setdefault("deleted_sessions_stack", []).append(sess)
            save_local_db(self.db)
            self.refresh_sessions_table()
            self.show_toast("Usunięto sesję", f"Sesja {sess_id} przeniesiona do kosza (Ctrl+Z przywraca).", "warning")

    def restore_deleted_session(self):
        stack = self.db.get("deleted_sessions_stack", [])
        if not stack:
            return
        sess = stack.pop()
        self.db.setdefault("remanent_sessions", {})[sess["id"]] = sess
        save_local_db(self.db)
        self.refresh_sessions_table()
        self.show_toast("Przywrócono sesję", f"Sesja {sess['id']} została przywrócona.", "success")

    def load_full_part_history(self):
        if not self.is_online or not self.ws_historia:
            return messagebox.showwarning("Offline", "Historia operacji wymaga połączenia z Google Sheets.")
        flt = self.hist_filter_ent.get().strip().lower()

        def _worker():
            try:
                with self.gsheets_lock:
                    rows = self.gw.get_all_values(self.ws_historia)[1:][::-1]
                def _fill():
                    for item in self.tree_part_hist.get_children():
                        self.tree_part_hist.delete(item)
                    for r in rows[:300]:
                        line = " ".join(str(x) for x in r).lower()
                        if flt and flt not in line:
                            continue
                        padded = (r + [""] * 9)[:9]
                        self.tree_part_hist.insert("", tk.END, values=padded)
                self._ui_after(0, _fill)
            except Exception as e:
                self.log_error(f"Blad pobierania historii: {e}")

        threading.Thread(target=_worker, daemon=True).start()
        
    def export_history(self):
        if not HAS_OPENPYXL:
            return messagebox.showwarning("Brak biblioteki", "Zainstaluj pakiet 'openpyxl' (pip install openpyxl).")

        rows = [self.tree_part_hist.item(iid, "values") for iid in self.tree_part_hist.get_children()]
        if not rows:
            conn = sqlite3.connect(SQLITE_DB_FILE)
            rows = conn.execute(
                "SELECT timestamp, op_type, doc_id, part_code, part_name, warehouse, qty_str, stock_after, employee FROM history ORDER BY timestamp DESC"
            ).fetchall()
            conn.close()

        if not rows:
            return messagebox.showinfo("Brak danych", "Brak wpisów historii do wyeksportowania. Pobierz historię lub wykonaj operację.")

        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile=f"Historia_operacji_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
        )
        if not path:
            return

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Historia Operacji"
        headers = ["Data i godzina", "Typ operacji", "ID Dokumentu", "Kod części", "Nazwa części", "Magazyn", "Ilość", "Stan po operacji", "Pracownik / Stanowisko"]
        ws.append(headers)
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color="0055A4", end_color="0055A4", fill_type="solid")
            cell.alignment = Alignment(horizontal="center")

        for r in rows:
            ws.append(list(r))

        for col_cells in ws.columns:
            max_len = max(len(str(c.value or "")) for c in col_cells)
            ws.column_dimensions[col_cells[0].column_letter].width = max_len + 4

        wb.save(path)
        messagebox.showinfo("Eksport zakończony", f"Wyeksportowano {len(rows)} wpisów historii do:\n{path}")
# =========================================================================
    # ZAKŁADKA 8: WYCENIARKA (POJEDYNCZA + ZAPIS ONLINE & ZBIORCZA + SCHOWEK)
    # =========================================================================
    def _build_pricer_tab(self):
        sub_nb = tb.Notebook(self.tab_pricer)
        sub_nb.pack(fill=tk.BOTH, expand=True)

        tab_single = tb.Frame(sub_nb, padding=10)
        tab_multi = tb.Frame(sub_nb, padding=10)
        tab_vhist = tb.Frame(sub_nb, padding=10)

        sub_nb.add(tab_single, text=" Kalkulator Pojedynczy ")
        sub_nb.add(tab_multi, text=" Kosztorys Zbiorczy (Wiele części) ")
        sub_nb.add(tab_vhist, text=" Archiwum Wycen ")

        # --- Kalkulator pojedynczy ---
        form = tb.Labelframe(tab_single, text=" Kalkulacja ceny sprzedaży (Netto / Brutto) ", padding=12, bootstyle="primary")
        form.pack(fill=tk.X, pady=(0, 10))

        r1 = tb.Frame(form)
        r1.pack(fill=tk.X, pady=4)
        tb.Label(r1, text="Wybierz część z bazy:", width=22).pack(side=tk.LEFT)
        self.pricer_barcode_combo = tb.Combobox(r1, width=48)
        self.pricer_barcode_combo.pack(side=tk.LEFT, padx=5)
        LiveSearchComboboxHelper(self.pricer_barcode_combo, lambda: self.parts_list)
        self.pricer_barcode_combo.bind("<<ComboboxSelected>>", self._on_pricer_part_selected)

        r2 = tb.Frame(form)
        r2.pack(fill=tk.X, pady=4)
        tb.Label(r2, text="Cena zakupu netto (PLN):", width=22).pack(side=tk.LEFT)
        self.pricer_cost_ent = tb.Entry(r2, width=16)
        self.pricer_cost_ent.pack(side=tk.LEFT, padx=5)

        tb.Label(r2, text="Robocizna netto (PLN):").pack(side=tk.LEFT, padx=(15, 5))
        self.pricer_labor_ent = tb.Entry(r2, width=14)
        self.pricer_labor_ent.insert(0, "0.00")
        self.pricer_labor_ent.pack(side=tk.LEFT, padx=5)

        tb.Button(r2, text="Oblicz wycenę", command=self.calculate_single_price, bootstyle="success").pack(side=tk.LEFT, padx=10)
        tb.Button(r2, text="Zapisz wycenę i wyślij (Sheets)", command=self.save_single_valuation_online, bootstyle="primary").pack(side=tk.LEFT, padx=5)

        self.lbl_pricer_result = tb.Label(
            tab_single, text="Wprowadź cenę zakupu, aby obliczyć marżę, cenę netto oraz brutto (23% VAT).", font=("Segoe UI", 11, "bold")
        )
        self.lbl_pricer_result.pack(anchor="w", pady=10)

        # --- Kosztorys zbiorczy ---
        mv_top = tb.Frame(tab_multi)
        mv_top.pack(fill=tk.X, pady=(0, 6))

        tb.Label(mv_top, text="Część:").pack(side=tk.LEFT, padx=(0, 4))
        self.mv_barcode_combo = tb.Combobox(mv_top, width=36)
        self.mv_barcode_combo.pack(side=tk.LEFT, padx=(0, 6))
        LiveSearchComboboxHelper(self.mv_barcode_combo, lambda: self.parts_list)
        self.mv_barcode_combo.bind("<<ComboboxSelected>>", self._on_mv_part_selected)

        tb.Label(mv_top, text="Zakup netto:").pack(side=tk.LEFT, padx=(4, 4))
        self.mv_cost_ent = tb.Entry(mv_top, width=10)
        self.mv_cost_ent.pack(side=tk.LEFT, padx=(0, 6))

        tb.Label(mv_top, text="Ilość:").pack(side=tk.LEFT, padx=(4, 4))
        self.mv_qty_var = tk.IntVar(value=1)
        tb.Spinbox(mv_top, from_=1, to=999, textvariable=self.mv_qty_var, width=5).pack(side=tk.LEFT, padx=(0, 8))

        tb.Button(mv_top, text="+ Dodaj pozycję", command=self.add_mv_item, bootstyle="success").pack(side=tk.LEFT, padx=4)
        tb.Button(mv_top, text="Wyczyść", command=self.clear_mv_items, bootstyle="danger-outline").pack(side=tk.RIGHT, padx=4)
        tb.Button(mv_top, text="Kopiuj do schowka", command=self.copy_mv_to_clipboard, bootstyle="info").pack(side=tk.RIGHT, padx=4)
        tb.Button(mv_top, text="Zapisz w Archiwum Wycen", command=self.save_mv_to_archive, bootstyle="primary").pack(side=tk.RIGHT, padx=4)

        mv_cols = ("Kod", "Nazwa", "Ilość", "Zakup netto", "Mnożnik", "Sprzedaż netto", "Sprzedaż brutto")
        self.mv_tree = tb.Treeview(tab_multi, columns=mv_cols, show="headings", height=14)
        for c, w in zip(mv_cols, [120, 290, 60, 105, 80, 115, 115]):
            self.mv_tree.heading(c, text=c)
            self.mv_tree.column(c, width=w, anchor="w" if c == "Nazwa" else "center")
        self.mv_tree.pack(fill=tk.BOTH, expand=True)

        self.lbl_mv_summary = tb.Label(tab_multi, text="SUMA KOSZTORYSU: 0.00 PLN netto | 0.00 PLN brutto", font=("Segoe UI", 11, "bold"), bootstyle="info")
        offer_bar = tb.Frame(tab_multi)
        offer_bar.pack(fill=tk.X, pady=(6, 0))
        tb.Button(offer_bar, text=tr("offer.generate"), command=self.generate_offer_pdf,
                  bootstyle="success").pack(side=tk.RIGHT, padx=6)
        self.lbl_mv_summary.pack(anchor="e", pady=8)

        # --- Archiwum wycen ---
        vh_cols = ("ID", "Data", "Opis / Pozycje", "Suma Netto", "Suma Brutto")
        vh_bar = tb.Frame(tab_vhist)
        vh_bar.pack(fill=tk.X, pady=(0, 6))
        tb.Button(
            vh_bar,
            text="Eksportuj archiwum wycen do Excela (.xlsx)",
            command=self.export_valuations,
            bootstyle="success",
        ).pack(side=tk.RIGHT)
        self.tree_val_hist = tb.Treeview(tab_vhist, columns=vh_cols, show="headings", height=18)
        for c, w in zip(vh_cols, [160, 140, 420, 120, 120]):
            self.tree_val_hist.heading(c, text=c)
            self.tree_val_hist.column(c, width=w, anchor="w" if c == "Opis / Pozycje" else "center")
        self.tree_val_hist.pack(fill=tk.BOTH, expand=True)

    def _compute_sell_price(self, cost_net: float, code: str = "") -> tuple:
        s = self.db.get("settings", {})
        group_margins = s.get("margin_by_group", {}) or {}
        grp = self.get_part_group(code) if code else ""
        if grp and grp in group_margins:
            try:
                multi = float(group_margins[grp])
            except (TypeError, ValueError):
                multi = float(s.get("multi_low", 2.0))
        else:
            threshold = float(s.get("threshold", 200.0))
            multi = float(s.get("multi_high", 1.6)) if cost_net > threshold else float(s.get("multi_low", 2.0))
        sell_net = round(cost_net * multi, 2)
        sell_gross = round(sell_net * 1.23, 2)
        return multi, sell_net, sell_gross

    def _on_pricer_part_selected(self, event=None):
        code = norm_code(self.pricer_barcode_combo.get().split("|")[0])
        info = self.products_db.get(code)
        if info:
            locs = self._format_locations_display(info.get("locations", {}))
            if info.get("cost", 0) > 0:
                self.pricer_cost_ent.delete(0, tk.END)
                self.pricer_cost_ent.insert(0, f"{info['cost']:.2f}")
            self.update_status(f"Wybrano: {info['name']} | Ost. cena: {info.get('cost', 0):.2f} zł | Lokalizacja: {locs or 'brak'}")

    def _on_mv_part_selected(self, event=None):
        code = norm_code(self.mv_barcode_combo.get().split("|")[0])
        info = self.products_db.get(code)
        if info and info.get("cost", 0) > 0:
            self.mv_cost_ent.delete(0, tk.END)
            self.mv_cost_ent.insert(0, f"{info['cost']:.2f}")

    def calculate_single_price(self):
        cost = self.get_safe_float(self.pricer_cost_ent.get())
        labor = self.get_safe_float(self.pricer_labor_ent.get())
        if cost <= 0 and labor <= 0:
            return messagebox.showwarning("Brak kwoty", "Podaj dodatnią cenę zakupu lub robocizny.")
        raw_code = norm_code(self.pricer_barcode_combo.get().split("|")[0])
        _, raw_code, _ = self.resolve_barcode(raw_code)
        multi, part_net, _ = self._compute_sell_price(cost, raw_code)
        total_net = round(part_net + labor, 2)
        total_gross = round(total_net * 1.23, 2)
        self.calculated_data = (raw_code, cost, total_net, total_gross)
        self.lbl_pricer_result.config(
            text=(
                f"Mnożnik: x{multi:.2f} | Część netto: {part_net:.2f} PLN | "
                f"Razem NETTO: {total_net:.2f} PLN | Razem BRUTTO (23% VAT): {total_gross:.2f} PLN"
            ),
            bootstyle="success",
        )

    def save_single_valuation_online(self):
        if not self._require_perm("prices_edit", "zapisu wycen"):
            return
        if not self.calculated_data:
            self.calculate_single_price()
        if not self.calculated_data:
            return
        code, cost, net, gross = self.calculated_data
        val_id = self.generate_next_id("WYC")
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
        self.persist_valuation({
            "id": val_id, "date": now_str, "code": code,
            "name": self.products_db.get(code, {}).get("name", "Wycena ręczna") if code else "Wycena ręczna",
            "cost": cost, "net": net, "gross": gross,
            "employee": self.active_employee_var.get(),
        })
        self.show_toast("Zapisano wycenę", f"Wycena {val_id} zapisana (arkusz WYCENY).", "success")

    def add_mv_item(self):
        raw_sel = self.mv_barcode_combo.get().strip()
        code = raw_sel.split("|")[0].strip() if raw_sel else "USŁUGA/CZĘŚĆ"
        name = raw_sel.split("|")[1].strip() if "|" in raw_sel else raw_sel or "Pozycja ręczna"
        cost = self.get_safe_float(self.mv_cost_ent.get())
        qty = max(1, _var_int(self.mv_qty_var, 1))
        if cost <= 0:
            return messagebox.showwarning("Błąd", "Podaj cenę zakupu netto większą od 0.")

        multi, unit_net, _ = self._compute_sell_price(cost, code)
        sum_net = round(unit_net * qty, 2)
        sum_gross = round(sum_net * 1.23, 2)

        self.multi_val_items.append({
            "code": code,
            "name": name,
            "qty": qty,
            "cost": cost,
            "multi": multi,
            "net": sum_net,
            "gross": sum_gross,
        })
        self._refresh_mv_tree()

    def _refresh_mv_tree(self):
        for item in self.mv_tree.get_children():
            self.mv_tree.delete(item)
        tot_net = 0.0
        tot_gross = 0.0
        for it in self.multi_val_items:
            tot_net += it["net"]
            tot_gross += it["gross"]
            self.mv_tree.insert(
                "", tk.END, values=(it["code"], it["name"], it["qty"], f"{it['cost']:.2f}", f"x{it['multi']:.2f}", f"{it['net']:.2f}", f"{it['gross']:.2f}")
            )
        self.lbl_mv_summary.config(text=f"SUMA KOSZTORYSU: {tot_net:.2f} PLN netto | {tot_gross:.2f} PLN brutto")

    def clear_mv_items(self):
        self.multi_val_items = []
        self._refresh_mv_tree()

    def save_mv_to_archive(self):
        if not self._require_perm("prices_edit", "zapisu wycen"):
            return
        if not self.multi_val_items:
            return
        val_id = self.generate_next_id("WYC")
        tot_net = round(sum(i["net"] for i in self.multi_val_items), 2)
        tot_gross = round(sum(i["gross"] for i in self.multi_val_items), 2)
        desc = ", ".join(f"{i['code']} x{i['qty']}" for i in self.multi_val_items)
        self.persist_valuation({
            "id": val_id,
            "date": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "code": "",
            "name": f"Kosztorys: {desc[:180]}",
            "cost": round(sum(i["cost"] * i["qty"] for i in self.multi_val_items), 2),
            "net": tot_net,
            "gross": tot_gross,
            "employee": self.active_employee_var.get(),
        })
        self.show_toast("Zapisano wycenę", f"Kosztorys {val_id} dodany do arkusza WYCENY.", "success")

    def refresh_valuations_history_tree(self):
        if not hasattr(self, "tree_val_hist"):
            return
        for item in self.tree_val_hist.get_children():
            self.tree_val_hist.delete(item)
        for v in reversed(self.db.get("valuations", [])):
            self.tree_val_hist.insert(
                "", tk.END, values=(v.get("id", ""), v.get("date", ""), v.get("name", v.get("desc", "")),
                                    f"{v.get('net', 0):.2f} PLN", f"{v.get('gross', 0):.2f} PLN")
            )

    def open_pricer_settings(self):
        win = tb.Toplevel(self)
        win.title("Ustawienia Wyceniarki i Powiadomień E-mail")
        win.geometry("460x320")
        win.grab_set()

        s = self.db.get("settings", {})
        entries = {}
        fields = [
            ("multi_high", "Mnożnik powyżej progu:"),
            ("multi_low", "Mnożnik poniżej progu:"),
            ("threshold", "Próg kwotowy netto (PLN):"),
            ("smtp_sender", "E-mail nadawcy SMTP:"),
            ("smtp_recipient", "E-mail odbiorcy raportów:"),
        ]
        for k, lbl in fields:
            r = tb.Frame(win)
            r.pack(fill="x", padx=15, pady=6)
            tb.Label(r, text=lbl, width=25).pack(side="left")
            ent = tb.Entry(r)
            ent.insert(0, str(s.get(k, "")))
            ent.pack(side="left", fill="x", expand=True)
            entries[k] = ent

        def save_s():
            s["multi_high"] = self.get_safe_float(entries["multi_high"].get()) or 1.6
            s["multi_low"] = self.get_safe_float(entries["multi_low"].get()) or 2.0
            s["threshold"] = self.get_safe_float(entries["threshold"].get()) or 200.0
            s["smtp_sender"] = entries["smtp_sender"].get().strip()
            s["smtp_recipient"] = entries["smtp_recipient"].get().strip()
            self.db["settings"] = s
            save_local_db(self.db)
            win.destroy()
            self.show_toast("Zapisano ustawienia", "Parametry wyceniarki zaktualizowane.", "success")

        tb.Button(win, text="Zapisz ustawienia", command=save_s, bootstyle="success").pack(pady=15)

    def copy_mv_to_clipboard(self):
        if not self.multi_val_items:
            return
        text = "".join(
            [f"Nazwa: {i['name']}\nKod: {i['code']} (x{i['qty']})\nCena: {i['gross']:.2f} zł\n\n" for i in self.multi_val_items]
        )
        text += f"SUMA: {sum(i['gross'] for i in self.multi_val_items):.2f} zł"
        self.clipboard_clear()
        self.clipboard_append(text)
        self.show_toast("Schowek", "Skopiowano wycenę zbiorczą do schowka!", "success")

    # =========================================================================
    # ZAKŁADKA 9: GENERATOR MAILA PANASONIC (A/B/C + WZ) & ODBIÓR NA MIEJSCU
    # =========================================================================
    def _build_panasonic_and_pickup_tab(self):
        sub_nb = tb.Notebook(self.tab_panasonic)
        sub_nb.pack(fill=tk.BOTH, expand=True)

        tab_mail = tb.Frame(sub_nb, padding=8)
        tab_pickup = tb.Frame(sub_nb, padding=12)

        sub_nb.add(tab_mail, text=" Generator Maila Panasonic ")
        sub_nb.add(tab_pickup, text=" Odbiór na miejscu (Dokument TXT) ")

        # ---------------------------------------------------------------------
        # PODZAKŁADKA 1: DOKŁADNY GENERATOR MAILA Z WYCENIARKI
        # ---------------------------------------------------------------------
        self.panasonic_parts_entries = []

        tpl_frame = tb.Frame(tab_mail)
        tpl_frame.pack(fill="x", padx=10, pady=6)
        tb.Label(tpl_frame, text="Szablon wiadomości:", font=("Segoe UI", 9, "bold")).pack(side="left")
        self.panasonic_template_combo = tb.Combobox(tpl_frame, width=34, state="readonly")
        self.panasonic_template_combo.pack(side="left", padx=5)
        tb.Button(tpl_frame, text="Zastosuj", command=self.apply_panasonic_template, bootstyle="info-outline").pack(side="left")
        tb.Button(tpl_frame, text="Zapisz bieżący tekst jako szablon", command=self.save_panasonic_template_from_ui, bootstyle="secondary-outline").pack(side="left", padx=6)
        tb.Button(tpl_frame, text="Edytuj / usuń szablony", command=self.open_panasonic_templates, bootstyle="secondary-outline").pack(side="left")
        self.refresh_panasonic_templates()

        ctrl_frame = tb.Frame(tab_mail)
        ctrl_frame.pack(fill="x", padx=10, pady=6)

        self.panasonic_wz_var = tb.BooleanVar(value=False)
        tb.Checkbutton(
            ctrl_frame,
            text="Generuj jednocześnie wydanie z magazynu (WZ)",
            variable=self.panasonic_wz_var,
            bootstyle="warning-round-toggle",
        ).grid(row=0, column=0, columnspan=3, sticky="w", pady=5)

        tb.Label(ctrl_frame, text="Numer naprawy:", font=("Segoe UI", 9, "bold")).grid(row=1, column=0, sticky="w", pady=5)
        self.panasonic_repair_entry = tb.Entry(ctrl_frame, width=28)
        self.panasonic_repair_entry.grid(row=1, column=1, sticky="w", padx=6, pady=5)

        tb.Label(ctrl_frame, text="Wybierz funkcję:", font=("Segoe UI", 9, "bold")).grid(row=2, column=0, sticky="w", pady=5)
        self.panasonic_func_var = tk.StringVar(value="A")

        tb.Radiobutton(
            ctrl_frame, text="A) Odbiór", variable=self.panasonic_func_var, value="A", command=self.toggle_panasonic_date
        ).grid(row=3, column=0, columnspan=3, sticky="w", padx=5, pady=2)
        tb.Radiobutton(
            ctrl_frame, text="B) Wysyłka od nas", variable=self.panasonic_func_var, value="B", command=self.toggle_panasonic_date
        ).grid(row=4, column=0, columnspan=3, sticky="w", padx=5, pady=2)
        tb.Radiobutton(
            ctrl_frame, text="C) Wysyłka z Horizona", variable=self.panasonic_func_var, value="C", command=self.toggle_panasonic_date
        ).grid(row=5, column=0, columnspan=3, sticky="w", padx=5, pady=2)

        self.panasonic_date_frame = tb.Frame(ctrl_frame)
        tb.Label(self.panasonic_date_frame, text="Data wyjścia:").pack(side="left")
        self.panasonic_date_entry = tb.Entry(self.panasonic_date_frame, width=15)
        self.panasonic_date_entry.pack(side="left", padx=5)
        self.panasonic_date_entry.insert(0, datetime.now().strftime("%Y-%m-%d"))

        self.panasonic_today_var = tk.BooleanVar(value=True)
        self.panasonic_today_check = tb.Checkbutton(
            self.panasonic_date_frame,
            text="Dzisiaj",
            variable=self.panasonic_today_var,
            command=self.set_panasonic_today_date,
        )
        self.panasonic_today_check.pack(side="left", padx=5)

        self.parts_frame_container = tb.Labelframe(tab_mail, text=" Części zamienne ", padding=10, bootstyle="primary")
        self.parts_frame_container.pack(fill="x", padx=10, pady=6)

        self.add_panasonic_part_row()
        self.toggle_panasonic_date()

        tb.Button(
            tab_mail,
            text="Generuj wiadomość i WZ",
            command=self.generate_panasonic_message,
            bootstyle="success",
            padding=(14, 7),
        ).pack(anchor="w", padx=10, pady=5)

        tb.Label(tab_mail, text="Wiadomość do skopiowania:", font=("Segoe UI", 9, "bold")).pack(anchor="w", padx=10, pady=(6, 2))
        self.panasonic_text_res = tk.Text(tab_mail, height=12, font=("Segoe UI", 10), wrap=tk.WORD)
        self.panasonic_text_res.pack(fill="both", expand=True, padx=10, pady=4)

        tb.Button(
            tab_mail,
            text="Kopiuj do schowka",
            command=self.copy_panasonic_text_to_clipboard,
            bootstyle="primary",
        ).pack(fill="x", padx=10, pady=6)

        # ---------------------------------------------------------------------
        # PODZAKŁADKA 2: ODBIÓR NA MIEJSCU (DOKUMENT TXT Z WYCENIARKI)
        # ---------------------------------------------------------------------
        self.pickup_var = tk.StringVar(value="A")

        tb.Radiobutton(
            tab_pickup, text="A - Do naprawy", variable=self.pickup_var, value="A", command=self.update_pickup_ui
        ).grid(row=0, column=0, padx=15, pady=15, sticky="w")
        tb.Radiobutton(
            tab_pickup, text="B - Zakup", variable=self.pickup_var, value="B", command=self.update_pickup_ui
        ).grid(row=0, column=1, padx=15, pady=15, sticky="w")

        self.lbl_repair = tb.Label(tab_pickup, text="Numer naprawy:", font=("Segoe UI", 9, "bold"))
        self.lbl_repair.grid(row=1, column=0, padx=15, pady=6, sticky="w")
        self.entry_repair = tb.Entry(tab_pickup, width=32)
        self.entry_repair.grid(row=1, column=1, padx=15, pady=6, sticky="w")

        tb.Label(tab_pickup, text="Kody kreskowe (oddzielone przecinkiem):", font=("Segoe UI", 9, "bold")).grid(
            row=2, column=0, padx=15, pady=6, sticky="w"
        )
        self.entry_pickup_parts = tb.Entry(tab_pickup, width=52)
        self.entry_pickup_parts.grid(row=2, column=1, columnspan=2, padx=15, pady=6, sticky="w")

        tb.Button(
            tab_pickup,
            text="Generuj Dokument TXT",
            command=self.generate_pickup_doc,
            bootstyle="success",
            padding=(14, 8),
        ).grid(row=3, column=0, columnspan=2, pady=25, padx=15, sticky="w")

    def add_panasonic_part_row(self):
        row_idx = len(self.panasonic_parts_entries)
        row_frame = tb.Frame(self.parts_frame_container)
        row_frame.pack(fill="x", pady=3)

        tb.Label(row_frame, text=f"{row_idx + 1}. Numer części:").pack(side="left")
        part_entry = tb.Combobox(row_frame, width=32)
        part_entry.pack(side="left", padx=5)
        LiveSearchComboboxHelper(part_entry, lambda: self.parts_list)

        tb.Label(row_frame, text="Ilość:").pack(side="left", padx=(5, 0))
        qty_entry = tb.Entry(row_frame, width=6)
        qty_entry.pack(side="left", padx=5)
        qty_entry.insert(0, "1")

        tb.Label(row_frame, text="Magazyn:").pack(side="left", padx=(5, 0))
        wh_combo = tb.Combobox(row_frame, values=["STOK", "MAGAZYN", "S2I3", "SPR", "NIEWPISANA"], width=11, state="readonly")
        wh_combo.pack(side="left", padx=5)
        wh_combo.set("STOK")

        if row_idx == 0:
            tb.Button(row_frame, text=" + ", command=self.add_panasonic_part_row, bootstyle="success").pack(side="left", padx=5)
        else:
            tb.Button(
                row_frame,
                text=" - ",
                command=lambda rf=row_frame, pe=part_entry, qe=qty_entry, wc=wh_combo: self.remove_panasonic_part_row(rf, pe, qe, wc),
                bootstyle="danger",
            ).pack(side="left", padx=5)

        self.panasonic_parts_entries.append((part_entry, qty_entry, wh_combo))

    def remove_panasonic_part_row(self, frame, part_entry, qty_entry, wh_combo):
        self.panasonic_parts_entries.remove((part_entry, qty_entry, wh_combo))
        frame.destroy()
        for idx, (pe, qe, wc) in enumerate(self.panasonic_parts_entries):
            for widget in pe.master.winfo_children():
                if isinstance(widget, (tk.Label, tb.Label)) and "Numer części:" in widget.cget("text"):
                    widget.configure(text=f"{idx + 1}. Numer części:")

    def toggle_panasonic_date(self):
        func = self.panasonic_func_var.get()
        if func in ["B", "C"]:
            self.panasonic_date_frame.grid(row=6, column=0, columnspan=3, sticky="w", pady=5)
            self.set_panasonic_today_date()
        else:
            self.panasonic_date_frame.grid_forget()

    def set_panasonic_today_date(self):
        if self.panasonic_today_var.get():
            self.panasonic_date_entry.configure(state="normal")
            self.panasonic_date_entry.delete(0, tk.END)
            self.panasonic_date_entry.insert(0, datetime.now().strftime("%Y-%m-%d"))
            self.panasonic_date_entry.configure(state="disabled")
        else:
            self.panasonic_date_entry.configure(state="normal")

    def generate_panasonic_message(self):
        repair_no = self.panasonic_repair_entry.get().strip()
        func = self.panasonic_func_var.get()

        if not repair_no:
            messagebox.showwarning("Ostrzeżenie", "Proszę podać numer naprawy!")
            return

        parts_list = []
        for pe, qe, wc in self.panasonic_parts_entries:
            raw_val = pe.get().strip()
            p_code = raw_val.split("|")[0].strip().upper()
            p_qty = qe.get().strip()
            p_wh = wc.get()
            if p_code:
                if not p_qty.isdigit() or int(p_qty) <= 0:
                    messagebox.showerror("Błąd", f"Nieprawidłowa ilość dla części: {p_code}")
                    return
                parts_list.append((p_code, int(p_qty), p_wh))

        if not parts_list:
            messagebox.showwarning("Ostrzeżenie", "Proszę wprowadzić przynajmniej jeden numer części!")
            return

        if self.panasonic_wz_var.get():
            requested = {}
            for code, qty, wh_short in parts_list:
                clean_code = norm_code(code)
                unwritten = wh_short.strip().lower() in {"niewpisana", "niewpisane"}
                wh_full = "niewpisana" if unwritten else (
                    wh_short.strip().upper() if wh_short.strip().upper().startswith("ILOŚĆ_")
                    else f"ILOŚĆ_{wh_short.strip().upper()}"
                )
                part_info = self.products_db.get(clean_code)
                if not unwritten:
                    key = (clean_code, wh_full)
                    requested[key] = requested.get(key, 0) + qty
                    total = requested[key]
                    if not self._validate_issue_stock(part_info, wh_full, total, show_warning=False):
                        cur = self.get_safe_int((part_info or {}).get("stocks", {}).get(wh_full, 0))
                        return messagebox.showerror(
                            "WZ Panasonic",
                            f"Nie można wydać {code} z {wh_full}: stan {cur} szt., łączna żądana ilość {total} szt.",
                            parent=self,
                        )

            for code, qty, wh_short in parts_list:
                clean_code = norm_code(code)
                unwritten = wh_short.strip().lower() in {"niewpisana", "niewpisane"}
                wh_full = "niewpisana" if unwritten else (
                    wh_short.strip().upper() if wh_short.strip().upper().startswith("ILOŚĆ_")
                    else f"ILOŚĆ_{wh_short.strip().upper()}"
                )
                part_info = self.products_db.get(clean_code)
                part_name = part_info["name"] if part_info else f"CZĘŚĆ PANASONIC {code}"
                doc_id = self.generate_next_id("WYD")
                now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
                issue_row = [doc_id, now_str, code, part_name, repair_no, "", qty, wh_full]
                row_idx = part_info["row_index"] if part_info else -1
                col_idx = WAREHOUSES.get(wh_full, {}).get("sheet_col", -1)
                expected = None if unwritten or not part_info else self.get_safe_int(part_info.get("stocks", {}).get(wh_full, 0))
                if part_info and not unwritten and wh_full in part_info["stocks"]:
                    part_info["stocks"][wh_full] = expected - qty
                op = {
                    "type": "WYDANIE", "row_idx": row_idx, "col_idx": col_idx,
                    "mag_name": wh_full, "qty": qty, "code": clean_code, "name": part_name,
                    "issue_data": issue_row, "stanowisko": self.get_operator_signature(),
                    "expected": expected, "niewpisane": unwritten,
                }
                self._run_cloud_op(
                    op, self._apply_cloud_issue,
                    on_error=lambda e, d=doc_id: self.log_error(f"WZ Panasonic {d}: {e or 'tryb offline'} — operacja w kolejce"),
                )

            self.refresh_stan_magazynowy()
            self.refresh_dashboard()

        link = "https://www.panasonicproclub.com/PL_pl/login/?return_path=/PL_pl/service/technical-bulletins/"
        date_out = self.panasonic_date_entry.get().strip() if func in ["B", "C"] else ""

        if func == "A":
            msg = (
                f"Szanowni Państwo,\n"
                f"dziękujemy za zgłoszenie.\n"
                f"Informujemy, iż zamówienie wskazanej części zamiennej zostało zarejestrowane pod nr {repair_no}, część jest gotowa do odbioru.\n"
                f"Zgodnie z procedurą Panasonic ({link}) przypominamy, że podstawą zaakceptowania gwarancyjnej wymiany części jest przesłanie w terminie do 8 dni roboczych od dostawy części zamiennej wypełnego i podpisanego protokołu naprawy (do pobrania). Dla produktów kategorii pomp ciepła oraz klimatyzacji domowej (RAC) także wypłaty za wykonaną czynność serwisową. Wypłata wynagrodzenia za wykonaną czynność serwisową, nastąpi w kolejnym miesiącu kalendarzowym -zgodnie z procedurą Panasonic opublikowaną w systemie Proclub.\n\n"
                f"Prosimy także o odesłanie uszkodzonej części na adres: ul. Siemianowicka 78/10 41-902 Bytom GHP EKO-SERWIS Grzegorz Morawiec z informacją o nr naprawy.\n"
                f"Aby zapewnić sprawną obsługę zapytań, bardzo prosimy o odpowiadanie na email zachowując ciągłość korespondencji, w tym w/w numer zamówienia. Dziękujemy."
            )
        elif func == "B":
            msg = (
                f"Szanowni Państwo,\n"
                f"dziękujemy za zgłoszenie.\n"
                f"Informujemy, iż zamówienie wskazanej części zamiennej zostało zarejestrowane pod nr {repair_no}, termin wyjścia z naszego magazynu: {date_out}\n\n"
                f"Zgodnie z procedurą Panasonic ({link}) przypominamy, że podstawą zaakceptowania gwarancyjnej wymiany części jest przesłanie w terminie do 8 dni roboczych od dostawy części zamiennej wypełnionego i podpisanego protokołu naprawy (do pobrania). Dla produktów kategorii pomp ciepła oraz klimatyzacji domowej (RAC) także wypłaty za wykonaną czynność serwisową. Wypłata wynagrodzenia za wykonaną czynność serwisową, nastąpi w kolejnym miesiącu kalendarzowym -zgodnie z procedurą Panasonic opublikowaną w systemie Proclub.\n\n"
                f"Prosimy także o odesłanie uszkodzonej części na adres: ul. Siemianowicka 78/10 41-902 Bytom GHP EKO-SERWIS Grzegorz Morawiec z informacją o nr naprawy.\n"
                f"Aby zapewnić sprawną obsługę zapytań, bardzo prosimy o odpowiadanie na email zachowując ciągłość korespondencji, w tym w/w numer zamówienia. Dziękujemy."
            )
        else:
            msg = (
                f"Szanowni Państwo,\n"
                f"dziękujemy za zgłoszenie.\n"
                f"Informujemy, iż zamówienie wskazanej części zamiennej zostało zarejestrowane pod nr {repair_no}, termin wyjścia z magazynu wg systemu Panasonic: {date_out}\n\n"
                f"Zgodnie z procedurą Panasonic ({link}) przypominamy, że podstawą zaakceptowania gwarancyjnej wymiany części jest przesłanie w terminie do 8 dni roboczych od dostawy części zamiennej wypełnionego i podpisanego protokołu naprawy (do pobrania). Dla produktów kategorii pomp ciepła oraz klimatyzacji domowej (RAC) także wypłaty za wykonaną czynność serwisową. Wypłata wynagrodzenia za wykonaną czynność serwisową, nastąpi w kolejnym miesiącu kalendarzowym -zgodnie z procedurą Panasonic opublikowaną w systemie Proclub.\n\n"
                f"Prosimy także o odesłanie uszkodzonej części na adres: ul. Siemianowicka 78/10 41-902 Bytom GHP EKO-SERWIS Grzegorz Morawiec z informacją o nr naprawy.\n"
                f"Aby zapewnić sprawną obsługę zapytań, bardzo prosimy o odpowiadanie na email zachowując ciągłość korespondencji, w tym w/w numer zamówienia. Dziękujemy."
            )

        self.panasonic_text_res.delete("1.0", tk.END)
        self.panasonic_text_res.insert(tk.END, msg)

        if self.panasonic_wz_var.get():
            messagebox.showinfo("Sukces", "Wygenerowano wiadomość e-mail oraz pomyślnie wydano towary z bazy (WZ) i zsynchronizowano z historią online.")
        else:
            messagebox.showinfo("Sukces", "Wiadomość e-mail została wygenerowana!")

    def copy_panasonic_text_to_clipboard(self):
        txt = self.panasonic_text_res.get("1.0", tk.END)
        self.clipboard_clear()
        self.clipboard_append(txt)
        messagebox.showinfo("Schowek", "Skopiowano tekst wiadomości do schowka!")

    def update_pickup_ui(self):
        if self.pickup_var.get() == "A":
            self.lbl_repair.grid()
            self.entry_repair.grid()
        else:
            self.lbl_repair.grid_remove()
            self.entry_repair.grid_remove()

    def generate_pickup_doc(self):
        parts = self.entry_pickup_parts.get().strip()
        mode = self.pickup_var.get()
        repair_no = self.entry_repair.get().strip()

        if not parts:
            return
        if mode == "A" and not repair_no:
            return

        content = f"Potwierdzam odbiór części ({parts}) do naprawy ({repair_no})\n\n" if mode == "A" else f"Potwierdzam odbiór części ({parts})\n\n"
        content += "Data:  ________________________\n\n"
        content += "Podpis Odbierającego:  ...........................................................\n\n\n"
        content += "Podpis Wydającego:     ...........................................................\n"

        filename = f"Odbior_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
        with open(filename, "w", encoding="utf-8") as file:
            file.write(content)
        try:
            os.startfile(filename)
        except Exception:
            messagebox.showinfo("Zapisano", f"Wygenerowano plik:\n{os.path.abspath(filename)}")


    # =========================================================================
    # MODUŁ ENSURE_SCHEMA — sprawdza i tworzy arkusze oraz kolumny przy starcie
    # =========================================================================
    def ensure_schema(self):
        """Przy każdym starcie online: tworzy brakujące arkusze (WYCENY, USTAWIENIA,
        HISTORIA_REMANENTÓW, HISTORIA_WYC i pozostałe) oraz uzupełnia brakujące nagłówki."""
        try:
            existing = {}
            for ws in self.gw.retry(self.spreadsheet.worksheets):
                existing.setdefault(str(ws.title).strip().casefold(), ws)
                existing[ws.title] = ws
        except Exception as e:
            self.log_error(f"ensure_schema: nie udało się pobrać listy arkuszy: {e}")
            existing = {}

        def get_or_create(title, headers, cols=10):
            ws = existing.get(title) or existing.get(title.strip().casefold())
            if ws is not None:
                try:
                    header_row = self.gw.retry(ws.row_values, 1)
                except Exception:
                    header_row = []
                missing = []
                for i, h in enumerate(headers, start=1):
                    if len(header_row) < i or str(header_row[i - 1]).strip() != h:
                        missing.append({"range": self.gspread_a1(i, 1), "values": [[h]]})
                if missing:
                    try:
                        self.gw.update_ranges(ws, missing, value_input_option="RAW")
                    except Exception as e:
                        self.log_error(f"ensure_schema: nagłówki {ws.title}: {e}")
                return ws
            ws = self.gw.retry(self.spreadsheet.add_worksheet, title=title, rows=200, cols=max(10, len(headers)))
            self.gw.append_row(ws, headers)
            return ws

        self.ws_wydania = get_or_create('WYDANIA', SHEET_SCHEMAS['WYDANIA'])
        self.ws_przyjecia = get_or_create('PRZYJĘCIA', SHEET_SCHEMAS['PRZYJĘCIA'])
        self.ws_cofniecia = get_or_create('COFNIĘCIA', SHEET_SCHEMAS['COFNIĘCIA'])
        self.ws_akcje = get_or_create('AKCJE', SHEET_SCHEMAS['AKCJE'])
        self.ws_stok_wym = get_or_create('STOK_WYMAGANE', SHEET_SCHEMAS['STOK_WYMAGANE'], cols=5)
        self.ws_log_data = get_or_create('log_data', SHEET_SCHEMAS['log_data'], cols=10)
        self.ws_historia = get_or_create('HISTORIA_OPERACJI', SHEET_SCHEMAS['HISTORIA_OPERACJI'], cols=10)
        self.ws_wyceny = get_or_create('WYCENY', SHEET_SCHEMAS['WYCENY'])
        self.ws_hist_wyc = get_or_create('HISTORIA_WYC', SHEET_SCHEMAS['HISTORIA_WYC'])
        self.ws_hist_rem = get_or_create('HISTORIA_REMANENTÓW', SHEET_SCHEMAS['HISTORIA_REMANENTÓW'])
        self.ws_ustawienia = get_or_create('USTAWIENIA', SHEET_SCHEMAS['USTAWIENIA'])
        self.ws_rezerwacje = get_or_create('REZERWACJE', SHEET_SCHEMAS['REZERWACJE'])
        self.ws_uzytkownicy = get_or_create('UŻYTKOWNICY', SHEET_SCHEMAS['UŻYTKOWNICY'], cols=8)
        self.ws_dziennik_upr = get_or_create('DZIENNIK_UPRAWNIEŃ', SHEET_SCHEMAS['DZIENNIK_UPRAWNIEŃ'], cols=6)
        self.ws_zamowienia = get_or_create('ZAMOWIENIA', SHEET_SCHEMAS['ZAMOWIENIA'], cols=10)
        self.ws_zwroty = get_or_create('ZWROTY', SHEET_SCHEMAS['ZWROTY'], cols=12)
        self.ws_naprawy = get_or_create('NAPRAWY', SHEET_SCHEMAS['NAPRAWY'], cols=8)

        try:
            header_row = self.gw.retry(self.ws_arkusz1.row_values, 1)
            for col_idx, name in ARKUSZ1_HEADERS.items():
                if len(header_row) < col_idx or str(header_row[col_idx - 1]).strip().upper() != name:
                    self.gw.update_cell(self.ws_arkusz1, 1, col_idx, name)
        except Exception as e:
            self.log_error(f"ensure_schema: nagłówki Arkusz1: {e}")

        self._historia_rows_cache = []
        self._historia_rows_time = 0.0

    @staticmethod
    def gspread_a1(col: int, row: int) -> str:
        result = ""
        c = col
        while c:
            c, rem = divmod(c - 1, 26)
            result = chr(65 + rem) + result
        return f"{result}{row}"

    # =========================================================================
    # WSKAŹNIK POŁĄCZENIA (pasek statusu, bez blokujących okien) + sieć
    # =========================================================================
    def _set_connection_status(self, mode: str, detail: str = ""):
        mapping = {
            "online": ("●", "success", tr("status.online")),
            "offline": ("●", "danger", tr("status.offline") + (f" ({detail})" if detail else "")),
            "error": ("●", "danger", "Błąd połączenia z chmurą — dane lokalne, automatyczny retry"),
            "syncing": ("●", "warning", tr("status.syncing")),
        }
        dot, style, text = mapping.get(mode, mapping["offline"])
        if hasattr(self, "lbl_conn_dot"):
            self.lbl_conn_dot.config(text=dot, bootstyle=style)
        if hasattr(self, "lbl_conn_text"):
            self.lbl_conn_text.config(text=text, bootstyle=style)
        if hasattr(self, "lbl_cloud_status"):
            self.lbl_cloud_status.config(text=text, bootstyle=style)

    def start_network_watcher(self):
        self._net_was_online = None
        self._network_watch_tick()

    def _probe_network(self) -> bool:
        """Ping sieci w wątku roboczym; gniazdo zawsze zamykane (brak wycieku)."""
        s = None
        try:
            s = socket.create_connection(("8.8.8.8", 53), timeout=2.5)
            return True
        except OSError:
            return False
        finally:
            if s:
                try:
                    s.close()
                except OSError:
                    pass

    def _network_watch_tick(self):
        self.net_watch_job = None
        if self.closing:
            return

        def _worker():
            net_ok = self._probe_network()
            token_ok = os.path.exists(TOKEN_FILE)
            self._ui_after(0, lambda: self._net_watch_apply(net_ok, token_ok))

        threading.Thread(target=_worker, daemon=True).start()
        try:
            if not self.closing:
                self.net_watch_job = self.after(30000, self._network_watch_tick)
        except Exception:
            pass  # okno zniszczone

    def _net_watch_apply(self, net_ok: bool, token_ok: bool):
        if self.closing:
            return
        if not token_ok:
            self._set_connection_status("offline", "brak token.json — zaloguj się ponownie")
            self.update_status("Brak token.json — praca offline. Zapisy czekają w kolejce.")
        if self._net_was_online is None:
            self._net_was_online = net_ok
        elif net_ok and not self._net_was_online:
            self.show_toast("Sieć dostępna", "Połączenie przywrócone — synchronizuję zaległe zmiany.", "info")
            if not self.is_online:
                threading.Thread(target=self.connect_google_sheets, daemon=True).start()
            else:
                threading.Thread(target=self.sync_offline_data, daemon=True).start()
        elif not net_ok and self._net_was_online and self.is_online:
            self.is_online = False
            self._set_connection_status("offline")
            self.update_status(tr("status.offline"))
        elif net_ok and token_ok and not self.is_online:
            self._set_connection_status("syncing")
        self._net_was_online = net_ok

    # =========================================================================
    # HARMONOGRAM KOPII ZAPASOWYCH
    # =========================================================================
    def setup_backup_scheduler(self):
        if self.backup_job is not None:
            try:
                self.after_cancel(self.backup_job)
            except Exception:
                pass
            self.backup_job = None
        s = self.db.get("settings", {})
        if not s.get("backup_enabled", True):
            return
        freq = s.get("backup_freq", "daily")
        if freq == "off":
            return
        if freq == "startup":
            try:
                if not self.closing:
                    self.backup_job = self.after(20000, lambda: self.backup_now(False))
            except Exception:
                pass  # okno zniszczone
            return
        if freq == "minutes":
            interval = max(5, int(s.get("backup_minutes", 60) or 60)) * 60 * 1000
        elif freq == "hourly":
            interval = 3600 * 1000
        else:
            now = datetime.now()
            next_run = (now + timedelta(days=1)).replace(hour=3, minute=0, second=0)
            interval = max(60000, int((next_run - now).total_seconds() * 1000))
        try:
            if not self.closing:
                self.backup_job = self.after(interval, self._backup_tick)
        except Exception:
            pass  # okno zniszczone

    def _backup_tick(self):
        self.backup_job = None
        if not self.closing:
            self.backup_now(False)
            self.setup_backup_scheduler()

    # =========================================================================
    # OBSŁUGA ZAMKNIĘCIA (on close): sesja, kopia, bezpieczne wątki
    # =========================================================================
    def _cancel_periodic_jobs(self):
        jobs = [self.auto_refresh_job, self.net_watch_job, self.backup_job,
                getattr(self, "_drain_ui_job", None)]
        panel = getattr(self, "fgaz_panel", None)
        if panel is not None:
            jobs.append(getattr(panel, "_periodic_sync_job", None))
        for job in jobs:
            if job:
                try:
                    self.after_cancel(job)
                except Exception:
                    pass
        timers = list(getattr(self, "_ui_timers", set()))
        for timer in timers:
            timer.cancel()
        timers_lock = getattr(self, "_ui_timers_lock", None)
        if timers_lock is not None:
            with timers_lock:
                self._ui_timers.clear()
        self.auto_refresh_job = None
        self.net_watch_job = None
        self.backup_job = None
        self._drain_ui_job = None
        if panel is not None:
            panel._periodic_sync_job = None

    def on_close(self):
        if self.closing:
            self.destroy()
            return
        self.closing = True
        self._cancel_periodic_jobs()
        try:
            self.update_status("Zamykanie: zapis sesji, buforów i kopia zapasowa...")
            if self.session_id:
                if self.timer_running:
                    self.accumulated_time += time.time() - self.start_time
                    self.timer_running = False
                self._save_current_session_state(status="IN_PROGRESS")
        except Exception as e:
            self.log_error(f"on_close: zapis sesji: {e}")
        try:
            self._handle_unsent_buffers(self.gw.flush_batches())
        except Exception as e:
            self.log_error(f"on_close: flush buforów: {e}")
        try:
            if self._sync_lock.acquire(timeout=3):
                try:
                    self._handle_unsent_buffers(self.gw.flush_batches())
                finally:
                    self._sync_lock.release()
        except Exception:
            pass
        try:
            save_local_db(self.db, force=True)
            flush_pending_db()
        except Exception:
            pass
        try:
            create_full_backup(save_as=False, sheets_dump={}, reason="on_close")
        except Exception as e:
            self.log_error(f"on_close: kopia zapasowa: {e}")
        deadline = time.time() + 3
        for t in threading.enumerate():
            if t is not threading.current_thread() and not t.daemon and t.is_alive():
                t.join(timeout=max(0.1, deadline - time.time()))
        try:
            self.destroy()
        except Exception:
            pass

    # =========================================================================
    # COFANIE OPERACJI (Ctrl+Z) — wydania, przyjęcia, przesunięcia
    # =========================================================================
    def push_undo(self, entry: dict):
        self.undo_stack.append(entry)
        if len(self.undo_stack) > 25:
            self.undo_stack.pop(0)

    def _undo_progress(self, op: dict) -> dict:
        op_id = self._queue_op_id(op)
        store = self.db.setdefault("undo_cloud_progress", {})
        saved = store.get(op_id)
        flags = op.setdefault("_undo_cloud", {})
        if saved is not None:
            flags.update(saved)
        else:
            store[op_id] = flags
        return flags

    def _save_undo_progress(self, op: dict):
        op_id = self._queue_op_id(op)
        self.db.setdefault("undo_cloud_progress", {})[op_id] = op.setdefault("_undo_cloud", {})
        with _DB_LOCK:
            save_local_db(self.db, force=True)

    def _revert_cloud_operation(self, entry: dict, raise_errors: bool = False):
        etype = entry.get("type")
        op = entry.get("op", {})
        code = entry.get("code", "")
        try:
            cloud_flags = op.get("_cloud", {}) or {}
            undo_flags = self._undo_progress(op)
            doc_id = str((op.get("issue_data") or [op.get("doc_id", "")])[0])
            doc_exists = False
            if etype in ("WYDANIE", "PRZYJECIE"):
                ws_doc = self.ws_wydania if etype == "WYDANIE" else self.ws_przyjecia
                doc_exists = False if undo_flags.get("doc_deleted") else self._sheet_has_doc(ws_doc, doc_id)
                if not doc_exists and not cloud_flags.get("stock") and not undo_flags.get("stock"):
                    self._ui_after(0, lambda: self.show_toast(
                        "Cofanie", "Operacja nie dotarła jeszcze do chmury — nic nie cofnięto.", "info"))
                    return
            with self.gsheets_lock:
                if etype == "WYDANIE":
                    row_idx, col_idx = op.get("row_idx", -1), op.get("col_idx", -1)
                    qty = op.get("qty", 1)
                    unwritten = is_unwritten_warehouse(op.get("mag_name")) or bool(op.get("niewpisane"))
                    can_change_stock = row_idx > 0 and col_idx > 0 and not unwritten and (
                        doc_exists or cloud_flags.get("stock") or undo_flags.get("stock")
                    )
                    if can_change_stock and not undo_flags.get("stock"):
                        cur = self.get_safe_int(self.gw.cell(self.ws_arkusz1, row_idx, col_idx).value)
                        self.gw.update_cell(self.ws_arkusz1, row_idx, col_idx, cur + qty)
                        undo_flags["stock"] = True
                        self._save_undo_progress(op)
                    if doc_exists and not undo_flags.get("doc_deleted"):
                        self._delete_row_by_first_cell(self.ws_wydania, doc_id)
                        undo_flags["doc_deleted"] = True
                        self._save_undo_progress(op)
                    elif not doc_exists and not undo_flags.get("doc_deleted"):
                        undo_flags["doc_deleted"] = True
                        self._save_undo_progress(op)
                    if not undo_flags.get("history"):
                        self.record_historia_operacji("COFNIĘCIE", doc_id, code, "", op.get("mag_name", ""), f"+{qty} (undo)", "-")
                        undo_flags["history"] = True
                        self._save_undo_progress(op)
                elif etype == "PRZYJECIE":
                    row_idx, col_idx = op.get("row_idx", -1), op.get("col_idx", -1)
                    qty = op.get("qty", 1)
                    can_change_stock = row_idx > 0 and col_idx > 0 and (
                        doc_exists or cloud_flags.get("stock") or undo_flags.get("stock")
                    )
                    if can_change_stock and not undo_flags.get("stock"):
                        cur = self.get_safe_int(self.gw.cell(self.ws_arkusz1, row_idx, col_idx).value)
                        self.gw.update_cell(self.ws_arkusz1, row_idx, col_idx, max(0, cur - qty))
                        undo_flags["stock"] = True
                        self._save_undo_progress(op)
                    if doc_exists and not undo_flags.get("doc_deleted"):
                        self._delete_row_by_first_cell(self.ws_przyjecia, doc_id)
                        undo_flags["doc_deleted"] = True
                        self._save_undo_progress(op)
                    elif not doc_exists and not undo_flags.get("doc_deleted"):
                        undo_flags["doc_deleted"] = True
                        self._save_undo_progress(op)
                    if not undo_flags.get("history"):
                        self.record_historia_operacji("COFNIĘCIE", doc_id, code, "", op.get("mag_name", ""), f"-{qty} (undo)", "-")
                        undo_flags["history"] = True
                        self._save_undo_progress(op)
                elif etype == "PRZESUNIECIE" and (cloud_flags.get("stock") or cloud_flags.get("done") or undo_flags.get("stock")):
                    if not undo_flags.get("stock"):
                        row_idx = op.get("row_idx", -1)
                        qty = op.get("qty", 0)
                        col_from, col_to = op.get("col_from"), op.get("col_to")
                        if row_idx > 0 and col_from and col_to:
                            cf = self.get_safe_int(self.gw.cell(self.ws_arkusz1, row_idx, col_from).value)
                            ct = self.get_safe_int(self.gw.cell(self.ws_arkusz1, row_idx, col_to).value)
                            self.gw.update_ranges(self.ws_arkusz1, [
                                {"range": f"{self.gspread_a1(col_from, row_idx)}:{self.gspread_a1(col_from, row_idx)}", "values": [[cf + qty]]},
                                {"range": f"{self.gspread_a1(col_to, row_idx)}:{self.gspread_a1(col_to, row_idx)}", "values": [[max(0, ct - qty)]]},
                            ], value_input_option="USER_ENTERED")
                        undo_flags["stock"] = True
                        self._save_undo_progress(op)
                    if not undo_flags.get("history"):
                        self.record_historia_operacji("COFNIĘCIE", op.get("doc_id", "-"), code, "", "PRZESUNIĘCIE", f"undo {op.get('qty', 0)}", "-")
                        undo_flags["history"] = True
                        self._save_undo_progress(op)
            self._ui_after(0, lambda: self.show_toast("Cofnięto", f"Cofnięto operację: {etype}", "warning"))
            self._ui_after(0, self.start_refresh_data)
        except Exception as e:
            self.log_error(f"Cofanie operacji: {e}")
            if raise_errors:
                raise
            try:
                self._queue_offline({"type": "UNDO", "entry": entry, "cloud": True})
            except Exception as queue_error:
                self.log_error(f"Kolejka ponowienia cofania: {queue_error}")
            self._ui_after(0, lambda e=e: self.show_toast(
                "Błąd cofania", f"{e} Operacja cofania zostanie ponowiona.", "danger"))

    def undo_last_operation(self, event=None):
        if not self._require_perm("undo", "cofania operacji (Ctrl+Z)"):
            return
        if not self.undo_stack:
            self.show_toast("Cofanie", "Brak operacji do cofnięcia.", "info")
            return
        if not messagebox.askyesno("Cofnij ostatnią operację", "Cofnąć ostatnią operację i przywrócić stany?"):
            return
        entry = self.undo_stack.pop()
        etype = entry.get("type")
        op = entry.get("op", {})
        code = entry.get("code", "")
        local = entry.get("local")

        doc_id = ""
        if op.get("issue_data"):
            doc_id = str(op["issue_data"][0])
        elif op.get("doc_id"):
            doc_id = str(op["doc_id"])
        op_id = op.get("op_id") or self._queue_op_id(op)
        queued = None
        for q in self.db.get("offline_queue", []):
            q_doc = str((q.get("issue_data") or [q.get("doc_id", "")])[0]) if (q.get("issue_data") or q.get("doc_id")) else ""
            same_id = bool(op_id and q.get("op_id") == op_id)
            same_doc = bool(doc_id and q.get("type") == op.get("type") and q_doc == doc_id)
            if same_id or same_doc:
                queued = q
                break
        if queued is not None:
            flags = queued.get("_cloud", {}) or {}
            in_flight = bool(
                flags.get("sending") or flags.get("stock") or flags.get("doc")
                or flags.get("history") or flags.get("done")
            )
            if not in_flight:
                queued["_cancelled"] = True
                with _DB_LOCK:
                    self.db["offline_queue"] = [q for q in self.db.get("offline_queue", []) if q is not queued]
                    save_local_db(self.db, force=True)
                if local is not None and code in self.products_db and not (
                    is_unwritten_warehouse(op.get("mag_name")) or bool(op.get("niewpisane"))
                ):
                    self.products_db[code]["stocks"] = dict(local)
                self.show_toast(
                    "Cofnięto",
                    "Operacja była w kolejce — usunięto ją; chmura nie została zmieniona.",
                    "info",
                )
                self.refresh_stan_magazynowy()
                return

            undo_op = {"type": "UNDO", "entry": entry, "cloud": True}
            already_queued = any(
                q.get("type") == "UNDO" and q.get("cloud")
                and q.get("entry", {}).get("op", {}).get("op_id") == op_id
                for q in self.db.get("offline_queue", [])
            )
            if not already_queued:
                self._queue_op_id(undo_op)
                with _DB_LOCK:
                    queue = self.db.setdefault("offline_queue", [])
                    index = next((i for i, q in enumerate(queue) if q is queued), len(queue) - 1)
                    queue.insert(index + 1, undo_op)
                    save_local_db(self.db, force=True)
            if self.is_online:
                self.sync_offline_data()
            self.show_toast(
                "Cofanie oczekuje",
                "Operacja jest w trakcie wysyłki lub częściowo wykonana. Cofnięcie w chmurze nastąpi po jej wyniku.",
                "info",
            )
            self.refresh_stan_magazynowy()
            return

        if etype == "WYDANIE":
            issue_data = op.get("issue_data") or []
            pv_val = op.get("pv") or (issue_data[4] if len(issue_data) > 4 else "")
            if pv_val:
                self._undo_repair_position(pv_val, code, op.get("qty", 1))

        if local is not None and code in self.products_db and not (
            is_unwritten_warehouse(op.get("mag_name")) or bool(op.get("niewpisane"))
        ):
            self.products_db[code]["stocks"] = dict(local)
        if self.is_online:
            threading.Thread(target=self._revert_cloud_operation, args=(entry,), daemon=True).start()
        else:
            doc_id = ""
            if op.get("issue_data"):
                doc_id = str(op["issue_data"][0])
            elif op.get("doc_id"):
                doc_id = str(op["doc_id"])
            removed = False
            keep = []
            for q in self.db.get("offline_queue", []):
                q_doc = ""
                if q.get("issue_data"):
                    q_doc = str(q["issue_data"][0])
                elif q.get("doc_id"):
                    q_doc = str(q["doc_id"])
                if q.get("type") == op.get("type") and doc_id and q_doc == doc_id:
                    removed = True
                else:
                    keep.append(q)
            if removed:
                with _DB_LOCK:
                    self.db["offline_queue"] = keep
                    save_local_db(self.db)
                self.record_historia_operacji("COFNIĘCIE", doc_id, code, "", op.get("mag_name", ""), "(usunięto oczekującą operację z kolejki)", "-")
                self.show_toast("Cofnięto", "Operacja była jeszcze w kolejce offline — usunięto ją (nie dotarła do chmury).", "info")
            else:
                self._queue_offline({"type": "UNDO", "entry": entry})
                save_local_db(self.db)
                self.show_toast("Tryb offline", "Operacja do cofnięcia zapisana w kolejce.", "warning")
        self.refresh_stan_magazynowy()

    def _delete_row_by_first_cell(self, worksheet, first_cell_value: str):
        if not str(first_cell_value or "").strip():
            return
        rows = self.gw.get_all_values(worksheet)
        for idx, row in enumerate(rows, start=1):
            if row and str(row[0]).strip() == str(first_cell_value).strip():
                self.gw.retry(worksheet.delete_rows, idx)
                return
        raise RuntimeError(f"Nie udało się usunąć dokumentu {first_cell_value}: wiersza nie znaleziono.")

    # =========================================================================
    # APLIKATORY OPERACJI CHMUROWYCH (uzywane online i przez kolejke offline)
    # =========================================================================
    def _store_conflict(self, op: dict, expected, actual):
        with _DB_LOCK:
            self.db.setdefault("conflicts", []).append({
                "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "type": op.get("type", "?"),
                "doc": (op.get("issue_data") or ["-"])[0] if op.get("issue_data") else op.get("session_id", "-"),
                "expected": expected,
                "actual": actual,
                "op": op,
            })
            save_local_db(self.db, force=True)

    def _record_conflict(self, op: dict, expected, actual):
        self._store_conflict(op, expected, actual)
        raise CloudConflict(f"Konflikt wartości: oczekiwano {expected}, w chmurze {actual}")

    def _is_permanent_operation_error(self, exc: Exception) -> bool:
        if isinstance(exc, CloudConflict):
            return True
        text = str(exc).lower()
        markers = (
            "brak części", "nie znaleziono części", "brak_czesci",
            "za_mały_stan", "za_maly_stan", "badna_kolumna", "badna_historia",
            "stan_zmieniony",
        )
        return any(marker in text for marker in markers)

    def _find_row_by_code(self, code: str, strict: bool = False) -> int:
        """Znajduje bieżący numer wiersza części w Arkusz1 po KOD (kolumna A).
        Odporny na usunięcie/sortowanie/wstawienie wierszy — kolejka offline nie
        polega na zapisanym row_idx. strict=True: błąd sieci rzuca wyjątek
        (zamiast zwracać -1), dzięki czemu operacja NIE jest uznawana za wykonaną."""
        if not self.ws_arkusz1 or not code:
            return -1
        target = norm_code(code)
        try:
            with self.gsheets_lock:
                rows = self.gw.get_all_values(self.ws_arkusz1)
        except Exception as e:
            self.log_error(f"_find_row_by_code({code}): {e}")
            if strict:
                raise
            return -1
        for i, r in enumerate(rows[1:], start=2):
            if r and norm_code(r[0]) == target:
                return i
        return -1

    def _sheet_has_doc(self, ws, doc_id: str) -> bool:
        """Idempotencja: sprawdza, czy dokument o tym ID już istnieje w arkuszu.
        Błąd sieci RZUCA wyjątek — NIGDY nie zwraca False przy błędzie odczytu,
        bo False oznaczałby „dokumentu brak" i ryzyko ponownego dopisania."""
        if not ws or not doc_id:
            return False
        try:
            with self.gsheets_lock:
                rows = self.gw.get_all_values(ws)
            for r in rows[1:]:
                if r and str(r[0]).strip() == str(doc_id).strip():
                    return True
        except Exception as e:
            self.log_error(f"_sheet_has_doc({doc_id}): {e}")
            raise
        return False

    def _cloud_op_marker(self, op: dict) -> str:
        return "OP_ID_" + self._queue_op_id(op)

    def _sheet_has_cloud_op(self, op: dict) -> bool:
        if not self.ws_ustawienia:
            return False
        marker = self._cloud_op_marker(op)
        rows = self.gw.get_all_values(self.ws_ustawienia)
        return any(r and str(r[0]).strip() == marker for r in rows[1:])

    def _mark_cloud_op(self, op: dict, op_type: str):
        if not self.ws_ustawienia:
            raise RuntimeError("Arkusz USTAWIENIA jest niedostępny — nie można zapisać op_id")
        self.gw.append_row(self.ws_ustawienia, [self._cloud_op_marker(op), "DONE", op_type])

    def _save_cloud_progress(self, op: dict):
        """Zapisuje flagi postępu operacji chmurowej (op["_cloud"]). Op jest
        współdzielonym obiektem z kolejki offline, więc mutacja + zapis lokalny
        gwarantują, że retry pominie kroki już wykonane w chmurze (brak
        podwójnego odejmowania/dodawania stanu). Zapis natychmiastowy force=True —
        flagi _cloud muszą przeżyć awarię, inaczej retry wykona krok ponownie."""
        with _DB_LOCK:
            save_local_db(self.db, force=True)

    def _apply_cloud_issue(self, op: dict) -> bool:
        with self.gsheets_lock:
            issue_data = op["issue_data"]
            doc_id = str(issue_data[0]) if issue_data else ""
            flags = op.setdefault("_cloud", {})
            if flags.get("doc") or self._sheet_has_doc(self.ws_wydania, doc_id):
                flags["stock"] = True
                flags["doc"] = True
                return True
            qty = op.get("qty", 1)
            code = op.get("code") or (str(issue_data[2]) if len(issue_data) > 2 else "")
            unwritten = is_unwritten_warehouse(op.get("mag_name")) or bool(op.get("niewpisane"))
            new_stock_str = "niewpisana"
            if not flags.get("stock"):
                row_idx = -1
                col_idx = op.get("col_idx", -1)
                if not unwritten:
                    row_idx = self._find_row_by_code(code, strict=True) if code else -1
                    if row_idx <= 0:
                        self._record_conflict(op, op.get("expected"), f"brak części {code} w Arkusz1")
                    if row_idx > 0 and col_idx > 0:
                        cur = self.get_safe_int(self.gw.cell(self.ws_arkusz1, row_idx, col_idx).value)
                        if cur < qty:
                            self._record_conflict(op, op.get("expected"), f"za mały stan: {cur} < {qty}")
                        if op.get("expected") is not None and cur != op["expected"]:
                            self._record_conflict(op, op["expected"], cur)
                        new_val = cur - qty
                        self.gw.update_cell(self.ws_arkusz1, row_idx, col_idx, new_val)
                        self.gw.update_cell(self.ws_arkusz1, row_idx, 7, datetime.now().strftime("%Y-%m-%d %H:%M"))
                        new_stock_str = str(new_val)
                        op["row_idx"] = row_idx
                flags["stock"] = True
                flags["stock_value"] = new_stock_str
                self._save_cloud_progress(op)
            else:
                new_stock_str = flags.get("stock_value", new_stock_str)
            if not flags.get("doc"):
                self.gw.append_row(self.ws_wydania, issue_data)
                flags["doc"] = True
                self._save_cloud_progress(op)
                d = issue_data
                if not op.get("history_recorded"):
                    self.record_historia_operacji("WYDANIE", d[0], d[2], d[3], op.get("mag_name", ""), f"-{qty}", new_stock_str)
        return True

    def _apply_cloud_receipt(self, op: dict) -> bool:
        with self.gsheets_lock:
            issue_data = op["issue_data"]
            doc_id = str(issue_data[0]) if issue_data else ""
            flags = op.setdefault("_cloud", {})
            if flags.get("doc") or self._sheet_has_doc(self.ws_przyjecia, doc_id):
                flags["stock"] = True
                flags["doc"] = True
                return True
            qty = op.get("qty", 1)
            code = op.get("code") or (str(issue_data[2]) if len(issue_data) > 2 else "")
            new_val = qty
            if not flags.get("stock"):
                row_idx = self._find_row_by_code(code, strict=True) if code else -1
                col_idx = op.get("col_idx", -1)
                if row_idx <= 0:
                    # Brak części w Arkusz1 NIE może skończyć się przyjęciem bez dodania stanu.
                    self._record_conflict(op, op.get("expected"), f"brak części {code} w Arkusz1")
                if row_idx > 0 and col_idx > 0:
                    cur = self.get_safe_int(self.gw.cell(self.ws_arkusz1, row_idx, col_idx).value)
                    new_val = cur + qty
                    self.gw.update_cell(self.ws_arkusz1, row_idx, col_idx, new_val)
                    self.gw.update_cell(self.ws_arkusz1, row_idx, 8, datetime.now().strftime("%Y-%m-%d %H:%M"))
                    op["row_idx"] = row_idx
                flags["stock"] = True
                flags["stock_value"] = str(new_val)
                self._save_cloud_progress(op)
            else:
                new_val = flags.get("stock_value", new_val)
            if not flags.get("doc"):
                self.gw.append_row(self.ws_przyjecia, issue_data)
                flags["doc"] = True
                self._save_cloud_progress(op)
                d = issue_data
                if not op.get("history_recorded"):
                    self.record_historia_operacji("PRZYJĘCIE", d[0], d[2], d[3], op.get("mag_name", ""), f"+{qty}", str(new_val))
        return True

    def _apply_cloud_return(self, op: dict) -> bool:
        with self.gsheets_lock:
            ret_data = op["issue_data"]
            doc_id = str(ret_data[0]) if ret_data else ""
            flags = op.setdefault("_cloud", {})
            if flags.get("doc") or self._sheet_has_doc(self.ws_zwroty, doc_id):
                flags["stock"] = True
                flags["doc"] = True
                return True
            qty = op.get("qty", 1)
            code = op.get("code", "")
            unwritten = is_unwritten_warehouse(op.get("mag_name")) or bool(op.get("niewpisane"))
            if not flags.get("stock"):
                if not unwritten:
                    row_idx = self._find_row_by_code(code, strict=True) if code else -1
                    col_idx = op.get("col_idx", -1)
                    if row_idx <= 0:
                        self._record_conflict(op, op.get("expected"), f"brak części {code} w Arkusz1")
                    if row_idx > 0 and col_idx > 0:
                        cur = self.get_safe_int(self.gw.cell(self.ws_arkusz1, row_idx, col_idx).value)
                        self.gw.update_cell(self.ws_arkusz1, row_idx, col_idx, cur + qty)
                        self.gw.update_cell(self.ws_arkusz1, row_idx, 8, datetime.now().strftime("%Y-%m-%d %H:%M"))
                        op["row_idx"] = row_idx
                flags["stock"] = True
                flags["stock_value"] = "niewpisana" if unwritten else flags.get("stock_value", "-")
                self._save_cloud_progress(op)
            if not flags.get("doc"):
                self.gw.append_row(self.ws_zwroty, ret_data)
                flags["doc"] = True
                self._save_cloud_progress(op)
                d = ret_data
                if not op.get("history_recorded"):
                    self.record_historia_operacji("ZWROT", d[0], d[2], d[3], op.get("mag_name", ""), f"+{qty}", flags.get("stock_value", "-"))
        return True

    def _apply_cloud_transfer(self, op: dict) -> bool:
        with self.gsheets_lock:
            if not self.ws_ustawienia:
                raise RuntimeError("USTAWIENIA: brak trwałego rejestru op_id")
            op_id = self._queue_op_id(op)
            flags = op.setdefault("_cloud", {})
            already = flags.get("done") or self._sheet_has_cloud_op(op)
            if already:
                flags["stock"] = True
                flags["history"] = True
            if op.get("history_recorded"):
                flags["history"] = True
            if not already:
                code = norm_code(op.get("code", ""))
                row_idx = self._find_row_by_code(code, strict=True) if code else op.get("row_idx", -1)
                if row_idx <= 0:
                    raise RuntimeError(f"Nie znaleziono części '{code}' w Arkusz1 — przesunięcie nie wykonane.")
                col_from, col_to, qty = op.get("col_from"), op.get("col_to"), op.get("qty", 0)
                if not col_from or not col_to or col_from == col_to:
                    raise RuntimeError("Przesunięcie wymaga dwóch różnych magazynów")
                cf = self.get_safe_int(self.gw.cell(self.ws_arkusz1, row_idx, col_from).value)
                ct = self.get_safe_int(self.gw.cell(self.ws_arkusz1, row_idx, col_to).value)
                if op.get("expected") is not None and (cf + ct) != op["expected"]:
                    self._record_conflict(op, op["expected"], cf + ct)
                if cf - qty < 0:
                    self._record_conflict(op, op.get("expected"), f"za mało towaru: {cf} < {qty}")
                batch_data = [
                    {
                        "range": f"{self.gspread_a1(col_from, row_idx)}:{self.gspread_a1(col_from, row_idx)}",
                        "values": [[cf - qty]],
                    },
                    {
                        "range": f"{self.gspread_a1(col_to, row_idx)}:{self.gspread_a1(col_to, row_idx)}",
                        "values": [[ct + qty]],
                    },
                ]
                self.gw.update_ranges(self.ws_arkusz1, batch_data, value_input_option="USER_ENTERED")
                op["row_idx"] = row_idx
                flags["stock"] = True
                self._save_cloud_progress(op)
            if not flags.get("history"):
                self.record_historia_operacji(
                    "PRZESUNIĘCIE", op.get("doc_id", op_id), op.get("code", ""), op.get("name", ""),
                    f"{op.get('from_wh')} -> {op.get('to_wh')}", str(op.get("qty", 0)), "-",
                )
                flags["history"] = True
                self._save_cloud_progress(op)
            if not already:
                self._mark_cloud_op(op, "PRZESUNIECIE")
            flags["done"] = True
            self._save_cloud_progress(op)
        return True

    def _apply_cloud_cell_update(self, op: dict) -> bool:
        with self.gsheets_lock:
            code = op.get("code", "")
            row_idx = self._find_row_by_code(code, strict=True) if code else op.get("row_idx", -1)
            col_idx = op.get("col_idx", -1)
            if row_idx <= 0 or col_idx <= 0 or not self.ws_arkusz1:
                raise RuntimeError(f"Nie znaleziono części '{code}' lub kolumny w Arkusz1 — zmiana komórki nie wykonana.")
            self.gw.update_cell(self.ws_arkusz1, row_idx, col_idx, op.get("value", ""))
            op["row_idx"] = row_idx
        return True

    def _apply_offline_undo(self, op: dict):
        """UNDO zapisane offline: jeśli pierwotna operacja wciąż czeka w kolejce,
        usuwamy ją (nie zdązyła się wykonać — nie trzeba nic odwracać)."""
        entry = op.get("entry", {})
        orig = entry.get("op", {})
        if op.get("cloud"):
            self._revert_cloud_operation(entry, raise_errors=True)
            local = entry.get("local")
            code = entry.get("code", "")
            if local is not None and code in self.products_db and not (
                is_unwritten_warehouse(orig.get("mag_name")) or bool(orig.get("niewpisane"))
            ):
                self.products_db[code]["stocks"] = dict(local)
            self._ui_after(0, self.refresh_stan_magazynowy)
            return
        doc_id = ""
        if orig.get("issue_data"):
            doc_id = str(orig["issue_data"][0])
        elif orig.get("doc_id"):
            doc_id = str(orig["doc_id"])
        removed = False
        keep = []
        for q in self.db.get("offline_queue", []):
            q_doc = ""
            if q.get("issue_data"):
                q_doc = str(q["issue_data"][0])
            elif q.get("doc_id"):
                q_doc = str(q["doc_id"])
            is_same = (q is orig) or (doc_id and q_doc == doc_id and q.get("type") == orig.get("type"))
            if is_same:
                removed = True
            else:
                keep.append(q)
        if removed:
            self.db["offline_queue"] = keep
            save_local_db(self.db)
            self.record_historia_operacji("COFNIĘCIE", doc_id or "-", entry.get("code", ""), "", orig.get("mag_name", ""), "(usunięto z kolejki offline)", "-")
        else:
            self.db.setdefault("conflicts", []).append({
                "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "type": "UNDO", "doc": doc_id or "-",
                "expected": "operacja w kolejce", "actual": "nie znaleziono w kolejce",
                "op": op,
            })
            save_local_db(self.db)

    def _apply_cloud_remanent(self, op: dict) -> bool:
        """Stosuje zapisany plan różnic; retry nie powtarza delty ani nie nadpisuje ruchu."""
        with self.gsheets_lock:
            flags = op.setdefault("_cloud", {})
            if flags.get("stock"):
                changed_pairs = op.get("changed_pairs", [])
                changed = len(changed_pairs)
                skipped = int(op.get("skipped", 0) or 0)
            else:
                scans = {
                    wh: {norm_code(c): q for c, q in sc.items()}
                    for wh, sc in (op.get("scans") or {}).items()
                }
                baseline = op.get("baseline") or {}
                session_baseline = op.get("session_baseline") or baseline
                mode = op.get("mode", "full")
                warehouses = [w for w in op.get("warehouses", []) if w]
                rows = self.gw.get_all_values(self.ws_arkusz1)
                plans = flags.get("planned") or []
                if not plans:
                    for i, r in enumerate(rows[1:], start=2):
                        code = norm_code(r[0]) if r else ""
                        if not code:
                            continue
                        for wh in warehouses:
                            col = WAREHOUSES[wh]["sheet_col"]
                            cur_val = self.get_safe_int(r[col - 1]) if len(r) >= col else 0
                            is_scanned = code in scans.get(wh, {})
                            base_map = baseline if is_scanned else session_baseline
                            base_val = self.get_safe_int(
                                (base_map.get(code, {}) or {}).get(wh, cur_val)
                            )
                            plan = {
                                "row": i, "col": col, "code": code, "wh": wh,
                                "before": cur_val, "after": cur_val, "skip": False,
                            }
                            if is_scanned:
                                scan_q = self.get_safe_int(scans[wh][code])
                                new_val = cur_val + (scan_q - base_val)
                                if new_val < 0:
                                    self._record_conflict(op, base_val, f"remanent dałby stan {new_val} dla {code}/{wh}")
                                if new_val != cur_val:
                                    plan["after"] = new_val
                                    plans.append(plan)
                            elif mode != "cycle":
                                if cur_val != base_val:
                                    plan["skip"] = True
                                    plans.append(plan)
                                elif cur_val != 0:
                                    plan["after"] = 0
                                    plans.append(plan)
                    flags["planned"] = plans
                    self._save_cloud_progress(op)

                batch_data = []
                changed_pairs = []
                log_rows = []
                skipped = 0
                for plan in plans:
                    r = rows[plan["row"] - 1]
                    cur_val = self.get_safe_int(r[plan["col"] - 1]) if len(r) >= plan["col"] else 0
                    if plan.get("skip"):
                        skipped += 1
                        log_rows.append([
                            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                            "KOREKTA_REMANENTOWA",
                            f"{plan['code']} | {plan['wh']}: pominięto — ruch po skanowaniu ({plan['before']} -> {cur_val})",
                        ])
                        continue
                    if cur_val == plan["after"]:
                        changed_pairs.append((plan["code"], plan["wh"], plan["after"]))
                        continue
                    if cur_val != plan["before"]:
                        skipped += 1
                        log_rows.append([
                            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                            "KOREKTA_REMANENTOWA",
                            f"{plan['code']} | {plan['wh']}: pominięto — zmiana między próbami ({plan['before']} -> {cur_val})",
                        ])
                        continue
                    batch_data.append({
                        "range": f"{self.gspread_a1(plan['col'], plan['row'])}:{self.gspread_a1(plan['col'], plan['row'])}",
                        "values": [[plan["after"]]],
                    })
                    changed_pairs.append((plan["code"], plan["wh"], plan["after"]))
                    log_rows.append([
                        datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        "KOREKTA_REMANENTOWA",
                        f"{plan['code']} | {plan['wh']}: {cur_val} -> {plan['after']} (remanent; baza {plan['before']})",
                    ])
                if batch_data:
                    self.gw.update_ranges(self.ws_arkusz1, batch_data, value_input_option="USER_ENTERED")
                if log_rows and getattr(self, "ws_log_data", None):
                    self.gw.append_rows(self.ws_log_data, log_rows)
                op["changed_pairs"] = changed_pairs
                op["skipped"] = skipped
                changed = len(changed_pairs)
                flags["stock"] = True
                self._save_cloud_progress(op)

            if not flags.get("history"):
                history_row = op.get("history_row") or [
                    datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "REMANENT",
                    op.get("session_id", "-"),
                    "BATCH",
                    f"Remanent: {changed} korekt, {skipped} pominiętych",
                    ", ".join(op.get("warehouses", [])),
                    "-",
                    "OK",
                    op.get("stanowisko", self.get_operator_signature()),
                ]
                if getattr(self, "ws_historia", None):
                    self.gw.append_row(self.ws_historia, history_row)
                    sqlite_insert_history(history_row)
                    flags["history"] = True
                    self._save_cloud_progress(op)
            if not flags.get("remanent_history") and getattr(self, "ws_hist_rem", None):
                rem_history_row = op.get("rem_history_row") or [
                    op.get("session_id", "-"),
                    op.get("title", "Sesja remanentu"),
                    op.get("started", ""),
                    datetime.now().strftime("%Y-%m-%d %H:%M"),
                    int(op.get("elapsed", 0) or 0),
                    op.get("mode", "full"),
                    ", ".join(op.get("warehouses", [])),
                    len(op.get("diffs", [])),
                    changed,
                    f"{float(op.get('diff_value', 0) or 0):.2f}",
                    "ZAKOŃCZONA",
                    op.get("stanowisko", self.get_operator_signature()),
                ]
                self.gw.append_row(self.ws_hist_rem, rem_history_row)
                flags["remanent_history"] = True
                self._save_cloud_progress(op)
            op["changed_pairs"] = changed_pairs
        return True

    def _apply_cloud_part_update(self, op: dict) -> bool:
        with self.gsheets_lock:
            code = op.get("code", "")
            row_idx = self._find_row_by_code(code, strict=True) if code else op.get("row_idx", -1)
            if row_idx <= 0:
                raise RuntimeError(f"Nie znaleziono części '{code}' w Arkusz1 — edycja kartoteki nie wykonana.")
            vals = op.get("values", [])
            if vals:
                self.gw.retry(self.ws_arkusz1.update,
                              values=[vals[:6]], range_name=f"A{row_idx}:F{row_idx}")
            if op.get("loc") is not None:
                self.gw.update_cell(self.ws_arkusz1, row_idx, 9, op["loc"])
            op["row_idx"] = row_idx
        return True

    def _apply_cloud_part_append(self, op: dict) -> bool:
        """Dopisanie nowej kartoteki (wiersz do Arkusz1); idempotentne po kodzie.
        strict=True: błąd sieci przy szukaniu duplikatu przerywa operację
        (zamiast dopisywać wiersz mimo nieznanego stanu chmury)."""
        with self.gsheets_lock:
            if not self.ws_arkusz1:
                return False
            row = op.get("row", [])
            code = norm_code(row[0]) if row else ""
            if code and self._find_row_by_code(code, strict=True) > 0:
                return True
            self.gw.append_row(self.ws_arkusz1, row)
        return True

    def open_conflicts_window(self):
        win = tb.Toplevel(self)
        win.title("Kolejka offline i konflikty synchronizacji")
        win.geometry("860x520")
        nb = tb.Notebook(win)
        nb.pack(fill=tk.BOTH, expand=True)

        tab_q = tb.Frame(nb, padding=8); tab_c = tb.Frame(nb, padding=8)
        nb.add(tab_q, text=f" Kolejka ({len(self.db.get('offline_queue', []))}) ")
        nb.add(tab_c, text=f" Konflikty ({len(self.db.get('conflicts', []))}) ")

        cols_q = ("Typ", "Dokument", "Magazyn", "Ilość", "Błąd")
        tree_q = tb.Treeview(tab_q, columns=cols_q, show="headings")
        for c, w in zip(cols_q, [110, 220, 130, 70, 240]):
            tree_q.heading(c, text=c); tree_q.column(c, width=w)
        tree_q.pack(fill=tk.BOTH, expand=True)
        for op in self.db.get("offline_queue", []):
            doc = (op.get("issue_data") or ["-"])[0] if op.get("issue_data") else op.get("session_id", "-")
            tree_q.insert("", tk.END, values=(op.get("type", "?"), doc, op.get("mag_name", op.get("warehouses", "")), op.get("qty", ""), op.get("error", "")))

        cols_c = ("Czas", "Typ", "Dokument", "Oczekiwano", "W chmurze")
        tree_c = tb.Treeview(tab_c, columns=cols_c, show="headings")
        for c, w in zip(cols_c, [140, 110, 180, 120, 120]):
            tree_c.heading(c, text=c); tree_c.column(c, width=w)
        tree_c.pack(fill=tk.BOTH, expand=True)
        for c in self.db.get("conflicts", []):
            tree_c.insert("", tk.END, values=(c.get("time", ""), c.get("type", ""), c.get("doc", ""), c.get("expected", ""), c.get("actual", "")))

        def retry_selected():
            sel = tree_c.selection()
            if not sel:
                return
            idx = tree_c.index(sel[0])
            conflicts = self.db.get("conflicts", [])
            if 0 <= idx < len(conflicts):
                conflict = conflicts.pop(idx)
                op = conflict.get("op", {})
                op["expected"] = conflict.get("actual")
                op.pop("error", None)
                op_id = self._queue_op_id(op)
                with _DB_LOCK:
                    in_queue = any(q.get("op_id") == op_id for q in self.db.get("offline_queue", []))
                    if not in_queue:
                        self.db.setdefault("offline_queue", []).append(op)
                    save_local_db(self.db)
                tree_c.delete(sel[0])
                self._update_offline_queue_label()
                self.show_toast("Konflikt", "Operacja zwrócona do kolejki z aktualną wartością.", "info")

        def dismiss_selected():
            sel = tree_c.selection()
            if not sel:
                return
            idx = tree_c.index(sel[0])
            conflicts = self.db.get("conflicts", [])
            if 0 <= idx < len(conflicts):
                conflicts.pop(idx)
                save_local_db(self.db)
                tree_c.delete(sel[0])

        bar = tb.Frame(tab_c, padding=6); bar.pack(fill=tk.X)
        tb.Button(bar, text="Zaakceptuj stan chmury i wyślij ponownie", command=retry_selected, bootstyle="warning").pack(side=tk.LEFT, padx=4)
        tb.Button(bar, text="Odrzuć konflikt", command=dismiss_selected, bootstyle="danger-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(bar, text="Synchronizuj teraz", command=lambda: threading.Thread(target=self.sync_offline_data, daemon=True).start(), bootstyle="info").pack(side=tk.RIGHT, padx=4)

    # =========================================================================
    # WYCENY: zapis do arkusza WYCENY + HISTORIA_WYC + cache; odczyt z chmury
    # =========================================================================
    def persist_valuation(self, val: dict):
        old_cost = float(self.db.get("part_costs", {}).get(val.get("code", ""), 0.0) or 0.0)
        new_cost = float(val.get("cost", 0.0) or 0.0)
        self.db.setdefault("valuations", []).append(val)
        if val.get("code"):
            self.db.setdefault("part_costs", {})[val["code"]] = new_cost
            if val["code"] in self.products_db:
                self.products_db[val["code"]]["cost"] = new_cost
                self.products_db[val["code"]]["net"] = float(val.get("net", 0.0))
                self.products_db[val["code"]]["gross"] = float(val.get("gross", 0.0))
        sqlite_upsert_valuation(val)
        save_local_db(self.db)

        if self.is_online and self.ws_wyceny:
            def _cloud_val():
                try:
                    with self.gsheets_lock:
                        self.gw.queue_row(self.ws_wyceny, [
                            val.get("id", ""), val.get("date", ""), val.get("code", ""),
                            val.get("name", ""), f"{new_cost:.2f}", "", "", 
                            f"{float(val.get('net', 0.0)):.2f}", f"{float(val.get('gross', 0.0)):.2f}",
                            val.get("employee", ""), "",
                        ])
                        if val.get("code") and old_cost > 0 and abs(new_cost - old_cost) / max(old_cost, 0.01) > 0.25:
                            self.gw.queue_row(self.ws_hist_wyc, [
                                val.get("date", ""), val.get("code", ""), "SKOK_CENY",
                                f"{old_cost:.2f}", f"{new_cost:.2f}", val.get("employee", ""),
                                f"Zmiana kosztu o {(new_cost - old_cost) / old_cost * 100:.0f}%",
                            ])
                        else:
                            self.gw.queue_row(self.ws_hist_wyc, [
                                val.get("date", ""), val.get("code", ""), "NOWA_WYCENA",
                                f"{old_cost:.2f}", f"{new_cost:.2f}", val.get("employee", ""), "",
                            ])
                except Exception as e:
                    self.log_error(f"Zapis wyceny do chmury: {e}")
            threading.Thread(target=_cloud_val, daemon=True).start()
        self.refresh_valuations_history_tree()

    def _cloud_load_valuations_and_settings(self):
        try:
            if self.is_online and self.ws_wyceny:
                rows = self.gw.get_all_values(self.ws_wyceny)[1:]
                vals = []
                for r in rows:
                    if not r or not r[0]:
                        continue
                    vals.append({
                        "id": r[0], "date": r[1] if len(r) > 1 else "",
                        "code": r[2] if len(r) > 2 else "", "name": r[3] if len(r) > 3 else "",
                        "cost": self.get_safe_float(r[4]) if len(r) > 4 else 0.0,
                        "net": self.get_safe_float(r[7]) if len(r) > 7 else 0.0,
                        "gross": self.get_safe_float(r[8]) if len(r) > 8 else 0.0,
                        "employee": r[9] if len(r) > 9 else "",
                    })
                self.db["valuations"] = vals
                with _DB_LOCK:
                    save_local_db(self.db)
                self._ui_after(0, self.refresh_valuations_history_tree)

            if self.is_online and self.ws_ustawienia:
                rows = self.gw.get_all_values(self.ws_ustawienia)[1:]
                s = self.db.setdefault("settings", {})
                for r in rows:
                    if len(r) >= 2 and r[0].strip():
                        key, raw = r[0].strip(), r[1]
                        try:
                            parsed = json.loads(raw)
                        except Exception:
                            parsed = raw
                        if key in ("backup_dir", "language", "smtp_sender", "smtp_recipient", "backup_freq", "admin_password"):
                            s[key] = parsed
                        elif key not in s:
                            s[key] = parsed
                set_language(s.get("language", "pl"))
                save_local_db(self.db)
        except Exception as e:
            self.log_error(f"Odczyt wycen/ustawień z chmury: {e}")

    def sync_settings_to_cloud(self):
        if not (self.is_online and self.ws_ustawienia):
            return
        def _worker():
            try:
                rows = self.gw.get_all_values(self.ws_ustawienia)
                existing = {r[0].strip(): i + 1 for i, r in enumerate(rows) if r}
                for key in ("proforma_alert_days", "dead_stock_months", "cycle_count_weeks", "margin_by_group", "panasonic_templates", "admin_password", "label_templates"):
                    val = json.dumps(self.db.get("settings", {}).get(key, ""), ensure_ascii=False)
                    if key in existing:
                        self.gw.update_cell(self.ws_ustawienia, existing[key], 2, val)
                    else:
                        with self.gsheets_lock:
                            self.gw.queue_row(self.ws_ustawienia, [key, val, ""])
            except Exception as e:
                self.log_error(f"Zapis ustawień do chmury: {e}")
        threading.Thread(target=_worker, daemon=True).start()

    # =========================================================================
    # DZIENNIK ZMIAN (przed / po) + LOG BŁĘDÓW
    # =========================================================================
    def add_journal_entry(self, code: str, action: str, before: dict, after: dict):
        entry = {
            "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "code": code, "action": action,
            "before": before, "after": after,
            "employee": self.get_operator_signature(),
        }
        self.db.setdefault("change_journal", []).append(entry)
        self.db["change_journal"] = self.db["change_journal"][-1000:]
        save_local_db(self.db)
        self.log_operation("DZIENNIK_ZMIAN", f"{action} | {code} | przed: {json.dumps(before, ensure_ascii=False)[:200]} | po: {json.dumps(after, ensure_ascii=False)[:200]}")

    def open_journal_window(self):
        win = tb.Toplevel(self)
        win.title("Dziennik zmian (przed / po)")
        win.geometry("1000x560")
        cols = ("Czas", "Kod", "Akcja", "Przed", "Po", "Pracownik")
        tree = tb.Treeview(win, columns=cols, show="headings")
        for c, w in zip(cols, [140, 130, 130, 250, 250, 120]):
            tree.heading(c, text=c); tree.column(c, width=w)
        sb = tb.Scrollbar(win, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(10, 0), pady=10)
        sb.pack(side=tk.LEFT, fill=tk.Y, pady=10)
        for e in reversed(self.db.get("change_journal", [])):
            tree.insert("", tk.END, values=(
                e.get("time", ""), e.get("code", ""), e.get("action", ""),
                json.dumps(e.get("before", {}), ensure_ascii=False)[:120],
                json.dumps(e.get("after", {}), ensure_ascii=False)[:120],
                e.get("employee", ""),
            ))
        bar = tb.Frame(win, padding=6); bar.pack(side=tk.BOTTOM, fill=tk.X)
        def export():
            rows = [(e.get("time", ""), e.get("code", ""), e.get("action", ""),
                     json.dumps(e.get("before", {}), ensure_ascii=False),
                     json.dumps(e.get("after", {}), ensure_ascii=False), e.get("employee", ""))
                    for e in self.db.get("change_journal", [])]
            path = ExportManager.export(rows, list(cols), fmt="xlsx", suggested_name="dziennik_zmian")
            if path:
                messagebox.showinfo("Eksport", f"Zapisano: {path}", parent=win)
        tb.Button(bar, text="Eksport XLSX", command=export, bootstyle="success").pack(side=tk.LEFT)

    def log_error(self, message: str):
        stamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        entry = f"[{stamp}] {message}"
        self.db.setdefault("error_log", []).append(entry)
        self.db["error_log"] = self.db["error_log"][-500:]
        try:
            save_local_db(self.db)
        except Exception:
            pass
        print("BLAD:", entry)

    def open_error_log(self):
        win = tb.Toplevel(self)
        win.title("Log błędów aplikacji")
        win.geometry("820x480")
        txt = tk.Text(win, wrap="word", font=("Consolas", 9))
        sb = tb.Scrollbar(win, orient="vertical", command=txt.yview)
        txt.configure(yscrollcommand=sb.set)
        txt.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(10, 0), pady=10)
        sb.pack(side=tk.LEFT, fill=tk.Y, pady=10)
        entries = self.db.get("error_log", [])
        txt.insert("1.0", "\n".join(entries) if entries else "Brak zapisanych błędów.")
        txt.config(state="disabled")
        bar = tb.Frame(win, padding=6); bar.pack(side=tk.BOTTOM, fill=tk.X)
        def clear():
            self.db["error_log"] = []
            save_local_db(self.db)
            txt.config(state="normal"); txt.delete("1.0", tk.END); txt.config(state="disabled")
        tb.Button(bar, text="Wyczyść log", command=clear, bootstyle="danger-outline").pack(side=tk.LEFT)

    def report_callback_exception(self, exc, val, tb):
        try:
            import traceback as _tbmod
            tb_txt = "".join(_tbmod.format_exception(exc, val, tb))[-1800:]
        except Exception:
            tb_txt = ""
        self.log_error(f"UI exception: {exc.__name__}: {val}")
        if tb_txt:
            self.log_error(f"UI traceback:\n{tb_txt}")
        self.show_toast("Błąd aplikacji", f"{exc.__name__}: {val} (szczegóły: Narzędzia > Log błędów)", "danger", duration=5000)

    # =========================================================================
    # GRUPY CZĘŚCI I MARŻE
    # =========================================================================
    def get_part_group(self, code: str) -> str:
        code = norm_code(code or "")
        return code[:3] if code else ""

    def open_margin_groups_editor(self):
        win = tb.Toplevel(self)
        win.title("Marże na grupy części (3 pierwsze znaki kodu)")
        win.geometry("520x420")
        win.grab_set()
        margins = dict(self.db.get("settings", {}).get("margin_by_group", {}) or {})
        cols = ("Grupa", "Mnożnik")
        tree = tb.Treeview(win, columns=cols, show="headings", height=12)
        for c, w in zip(cols, [200, 120]):
            tree.heading(c, text=c); tree.column(c, width=w, anchor="center")
        tree.pack(fill=tk.BOTH, expand=True, padx=10, pady=8)
        for g, m in sorted(margins.items()):
            tree.insert("", tk.END, values=(g, m))
        row = tb.Frame(win); row.pack(fill="x", padx=10, pady=4)
        tb.Label(row, text="Grupa:").pack(side=tk.LEFT)
        ent_g = tb.Entry(row, width=12); ent_g.pack(side=tk.LEFT, padx=4)
        tb.Label(row, text="Mnożnik:").pack(side=tk.LEFT, padx=(10, 0))
        ent_m = tb.Entry(row, width=8); ent_m.pack(side=tk.LEFT, padx=4)
        def add_upd():
            g = ent_g.get().strip().upper()[:3]
            m = self.get_safe_float(ent_m.get())
            if not g or m <= 0:
                return messagebox.showwarning("Dane", "Podaj grupę i dodatni mnożnik.", parent=win)
            margins[g] = m
            for it in tree.get_children():
                if tree.item(it, "values")[0] == g:
                    tree.delete(it)
            tree.insert("", tk.END, values=(g, m))
        def delete_sel():
            sel = tree.selection()
            if sel:
                g = tree.item(sel[0], "values")[0]
                margins.pop(g, None)
                tree.delete(sel[0])
        def save():
            self.db.setdefault("settings", {})["margin_by_group"] = margins
            save_local_db(self.db)
            self.sync_settings_to_cloud()
            self.show_toast("Marże grup", "Zapisano marże dla grup części.", "success")
            win.destroy()
        bar = tb.Frame(win); bar.pack(fill="x", padx=10, pady=8)
        tb.Button(bar, text="Dodaj / zaktualizuj", command=add_upd, bootstyle="success").pack(side=tk.LEFT, padx=4)
        tb.Button(bar, text="Usuń zaznaczoną", command=delete_sel, bootstyle="danger-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(bar, text="Zapisz", command=save, bootstyle="primary").pack(side=tk.RIGHT, padx=4)

    # =========================================================================
    # JĘZYK INTERFEJSU
    # =========================================================================
    def switch_language(self, lang: str):
        set_language(lang)
        self.db.setdefault("settings", {})["language"] = lang
        save_local_db(self.db)
        self.title(f"{tr('app.title')} v{APP_VERSION}")
        try:
            self.notebook.tab(self.tab_dashboard, text=tr("tab.dashboard"))
            self.notebook.tab(self.tab_wydania, text=tr("tab.wydania"))
            self.notebook.tab(self.tab_przyjecia, text=tr("tab.przyjecia"))
            self.notebook.tab(self.tab_stan, text=tr("tab.stan"))
            self.notebook.tab(self.tab_scanning, text=tr("tab.remanent"))
            self.notebook.tab(self.tab_stock, text=tr("tab.stock"))
            self.notebook.tab(self.tab_history, text=tr("tab.history"))
            self.notebook.tab(self.tab_pricer, text=tr("tab.pricer"))
            self.notebook.tab(self.tab_panasonic, text=tr("tab.panasonic"))
            self.notebook.tab(self.tab_proformy, text=tr("tab.proformy"))
            self.notebook.tab(self.tab_reports, text=tr("tab.reports"))
            self.notebook.tab(self.tab_control, text=tr("tab.control"))
        except Exception:
            pass
        self.build_menu()
        self.show_toast("Język / Language / Idioma", f"{lang.upper()}", "info")

    # =========================================================================
    # REMANENT: różnice, podejrzane pozycje, wartość, podgląd przed zapisem
    # =========================================================================
    def _compute_session_diffs(self, sess: dict = None):
        if sess is None:
            sess = {"warehouses": self.selected_warehouses, "scans": self.warehouse_scans,
                    "mode": self.inventory_mode, "filter": self.cycle_filter_text}
        diffs = []
        for wh in sess.get("warehouses", []):
            wh_scans = sess.get("scans", {}).get(wh, {})
            all_c = set(self.products_db.keys()) | set(wh_scans.keys())
            for code in sorted(all_c):
                info = self.products_db.get(code, {"name": "[POZA BAZĄ]", "stocks": {}, "locations": {}})
                loc_disp = self._format_locations_display(info.get("locations", {}), [wh])
                if sess.get("mode") == "cycle" and sess.get("filter"):
                    flt = sess["filter"]
                    if flt not in code.lower() and flt not in loc_disp.lower() and flt not in info.get("name", "").lower():
                        continue
                sys_q = info.get("stocks", {}).get(wh, 0)
                scn_q = wh_scans.get(code, 0)
                if sys_q == 0 and scn_q == 0:
                    continue
                diffs.append((code, info.get("name", ""), wh, sys_q, scn_q, scn_q - sys_q, loc_disp))
        return diffs

    def _is_suspicious_diff(self, sys_q: int, scn_q: int, cost: float) -> bool:
        delta = abs(scn_q - sys_q)
        if delta == 0:
            return False
        value = delta * float(cost or 0.0)
        if sys_q > 0 and delta >= max(3, int(sys_q * 0.3)):
            return True
        if value >= 500.0:
            return True
        return sys_q == 0 and scn_q >= 3

    def _show_diff_preview(self, diffs) -> bool:
        win = tb.Toplevel(self)
        win.title("Podgląd raportu różnic (przed zapisem do chmury)")
        win.geometry("1020x560")
        win.grab_set()
        cols = ("Kod", "Nazwa", "Magazyn", "Stan", "Skan", "Różnica", "Wartość [PLN]", "Podejrzana")
        tree = tb.Treeview(win, columns=cols, show="headings")
        for c, w in zip(cols, [130, 260, 90, 70, 70, 80, 110, 90]):
            tree.heading(c, text=c); tree.column(c, width=w, anchor="w" if c == "Nazwa" else "center")
        sb = tb.Scrollbar(win, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        tree.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=10, pady=(10, 4))
        sb.place(relx=0.99, rely=0.5, anchor="e")
        tree.tag_configure("suspect", background="#f8d7da")
        total_value = 0.0
        suspects = 0
        for d in diffs:
            code, name, wh, sys_q, scn_q, delta, loc_disp = d
            cost = float(self.products_db.get(code, {}).get("cost", 0.0) or 0.0)
            value = abs(delta) * cost
            total_value += value
            sus = self._is_suspicious_diff(sys_q, scn_q, cost)
            if sus:
                suspects += 1
            tree.insert("", tk.END, values=(code, name, wh, sys_q, scn_q, f"{delta:+d}", f"{value:.2f}", "TAK" if sus else ""), tags=("suspect",) if sus else ())
        lbl = tb.Label(win, text=f"Pozycji: {len(diffs)} | Podejrzanych (do przeliczenia): {suspects} | Wartość różnic: {total_value:.2f} PLN",
                        font=("Segoe UI", 10, "bold"), bootstyle="warning")
        lbl.pack(anchor="w", padx=10, pady=4)
        result = {"ok": False}
        bar = tb.Frame(win, padding=8); bar.pack(fill=tk.X)
        def accept():
            result["ok"] = True
            win.destroy()
        tb.Button(bar, text="Zatwierdź i zapisz do chmury", command=accept, bootstyle="success").pack(side=tk.RIGHT, padx=6)
        tb.Button(bar, text="Wróć do skanowania", command=win.destroy, bootstyle="secondary").pack(side=tk.RIGHT)
        win.wait_window()
        return result["ok"]

    def _write_remanent_history_row(self, diffs, corrected: int, diff_value: float, session_id=None, mode=None, warehouses=None):
        if not (self.is_online and self.ws_hist_rem):
            return
        try:
            started_str = (datetime.now() - timedelta(seconds=int(self.accumulated_time))).strftime("%Y-%m-%d %H:%M") if self.accumulated_time else datetime.now().strftime("%Y-%m-%d %H:%M")
            self.gw.append_row(self.ws_hist_rem, [
                session_id if session_id is not None else (self.session_id or "-"), self.session_title or "Sesja remanentu",
                started_str,
                datetime.now().strftime("%Y-%m-%d %H:%M"),
                int(self.accumulated_time),
                mode if mode is not None else self.inventory_mode,
                warehouses if warehouses is not None else ", ".join(self.selected_warehouses),
                len(diffs), corrected, f"{diff_value:.2f}", "ZAKOŃCZONA", self.get_operator_signature(),
            ])
        except Exception as e:
            self.log_error(f"HISTORIA_REMANENTÓW: {e}")

    def show_unscanned_items(self):
        if not self.session_id:
            return messagebox.showinfo("Niezeskanowane pozycje", "Brak aktywnej sesji remanentu.")
        win = tb.Toplevel(self)
        win.title("Okno niezeskanywanych pozycji (aktywna sesja)")
        win.geometry("820x540")
        cols = ("Kod", "Nazwa", "Magazyn", "Stan systemowy", "Lokalizacja")
        tree = tb.Treeview(win, columns=cols, show="headings")
        for c, w in zip(cols, [140, 280, 110, 110, 160]):
            tree.heading(c, text=c); tree.column(c, width=w, anchor="w" if c == "Nazwa" else "center")
        sb = tb.Scrollbar(win, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(10, 0), pady=10)
        sb.pack(side=tk.LEFT, fill=tk.Y, pady=10)
        missing = 0
        for wh in self.selected_warehouses:
            scanned = self.warehouse_scans.get(wh, {})
            for code, info in self.products_db.items():
                sys_q = info.get("stocks", {}).get(wh, 0)
                if sys_q <= 0 or code in scanned:
                    continue
                missing += 1
                tree.insert("", tk.END, values=(code, info.get("name", ""), wh, sys_q,
                                                self._format_locations_display(info.get("locations", {}), [wh])))
        lbl = tb.Label(win, text=f"Niezeskanowanych pozycji ze stanem > 0: {missing}", font=("Segoe UI", 10, "bold"), bootstyle="danger")
        lbl.pack(side=tk.BOTTOM, anchor="w", padx=10, pady=6)

    def open_cycle_plan(self):
        """Plan remanentów cyklicznych: rotacja po całym asortymencie w X tygodni,
        najpierw najdroższe i najczęściej ruszane pozycje."""
        weeks = max(1, int(self.db.get("settings", {}).get("cycle_count_weeks", 12) or 12))
        win = tb.Toplevel(self)
        win.title(f"Plan remanentów cyklicznych (rotacja: {weeks} tygodni)")
        win.geometry("900x560")
        cols = ("Tydzień", "Kod", "Nazwa", "Koszt", "Ruchy (historia)", "Wartość", "Lokalizacja")
        tree = tb.Treeview(win, columns=cols, show="headings")
        for c, w in zip(cols, [80, 130, 260, 80, 110, 100, 130]):
            tree.heading(c, text=c); tree.column(c, width=w, anchor="w" if c in ("Nazwa", "Lokalizacja") else "center")
        sb = tb.Scrollbar(win, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        tree.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=10, pady=10)

        def _worker():
            rows = self._get_historia_rows()
            movement = Counter()
            for r in rows:
                if len(r) > 3 and r[3]:
                    movement[norm_code(r[3])] += 1
            scored = []
            for code, info in self.products_db.items():
                cost = float(info.get("cost", 0.0) or 0.0)
                total_stock = sum(info.get("stocks", {}).values())
                scored.append((cost, movement.get(code, 0), code, info, total_stock * cost))
            scored.sort(key=lambda t: (t[0], t[1]), reverse=True)
            per_week = max(1, (len(scored) + weeks - 1) // weeks)
            def _fill():
                for i, (cost, moves, code, info, value) in enumerate(scored):
                    week = i // per_week + 1
                    if week > weeks:
                        week = weeks
                    tree.insert("", tk.END, values=(
                        week, code, info.get("name", ""), f"{cost:.2f}", moves, f"{value:.2f}",
                        self._format_locations_display(info.get("locations", {})),
                    ))
            self._ui_after(0, _fill)
        threading.Thread(target=_worker, daemon=True).start()
        tb.Label(win, text=f"Kolejność: najpierw najdroższe i najczęściej ruszane; rotacja pokrywa cały asortyment w {weeks} tygodni (ustawienie: cycle_count_weeks).", wraplength=860).pack(side=tk.BOTTOM, pady=6)

    def _get_historia_rows(self, force=False):
        if force or time.time() - getattr(self, "_historia_rows_time", 0) > 300:
            try:
                if self.is_online and self.ws_historia:
                    self._historia_rows_cache = self.gw.get_all_values(self.ws_historia)[1:]
                    self._historia_rows_time = time.time()
            except Exception as e:
                self.log_error(f"Odczyt HISTORIA_OPERACJI: {e}")
        return getattr(self, "_historia_rows_cache", [])

    # =========================================================================
    # LOGI PRZYJĘĆ & WYDAŃ + RAPORTY PDF (wydań / przyjęć / części)
    # =========================================================================

    def _parse_hist_dt(self, s):
        for fmt in ("%Y-%m-%d %H:%M", "%Y-%m-%d"):
            try:
                return datetime.strptime(str(s)[:16].strip(), fmt)
            except Exception:
                continue
        return None

    def _collect_history(self, op_type=None, code=None, date_from=None, date_to=None, wh=None, emp=None):
        def _norm(r):
            r = list(r) + [""] * 9
            return [str(x).strip() for x in r[:9]]

        raw, seen = [], set()
        for r in self._get_historia_rows(force=False):
            n = _norm(r)
            key = tuple(n[:8])
            if key in seen:
                continue
            seen.add(key)
            raw.append(n)
        try:
            conn = sqlite3.connect(SQLITE_DB_FILE)
            for row in conn.execute(
                "SELECT timestamp, op_type, doc_id, part_code, part_name, warehouse, qty_str, stock_after, employee FROM history"
            ):
                n = [str(x).strip() for x in (list(row) + [""] * 9)[:9]]
                key = tuple(n[:8])
                if key in seen:
                    continue
                seen.add(key)
                raw.append(n)
            conn.close()
        except Exception as e:
            _app_log_error(f"SQLite (powiadomienia): {e}")

        df = self._parse_hist_dt(date_from) if date_from else None
        dt_ = self._parse_hist_dt(date_to) if date_to else None
        if dt_:
            dt_ = dt_.replace(hour=23, minute=59)
        op_up = (op_type or "").strip().upper()
        code_up = norm_code(code or "")
        wh_up = (wh or "").strip().upper()
        emp_up = (emp or "").strip().lower()

        out = []
        for n in raw:
            if op_up and op_up not in n[1].upper():
                continue
            if code_up and code_up != norm_code(n[3]):
                continue
            if wh_up and not (wh_up in ("NIEWPISANA",) and not n[5].strip()) and wh_up not in n[5].upper():
                continue
            if emp_up and emp_up not in n[8].lower():
                continue
            d = self._parse_hist_dt(n[0])
            if df and (not d or d < df):
                continue
            if dt_ and (not d or d > dt_):
                continue
            out.append(n)
        out.sort(key=lambda n: n[0])
        return out

    def build_tab_logi(self):
        top = tb.Frame(self.tab_logi)
        top.pack(fill=tk.X, pady=(0, 6))
        tb.Label(top, text="Typ:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(0, 4))
        self.logi_typ_var = tk.StringVar(value="WSZYSTKIE")
        tb.Combobox(top, textvariable=self.logi_typ_var,
                    values=["WSZYSTKIE", "WYDANIE", "PRZYJĘCIE"], width=13,
                    state="readonly").pack(side=tk.LEFT, padx=(0, 10))
        tb.Label(top, text="Od (RRRR-MM-DD):").pack(side=tk.LEFT)
        self.logi_date_from = tb.Entry(top, width=11)
        self.logi_date_from.pack(side=tk.LEFT, padx=(2, 8))
        tb.Label(top, text="Do (RRRR-MM-DD):").pack(side=tk.LEFT)
        self.logi_date_to = tb.Entry(top, width=11)
        self.logi_date_to.pack(side=tk.LEFT, padx=(2, 8))
        tb.Label(top, text="Magazyn:").pack(side=tk.LEFT)
        self.logi_wh_var = tk.StringVar(value="WSZYSTKIE")
        tb.Combobox(top, textvariable=self.logi_wh_var,
                    values=["WSZYSTKIE"] + list(WAREHOUSES.keys()) + ["NIEWPISANA"], width=12,
                    state="readonly").pack(side=tk.LEFT, padx=(2, 8))
        tb.Label(top, text="Pracownik:").pack(side=tk.LEFT)
        self.logi_emp_var = tk.StringVar()
        tb.Entry(top, textvariable=self.logi_emp_var, width=14).pack(side=tk.LEFT, padx=(2, 8))
        tb.Label(top, text="Szukaj:").pack(side=tk.LEFT)
        self.logi_search_var = tk.StringVar()
        tb.Entry(top, textvariable=self.logi_search_var, width=18).pack(side=tk.LEFT, padx=(2, 8))
        tb.Button(top, text="Odśwież", command=self.refresh_logi_tree,
                  bootstyle="info-outline").pack(side=tk.LEFT, padx=4)

        top2 = tb.Frame(self.tab_logi)
        top2.pack(fill=tk.X, pady=(0, 6))
        tb.Button(top2, text="Raport PDF wydań (zakres dat)",
                  command=lambda: self.open_movement_pdf_dialog("WYDANIE"),
                  bootstyle="danger-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(top2, text="Raport PDF przyjęć (zakres dat)",
                  command=lambda: self.open_movement_pdf_dialog("PRZYJĘCIE"),
                  bootstyle="success-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(top2, text="Raport PDF części (wszystkie ruchy)",
                  command=self.open_part_movement_pdf_dialog,
                  bootstyle="primary-outline").pack(side=tk.LEFT, padx=4)
        self.lbl_logi_info = tb.Label(top2, text="", bootstyle="info")
        self.lbl_logi_info.pack(side=tk.LEFT, padx=12)

        cols = ("Data", "Typ", "ID Dok.", "Kod", "Nazwa", "Magazyn", "Ilość", "Stan po", "Stanowisko")
        self.tree_logi = ttk.Treeview(self.tab_logi, columns=cols, show="headings", height=20)
        widths = (120, 95, 90, 120, 240, 100, 70, 80, 190)
        for c, w in zip(cols, widths):
            self.tree_logi.heading(c, text=c)
            self.tree_logi.column(c, width=w, anchor="w" if c in ("Nazwa", "Stanowisko") else "center")
        sb = tb.Scrollbar(self.tab_logi, orient="vertical", command=self.tree_logi.yview)
        self.tree_logi.configure(yscrollcommand=sb.set)
        self.tree_logi.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(6, 0), pady=4)
        sb.pack(side=tk.LEFT, fill=tk.Y, pady=4)
        self.refresh_logi_tree()

    def refresh_logi_tree(self):
        if not hasattr(self, "tree_logi"):
            return
        typ = (self.logi_typ_var.get() or "WSZYSTKIE").strip().upper()
        op_type = None if typ in ("", "WSZYSTKIE") else typ
        d_from = self.logi_date_from.get().strip()
        d_to = self.logi_date_to.get().strip()
        wh_f = "" if (self.logi_wh_var.get() or "WSZYSTKIE").strip().upper() in ("", "WSZYSTKIE") else self.logi_wh_var.get().strip()
        emp_f = (self.logi_emp_var.get() or "").strip()
        search = (self.logi_search_var.get() or "").strip().lower()

        def _worker():
            try:
                rows = self._collect_history(op_type=op_type, date_from=d_from, date_to=d_to,
                                             wh=wh_f, emp=emp_f)
                if search:
                    rows = [n for n in rows if search in " ".join(n).lower()]
                rows = rows[-1000:]

                def _fill():
                    if not hasattr(self, "tree_logi"):
                        return
                    self.tree_logi.delete(*self.tree_logi.get_children())
                    for n in rows:
                        self.tree_logi.insert("", tk.END, values=tuple(n))
                    if hasattr(self, "lbl_logi_info"):
                        self.lbl_logi_info.config(text=f"Logi: {len(rows)} wpisów (max 1000)")

                self._ui_after(0, _fill)
            except Exception as e:
                self.log_error(f"Logi (odswiezanie): {e}")

        threading.Thread(target=_worker, daemon=True).start()

    def _drain_ui_queue(self):
        """Odbiera zadania UI wrzucone z watkow tla i wykonuje je w watku glownym."""
        self._drain_ui_job = None
        if getattr(self, "closing", False):
            return
        try:
            while True:
                fn = self._ui_queue.get_nowait()
                try:
                    fn()
                except Exception as e:
                    self.log_error(f"Zadanie UI: {e}")
        except queue.Empty:
            pass
        try:
            if not getattr(self, "closing", False) and self.winfo_exists():
                self._drain_ui_job = self.after(150, self._drain_ui_queue)
        except Exception:
            self._drain_ui_job = None

    def _worksheet_by_title(self, title: str):
        for name in (
            "ws_arkusz1", "ws_stok_wym", "ws_historia", "ws_log_data", "ws_wydania",
            "ws_przyjecia", "ws_zwroty", "ws_rezerwacje", "ws_wyceny", "ws_hist_wyc",
            "ws_ustawienia", "ws_hist_rem", "ws_cofniecia", "ws_akcje", "ws_zamowienia",
            "ws_naprawy", "ws_uzytkownicy", "ws_dziennik_upr",
        ):
            ws = getattr(self, name, None)
            if ws is not None and getattr(ws, "title", None) == title:
                return ws
        if self.spreadsheet is not None:
            try:
                return self.gw.retry(self.spreadsheet.worksheet, title)
            except Exception:
                return None
        return None

    def _handle_unsent_buffers(self, unsent):
        if not unsent:
            return
        log_title = getattr(self.ws_log_data, "title", None)
        with self.gw._batch_lock:
            with _DB_LOCK:
                for buf in unsent:
                    if buf.get("sheet") != log_title:
                        continue
                    self.db.setdefault("offline_logs", []).extend(
                        [list(row) for row in buf.get("rows", [])]
                    )
                    current = self.gw._buffers.get(buf.get("id"))
                    if current is not None:
                        self.gw._remove_buffer_locked(current)
                save_local_db(self.db, force=True)

    def _queue_offline(self, op: dict):
        """Thread-safe dopisanie operacji do kolejki offline (mutacja + natychmiastowy
        zapis na dysk force=True — throttle save_local_db nie może pominąć zapisu
        kolejki, bo operacja ma przeżyć awarię aplikacji)."""
        with _DB_LOCK:
            self.db.setdefault("offline_queue", []).append(op)
            save_local_db(self.db, force=True)

    def _queue_offline_log(self, entry: list):
        """Thread-safe dopisanie wiersza do offline_logs (mutacja + natychmiastowy zapis force=True)."""
        with _DB_LOCK:
            self.db.setdefault("offline_logs", []).append(entry)
            save_local_db(self.db, force=True)

    def _dequeue_op(self, op_id: str):
        """Usuwa operację z kolejki offline PO potwierdzeniu zapisu w chmurze
        (lub przy zapisanym konflikcie). Natychmiastowy zapis force=True."""
        with _DB_LOCK:
            self.db["offline_queue"] = [o for o in self.db.get("offline_queue", [])
                                        if o.get("op_id") != op_id]
            save_local_db(self.db, force=True)

    def _as_client(self):
        """ETAP 2: klient Google Apps Script, jeśli skonfigurowany w config.json."""
        if not APPS_SCRIPT_URL or not APPS_SCRIPT_KEY:
            return None
        if not hasattr(self, "_as_client_obj"):
            self._as_client_obj = AppsScriptClient(APPS_SCRIPT_URL, APPS_SCRIPT_KEY)
        return self._as_client_obj

    def _as_enabled(self) -> bool:
        return self._as_client() is not None

    def _apply_cloud_via_apps_script(self, op: dict) -> bool:
        """Wysyła deltę, dokument i jeden wpis historii do Apps Script."""
        client = self._as_client()
        if client is None:
            raise RuntimeError("Apps Script nie skonfigurowany")
        op_type = op.get("type")
        op_id = self._queue_op_id(op)
        qty = self.get_safe_int(op.get("qty", 0))
        code = norm_code(op.get("code", ""))
        unwritten = is_unwritten_warehouse(op.get("mag_name")) or bool(op.get("niewpisane"))
        changes = []
        doc_sheet = None
        doc_row = None
        history_row = None if op.get("history_recorded") else op.get("historia_row")
        history_col = op.get("col_idx")
        if unwritten and op_type in {"WYDANIE", "ZWROT"}:
            history_col = None
        if op_type == "WYDANIE":
            if not unwritten:
                changes.append({"col": op.get("col_idx"), "delta": -qty})
            doc_sheet = self.ws_wydania.title if self.ws_wydania else None
            doc_row = op.get("issue_data")
            history_type = "WYDANIE"
            history_qty = str(-qty)
        elif op_type == "PRZYJECIE":
            changes.append({"col": op.get("col_idx"), "delta": qty})
            doc_sheet = self.ws_przyjecia.title if self.ws_przyjecia else None
            doc_row = op.get("issue_data")
            history_type = "PRZYJĘCIE"
            history_qty = str(qty)
        elif op_type == "ZWROT":
            if not unwritten:
                changes.append({"col": op.get("col_idx"), "delta": qty})
            doc_sheet = self.ws_zwroty.title if self.ws_zwroty else None
            doc_row = op.get("issue_data")
            history_type = "ZWROT"
            history_qty = str(qty)
        elif op_type == "PRZESUNIECIE":
            changes.append({"col": op.get("col_from"), "delta": -qty})
            changes.append({"col": op.get("col_to"), "delta": qty})
            history_type = "PRZESUNIECIE"
            history_qty = str(qty)
            history_col = op.get("col_to")
        elif op_type == "KOREKTA":
            wh = op.get("mag_name")
            changes.append({"col": WAREHOUSES[wh]["sheet_col"], "delta": qty})
            doc_sheet = self.ws_historia.title if getattr(self, "ws_historia", None) else None
            doc_row = history_row
            history_row = None
            history_type = "KOREKTA"
            history_qty = str(qty)
            history_col = WAREHOUSES[wh]["sheet_col"]
        else:
            raise RuntimeError(f"Apps Script — nieobsługiwany typ operacji {op_type}")
        if doc_row is not None and not doc_sheet:
            raise RuntimeError(f"Apps Script — brak arkusza dokumentu dla {op_type}")
        if history_row is None and op_type != "KOREKTA" and not op.get("history_recorded"):
            if op_type == "PRZESUNIECIE":
                doc_id = op.get("doc_id") or op_id
                warehouse = f"{op.get('from_wh')} -> {op.get('to_wh')}"
            else:
                doc_id = (op.get("issue_data") or [op_id])[0]
                warehouse = op.get("mag_name", "")
            history_row = [
                datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                history_type,
                str(doc_id),
                code,
                op.get("name", ""),
                warehouse,
                history_qty,
                "-",
                op.get("stanowisko", self.get_operator_signature()),
            ]
        try:
            client.call(
                "apply",
                op_id=op_id,
                type=op_type,
                code=code,
                changes=changes,
                doc_sheet=doc_sheet,
                doc_row=doc_row,
                history_row=history_row,
                history_col=history_col,
                niewpisane=unwritten,
            )
        except AppsScriptRejected as rej:
            if rej.code in {"BRAK_CZESCI", "ZA_MALY_STAN"}:
                self._record_conflict(op, op.get("expected"), f"{rej.code}: {rej.details}")
            raise
        flags = op.setdefault("_cloud", {})
        flags["stock"] = True
        flags["doc"] = True
        flags["history"] = True
        flags["done"] = True
        self._save_cloud_progress(op)
        return True

    def _apply_cloud_korekta(self, op: dict) -> bool:
        """Fallback gspread: stan oraz dokładnie jeden wpis KOREKTA z powodem."""
        with self.gsheets_lock:
            flags = op.setdefault("_cloud", {})
            already = flags.get("done") or (
                getattr(self, "ws_ustawienia", None) is not None and self._sheet_has_cloud_op(op)
            )
            if already:
                flags["stock"] = True
                flags["history"] = True
            if op.get("history_recorded"):
                flags["history"] = True
            if not already:
                code = norm_code(op.get("code", ""))
                row_idx = self._find_row_by_code(code, strict=True)
                if row_idx <= 0:
                    raise RuntimeError(f"KOREKTA: nie znaleziono części '{code}' w Arkusz1.")
                wh = op.get("mag_name")
                col_idx = WAREHOUSES[wh]["sheet_col"]
                qty = self.get_safe_int(op.get("qty", 0))
                cur = self.get_safe_int(self.gw.cell(self.ws_arkusz1, row_idx, col_idx).value)
                new_val = cur + qty
                if new_val < 0:
                    self._record_conflict(op, op.get("expected"), f"KOREKTA dałaby stan {new_val} (<0)")
                self.gw.update_cell(self.ws_arkusz1, row_idx, col_idx, new_val)
                op["row_idx"] = row_idx
                flags["stock"] = True
                flags["stock_value"] = str(new_val)
                self._save_cloud_progress(op)
            if not flags.get("history"):
                if op.get("historia_row") and getattr(self, "ws_historia", None):
                    self.gw.append_row(self.ws_historia, op["historia_row"])
                    sqlite_insert_history(op["historia_row"])
                else:
                    self.record_historia_operacji(
                        "KOREKTA", op.get("doc_id", "-"), op.get("code", ""), op.get("name", ""),
                        op.get("mag_name", ""), str(op.get("qty", 0)), flags.get("stock_value", "-"),
                    )
                flags["history"] = True
                self._save_cloud_progress(op)
            if getattr(self, "ws_ustawienia", None) is not None and not already:
                self._mark_cloud_op(op, "KOREKTA")
            flags["done"] = True
            self._save_cloud_progress(op)
        return True

    def _run_cloud_op(self, op: dict, apply_fn, on_success=None, on_conflict=None, on_error=None):
        """Kolejka najpierw, wysyłka później przez jeden stały wątek FIFO.
        Callbacki pozostają w pamięci; trwała kolejka zawiera tylko dane operacji.
        """
        op_id = self._queue_op_id(op)
        self._cloud_callbacks[op_id] = {
            "apply_fn": apply_fn,
            "on_success": on_success,
            "on_conflict": on_conflict,
            "on_error": on_error,
        }
        self._queue_offline(op)
        if not self.is_online:
            if on_error:
                self._ui_after(0, lambda: on_error(None))
            return
        self.sync_offline_data()

    def _ui_after(self, delay_ms, fn):
        """Bezpieczne planowanie zadania UI (takze z watku tla). delay_ms=0 ->
        wykonanie w najblizszym tnie _drain_ui_queue; tkinter.after NIGDY nie jest
        wywolywany z watku tla."""
        if getattr(self, "closing", False):
            return
        if delay_ms and delay_ms > 0:
            def _enqueue():
                try:
                    if not getattr(self, "closing", False):
                        self._ui_queue.put(fn)
                finally:
                    with self._ui_timers_lock:
                        self._ui_timers.discard(timer)

            timer = threading.Timer(delay_ms / 1000.0, _enqueue)
            timer.daemon = True
            with self._ui_timers_lock:
                self._ui_timers.add(timer)
            try:
                timer.start()
            except Exception:
                with self._ui_timers_lock:
                    self._ui_timers.discard(timer)
                raise
        else:
            self._ui_queue.put(fn)

    def _open_file_if_possible(self, path):
        try:
            if path and os.path.exists(path) and hasattr(os, "startfile"):
                os.startfile(path)
        except Exception:
            pass

    def _raporty_dir(self):
        d = os.path.join(APP_DIR, "raporty")
        try:
            os.makedirs(d, exist_ok=True)
        except Exception:
            d = APP_DIR
        return d

    def open_movement_pdf_dialog(self, op_type="WYDANIE"):
        if not FPDF:
            return messagebox.showwarning("Brak biblioteki", "Zainstaluj pakiet 'fpdf2' (pip install fpdf2).")
        today = datetime.now()
        label = "wydań" if op_type == "WYDANIE" else "przyjęć"
        win = tb.Toplevel(title=f"Raport {label} — zakres dat")
        win.geometry("380x240+300+200")
        win.grab_set()
        tb.Label(win, text=f"Raport {label} — zakres dat", font=("Segoe UI", 11, "bold"),
                 bootstyle="primary").pack(pady=(12, 8))
        f1 = tb.Frame(win)
        f1.pack(pady=3)
        tb.Label(f1, text="Od (RRRR-MM-DD):", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        e_from = tb.Entry(f1, width=12)
        e_from.pack(side=tk.LEFT, padx=6)
        e_from.insert(0, today.replace(day=1).strftime("%Y-%m-%d"))
        f2 = tb.Frame(win)
        f2.pack(pady=3)
        tb.Label(f2, text="Do (RRRR-MM-DD):", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        e_to = tb.Entry(f2, width=12)
        e_to.pack(side=tk.LEFT, padx=6)
        e_to.insert(0, today.strftime("%Y-%m-%d"))
        lbl_st = tb.Label(win, text="", bootstyle="info")
        lbl_st.pack(pady=6)

        def _gen():
            d_from, d_to = e_from.get().strip(), e_to.get().strip()
            btn.config(state="disabled")
            lbl_st.config(text="Generowanie PDF w tle...")

            def _worker():
                err, path = "", ""
                try:
                    path = self._build_movement_pdf(op_type, d_from, d_to)
                except Exception as e:
                    err = str(e)

                def _done():
                    btn.config(state="normal")
                    if err:
                        lbl_st.config(text=f"Błąd: {err}", bootstyle="danger")
                        return
                    win.destroy()
                    self._open_file_if_possible(path)
                    messagebox.showinfo("Raport gotowy", f"Zapisano raport:\n{path}")

                self._ui_after(0, _done)

            threading.Thread(target=_worker, daemon=True).start()

        btn = tb.Button(win, text="Generuj PDF", command=_gen, bootstyle="success", padding=(12, 5))
        btn.pack(pady=8)

    def _hist_qty_int(self, qty_str):
        digits = re.sub(r"[^0-9]", "", str(qty_str or ""))
        return self.get_safe_int(digits) if digits else 0

    def _build_movement_pdf(self, op_type, d_from, d_to):
        rows = self._collect_history(op_type=op_type, date_from=d_from, date_to=d_to)
        doc = self._pdf_setup_doc(
            f"Raport {'wydań' if op_type == 'WYDANIE' else 'przyjęć'}",
            f"Zakres: {d_from or 'początek'} — {d_to or datetime.now().strftime('%Y-%m-%d')}    Operacji: {len(rows)}")
        if doc is None:
            raise RuntimeError("Brak biblioteki fpdf2")

        self._pdf_section(doc, "LISTA OPERACJI")
        headers = ["Data", "ID Dok.", "Kod", "Nazwa", "Magazyn", "Ilość", "Stan po", "Stanowisko"]
        widths = [26, 20, 24, 48, 18, 12, 14, 28]
        table_rows = [[n[0], n[2], n[3], n[4], n[5], n[6], n[7], n[8]] for n in rows]
        self._pdf_table(doc, headers, widths, table_rows, font_size=7.0, align_map={5: "C", 6: "C"})

        total_qty = sum(self._hist_qty_int(n[6]) for n in rows)
        per_wh, per_part = {}, {}
        for n in rows:
            q = self._hist_qty_int(n[6])
            per_wh[n[5] or "-"] = per_wh.get(n[5] or "-", 0) + q
            key = (n[3] or "-", n[4] or "-")
            per_part[key] = per_part.get(key, 0) + q

        self._pdf_section(doc, "PODSUMOWANIE")
        doc.set_font(doc._font_name, "", 9)
        doc.cell(0, 6, self._pdf_txt(doc, f"Liczba operacji: {len(rows)}    Suma sztuk: {total_qty}"), ln=True)
        doc.ln(2)
        self._pdf_table(doc, ["Magazyn", "Sztuki"], [60, 30],
                        [[w, q] for w, q in sorted(per_wh.items())],
                        font_size=8.5, align_map={1: "C"})
        doc.ln(3)
        top_parts = sorted(per_part.items(), key=lambda kv: kv[1], reverse=True)[:10]
        self._pdf_table(doc, ["Top część (Kod)", "Nazwa", "Sztuki"], [40, 90, 25],
                        [[k, nm, q] for (k, nm), q in top_parts],
                        font_size=8.5, align_map={2: "C"})

        fname = f"raport_{'wydan' if op_type == 'WYDANIE' else 'przyjec'}_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf"
        full = os.path.join(self._raporty_dir(), fname)
        doc.output(full)
        return full

    def open_part_movement_pdf_dialog(self):
        if not FPDF:
            return messagebox.showwarning("Brak biblioteki", "Zainstaluj pakiet 'fpdf2' (pip install fpdf2).")
        win = tb.Toplevel(title="Raport PDF — historia części")
        win.geometry("460x310+300+180")
        win.grab_set()
        tb.Label(win, text="Raport ruchów części (wydania + przyjęcia)", font=("Segoe UI", 11, "bold"),
                 bootstyle="primary").pack(pady=(12, 8))
        f0 = tb.Frame(win)
        f0.pack(pady=3, fill=tk.X, padx=14)
        tb.Label(f0, text="Część:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        combo = tb.Combobox(f0, values=self.parts_list, width=34)
        combo.pack(side=tk.LEFT, padx=6)
        if self.parts_list:
            combo.set(self.parts_list[0])
        f1 = tb.Frame(win)
        f1.pack(pady=3)
        tb.Label(f1, text="Od (RRRR-MM-DD):", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        e_from = tb.Entry(f1, width=12)
        e_from.pack(side=tk.LEFT, padx=6)
        f2 = tb.Frame(win)
        f2.pack(pady=3)
        tb.Label(f2, text="Do (RRRR-MM-DD):", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        e_to = tb.Entry(f2, width=12)
        e_to.pack(side=tk.LEFT, padx=6)
        lbl_st = tb.Label(win, text="", bootstyle="info")
        lbl_st.pack(pady=6)

        def _gen():
            raw = combo.get().strip()
            if not raw:
                return messagebox.showwarning("Brak części", "Wybierz część.", parent=win)
            code = norm_code(raw.split("|")[0])
            d_from, d_to = e_from.get().strip(), e_to.get().strip()
            btn.config(state="disabled")
            lbl_st.config(text="Generowanie PDF w tle...")

            def _worker():
                err, path = "", ""
                try:
                    path = self._build_part_movement_pdf(code, d_from, d_to)
                except Exception as e:
                    err = str(e)

                def _done():
                    btn.config(state="normal")
                    if err:
                        lbl_st.config(text=f"Błąd: {err}", bootstyle="danger")
                        return
                    win.destroy()
                    self._open_file_if_possible(path)
                    messagebox.showinfo("Raport gotowy", f"Zapisano raport:\n{path}")

                self._ui_after(0, _done)

            threading.Thread(target=_worker, daemon=True).start()

        btn = tb.Button(win, text="Generuj PDF", command=_gen, bootstyle="success", padding=(12, 5))
        btn.pack(pady=8)

    def _build_part_movement_pdf(self, code, d_from, d_to):
        clean = norm_code(code)
        info = self.products_db.get(clean, {})
        name = info.get("name", "")
        wyd = self._collect_history(op_type="WYDANIE", code=clean, date_from=d_from, date_to=d_to)
        prz = self._collect_history(op_type="PRZYJĘCIE", code=clean, date_from=d_from, date_to=d_to)
        doc = self._pdf_setup_doc(
            f"Raport ruchów części: {clean}",
            f"{name}    Zakres: {d_from or 'początek'} — {d_to or datetime.now().strftime('%Y-%m-%d')}")
        if doc is None:
            raise RuntimeError("Brak biblioteki fpdf2")

        doc.set_font(doc._font_name, "", 9)
        st = info.get("stocks", {})
        st_txt = " | ".join(f"{WAREHOUSES[w]['short']}: {self.get_safe_int(st.get(w, 0))}" for w in WAREHOUSES)
        doc.cell(0, 6, self._pdf_txt(doc, f"Stany aktualne: {st_txt}"), ln=True)
        alts = ", ".join(info.get("alts", [])) or "brak"
        doc.cell(0, 6, self._pdf_txt(doc, f"Zamienniki: {alts}"), ln=True)
        doc.ln(2)

        headers = ["Data", "ID Dok.", "Magazyn", "Ilość", "Stan po", "Stanowisko"]
        widths = [30, 24, 22, 16, 18, 70]
        self._pdf_section(doc, f"WYDANIA ({len(wyd)})")
        self._pdf_table(doc, headers, widths,
                        [[n[0], n[2], n[5], n[6], n[7], n[8]] for n in wyd],
                        font_size=7.5, align_map={3: "C", 4: "C"})
        self._pdf_section(doc, f"PRZYJĘCIA ({len(prz)})")
        self._pdf_table(doc, headers, widths,
                        [[n[0], n[2], n[5], n[6], n[7], n[8]] for n in prz],
                        font_size=7.5, align_map={3: "C", 4: "C"})

        wyd_szt = sum(self._hist_qty_int(n[6]) for n in wyd)
        prz_szt = sum(self._hist_qty_int(n[6]) for n in prz)
        self._pdf_section(doc, "PODSUMOWANIE")
        doc.set_font(doc._font_name, "", 9)
        doc.cell(0, 6, self._pdf_txt(
            doc,
            f"Wydano łącznie: {wyd_szt} szt.    Przyjęto łącznie: {prz_szt} szt.    "
            f"Bilans: {prz_szt - wyd_szt:+d} szt."), ln=True)

        safe_code = re.sub(r"[^A-Za-z0-9_-]", "_", clean)
        fname = f"raport_czesci_{safe_code}_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf"
        full = os.path.join(self._raporty_dir(), fname)
        doc.output(full)
        return full

    # =========================================================================
    # OSTRZEŻENIE O STANIE, ZAMIENNIKI, SZYBKIE PRZESUNIĘCIE
    # =========================================================================

    def _get_substitutes(self, code: str) -> list:
        clean = norm_code(code)
        info = self.products_db.get(clean, {})
        row_idx = info.get("row_index", -1)
        if row_idx < 1 or row_idx - 1 >= len(self.arkusz1_data):
            return []
        row = self.arkusz1_data[row_idx - 1]
        raw = str(row[9]).strip() if len(row) > 9 else ""
        if not raw:
            return []
        result = []
        for token in raw.replace(";", ",").replace("/", ",").split(","):
            sub_code = token.strip()
            if not sub_code:
                continue
            sub_clean = norm_code(sub_code)
            sub_info = self.products_db.get(sub_clean, {})
            result.append({
                "code": sub_code,
                "name": sub_info.get("name", ""),
                "stocks": sub_info.get("stocks", {}),
            })
        return result

    def warn_low_stock(self, code, part_name, mag_name, qty) -> bool:
        clean = norm_code(code)
        info = self.products_db.get(clean, {})
        stocks = info.get("stocks", {})
        cur = self.get_safe_int(stocks.get(mag_name, 0))
        if qty <= cur:
            return True

        lines = [tr("lowstock.msg", code=code, name=part_name, wh=mag_name, qty=qty, cur=cur)]
        reserved_n = self.get_reserved_qty(clean)
        if reserved_n > 0:
            lines.append(tr("lowstock.reserved", n=reserved_n))
        alt_avail = []
        for alt in info.get("alts", []):
            alt_info = self.products_db.get(alt)
            if alt_info:
                tot = sum(self.get_safe_int(q) for q in alt_info.get("stocks", {}).values())
                if tot > 0:
                    alt_avail.append(f"   • {alt} ({alt_info.get('name', '')}) — {tot} szt.")
        if alt_avail:
            lines.append(tr("lowstock.alt_codes"))
            lines.extend(alt_avail)
        others = {w: self.get_safe_int(q) for w, q in stocks.items()
                  if w != mag_name and self.get_safe_int(q) > 0}
        if others:
            lines.append(tr("lowstock.others"))
            for w, q in others.items():
                lines.append(f"   • {w}: {q} szt.")
        subs = self._get_substitutes(clean)
        sub_with_stock = []
        for s in subs:
            s_total = sum(self.get_safe_int(q) for q in s["stocks"].values())
            if s_total > 0:
                sub_with_stock.append((s, s_total))
        if sub_with_stock:
            lines.append(tr("lowstock.substitutes"))
            for s, tot in sub_with_stock:
                wh_detail = ", ".join(f"{w}: {self.get_safe_int(q)}" for w, q in s["stocks"].items()
                                      if self.get_safe_int(q) > 0)
                lines.append(f"   • {s['code']} ({s['name'] or '-'}) — {tr('lowstock.total')}: {tot} [{wh_detail}]")
        if not others and not sub_with_stock:
            lines.append(tr("lowstock.nothing"))

        win = tb.Toplevel(title=tr("lowstock.title"))
        win.geometry("+250+220")
        tb.Label(win, text=tr("lowstock.title"), font=("Segoe UI", 11, "bold"),
                 bootstyle="warning").pack(padx=16, pady=(12, 6))
        tb.Label(win, text="\n".join(lines), justify=tk.LEFT, font=("Segoe UI", 9)).pack(
            padx=16, pady=6, anchor="w")
        btns = tb.Frame(win)
        btns.pack(pady=12)

        result = {"go": False}

        def _transfer():
            if others:
                src_wh = max(others, key=others.get)
                result["go"] = False
                win.destroy()
                self.open_quick_transfer(prefill_code=code, prefill_from=src_wh, prefill_to=mag_name)
            else:
                messagebox.showinfo(tr("lowstock.title"), tr("lowstock.nothing"), parent=win)

        def _issue_anyway():
            result["go"] = True
            win.destroy()

        def _cancel():
            win.destroy()

        tb.Button(btns, text=tr("lowstock.transfer"), command=_transfer, bootstyle="warning").pack(side=tk.LEFT, padx=6)
        tb.Button(btns, text=tr("lowstock.issue_anyway"), command=_issue_anyway, bootstyle="danger").pack(side=tk.LEFT, padx=6)
        tb.Button(btns, text=tr("btn.cancel"), command=_cancel, bootstyle="secondary-outline").pack(side=tk.LEFT, padx=6)
        win.transient(self)
        win.grab_set()
        self.update_idletasks()
        win.wait_window()
        return result["go"]

    def open_quick_transfer(self, prefill_code="", prefill_from="", prefill_to="", event=None):
        wh_names = list(WAREHOUSES.keys())
        win = tb.Toplevel(title=tr("qtrans.title"))
        win.geometry("520x360+300+180")
        tb.Label(win, text=tr("qtrans.title"), font=("Segoe UI", 11, "bold")).pack(pady=(12, 4))
        tb.Label(win, text=tr("qtrans.hint"), font=("Segoe UI", 8), bootstyle="secondary").pack()

        frm = tb.Frame(win)
        frm.pack(pady=10, padx=16, fill=tk.X)
        frm.columnconfigure(1, weight=1)

        tb.Label(frm, text=tr("qtrans.part")).grid(row=0, column=0, sticky="w", pady=4)
        combo_code = tb.Combobox(frm, values=self.parts_list, width=42)
        if prefill_code:
            clean = norm_code(prefill_code)
            info = self.products_db.get(clean, {})
            combo_code.set(f"{prefill_code} | {info.get('name', '')}")
        combo_code.grid(row=0, column=1, sticky="ew")
        combo_code.bind("<KeyRelease>", lambda e: self._combo_filter(combo_code, self.parts_list))

        tb.Label(frm, text=tr("qtrans.from")).grid(row=1, column=0, sticky="w", pady=4)
        combo_from = tb.Combobox(frm, values=wh_names, state="readonly", width=20)
        combo_from.set(prefill_from if prefill_from in wh_names else wh_names[0])
        combo_from.grid(row=1, column=1, sticky="w")

        tb.Label(frm, text=tr("qtrans.to")).grid(row=2, column=0, sticky="w", pady=4)
        combo_to = tb.Combobox(frm, values=wh_names, state="readonly", width=20)
        combo_to.set(prefill_to if prefill_to in wh_names else (wh_names[1] if len(wh_names) > 1 else wh_names[0]))
        combo_to.grid(row=2, column=1, sticky="w")

        tb.Label(frm, text=tr("qtrans.qty")).grid(row=3, column=0, sticky="w", pady=4)
        var_qty = tk.IntVar(value=1)
        tb.Spinbox(frm, from_=1, to=99999, textvariable=var_qty, width=10).grid(row=3, column=1, sticky="w")

        lbl_stock = tb.Label(win, text="", font=("Segoe UI", 9), bootstyle="info")
        lbl_stock.pack(anchor="w", padx=16)

        def _update_stock(event=None):
            _raw, _clean, info = self.resolve_barcode(combo_code.get().split("|")[0].strip())
            info = info or {}
            st = info.get("stocks", {})
            detail = " | ".join(f"{w}: {self.get_safe_int(q)}" for w, q in st.items())
            lbl_stock.config(text=f"{tr('qtrans.stocks')}: {detail}" if detail else tr("qtrans.unknown_part"))

        combo_code.bind("<<ComboboxSelected>>", _update_stock)
        combo_from.bind("<<ComboboxSelected>>", _update_stock)
        _update_stock()

        def _do_transfer():
            _raw, clean, info = self.resolve_barcode(combo_code.get().split("|")[0].strip())
            if not info:
                return messagebox.showwarning(tr("qtrans.title"), tr("qtrans.unknown_part"), parent=win)
            from_wh, to_wh = combo_from.get(), combo_to.get()
            if from_wh == to_wh:
                return messagebox.showwarning(tr("qtrans.title"), tr("qtrans.same_wh"), parent=win)
            qty = max(1, int(var_qty.get() or 1))
            avail = self.get_safe_int(info.get("stocks", {}).get(from_wh, 0))
            if qty > avail:
                return messagebox.showwarning(tr("qtrans.title"),
                                              tr("qtrans.not_enough", avail=avail), parent=win)
            row_idx = info.get("row_index", -1)
            if row_idx < 1:
                return messagebox.showwarning(tr("qtrans.title"), tr("qtrans.no_row"), parent=win)
            col_from = WAREHOUSES[from_wh]["sheet_col"]
            col_to = WAREHOUSES[to_wh]["sheet_col"]
            doc_id = self.generate_next_id("PRZES")
            op = {
                "type": "PRZESUNIECIE", "row_idx": row_idx, "col_from": col_from, "col_to": col_to,
                "qty": qty, "code": clean, "name": info.get("name", _raw), "doc_id": doc_id,
                "from_wh": from_wh, "to_wh": to_wh,
                "expected": self.get_safe_int(info["stocks"].get(from_wh, 0))
                            + self.get_safe_int(info["stocks"].get(to_wh, 0)),
                "stanowisko": self.get_operator_signature(),
            }
            # ETAP 1 pkt 5: najpierw trwała kolejka, potem wysyłka w tle
            # (historia zapisuje się przy potwierdzeniu w _apply_cloud_transfer).
            self._run_cloud_op(
                op, self._apply_cloud_transfer,
                on_error=lambda e: self.log_error(f"Przesunięcie {doc_id}: {e or 'tryb offline'} — operacja w kolejce"),
            )
            if not self.is_online:
                info["stocks"][from_wh] = avail - qty
                info["stocks"][to_wh] = self.get_safe_int(info["stocks"].get(to_wh, 0)) + qty
            self.push_undo({"type": "PRZESUNIECIE", "op": op, "code": clean})
            save_local_db(self.db)
            self.update_status(tr("qtrans.done", code=clean, frm=from_wh, to=to_wh, qty=qty))
            self.show_toast(tr("qtrans.title"), tr("qtrans.done", code=clean, frm=from_wh, to=to_wh, qty=qty))
            win.destroy()
            threading.Thread(target=self._safe_refresh_data, daemon=True).start()

        tb.Button(win, text=tr("qtrans.execute"), command=_do_transfer, bootstyle="success").pack(pady=10)

    def _safe_refresh_data(self):
        try:
            if self.is_online and self.spreadsheet:
                self.refresh_data_thread()
        except Exception as e:
            self.log_error(f"refresh: {e}")

    def _combo_filter(self, combo, items):
        typed = (combo.get() or "").lower()
        if not typed:
            combo["values"] = items
            return
        tokens = [t for t in re.split(r"[\s|,;]+", typed) if t]
        if tokens:
            matches = [i for i in items if all(t in str(i).lower() for t in tokens)][:80]
        else:
            matches = items[:80]
        combo["values"] = matches

    # =========================================================================
    # KOSZ DOKUMENTU — WIELE POZYCJI, JEDEN PV/REP
    # =========================================================================

    def open_doc_basket(self):
        win = tb.Toplevel(title=tr("basket.title"))
        win.geometry("860x560+180+120")

        head = tb.Frame(win)
        head.pack(fill=tk.X, padx=12, pady=(12, 4))
        var_kind = tk.StringVar(value="WYDANIE")
        tb.Label(head, text=tr("basket.kind")).pack(side=tk.LEFT, padx=(0, 6))
        tb.Radiobutton(head, text=tr("basket.issue"), variable=var_kind, value="WYDANIE",
                       bootstyle="danger").pack(side=tk.LEFT, padx=4)
        tb.Radiobutton(head, text=tr("basket.receipt"), variable=var_kind, value="PRZYJĘCIE",
                       bootstyle="success").pack(side=tk.LEFT, padx=4)
        tb.Label(head, text=tr("basket.pv")).pack(side=tk.LEFT, padx=(16, 6))
        ent_pv = tb.Entry(head, width=16)
        ent_pv.pack(side=tk.LEFT)
        tb.Label(head, text=tr("basket.fv")).pack(side=tk.LEFT, padx=(12, 6))
        ent_fv = tb.Entry(head, width=16)
        ent_fv.pack(side=tk.LEFT)

        add = tb.Frame(win)
        add.pack(fill=tk.X, padx=12, pady=6)
        tb.Label(add, text=tr("basket.part")).pack(side=tk.LEFT, padx=(0, 4))
        combo_part = tb.Combobox(add, values=self.parts_list, width=40)
        combo_part.pack(side=tk.LEFT, padx=4)
        combo_part.bind("<KeyRelease>", lambda e: self._combo_filter(combo_part, self.parts_list))
        tb.Label(add, text=tr("basket.wh")).pack(side=tk.LEFT, padx=(8, 4))
        combo_wh = tb.Combobox(add, values=list(WAREHOUSES.keys()) + ["niewpisana"], state="readonly", width=14)
        combo_wh.set(list(WAREHOUSES.keys())[0])
        combo_wh.pack(side=tk.LEFT, padx=4)
        tb.Label(add, text=tr("basket.qty")).pack(side=tk.LEFT, padx=(8, 4))
        var_qty = tk.IntVar(value=1)
        tb.Spinbox(add, from_=1, to=99999, textvariable=var_qty, width=8).pack(side=tk.LEFT, padx=4)

        cols = ("kod", "nazwa", "magazyn", "ilosc", "stan")
        tree = ttk.Treeview(win, columns=cols, show="headings", height=12)
        for c, w in zip(cols, (140, 280, 130, 70, 70)):
            tree.heading(c, text=c.capitalize())
            tree.column(c, width=w, anchor="w")
        tree.pack(fill=tk.BOTH, expand=True, padx=12, pady=6)

        def _add_item():
            raw, clean, info = self.resolve_barcode(combo_part.get().split("|")[0].strip())
            wh = combo_wh.get()
            if not info and not is_unwritten_warehouse(wh):
                return messagebox.showwarning(tr("basket.title"), tr("qtrans.unknown_part"), parent=win)
            qty = max(1, int(var_qty.get() or 1))
            if info:
                clean = norm_code(clean or raw)
                part_name = info.get("name", "")
                stan = self.get_safe_int(info.get("stocks", {}).get(wh, 0))
            else:
                clean = norm_code(raw)
                part_name = "CZĘŚĆ SPOZA BAZY"
                stan = 0
            iid = f"{clean}|{wh}"
            if tree.exists(iid):
                cur = tree.item(iid, "values")
                tree.item(iid, values=(cur[0], cur[1], wh, self.get_safe_int(cur[3]) + qty, stan))
            else:
                tree.insert("", tk.END, iid=iid,
                            values=(raw, part_name, wh, qty, stan))
            combo_part.set("")
            combo_part.focus_set()

        def _remove_item():
            sel = tree.selection()
            for iid in sel:
                tree.delete(iid)

        tb.Button(add, text=tr("basket.add"), command=_add_item, bootstyle="success-outline").pack(side=tk.LEFT, padx=10)
        tb.Button(win, text=tr("basket.remove"), command=_remove_item, bootstyle="danger-outline").pack(anchor="e", padx=12)

        def _apply_basket():
            items = [(iid, tree.item(iid, "values")) for iid in tree.get_children()]
            if not items:
                return messagebox.showwarning(tr("basket.title"), tr("basket.empty"), parent=win)
            kind = var_kind.get()
            pv, fv = ent_pv.get().strip(), ent_fv.get().strip()
            if kind == "WYDANIE" and not pv:
                if not messagebox.askyesno(tr("basket.title"), tr("basket.no_pv"), parent=win):
                    return

            if kind == "WYDANIE":
                requested = {}
                for _iid, vals in items:
                    raw_code = str(vals[0])
                    wh = str(vals[2])
                    qty_s = self.get_safe_int(vals[3])
                    _raw, clean, info = self.resolve_barcode(raw_code)
                    if not info and not is_unwritten_warehouse(wh):
                        return messagebox.showwarning(tr("basket.title"), tr("qtrans.unknown_part"), parent=win)
                    if info and not is_unwritten_warehouse(wh):
                        requested[(clean, wh)] = requested.get((clean, wh), 0) + qty_s
                for (clean, wh), total in requested.items():
                    info = self.products_db.get(clean)
                    if not self._validate_issue_stock(info, wh, total, show_warning=False):
                        cur = self.get_safe_int((info or {}).get("stocks", {}).get(wh, 0))
                        return messagebox.showwarning(
                            tr("basket.title"),
                            f"Za mały stan na {wh} dla {clean}: {cur} szt., łącznie w koszu {total} szt.",
                            parent=win,
                        )

            now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
            doc_id = self.generate_next_id("WYD" if kind == "WYDANIE" else "PRZ")
            applied = 0
            cloud_ops = []
            for iid, vals in items:
                raw_code, name, wh, qty_s = str(vals[0]), str(vals[1]), str(vals[2]), self.get_safe_int(vals[3])
                raw_code, clean, info = self.resolve_barcode(raw_code)
                unwritten = kind == "WYDANIE" and is_unwritten_warehouse(wh)
                if not info and not unwritten:
                    continue
                if info:
                    part_name = info.get("name", name)
                    row_idx = info.get("row_index", -1)
                    expected = None if unwritten else self.get_safe_int(info.get("stocks", {}).get(wh, 0))
                else:
                    part_name = name or clean
                    row_idx = -1
                    expected = None
                col_idx = WAREHOUSES.get(wh, {}).get("sheet_col", -1)
                if kind == "WYDANIE":
                    row = [doc_id, now_str, raw_code, part_name, pv, fv, qty_s, wh]
                    op = {"type": "WYDANIE", "row_idx": row_idx, "col_idx": col_idx, "mag_name": wh,
                          "qty": qty_s, "code": clean, "issue_data": row, "stanowisko": self.get_operator_signature(),
                          "expected": expected, "doc_id": doc_id, "niewpisane": unwritten}
                    apply_fn = self._apply_cloud_issue
                    hist_typ = "WYDANIE"
                else:
                    row = [doc_id, now_str, raw_code, part_name, wh, qty_s]
                    op = {"type": "PRZYJECIE", "row_idx": row_idx, "col_idx": col_idx, "mag_name": wh,
                          "qty": qty_s, "code": clean, "issue_data": row, "stanowisko": self.get_operator_signature(),
                          "expected": expected, "doc_id": doc_id}
                    apply_fn = self._apply_cloud_receipt
                    hist_typ = "PRZYJĘCIE"
                cloud_ops.append((apply_fn, op))
                if kind == "WYDANIE":
                    if unwritten:
                        new_stan = "-"
                    else:
                        new_stan = expected - qty_s
                        info.setdefault("stocks", {})[wh] = new_stan
                else:
                    new_stan = expected + qty_s
                    info.setdefault("stocks", {})[wh] = new_stan
                self.record_historia_operacji(hist_typ, doc_id, clean, part_name, wh,
                                              str(qty_s), str(new_stan))
                op["history_recorded"] = True
                if kind == "PRZYJĘCIE" and pv:
                    self._create_reservation(clean, part_name, pv, qty_s, wh)
                applied += 1
            if kind == "WYDANIE":
                self.push_undo({"type": "KOSZ_WYDANIE", "doc_id": doc_id,
                                "items": [(iid, dict(vals)) for iid, vals in items]})
            save_local_db(self.db)

            for _apply_fn, op in cloud_ops:
                self._queue_op_id(op)
                self._queue_offline(op)
            if self.is_online:
                threading.Thread(target=self.sync_offline_data, daemon=True).start()

            self.update_status(tr("basket.applied", n=applied, doc=doc_id))
            self.show_toast(tr("basket.title"), tr("basket.applied", n=applied, doc=doc_id))
            win.destroy()
            threading.Thread(target=self._safe_refresh_data, daemon=True).start()

        foot = tb.Frame(win)
        foot.pack(pady=10)
        tb.Button(foot, text=tr("basket.apply"), command=_apply_basket, bootstyle="success").pack(side=tk.LEFT, padx=8)
        tb.Button(foot, text=tr("btn.cancel"), command=win.destroy, bootstyle="secondary-outline").pack(side=tk.LEFT, padx=8)

    # =========================================================================
    # WYSZUKIWANIE DOKUMENTÓW I EDYCJA WYDAŃ
    # =========================================================================

    def search_document_number(self):
        num = simpledialog.askstring(tr("docsearch.title"), tr("docsearch.prompt"), parent=self)
        if not num or not num.strip():
            return
        needle = num.strip().upper()

        def _work():
            results = {"wydania": [], "przyjecia": [], "historia": []}
            try:
                if self.ws_wydania:
                    rows = self.gw.get_all_values(self.ws_wydania)
                    results["wydania"] = [r for r in rows[1:] if any(needle in str(c).upper() for c in r[:6])]
                if self.ws_przyjecia:
                    rows = self.gw.get_all_values(self.ws_przyjecia)
                    results["przyjecia"] = [r for r in rows[1:] if any(needle in str(c).upper() for c in r[:6])]
                for r in self._get_historia_rows(force=True):
                    if any(needle in str(c).upper() for c in r[:9]):
                        results["historia"].append(r)
            except Exception as e:
                self.log_error(f"Wyszukiwanie dokumentu: {e}")
            self._ui_after(0, lambda: self._show_document_results(needle, results))

        threading.Thread(target=_work, daemon=True).start()
        self.update_status(tr("docsearch.searching", q=needle))

    def _show_document_results(self, needle, results):
        win = tb.Toplevel(title=tr("docsearch.title"))
        win.geometry("980x560+160+120")
        tb.Label(win, text=tr("docsearch.results", q=needle), font=("Segoe UI", 11, "bold")).pack(pady=(12, 4))
        nb = tb.Notebook(win)
        nb.pack(fill=tk.BOTH, expand=True, padx=10, pady=6)

        def _fill(tab, headers, rows):
            tree = ttk.Treeview(tab, columns=[str(i) for i in range(len(headers))], show="headings")
            for i, h in enumerate(headers):
                tree.heading(str(i), text=str(h))
                tree.column(str(i), width=130, anchor="w")
            tree.pack(fill=tk.BOTH, expand=True)
            for r in rows:
                tree.insert("", tk.END, values=[str(c) for c in r] + [""] * (len(headers) - len(r)))

        tab_w = tb.Frame(nb); tab_p = tb.Frame(nb); tab_h = tb.Frame(nb)
        nb.add(tab_w, text=tr("docsearch.tab_issues"))
        nb.add(tab_p, text=tr("docsearch.tab_receipts"))
        nb.add(tab_h, text=tr("docsearch.tab_history"))
        for child in tab_w.winfo_children():
            child.destroy()
        _fill(tab_w, SHEET_SCHEMAS["WYDANIA"] + ["Status"],
              [r + [self._doc_status(r)] for r in results["wydania"]])
        _fill(tab_p, SHEET_SCHEMAS["PRZYJĘCIA"], results["przyjecia"])
        _fill(tab_h, SHEET_SCHEMAS["HISTORIA_OPERACJI"], results["historia"])
        total = len(results["wydania"]) + len(results["przyjecia"]) + len(results["historia"])
        tb.Label(win, text=tr("docsearch.count", n=total), bootstyle="info").pack(pady=(0, 8))
        self.update_status(tr("docsearch.count", n=total))

    def _doc_status(self, row) -> str:
        fv = str(row[5]).strip().upper() if len(row) > 5 else ""
        if fv and fv != "PROFORMA":
            return tr("proforma.settled")
        return tr("proforma.pending")

    def edit_selected_issue(self):
        if not self._require_write("wydania", "edycji dokumentu wydania"):
            return
        sel = self.tree_wydania.selection()
        if not sel:
            return messagebox.showinfo(tr("editissue.title"), tr("editissue.select"), parent=self)
        vals = self.tree_wydania.item(sel[0], "values")
        doc_id = str(vals[0]).strip()
        cur_pv = str(vals[4]).strip() if len(vals) > 4 else ""
        cur_fv = str(vals[5]).strip() if len(vals) > 5 else ""
        new_pv = simpledialog.askstring(tr("editissue.title"), tr("editissue.pv", cur=cur_pv),
                                        initialvalue=cur_pv, parent=self)
        if new_pv is None:
            return
        new_fv = simpledialog.askstring(tr("editissue.title"), tr("editissue.fv", cur=cur_fv),
                                        initialvalue=cur_fv, parent=self)
        if new_fv is None:
            return

        def _work():
            try:
                if self.ws_wydania:
                    rows = self.gw.get_all_values(self.ws_wydania)
                    for i, r in enumerate(rows[1:], start=2):
                        if str(r[0]).strip() == doc_id:
                            with self.gsheets_lock:
                                self.gw.update_cell(self.ws_wydania, i, 5, new_pv.strip())
                                self.gw.update_cell(self.ws_wydania, i, 6, new_fv.strip())
                            self.add_journal_entry(doc_id, "EDYCJA_WYDANIA",
                                                   {"PV/REP": cur_pv, "FV/REP": cur_fv},
                                                   {"PV/REP": new_pv.strip(), "FV/REP": new_fv.strip()})
                            self._ui_after(0, lambda: self.show_toast(tr("editissue.title"), tr("editissue.saved")))
                            return
                self._ui_after(0, lambda: messagebox.showwarning(tr("editissue.title"),
                                                             tr("editissue.not_found", doc=doc_id), parent=self))
            except Exception as e:
                self.log_error(f"Edycja wydania: {e}")
                self._ui_after(0, lambda e=e: messagebox.showerror(tr("editissue.title"), str(e), parent=self))

        threading.Thread(target=_work, daemon=True).start()

    # =========================================================================
    # PRZYPOMNIENIA PRZY STARCIE
    # =========================================================================

    def startup_reminders(self):
        try:
            pending = [v for v in self.db.get("proformas", {}).values()
                       if v.get("status") == "OCZEKUJE_NA_FV"]
            today = datetime.now()
            old = []
            threshold = int(self.db.get("settings", {}).get("proforma_alert_days", 14))
            for p in pending:
                try:
                    d = datetime.strptime(str(p.get("date", ""))[:10], "%Y-%m-%d")
                    if (today - d).days > threshold:
                        old.append(p)
                except Exception:
                    pass
            undo_req = 0
            if self.is_online and self.ws_akcje:
                try:
                    rows = self.gw.get_all_values(self.ws_akcje)
                    undo_req = sum(1 for r in rows[1:]
                                   if len(r) > 6 and str(r[6]).strip().upper() in ("NOWE", "OCZEKUJE", ""))
                except Exception as e:
                    self.log_error(f"AKCJE reminder: {e}")
            if not pending and undo_req == 0:
                return
            msg = tr("remind.summary", proformas=len(pending), old=len(old), undo=undo_req)
            if old:
                msg += "\n" + "\n".join(f"  • {p.get('id')} ({p.get('date', '')[:10]}) {p.get('code', '')}"
                                        for p in old[:8])
            win = tb.Toplevel(title=tr("remind.title"))
            win.geometry("+260+180")
            tb.Label(win, text=tr("remind.title"), font=("Segoe UI", 11, "bold"),
                     bootstyle=("warning" if old else "info")).pack(padx=16, pady=(14, 6))
            tb.Label(win, text=msg, justify=tk.LEFT, font=("Segoe UI", 9)).pack(padx=16, pady=6)
            tb.Button(win, text=tr("remind.open_proformas"), command=lambda: (win.destroy(),
                       self._ui_after(0, lambda: self.notebook.select(self.tab_proformy))),
                       bootstyle="primary-outline").pack(side=tk.LEFT, padx=12, pady=12)
            tb.Button(win, text=tr("btn.ok"), command=win.destroy, bootstyle="secondary-outline").pack(side=tk.LEFT, pady=12)
            win.transient(self)
        except Exception as e:
            self.log_error(f"startup_reminders: {e}")

    def _prz_enter_scan(self, event=None):
        raw = (self.search_combo_prz.get() or "").strip()
        if not raw:
            return
        raw_code, clean, info = self.resolve_barcode(raw)
        if info:
            self._sync_prz_warehouse_auto(clean, info)
        if self.continuous_scan_var.get():
            wh = self.prz_mag_var.get() if hasattr(self, "prz_mag_var") else list(WAREHOUSES.keys())[0]
            ok = self._execute_receipt(
                raw_code, clean, info, wh, _var_int(self.prz_qty_var, 1),
                print_labels=self.prz_print_label_var.get(),
                label_count=_var_int(self.prz_label_qty_var, 1),
            )
            if ok:
                self.search_combo_prz.set("")
                self._ui_after(150, lambda: self.search_combo_prz.focus_set())
            return
        if not info:
            return messagebox.showwarning(
                "Nieznana część",
                "Części nie ma w bazie — dodaj ją najpierw przyciskiem '+ Dodaj zupełnie nową kartotekę części'.")
        self.show_warehouse_selection_prz(raw_code, clean, info)

    def open_prz_kreator(self):
        raw = (self.search_combo_prz.get() or "").strip()
        if not raw:
            return messagebox.showwarning("Brak części", "Wybierz lub zeskanuj część do przyjęcia.")
        raw_code, clean, info = self.resolve_barcode(raw)
        if not info:
            return messagebox.showwarning(
                "Nieznana część",
                "Części nie ma w bazie — dodaj ją najpierw przyciskiem '+ Dodaj zupełnie nową kartotekę części'.")
        self._sync_prz_warehouse_auto(clean, info)
        self.show_warehouse_selection_prz(raw_code, clean, info)

    # =========================================================================
    # v9.0: SNAPSHOT OFFLINE, AUTO-KONTROLA SPÓJNOŚCI, KOPIE PRZED REMANENTEM,
    #       POWIADOMIENIA E-MAIL, WZ/PZ CIĄGŁA NUMERACJA + PODGLĄD, KPI BRAKI,
    #       HISTORIA CEN, SKRÓTY F2-F4
    # =========================================================================

    def _load_offline_snapshot(self):
        try:
            snap, last_ts = sqlite_load_all_parts()
            if not snap:
                return
            self.products_db = snap
            self._rebuild_alt_map()
            self.parts_list = [f"{code} | {info.get('name', '')}" for code, info in snap.items()]
            ts_disp = last_ts if last_ts else "nieznany"
            self.update_status(f"Tryb offline — dane z ostatniej synchronizacji: {ts_disp}")
        except Exception as e:
            self.log_error(f"Snapshot offline: {e}")

    def _compute_consistency_warnings(self):
        negs = []
        dups_map = {}
        for code, info in (self.products_db or {}).items():
            for wh, q in (info.get("stocks", {}) or {}).items():
                if self.get_safe_int(q) < 0:
                    negs.append((code, info.get("name", ""), wh, self.get_safe_int(q)))
            for alt in info.get("alts", []) or []:
                a = str(alt).strip().upper()
                if a and a != code:
                    dups_map.setdefault(a, []).append(code)
        dups = [(a, ps) for a, ps in dups_map.items() if len(ps) > 1]
        return {"negatives": negs, "duplicates": dups, "time": datetime.now().strftime("%H:%M")}

    def show_consistency_details(self):
        cw = getattr(self, "consistency_warnings", None) or {"negatives": [], "duplicates": [], "time": ""}
        win = tb.Toplevel(title="Kontrola spójności danych")
        win.geometry("760x520+220+140")
        tb.Label(win, text=f"Kontrola spójności (sprawdzono o {cw.get('time', '')})",
                 font=("Segoe UI", 11, "bold"), bootstyle="primary").pack(pady=(10, 4))
        f1 = tb.Labelframe(win, text=f" Stany ujemne ({len(cw.get('negatives', []))}) ", padding=6, bootstyle="danger")
        f1.pack(fill=tk.BOTH, expand=True, padx=10, pady=4)
        cols1 = ("Kod", "Nazwa", "Magazyn", "Stan")
        t1 = ttk.Treeview(f1, columns=cols1, show="headings", height=8)
        for c, w in zip(cols1, (140, 300, 140, 80)):
            t1.heading(c, text=c)
            t1.column(c, width=w, anchor="w" if c == "Nazwa" else "center")
        for n in cw.get("negatives", []):
            t1.insert("", tk.END, values=tuple(n))
        t1.pack(fill=tk.BOTH, expand=True)
        f2 = tb.Labelframe(win, text=f" Zduplikowane kody zamienników ({len(cw.get('duplicates', []))}) ", padding=6, bootstyle="warning")
        f2.pack(fill=tk.BOTH, expand=True, padx=10, pady=4)
        cols2 = ("Kod zamienny", "Części główne")
        t2 = ttk.Treeview(f2, columns=cols2, show="headings", height=8)
        for c, w in zip(cols2, (240, 440)):
            t2.heading(c, text=c)
            t2.column(c, width=w, anchor="w")
        for a, ps in cw.get("duplicates", []):
            t2.insert("", tk.END, values=(a, ", ".join(ps)))
        t2.pack(fill=tk.BOTH, expand=True)
        tb.Button(win, text="Zamknij", command=win.destroy,
                  bootstyle="secondary-outline").pack(pady=(4, 10))

    def _backup_arkusz1_csv(self, reason="manual"):
        if not (self.is_online and self.ws_arkusz1):
            return ""
        try:
            values = self.gw.get_all_values(self.ws_arkusz1)
            kopie_dir = os.path.join(APP_DIR, "kopie")
            try:
                os.makedirs(kopie_dir, exist_ok=True)
            except Exception:
                kopie_dir = APP_DIR
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            safe_reason = "".join(ch for ch in str(reason) if ch.isalnum() or ch in "-_") or "op"
            path = os.path.join(kopie_dir, f"arkusz1_{safe_reason}_{stamp}.csv")
            with open(path, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f, delimiter=";")
                for r in values:
                    w.writerow(list(r))
            files = sorted(
                [p for p in os.listdir(kopie_dir) if p.startswith("arkusz1_") and p.endswith(".csv")]
            )
            while len(files) > 20:
                try:
                    os.remove(os.path.join(kopie_dir, files.pop(0)))
                except Exception:
                    break
            self.log_operation("KOPIA_ARKUSZ1", f"Kopia przed: {reason} -> {os.path.basename(path)} ({len(values)} wierszy)")
            return path
        except Exception as e:
            self.log_error(f"Kopia Arkusz1 ({reason}): {e}")
            return ""

    def _auto_notify_loop(self):
        try:
            self.maybe_send_auto_notifications()
        except Exception as e:
            self.log_error(f"Powiadomienia auto: {e}")
        try:
            self._ui_after(6 * 3600 * 1000,
                       lambda: threading.Thread(target=self._auto_notify_loop, daemon=True).start())
        except Exception as e:
            self.log_error(f"Auto-powiadomienia: harmonogram: {e}")

    def maybe_send_auto_notifications(self, force=False):
        settings = self.db.get("settings", {})
        cfg = settings.get("email_notify", {}) or {}
        if not cfg.get("enabled"):
            return False
        today = datetime.now().strftime("%Y-%m-%d")
        if not force and settings.get("email_notify_last") == today:
            return False
        recipients = [r.strip() for r in str(cfg.get("recipients", "")).replace(";", ",").split(",") if r.strip()]
        if not recipients:
            return False

        deficits = []
        deficits_s2 = []
        for code, info in (self.products_db or {}).items():
            req = self.stok_wymagane_dict.get(code, self.stock_limits.get(code, {}).get("ILOŚĆ_STOK", 0))
            if req > 0:
                cur = self.get_safe_int(info.get("stocks", {}).get("ILOŚĆ_STOK", 0))
                if cur < req:
                    deficits.append((code, info.get("name", ""), cur, req, req - cur))
            req_s2 = self.stok_wymagane_s2i3_dict.get(code, self.stock_limits.get(code, {}).get("ILOŚĆ_S2I3", 0))
            if req_s2 > 0:
                cur_s2 = self.get_safe_int(info.get("stocks", {}).get("ILOŚĆ_S2I3", 0))
                if cur_s2 < req_s2:
                    deficits_s2.append((code, info.get("name", ""), cur_s2, req_s2, req_s2 - cur_s2))
        deficits.sort(key=lambda x: x[4], reverse=True)
        deficits = deficits[:40]
        deficits_s2.sort(key=lambda x: x[4], reverse=True)
        deficits_s2 = deficits_s2[:40]

        threshold = self.get_safe_int(settings.get("proforma_alert_days", 14))
        today_dt = datetime.now()
        overdue = []
        for pid, p in (self.db.get("proformas", {}) or {}).items():
            if str(p.get("status", "")) != "OCZEKUJE_NA_FV":
                continue
            d = None
            for fmt in ("%Y-%m-%d %H:%M", "%Y-%m-%d"):
                try:
                    d = datetime.strptime(str(p.get("date", ""))[:16].strip(), fmt)
                    break
                except Exception:
                    continue
            if d and (today_dt - d).days > threshold:
                overdue.append((p.get("id", pid), str(p.get("date", ""))[:10],
                                (today_dt - d).days, p.get("code", ""), p.get("name", "")))

        if not deficits and not deficits_s2 and not overdue:
            self.db.setdefault("settings", {})["email_notify_last"] = today
            save_local_db(self.db)
            return False

        rows_def = "".join(
            f"<tr><td>{c}</td><td>{n}</td><td style='text-align:right;'>{s}</td><td style='text-align:right;'>{w}</td><td style='text-align:right; color:#c0392b;'><b>{b}</b></td></tr>"
            for c, n, s, w, b in deficits
        ) or "<tr><td colspan='5'>Brak braków.</td></tr>"
        rows_def_s2 = "".join(
            f"<tr><td>{c}</td><td>{n}</td><td style='text-align:right;'>{s}</td><td style='text-align:right;'>{w}</td><td style='text-align:right; color:#c0392b;'><b>{b}</b></td></tr>"
            for c, n, s, w, b in deficits_s2
        ) or "<tr><td colspan='5'>Brak braków.</td></tr>"
        rows_ovr = "".join(
            f"<tr><td>{i}</td><td>{d}</td><td style='text-align:right;'>{dd}</td><td>{c}</td><td>{n}</td></tr>"
            for i, d, dd, c, n in overdue
        ) or "<tr><td colspan='5'>Brak przeterminowanych proform.</td></tr>"

        body = f"""
        <html><body style="font-family: Arial, sans-serif;">
        <h2 style="color:#0055A4;">Automatyczne powiadomienie magazynowe — {today_dt.strftime('%d.%m.%Y')}</h2>
        <h3>Braki niskiego stanu (STOK) — top {len(deficits)}</h3>
        <table border="1" cellpadding="4" cellspacing="0" style="border-collapse:collapse;">
        <tr style="background:#f2f2f2;"><th>Kod</th><th>Nazwa</th><th>Stan</th><th>Wymagane</th><th>Brak</th></tr>
        {rows_def}
        </table>
        <h3>Braki niskiego stanu (S2I3 — Stok 2/3) — top {len(deficits_s2)}</h3>
        <table border="1" cellpadding="4" cellspacing="0" style="border-collapse:collapse;">
        <tr style="background:#f2f2f2;"><th>Kod</th><th>Nazwa</th><th>Stan</th><th>Wymagane</th><th>Brak</th></tr>
        {rows_def_s2}
        </table>
        <h3>Proformy przeterminowane (powyżej {threshold} dni bez FV)</h3>
        <table border="1" cellpadding="4" cellspacing="0" style="border-collapse:collapse;">
        <tr style="background:#f2f2f2;"><th>ID</th><th>Data</th><th>Dni</th><th>Kod</th><th>Nazwa</th></tr>
        {rows_ovr}
        </table>
        <p style="font-size:11px;color:grey;">Wiadomość automatyczna (raz dziennie) — Zintegrowany System Magazynowy GHP Eko-Serwis.</p>
        </body></html>"""

        ok = self._send_auto_email(
            f"[MAGAZYN] Powiadomienie: {len(deficits)} braków STOK, {len(deficits_s2)} braków S2I3, {len(overdue)} proform po terminie",
            body, recipients,
        )
        if ok:
            self.db.setdefault("settings", {})["email_notify_last"] = today
            save_local_db(self.db)
        return ok

    def _send_auto_email(self, subject, html_body, recipients):
        try:
            settings = self.db.get("settings", {})
            sender_email = settings.get("smtp_sender", "twoj_magazyn@ghpeko-serwis.pl")
            msg = MIMEMultipart()
            msg["From"] = sender_email
            msg["To"] = ", ".join(recipients)
            msg["Subject"] = subject
            msg.attach(MIMEText(html_body, "html"))
            smtp_host = str(APP_CONFIG["SMTP"].get("host") or SMTP_HOST)
            smtp_port = int(APP_CONFIG["SMTP"].get("port") or SMTP_PORT)
            smtp_user = str(APP_CONFIG["SMTP"].get("user") or SMTP_USER or sender_email)
            smtp_pass = str(APP_CONFIG["SMTP"].get("password") or SMTP_PASSWORD or "")
            if not smtp_pass:
                self.log_error("Powiadomienia e-mail: brak hasła SMTP w konfiguracji.")
                return False
            if smtp_port == 465:
                server = smtplib.SMTP_SSL(smtp_host, smtp_port)
            else:
                server = smtplib.SMTP(smtp_host, smtp_port)
                server.starttls()
            with server:
                server.login(smtp_user, smtp_pass)
                server.sendmail(sender_email, recipients, msg.as_string())
            return True
        except Exception as e:
            self.log_error(f"Powiadomienia e-mail (wysyłka): {e}")
            return False

    def open_email_notify_settings(self):
        settings = self.db.get("settings", {})
        cfg = settings.get("email_notify", {}) or {}
        win = tb.Toplevel(title="Powiadomienia e-mail (auto)")
        win.geometry("520x360+280+170")
        win.grab_set()
        tb.Label(win, text="Powiadomienia e-mail (raz dziennie)", font=("Segoe UI", 11, "bold"),
                 bootstyle="primary").pack(pady=(12, 6))
        var_en = tk.BooleanVar(value=bool(cfg.get("enabled")))
        tb.Checkbutton(win, text="Włącz automatyczne powiadomienia (niski stan + proformy po terminie)",
                       variable=var_en, bootstyle="round-toggle").pack(anchor="w", padx=16, pady=4)
        tb.Label(win, text="Odbiorcy (adresy e-mail po przecinku):", font=("Segoe UI", 9, "bold")).pack(anchor="w", padx=16)
        ent_rcp = tb.Entry(win, width=58)
        ent_rcp.insert(0, cfg.get("recipients", settings.get("smtp_recipient", "")))
        ent_rcp.pack(padx=16, pady=4, fill=tk.X)
        var_cont = tk.BooleanVar(value=bool(settings.get("numeracja_ciagla")))
        tb.Checkbutton(win, text="Numeracja ciągła dokumentów WZ/PZ (bez daty w numerze)",
                       variable=var_cont, bootstyle="round-toggle").pack(anchor="w", padx=16, pady=4)

        def _save():
            st = self.db.setdefault("settings", {})
            st["email_notify"] = {"enabled": bool(var_en.get()), "recipients": ent_rcp.get().strip()}
            st["numeracja_ciagla"] = bool(var_cont.get())
            st.pop("email_notify_last", None)
            save_local_db(self.db)
            messagebox.showinfo("Zapisano", "Ustawienia powiadomień i numeracji zapisane.", parent=win)
            win.destroy()

        bf = tb.Frame(win)
        bf.pack(pady=10)
        tb.Button(bf, text="Zapisz", command=_save, bootstyle="success").pack(side=tk.LEFT, padx=6)
        tb.Button(bf, text="Wyślij test teraz", command=lambda: threading.Thread(
            target=lambda: self.maybe_send_auto_notifications(force=True), daemon=True).start(),
            bootstyle="info-outline").pack(side=tk.LEFT, padx=6)
        tb.Button(bf, text="Anuluj", command=win.destroy, bootstyle="secondary-outline").pack(side=tk.LEFT, padx=6)

    def open_print_preview_dialog(self):
        if not FPDF:
            return messagebox.showwarning("Brak biblioteki", "Zainstaluj pakiet 'fpdf2' (pip install fpdf2).")
        win = tb.Toplevel(title="Podgląd wydruków WZ/PZ — historia dokumentów")
        win.geometry("900x600+180+80")
        top = tb.Frame(win)
        top.pack(fill=tk.X, padx=8, pady=6)
        tb.Label(top, text="Filtr:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        filt_var = tk.StringVar(value="WSZYSTKIE")
        tb.Combobox(top, textvariable=filt_var, values=["WSZYSTKIE", "WYDANIE", "PRZYJĘCIE"],
                    width=13, state="readonly").pack(side=tk.LEFT, padx=(4, 14))
        tree = ttk.Treeview(win, columns=("ID Dok.", "Typ", "Data", "Pozycji", "Sztuki"), show="headings", height=20)
        for c, w in zip(("ID Dok.", "Typ", "Data", "Pozycji", "Sztuki"), (200, 110, 150, 80, 90)):
            tree.heading(c, text=c)
            tree.column(c, width=w, anchor="center" if c != "ID Dok." else "w")
        sb = tb.Scrollbar(win, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(8, 0), pady=4)
        sb.pack(side=tk.LEFT, fill=tk.Y, pady=4)

        self._doc_preview_map = {}

        def _reload():
            filt = (filt_var.get() or "WSZYSTKIE").strip().upper()
            def _worker():
                rows = self._collect_history()
                groups = {}
                for n in rows:
                    doc_id = n[2]
                    if not doc_id:
                        continue
                    g = groups.setdefault(doc_id, {"typ": n[1], "data": n[0], "items": []})
                    g["items"].append(n)
                def _fill():
                    tree.delete(*tree.get_children())
                    self._doc_preview_map = groups
                    for doc_id, g in sorted(groups.items(), key=lambda kv: kv[1]["data"], reverse=True):
                        typ_up = g["typ"].upper()
                        if filt != "WSZYSTKIE" and filt not in typ_up:
                            continue
                        qty = sum(self._hist_qty_int(i[6]) for i in g["items"])
                        tree.insert("", tk.END, values=(doc_id, g["typ"], g["data"], len(g["items"]), qty))
                self._ui_after(0, _fill)
            threading.Thread(target=_worker, daemon=True).start()

        filt_var.trace_add("write", lambda *a: _reload())

        def _pdf_selected():
            sel = tree.selection()
            if not sel:
                return messagebox.showinfo("Podgląd wydruków", "Zaznacz dokument z listy.", parent=win)
            doc_id = tree.item(sel[0], "values")[0]
            g = (getattr(self, "_doc_preview_map", {}) or {}).get(doc_id)
            if not g:
                return messagebox.showwarning("Brak danych", "Nie znaleziono pozycji dokumentu.", parent=win)
            path = self._build_doc_pdf(doc_id, g["items"])
            if path:
                self._open_file_if_possible(path)

        btns = tb.Frame(win)
        btns.pack(fill=tk.X, padx=8, pady=6)
        tb.Button(btns, text="Generuj PDF (WZ/PZ) z podpisami", command=_pdf_selected,
                  bootstyle="primary").pack(side=tk.LEFT, padx=4)
        tb.Button(btns, text="Odśwież", command=_reload, bootstyle="info-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(btns, text="Zamknij", command=win.destroy, bootstyle="secondary-outline").pack(side=tk.LEFT, padx=4)
        _reload()

    def _build_doc_pdf(self, doc_id, items):
        try:
            doc = self._pdf_setup_doc(
                f"Dokument {doc_id}",
                f"Wydruk z historii operacji — {datetime.now().strftime('%d.%m.%Y %H:%M')}",
            )
            doc.add_page()
            typ_up = " ".join(str(i[1]).upper() for i in items)
            doc_type = "PZ — PRZYJĘCIE" if "PRZYJ" in typ_up else "WZ — WYDANIE"
            self._pdf_section(doc, doc_type)
            headers = ("Data", "Typ", "Kod", "Nazwa", "Magazyn", "Ilość", "Stan po", "Stanowisko")
            widths = (30, 22, 28, 46, 18, 12, 14, 30)
            rows = [tuple(n) for n in items]
            self._pdf_table(doc, headers, widths, rows, align_map={5: "C", 6: "C"})
            total = sum(self._hist_qty_int(i[6]) for i in items)
            self._pdf_section(doc, f"PODSUMOWANIE: pozycji {len(items)}, łącznie sztuk {total}")
            self._pdf_signatures(doc, ("Wydał / Przyjął", "Odebrał", "Sprawdził"))
            fname = f"{doc_type.split(' ')[0]}_{doc_id}.pdf"
            path = os.path.join(self._raporty_dir(), fname)
            doc.output(path)
            return path
        except Exception as e:
            self.log_error(f"PDF dokumentu {doc_id}: {e}")
            messagebox.showerror("Błąd PDF", f"Nie udało się wygenerować PDF:\n{e}")
            return ""

    def show_deficit_details(self, critical_only=False):
        win = tb.Toplevel(title="Braki — wymagane vs stan")
        win.geometry("820x560+240+120")
        tb.Label(win, text="Braki na STOK — wymagane vs stan", font=("Segoe UI", 11, "bold"),
                 bootstyle="danger").pack(pady=(10, 4))
        var_crit = tk.BooleanVar(value=bool(critical_only))
        top = tb.Frame(win)
        top.pack(fill=tk.X, padx=10)
        tb.Checkbutton(top, text="Tylko krytyczne (stan 0)", variable=var_crit,
                       command=lambda: _fill(), bootstyle="round-toggle").pack(side=tk.LEFT)
        cols = ("Kod", "Nazwa", "Stan STOK", "Wymagane", "Brak")
        tree = ttk.Treeview(win, columns=cols, show="headings", height=18)
        for c, w in zip(cols, (140, 320, 90, 100, 80)):
            tree.heading(c, text=c)
            tree.column(c, width=w, anchor="w" if c == "Nazwa" else "center")
        sb = tb.Scrollbar(win, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(10, 0), pady=4)
        sb.pack(side=tk.LEFT, fill=tk.Y, pady=4)

        def _fill():
            tree.delete(*tree.get_children())
            only_crit = bool(var_crit.get())
            rows = []
            for code, info in (self.products_db or {}).items():
                req = self.stok_wymagane_dict.get(code, self.stock_limits.get(code, {}).get("ILOŚĆ_STOK", 0))
                if req <= 0:
                    continue
                cur = self.get_safe_int(info.get("stocks", {}).get("ILOŚĆ_STOK", 0))
                if cur >= req:
                    continue
                if only_crit and cur != 0:
                    continue
                rows.append((cur - req, code, info.get("name", ""), cur, req, req - cur))
            rows.sort(key=lambda r: r[0])
            for _, code, name, cur, req, brak in rows:
                tree.insert("", tk.END, values=(code, name, cur, req, brak))
            if hasattr(self, "lbl_deficit_info"):
                self.lbl_deficit_info.config(text=f"Pozycji z brakiem: {len(rows)}")

        _fill()
        btns = tb.Frame(win)
        btns.pack(fill=tk.X, padx=10, pady=6)
        self.lbl_deficit_info = tb.Label(btns, text="", font=("Segoe UI", 9, "bold"))
        self.lbl_deficit_info.pack(side=tk.LEFT, padx=6)
        tb.Button(btns, text="Przejdź do uzupełnień STOK (przyjęcia)",
                  command=lambda: (win.destroy(), self.notebook.select(self.tab_przyjecia)),
                  bootstyle="success").pack(side=tk.RIGHT, padx=4)
        tb.Button(btns, text="Generuj zamówienie (lista zakupowa)", command=self.generate_shopping_list_dialog,
                  bootstyle="warning").pack(side=tk.RIGHT, padx=4)
        tb.Button(btns, text="Zamknij", command=win.destroy, bootstyle="secondary-outline").pack(side=tk.RIGHT, padx=4)

    def open_price_history_dialog(self):
        win = tb.Toplevel(title="Historia cen części (zapisy zmian)")
        win.geometry("640x520+280+140")
        tb.Label(win, text="Historia cen części", font=("Segoe UI", 11, "bold"),
                 bootstyle="primary").pack(pady=(10, 4))
        top = tb.Frame(win)
        top.pack(fill=tk.X, padx=10, pady=4)
        tb.Label(top, text="Część:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        combo = tb.Combobox(top, values=[], width=48)
        combo.pack(side=tk.LEFT, padx=6, fill=tk.X, expand=True)
        cols = ("Data", "Cena kupna (PLN)", "Źródło zmiany")
        tree = ttk.Treeview(win, columns=cols, show="headings", height=16)
        for c, w in zip(cols, (150, 140, 290)):
            tree.heading(c, text=c)
            tree.column(c, width=w, anchor="center" if c != "Źródło zmiany" else "w")
        sb = tb.Scrollbar(win, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(10, 0), pady=4)
        sb.pack(side=tk.LEFT, fill=tk.Y, pady=4)

        def _load_part():
            raw = norm_code(combo.get().split("|")[0])
            tree.delete(*tree.get_children())
            for d, p, s in sqlite_load_price_history(raw):
                try:
                    p_disp = f"{float(p):.2f}"
                except Exception:
                    p_disp = str(p)
                tree.insert("", tk.END, values=(d, p_disp, s))

        parts_sorted = sorted(
            (f"{c} | {i.get('name', '')}" for c, i in (self.products_db or {}).items()),
        )
        combo["values"] = parts_sorted
        tb.Button(top, text="Pokaż", command=_load_part, bootstyle="info-outline").pack(side=tk.LEFT, padx=4)
        tb.Label(win, text="Zmiany cen kupna są zapisywane automatycznie po każdej synchronizacji danych.",
                 bootstyle="secondary").pack(pady=6)
        tb.Button(win, text="Zamknij", command=win.destroy, bootstyle="secondary-outline").pack(pady=(0, 10))

    def _focus_tab_combo(self, tab, attr):
        try:
            self.notebook.select(tab)
            widget = getattr(self, attr, None)
            if widget is not None and hasattr(widget, "focus_set"):
                widget.focus_set()
        except Exception:
            pass

    def show_warehouse_selection_prz(self, raw_code, clean_code, info):
        if not self._require_write("przyjecia", "przyjęcia towaru"):
            return
        stocks = info.get("stocks", {})
        default_wh = default_receipt_warehouse(info)
        if getattr(self, "_prz_auto_code", None) == clean_code and hasattr(self, "prz_mag_var"):
            default_wh = self.prz_mag_var.get()
        stok_req = self.get_safe_int(self.stok_wymagane_dict.get(clean_code, 0))
        stok_cur = self.get_safe_int(stocks.get("ILOŚĆ_STOK", 0))
        s2_req = self.get_safe_int(self.stok_wymagane_s2i3_dict.get(clean_code, 0))
        s2_cur = self.get_safe_int(stocks.get("ILOŚĆ_S2I3", 0))
        win = tb.Toplevel(title="Przyjęcie do Magazynu")
        win.geometry("520x680+260+140")
        win.grab_set()
        tb.Label(win, text=f"Przyjęcie: {clean_code}", font=("Segoe UI", 12, "bold"),
                 bootstyle="success").pack(pady=(12, 2))
        tb.Label(win, text=info.get("name", ""), font=("Segoe UI", 9), wraplength=440).pack(pady=(0, 6))

        if stok_req > stok_cur:
            warn = tb.Labelframe(win, text=" Brak na STOK ", padding=8, bootstyle="danger")
            warn.pack(fill=tk.X, padx=12, pady=4)
            tb.Label(
                warn,
                text=("⚠ NALEŻY PRZYJĄĆ NA 'STOK'!\n"
                      f"Wymagane na STOK: {stok_req} szt. | Obecnie: {stok_cur} szt. | "
                      f"Brak: {stok_req - stok_cur} szt."),
                bootstyle="danger", font=("Segoe UI", 9, "bold"), justify=tk.LEFT,
            ).pack()
        else:
            okf = tb.Labelframe(win, text=" Stan STOK ", padding=8, bootstyle="success")
            okf.pack(fill=tk.X, padx=12, pady=4)
            tb.Label(
                okf,
                text=f"STOK w normie ({stok_cur}/{stok_req}) — można przyjąć na MAGAZYN.",
                bootstyle="success", font=("Segoe UI", 9),
            ).pack()

        if s2_req > 0:
            if s2_req > s2_cur:
                warn2 = tb.Labelframe(win, text=" Brak na S2I3 ", padding=8, bootstyle="warning")
                warn2.pack(fill=tk.X, padx=12, pady=4)
                tb.Label(
                    warn2,
                    text=("⚠ NALEŻY PRZYJĄĆ NA 'S2I3'!\n"
                          f"Wymagane na S2I3: {s2_req} szt. | Obecnie: {s2_cur} szt. | "
                          f"Brak: {s2_req - s2_cur} szt."),
                    bootstyle="warning", font=("Segoe UI", 9, "bold"), justify=tk.LEFT,
                ).pack()
            else:
                okf2 = tb.Labelframe(win, text=" Stan S2I3 ", padding=8, bootstyle="success")
                okf2.pack(fill=tk.X, padx=12, pady=4)
                tb.Label(
                    okf2,
                    text=f"S2I3 w normie ({s2_cur}/{s2_req}).",
                    bootstyle="success", font=("Segoe UI", 9),
                ).pack()

        qf = tb.Frame(win)
        qf.pack(fill=tk.X, padx=12, pady=4)
        tb.Label(qf, text="Ilość (+):", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        qty_var = tk.IntVar(value=1)
        tb.Spinbox(qf, from_=1, to=9999, textvariable=qty_var, width=7).pack(side=tk.LEFT, padx=6)

        loc_var = tk.StringVar(value=self._serialize_locations(info.get("locations", {})))
        lf = tb.Frame(win)
        lf.pack(fill=tk.X, padx=12, pady=4)
        tb.Label(lf, text="Lokalizacja (półka):", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        tb.Entry(lf, textvariable=loc_var, width=28).pack(side=tk.LEFT, padx=6, fill=tk.X, expand=True)

        box = tb.Labelframe(win, text=" Wybierz magazyn docelowy ", padding=8, bootstyle="info")
        box.pack(fill=tk.BOTH, expand=True, padx=12, pady=6)
        wh_var = tk.StringVar(value=default_wh)
        tb.Label(box, text=f"Sugerowany automatycznie: {WAREHOUSES[default_wh]['short']}").pack(anchor="w", pady=(0, 3))
        tb.Combobox(box, textvariable=wh_var, values=list(WAREHOUSES.keys()), state="readonly", width=20).pack(anchor="w", pady=(0, 5))
        print_var = tk.BooleanVar(value=bool(getattr(self, "prz_print_label_var", None) and self.prz_print_label_var.get()))
        tb.Checkbutton(box, text="Drukuj etykietę po przyjęciu", variable=print_var,
                       bootstyle="info-round-toggle").pack(anchor="w")
        label_qty_var = tk.IntVar(value=_var_int(getattr(self, "prz_label_qty_var", None), 1))
        lq = tb.Frame(box)
        lq.pack(anchor="w", pady=(2, 5))
        tb.Label(lq, text="Liczba etykiet:").pack(side=tk.LEFT)
        tb.Spinbox(lq, from_=1, to=999, textvariable=label_qty_var, width=6).pack(side=tk.LEFT, padx=5)
        for wh_key, wh_meta in WAREHOUSES.items():
            cur = self.get_safe_int(stocks.get(wh_key, 0))
            tb.Button(
                box,
                text=f"{wh_meta['short']} | Stan: {cur}",
                command=lambda wk=wh_key: self._commit_receipt_popup(
                    win, raw_code, clean_code, info, wk, _var_int(qty_var, 1), loc_var.get().strip(),
                    print_labels=print_var.get(), label_count=_var_int(label_qty_var, 1)),
                bootstyle="success-outline",
            ).pack(fill=tk.X, pady=3)

        tb.Button(
            box, text="Zatwierdź wybrany magazyn",
            command=lambda: self._commit_receipt_popup(
                win, raw_code, clean_code, info, wh_var.get(), _var_int(qty_var, 1), loc_var.get().strip(),
                print_labels=print_var.get(), label_count=_var_int(label_qty_var, 1)),
            bootstyle="success",
        ).pack(fill=tk.X, pady=(5, 2))

        btns = tb.Frame(win)
        btns.pack(pady=(2, 10))
        tb.Button(btns, text="Drukuj etykietę (Brother)", command=lambda: self.open_brother_label_dialog(clean_code),
                  bootstyle="secondary-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(btns, text="Anuluj", command=win.destroy, bootstyle="danger-outline").pack(side=tk.LEFT, padx=4)

    def _commit_receipt_popup(self, win, raw_code, clean_code, info, wh, qty, new_loc="", print_labels=False, label_count=1):
        win.destroy()
        if self._execute_receipt(raw_code, clean_code, info, wh, qty, new_loc=new_loc,
                                 print_labels=print_labels, label_count=label_count):
            threading.Thread(target=self._safe_refresh_data, daemon=True).start()

    def _execute_receipt(self, raw_code, clean_code, info, wh, qty, new_loc="", print_labels=False, label_count=1):
        if not self._require_write("przyjecia", "przyjęcia towaru"):
            return False
        if not info or wh not in WAREHOUSES:
            return False
        qty = max(1, int(qty or 1))
        row_idx = info.get("row_index", -1)
        col_idx = WAREHOUSES[wh]["sheet_col"]
        doc_id = self.generate_next_id("PRZ")
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
        row = [doc_id, now_str, raw_code, info.get("name", ""), wh, qty]
        expected = self.get_safe_int(info.get("stocks", {}).get(wh, 0))
        op = {"type": "PRZYJECIE", "row_idx": row_idx, "col_idx": col_idx, "mag_name": wh,
              "qty": qty, "code": clean_code, "issue_data": row, "stanowisko": self.get_operator_signature(),
              "expected": expected, "doc_id": doc_id, "history_recorded": True}
        stocks_before = dict(info.get("stocks", {}))
        self._run_cloud_op(op, self._apply_cloud_receipt)
        info.setdefault("stocks", {})[wh] = expected + qty
        if str(new_loc or "").strip() and str(new_loc).strip() != self._serialize_locations(info.get("locations", {})):
            info["locations"] = self._parse_locations(new_loc)
            if row_idx > 0 and self.is_online and self.ws_arkusz1:
                def _cloud_loc():
                    try:
                        self.gw.update_cell(self.ws_arkusz1, row_idx, 9, str(new_loc).strip())
                    except Exception as e:
                        self.log_error(f"Zapis lokalizacji (przyjęcie): {e}")
                threading.Thread(target=_cloud_loc, daemon=True).start()
        self.push_undo({"type": "PRZYJECIE", "op": op, "code": clean_code, "local": stocks_before})
        self.record_historia_operacji("PRZYJĘCIE", doc_id, clean_code, info.get("name", ""), wh,
                                      str(qty), str(expected + qty))
        save_local_db(self.db)
        self.update_status(tr("scan.receipt_ok", code=clean_code, qty=qty, wh=wh))
        if print_labels:
            self._print_receipt_labels(clean_code, info, wh, label_count)
        return True

    # =========================================================================
    # ZAKŁADKA PROFORMY — STARZENIE, STATUSY
    # =========================================================================

    def build_tab_proformy(self):
        top = tb.Frame(self.tab_proformy)
        top.pack(fill=tk.X, pady=(0, 8))
        tb.Button(top, text=tr("proforma.refresh"), command=self.refresh_proformy_tab,
                  bootstyle="info-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(top, text=tr("docsearch.title"), command=self.search_document_number,
                  bootstyle="info-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(top, text=tr("editissue.title"), command=self.edit_selected_issue,
                  bootstyle="warning-outline").pack(side=tk.LEFT, padx=4)
        self.lbl_proforma_aging = tb.Label(top, text="", font=("Segoe UI", 9, "bold"))
        self.lbl_proforma_aging.pack(side=tk.LEFT, padx=16)

        cols = ("ID", "Data", "Dni", "Kod", "Nazwa", "PV/REP", "FV/REP", "Status")
        self.tree_proformy = ttk.Treeview(self.tab_proformy, columns=cols, show="headings", height=18)
        widths = (90, 130, 60, 130, 260, 120, 120, 150)
        for c, w in zip(cols, widths):
            self.tree_proformy.heading(c, text=c)
            self.tree_proformy.column(c, width=w, anchor="w")
        vsb = ttk.Scrollbar(self.tab_proformy, orient="vertical", command=self.tree_proformy.yview)
        self.tree_proformy.configure(yscrollcommand=vsb.set)
        self.tree_proformy.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(4, 0), pady=4)
        vsb.pack(side=tk.LEFT, fill=tk.Y, pady=4)
        self.tree_proformy.tag_configure("stary", background="#ffcccc")
        self.tree_proformy.tag_configure("blisko", background="#fff3cd")
        self.tree_proformy.bind("<Double-1>", lambda e: self.edit_selected_issue())
        self.refresh_proformy_tab()

    def refresh_proformy_tab(self):
        if not hasattr(self, "tree_proformy"):
            return
        tree = self.tree_proformy
        tree.delete(*tree.get_children())
        threshold = int(self.db.get("settings", {}).get("proforma_alert_days", 14))
        today = datetime.now()
        n_old = 0
        rows = []

        def _parse_date(s):
            for fmt in ("%Y-%m-%d %H:%M", "%Y-%m-%d"):
                try:
                    return datetime.strptime(str(s)[:16].strip(), fmt)
                except Exception:
                    continue
            return None

        seen = {}
        for pid, p in self.db.get("proformas", {}).items():
            rows.append({"id": p.get("id", pid), "date": p.get("date", ""),
                         "code": p.get("code", ""), "name": p.get("name", ""),
                         "pv": p.get("pv", ""), "fv": p.get("fv", ""),
                         "status": p.get("status", "")})
            seen[p.get("id", pid)] = True

        if self.is_online and self.ws_wydania:
            try:
                for r in self.gw.get_all_values(self.ws_wydania)[1:]:
                    doc_id = str(r[0]).strip() if r else ""
                    if not doc_id or doc_id in seen:
                        continue
                    fv = str(r[5]).strip().upper() if len(r) > 5 else ""
                    if fv != "PROFORMA":
                        continue
                    rows.append({"id": doc_id, "date": str(r[1]) if len(r) > 1 else "",
                                 "code": str(r[2]) if len(r) > 2 else "",
                                 "name": str(r[3]) if len(r) > 3 else "",
                                 "pv": str(r[4]) if len(r) > 4 else "", "fv": fv,
                                 "status": tr("proforma.pending")})
            except Exception as e:
                self.log_error(f"Proformy (WYDANIA): {e}")

        for p in sorted(rows, key=lambda x: str(x.get("date", "")), reverse=True):
            d = _parse_date(p.get("date"))
            days = (today - d).days if d else -1
            tag = ""
            if p.get("status") == "OCZEKUJE_NA_FV" or not p.get("fv"):
                if days > threshold:
                    tag = "stary"
                    n_old += 1
                elif days >= max(0, threshold - 3):
                    tag = "blisko"
            tree.insert("", tk.END, tags=(tag,) if tag else (),
                        values=(p.get("id", ""), p.get("date", ""), days if days >= 0 else "—",
                                p.get("code", ""), p.get("name", ""), p.get("pv", ""),
                                p.get("fv", ""), p.get("status", "")))
        if n_old:
            self.lbl_proforma_aging.config(text=tr("proforma.aging_alert", n=n_old, days=threshold),
                                           bootstyle="danger")
        else:
            self.lbl_proforma_aging.config(text=tr("proforma.aging_ok", days=threshold), bootstyle="success")

    # =========================================================================
    # ZAKŁADKA RAPORTY — MARTWE STANY, RUCH PRACOWNIKÓW, LISTA ZAKUPOWA
    # =========================================================================

    def build_tab_reports(self):
        top = tb.Frame(self.tab_reports)
        top.pack(fill=tk.X, pady=(0, 8))
        tb.Button(top, text=tr("report.dead"), command=self.report_dead_stock,
                  bootstyle="danger-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(top, text=tr("report.movement"), command=self.report_movement_by_employee,
                  bootstyle="info-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(top, text=tr("report.shopping"), command=self.report_shopping_grouped,
                  bootstyle="success-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(top, text=tr("report.abc"), command=self.report_abc_analysis,
                  bootstyle="primary-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(top, text=tr("report.pdf_pro"), command=self.export_report_pdf_pro,
                  bootstyle="danger-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(top, text=tr("report.export"), command=self._export_report_tree,
                  bootstyle="secondary-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(top, text="Raport wydań (PDF)", command=lambda: self.open_movement_pdf_dialog("WYDANIE"),
                  bootstyle="danger-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(top, text="Raport przyjęć (PDF)", command=lambda: self.open_movement_pdf_dialog("PRZYJĘCIE"),
                  bootstyle="success-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(top, text="Raport części (PDF)", command=self.open_part_movement_pdf_dialog,
                  bootstyle="primary-outline").pack(side=tk.LEFT, padx=4)
        self.lbl_report_info = tb.Label(top, text="", bootstyle="info")
        self.lbl_report_info.pack(side=tk.LEFT, padx=12)

        self.report_tree = ttk.Treeview(self.tab_reports, columns=("c1", "c2", "c3", "c4", "c5", "c6", "c7"),
                                        show="headings", height=20)
        for c, w in zip(("c1", "c2", "c3", "c4", "c5", "c6", "c7"), (130, 260, 110, 110, 120, 170, 90)):
            self.report_tree.heading(c, text="")
            self.report_tree.column(c, width=w, anchor="w")
        self.report_tree.pack(fill=tk.BOTH, expand=True, padx=6, pady=6)

    def _set_report_headers(self, headers, title):
        self.report_tree.delete(*self.report_tree.get_children())
        for i, h in enumerate(headers, start=1):
            self.report_tree.heading(f"c{i}", text=str(h))
        self.lbl_report_info.config(text=title)

    def report_dead_stock(self):
        months = int(self.db.get("settings", {}).get("dead_stock_months", 6))
        cutoff = datetime.now() - timedelta(days=30 * months)
        rows_out = []
        total_frozen = 0.0
        for clean, info in self.products_db.items():
            last_out = info.get("last_issue") or self._last_movement_date(clean, "WYDANIE")
            last_in = info.get("last_receipt") or self._last_movement_date(clean, "PRZYJĘCIE")
            candidates = [d for d in (last_out, last_in) if d]
            last_any = max(candidates) if candidates else None
            total_stock = sum(self.get_safe_int(q) for q in info.get("stocks", {}).values())
            if total_stock <= 0:
                continue
            if last_any and last_any >= cutoff:
                continue
            cost = self.get_safe_float(info.get("cost", 0.0))
            if cost <= 0:
                cost = self.get_safe_float(self.db.get("part_costs", {}).get(clean, 0.0))
            frozen = cost * total_stock
            total_frozen += frozen
            rows_out.append((clean, info.get("name", ""), total_stock,
                             last_any.strftime("%Y-%m-%d") if last_any else "—",
                             f"{frozen:.2f}", self._format_locations_display(info.get("locations", {}))))
        self._set_report_headers(
            (tr("dead.col_code"), tr("dead.col_name"), tr("dead.col_qty"),
             tr("dead.col_last"), tr("dead.col_value"), tr("dead.col_loc")),
            tr("dead.title", months=months))
        for r in sorted(rows_out, key=lambda x: self._safe_float(x[4]), reverse=True):
            self.report_tree.insert("", tk.END, values=r)
        self.lbl_report_info.config(text=f"{tr('dead.title', months=months)} — "
                                         f"{len(rows_out)} {tr('report.items')}, "
                                         f"{tr('report.frozen')}: {total_frozen:.2f} PLN")

    def _last_movement_date(self, clean_code, typ):
        try:
            for r in reversed(self._get_historia_rows()):
                if len(r) > 3 and norm_code(r[3]) == clean_code and typ in str(r[1]):
                    d = datetime.strptime(str(r[0])[:10], "%Y-%m-%d")
                    return d
        except Exception:
            pass
        return None

    def report_movement_by_employee(self):
        agg = {}
        for r in self._get_historia_rows(force=True):
            if len(r) < 9:
                continue
            date = str(r[0])[:10]
            typ = str(r[1])
            emp = str(r[8]).strip() or "-"
            qty = self.get_safe_int(r[6])
            key = (emp, date)
            rec = agg.setdefault(key, {"WYDANIE": 0, "PRZYJĘCIE": 0, "PRZESUNIĘCIE": 0, "POZOSTAŁE": 0})
            if typ in rec:
                rec[typ] += qty
            else:
                rec["POZOSTAŁE"] += qty
        self._set_report_headers(
            (tr("mov.col_emp"), tr("mov.col_date"), tr("mov.col_issues"),
             tr("mov.col_receipts"), tr("mov.col_transfers"), tr("mov.col_other")),
            tr("mov.title"))
        for (emp, date) in sorted(agg.keys(), key=lambda k: (k[0], k[1]), reverse=True):
            rec = agg[(emp, date)]
            self.report_tree.insert("", tk.END, values=(
                emp, date, rec["WYDANIE"], rec["PRZYJĘCIE"], rec["PRZESUNIĘCIE"], rec["POZOSTAŁE"]))

    def report_shopping_grouped(self):
        rows_out = []
        for clean, req in self.stok_wymagane_dict.items():
            if self.get_safe_int(req) <= 0:
                continue
            info = self.products_db.get(clean)
            if not info:
                continue
            stocks = {w: self.get_safe_int(q) for w, q in info.get("stocks", {}).items()}
            total = sum(stocks.values())
            shortage = self.get_safe_int(req) - total
            if shortage <= 0:
                continue
            other_surplus = {}
            for w, q in stocks.items():
                other_surplus[w] = q
            rows_out.append((clean, info.get("name", ""), self.get_safe_int(req), total,
                             shortage, self._format_locations_display(info.get("locations", {}))))
        self._set_report_headers(
            (tr("shop.col_code"), tr("shop.col_name"), tr("shop.col_req"),
             tr("shop.col_total"), tr("shop.col_to_buy"), tr("shop.col_loc")),
            tr("shop.title"))
        for r in sorted(rows_out, key=lambda x: x[4], reverse=True):
            self.report_tree.insert("", tk.END, values=r)
        self.lbl_report_info.config(
            text=f"{tr('shop.title')} — {len(rows_out)} {tr('report.items')}. {tr('shop.note')}")

    def _export_report_tree(self):
        headers = [self.report_tree.heading(c)["text"] for c in self.report_tree["columns"]]
        rows = [list(self.report_tree.item(iid, "values")) for iid in self.report_tree.get_children()]
        if not rows:
            return messagebox.showinfo(tr("report.export"), tr("report.nothing"), parent=self)
        path = ExportManager.export(rows, headers, fmt="xlsx", suggested_name="raport")
        if path:
            self.show_toast(tr("report.export"), f"{path}")

    def _safe_float(self, v):
        try:
            return float(str(v).replace(",", "."))
        except Exception:
            return 0.0

    # =========================================================================
    # ZAKŁADKA KONTROLA & DANE
    # =========================================================================

    def build_tab_control(self):
        top = tb.Frame(self.tab_control)
        top.pack(fill=tk.X, pady=(0, 10))
        tb.Button(top, text=tr("ctrl.consistency"), command=self.check_data_consistency,
                  bootstyle="warning-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(top, text=tr("ctrl.diagnostics"), command=self.run_diagnostics,
                  bootstyle="info-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(top, text=tr("ctrl.journal"), command=self.open_journal_window,
                  bootstyle="secondary-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(top, text=tr("ctrl.errors"), command=self.open_error_log,
                  bootstyle="danger-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(top, text=tr("ctrl.queue_conflicts"), command=self.open_conflicts_window,
                  bootstyle="warning-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(top, text=tr("ctrl.export_db"), command=self.export_database_full,
                  bootstyle="success-outline").pack(side=tk.LEFT, padx=4)

        setfrm = tb.LabelFrame(self.tab_control, text=tr("ctrl.settings"), padding=10)
        setfrm.pack(fill=tk.X, padx=6, pady=6)
        self._ctrl_settings_vars = {}
        settings = self.db.get("settings", {})
        for row, (key, label_key, lo, hi, is_int) in enumerate([
            ("proforma_alert_days", "ctrl.set_proforma", 1, 365, True),
            ("dead_stock_months", "ctrl.set_dead", 1, 60, True),
            ("cycle_count_weeks", "ctrl.set_cycle", 1, 104, True),
            ("backup_keep", "ctrl.set_backup_keep", 1, 100, True),
            ("backup_freq_minutes", "ctrl.set_backup_min", 5, 1440, True),
        ]):
            tb.Label(setfrm, text=tr(label_key)).grid(row=row, column=0, sticky="w", pady=3, padx=(0, 8))
            var = tk.StringVar(value=str(settings.get(key, "")))
            self._ctrl_settings_vars[key] = var
            tb.Spinbox(setfrm, from_=lo, to=hi, textvariable=var, width=8).grid(row=row, column=1, sticky="w")

        tb.Label(setfrm, text=tr("menu.lang")).grid(row=0, column=2, sticky="e", padx=(24, 8))
        self.ctrl_lang_var = tk.StringVar(value=get_language())
        tb.Combobox(setfrm, textvariable=self.ctrl_lang_var, values=["pl", "en", "es"],
                    state="readonly", width=6).grid(row=0, column=3, sticky="w")

        tb.Label(setfrm, text=tr("backup.freq")).grid(row=1, column=2, sticky="e", padx=(24, 8))
        self.ctrl_backup_freq = tk.StringVar(value=str(settings.get("backup_freq", "wyłączona")))
        tb.Combobox(setfrm, textvariable=self.ctrl_backup_freq, width=16,
                    values=["wyłączona", "przy starcie", "co X minut", "co godzinę", "dziennie"],
                    state="readonly").grid(row=1, column=3, sticky="w")

        tb.Button(setfrm, text=tr("ctrl.save_settings"), command=self._save_control_settings,
                  bootstyle="success").grid(row=5, column=0, columnspan=2, sticky="w", pady=(10, 0))

    def _save_control_settings(self):
        settings = self.db.setdefault("settings", {})
        for key, var in self._ctrl_settings_vars.items():
            try:
                settings[key] = int(var.get())
            except Exception:
                pass
        settings["backup_freq"] = self.ctrl_backup_freq.get()
        lang = self.ctrl_lang_var.get()
        if lang != get_language():
            self.switch_language(lang)
        save_local_db(self.db)
        self.setup_backup_scheduler()
        self.sync_settings_to_cloud()
        self.show_toast(tr("ctrl.settings"), tr("ctrl.saved"))

    # =========================================================================
    # NOWE FUNKCJE: centrum synchronizacji, blokada remanentu, audyt,
    # moje operacje, tryb serwisanta
    # =========================================================================
    def _set_remanent_lock(self, on: bool):
        """Flaga „REMANENT_W_TOKU” w USTAWIENIA (chmura) + lokalnie: ostrzeżenie dla
        pozostałych stanowisk, że trwa remanent pełny."""
        self.db.setdefault("settings", {})["remanent_w_toku"] = bool(on)
        save_local_db(self.db)
        flag = "TAK" if on else "NIE"
        def _cloud():
            try:
                if not (self.is_online and self.ws_ustawienia):
                    return
                with self.gsheets_lock:
                    rows = self.gw.get_all_values(self.ws_ustawienia)
                    for i, r in enumerate(rows):
                        if r and str(r[0]).strip() == "REMANENT_W_TOKU":
                            self.gw.update_cell(self.ws_ustawienia, i + 1, 2, flag)
                            return
                    self.gw.append_row(self.ws_ustawienia, ["REMANENT_W_TOKU", flag, "Blokada wydań podczas pełnego remanentu"])
            except Exception as e:
                self.log_error(f"Flaga REMANENT_W_TOKU: {e}")
        threading.Thread(target=_cloud, daemon=True).start()

    def open_sync_center(self):
        """Okno „Co się nie zsynchronizowało”: oczekujące i błędne operacje
        z przyciskami Ponów / Usuń / Wyeksportuj + tryb suchego przebiegu."""
        win = tb.Toplevel(self)
        win.title("Centrum synchronizacji — kolejka offline (suchy przebieg i naprawa)")
        win.geometry("900x540")

        cols = ("Typ", "Dokument", "Magazyn", "Ilość", "Status/Błąd")
        tree = tb.Treeview(win, columns=cols, show="headings")
        for c, w in zip(cols, [120, 220, 140, 70, 300]):
            tree.heading(c, text=c); tree.column(c, width=w)
        tree.pack(fill=tk.BOTH, expand=True, padx=10, pady=8)

        def _reload(dry=False):
            for i in tree.get_children():
                tree.delete(i)
            if dry:
                report = self.sync_offline_data(dry_run=True) or []
                for op, status, detail in report:
                    doc = (op.get("issue_data") or ["-"])[0] if op.get("issue_data") else op.get("session_id", "-")
                    tree.insert("", tk.END, values=(op.get("type", "?"), doc,
                                op.get("mag_name", op.get("warehouses", "")), op.get("qty", ""), f"[SUCHY PRZEBIEG] {detail}"))
                self.show_toast("Suchy przebieg", f"Sprawdzono {len(report)} operacji — nic nie zostało wysłane.", "info")
                return
            for op in self.db.get("offline_queue", []):
                doc = (op.get("issue_data") or ["-"])[0] if op.get("issue_data") else op.get("session_id", "-")
                err = op.get("error", "") or "oczekuje"
                tree.insert("", tk.END, values=(op.get("type", "?"), doc,
                            op.get("mag_name", op.get("warehouses", "")), op.get("qty", ""), err))
            for c in self.db.get("conflicts", []):
                tree.insert("", tk.END, values=(c.get("type", "?"), c.get("doc", "-"), "", "",
                            f"KONFLIKT: oczekiwano {c.get('expected')} vs chmura {c.get('actual')}"))

        _reload()

        def _retry():
            threading.Thread(target=self.sync_offline_data, daemon=True).start()
            self.show_toast("Synchronizacja", "Ponawiam synchronizację kolejki.", "info")

        def _delete():
            sel = tree.selection()
            if not sel:
                return
            vals = tree.item(sel[0], "values")
            doc = str(vals[1])
            q = messagebox.askyesno("Usuń operację", f"Usunąć operację {vals[0]} ({doc}) z kolejki?\nNie zostanie wysłana do chmury.", parent=win)
            if not q:
                return
            self.db["offline_queue"] = [o for o in self.db.get("offline_queue", [])
                                        if ((o.get("issue_data") or ["-"])[0] if o.get("issue_data") else o.get("session_id", "-")) != doc]
            save_local_db(self.db)
            _reload()

        def _export():
            rows = [[tree.item(i, "values")[k] for k in range(5)] for i in tree.get_children()]
            path = ExportManager.export(rows, list(cols), fmt="xlsx", suggested_name="kolejka_offline")
            if path:
                self.show_toast("Eksport", str(path))

        bar = tb.Frame(win, padding=8); bar.pack(fill=tk.X)
        tb.Button(bar, text="Suchy przebieg (nic nie wysyła)", command=lambda: _reload(dry=True), bootstyle="info-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(bar, text="Ponów synchronizację", command=_retry, bootstyle="success").pack(side=tk.LEFT, padx=4)
        tb.Button(bar, text="Usuń wybraną", command=_delete, bootstyle="danger-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(bar, text="Wyeksportuj listę", command=_export, bootstyle="secondary-outline").pack(side=tk.LEFT, padx=4)

    def export_full_audit(self):
        """„Księga operacji”: pełny audyt (kto, co, kiedy, przed/po) w jednym pliku,
        z filtrami dat, pracownika i typu operacji."""
        win = tb.Toplevel(self)
        win.title("Eksport pełnego audytu (księga operacji)")
        win.geometry("420x260")
        frm = tb.Frame(win, padding=14); frm.pack(fill=tk.BOTH, expand=True)
        tb.Label(frm, text="Od (RRRR-MM-DD):").grid(row=0, column=0, sticky="w", pady=4)
        e_from = tb.Entry(frm, width=14); e_from.grid(row=0, column=1, padx=6)
        e_from.insert(0, (datetime.now() - timedelta(days=30)).strftime("%Y-%m-%d"))
        tb.Label(frm, text="Do (RRRR-MM-DD):").grid(row=1, column=0, sticky="w", pady=4)
        e_to = tb.Entry(frm, width=14); e_to.grid(row=1, column=1, padx=6)
        e_to.insert(0, datetime.now().strftime("%Y-%m-%d"))
        tb.Label(frm, text="Pracownik (fragment):").grid(row=2, column=0, sticky="w", pady=4)
        e_emp = tb.Entry(frm, width=24); e_emp.grid(row=2, column=1, padx=6)
        tb.Label(frm, text="Typ operacji (fragment):").grid(row=3, column=0, sticky="w", pady=4)
        e_typ = tb.Entry(frm, width=24); e_typ.grid(row=3, column=1, padx=6)

        def _do_export():
            rows_out = []
            head = ["Data", "Źródło", "Kto", "Akcja/Typ", "Kod/Cel", "Szczegóły (przed/po)"]
            d_from = e_from.get().strip(); d_to = e_to.get().strip()
            emp = e_emp.get().strip().lower(); typ = e_typ.get().strip().upper()
            for j in self.db.get("change_journal", []):
                line = [j.get("time", ""), "Dziennik zmian", j.get("employee", ""), j.get("action", ""),
                        j.get("code", ""), f"{json.dumps(j.get('before', ''), ensure_ascii=False, default=str)[:200]} -> "
                        f"{json.dumps(j.get('after', ''), ensure_ascii=False, default=str)[:200]}"]
                rows_out.append(line)
            for e in self.db.get("error_log", []):
                rows_out.append([str(e)[:24], "Log błędów", "", "ERROR", "", str(e)])
            for op in self.db.get("offline_queue", []):
                doc = (op.get("issue_data") or ["-"])[0] if op.get("issue_data") else op.get("session_id", "-")
                rows_out.append([op.get("time", ""), "Kolejka offline", op.get("stanowisko", ""), op.get("type", ""), doc, op.get("error", "")])
            for n in self._collect_history():
                rows_out.append([n[0], "Historia operacji", n[8], n[1], n[3], f"{n[5]} | {n[6]} | stan po: {n[7]}"])
            filt = []
            for r in rows_out:
                if d_from and str(r[0])[:10] and str(r[0])[:10] < d_from:
                    continue
                if d_to and str(r[0])[:10] and str(r[0])[:10] > d_to:
                    continue
                if emp and emp not in str(r[2]).lower():
                    continue
                if typ and typ not in str(r[3]).upper():
                    continue
                filt.append(r)
            filt.sort(key=lambda r: str(r[0]))
            path = ExportManager.export(filt, head, fmt="xlsx", suggested_name="ksiega_operacji")
            if path:
                self.log_operation("EKSPORT_AUDYTU", f"{len(filt)} wpisów -> {path}")
                self.show_toast("Eksport audytu", f"Zapisano {len(filt)} wpisów: {path}", "success")
                win.destroy()

        tb.Button(frm, text="Eksportuj (XLSX)", command=_do_export, bootstyle="success").grid(row=4, column=0, columnspan=2, pady=12)

    def open_my_operations(self):
        """Globalny widok „Moje ostatnie operacje” z przyciskiem cofania."""
        win = tb.Toplevel(self)
        win.title(f"Moje ostatnie operacje — {self.current_user or self.get_operator_signature()}")
        win.geometry("980x480")
        cols = ("Data", "Typ", "Dokument", "Kod", "Nazwa", "Magazyn", "Ilość")
        tree = tb.Treeview(win, columns=cols, show="headings")
        for c, w in zip(cols, [140, 110, 190, 130, 220, 100, 60]):
            tree.heading(c, text=c); tree.column(c, width=w)
        tree.pack(fill=tk.BOTH, expand=True, padx=10, pady=8)

        me = (self.current_user or self.get_operator_signature() or "").lower()
        rows = self._collect_history(emp=me)[-100:][::-1]
        for n in rows:
            tree.insert("", tk.END, values=(n[0], n[1], n[2], n[3], n[4], n[5], n[6]))

        def _undo():
            sel = tree.selection()
            if not sel:
                return
            vals = tree.item(sel[0], "values")
            typ, doc, code, name = str(vals[1]), str(vals[2]), str(vals[3]), str(vals[4])
            if "WYDANIE" in typ.upper():
                if not messagebox.askyesno("Cofnij", f"Cofnąć wydanie {doc} ({code})? Storno zostanie zapisane w COFNIĘCIA.", parent=win):
                    return
                self._undo_issue_document(doc, code, name, parent=win,
                                          on_done=lambda: self.start_refresh_data())
            elif "PRZYJĘCIE" in typ.upper():
                if not messagebox.askyesno("Cofnij", f"Cofnąć przyjęcie {doc} ({code})? Stan zostanie pomniejszony o wydrukowaną ilość.", parent=win):
                    return
                qty = self.get_safe_int(vals[6]) or 1
                wh = str(vals[5]) if str(vals[5]) in WAREHOUSES else "ILOŚĆ_STOK"
                col_idx = WAREHOUSES[wh]["sheet_col"]
                def _worker():
                    try:
                        with self.gsheets_lock:
                            row_idx = self._find_row_by_code(code)
                            if row_idx > 0:
                                cur = self.get_safe_int(self.gw.cell(self.ws_arkusz1, row_idx, col_idx).value)
                                if cur < qty:
                                    raise RuntimeError(f"Za mały stan na {wh}: {cur} szt., cofnięcie {qty} szt.")
                                self.gw.update_cell(self.ws_arkusz1, row_idx, col_idx, cur - qty)
                        self.record_historia_operacji("COFNIĘCIE", doc, code, name, wh, f"-{qty} (storno przyjęcia)", "-")
                        self._ui_after(0, self.start_refresh_data)
                    except Exception as e:
                        self.log_error(f"Cofanie przyjęcia {doc}: {e}")
                threading.Thread(target=_worker, daemon=True).start()
            else:
                messagebox.showinfo("Cofnij", f"Cofanie typu {typ} dostępne tylko dla wydań i przyjęć.", parent=win)

        bar = tb.Frame(win, padding=8); bar.pack(fill=tk.X)
        tb.Button(bar, text="Cofnij wybraną operację", command=_undo, bootstyle="warning").pack(side=tk.LEFT, padx=4)
        tb.Label(bar, text=f"Operacje pracownika: {self.current_user or '-'} (ostatnie 100)", bootstyle="secondary").pack(side=tk.LEFT, padx=10)

    def open_service_mode(self):
        """Tryb serwisanta: minimum przycisków, duże czcionki, pole skanera."""
        win = tb.Toplevel(self)
        win.title("TRYB SERWISANTA — skanuj kod i wydaj część")
        win.geometry("720x560")
        win.grab_set()
        big = ("Segoe UI", 16, "bold")
        tb.Label(win, text="SKANUJ / WPISZ KOD CZĘŚCI:", font=big).pack(pady=(24, 6))
        scan_var = tk.StringVar()
        ent = tb.Entry(win, textvariable=scan_var, font=big, width=28, justify="center")
        ent.pack(pady=8)
        ent.focus_set()
        lbl_info = tb.Label(win, text="", font=("Segoe UI", 12), bootstyle="info", wraplength=640, justify="left")
        lbl_info.pack(pady=8)
        lbl_last = tb.Label(win, text="", font=("Segoe UI", 11), bootstyle="secondary", wraplength=640, justify="left")
        lbl_last.pack(pady=4)

        def _issue(event=None):
            raw = scan_var.get().strip()
            if not raw:
                return
            raw_code, clean_code, part_info = self.resolve_barcode(raw)
            if not part_info:
                lbl_info.config(text=f"NIEZNANY KOD: {raw}", bootstyle="danger")
                scan_var.set("")
                return
            stocks = part_info.get("stocks", {})
            wh = max(stocks, key=lambda k: self.get_safe_int(stocks.get(k, 0))) if stocks else "ILOŚĆ_STOK"
            avail = self.get_safe_int(stocks.get(wh, 0))
            if avail < 1:
                lbl_info.config(text=f"{part_info.get('name', '')} ({clean_code})\nBRAK ZAPASU w {wh}. Dostępne: {stocks}", bootstyle="warning")
                scan_var.set("")
                return
            ok = self._execute_issue(raw_code, clean_code, part_info, part_info.get("name", ""), wh, 1, "SERWIS", "", False)
            lbl_info.config(text=f"WYDANO 1 szt. z {wh}:\n{part_info.get('name', '')} ({clean_code})\nStan po: {part_info.get('stocks', {}).get(wh)}",
                            bootstyle="success" if ok else "danger")
            last = lbl_last.cget("text").split("\n")[-5:]
            lbl_last.config(text="Ostatnie:\n" + "\n".join(last + [f"{datetime.now().strftime('%H:%M:%S')} — {clean_code} x1 z {wh}"]))
            scan_var.set("")
            ent.focus_set()

        ent.bind("<Return>", _issue)
        tb.Button(win, text="WYDAJ 1 SZT.", command=_issue, bootstyle="success", width=20).pack(pady=6)
        tb.Label(win, "Ilość zawsze 1 szt. — większe wydania zrób w zakładce Wydania.",
                 bootstyle="secondary").pack(pady=(2, 16))

    def check_data_consistency(self):
        issues = []

        codes_count = {}
        rows = self.arkusz1_data[1:] if self.arkusz1_data and self.arkusz1_data[0] and \
            str(self.arkusz1_data[0][0]).strip().upper() in ("KOD", "KOD CZĘŚCI", "KOD KRESKOWY") else self.arkusz1_data
        for i, r in enumerate(rows, start=2):
            code = norm_code(r[0]) if r else ""
            clean = norm_code(code)
            name = str(r[1]).strip() if len(r) > 1 else ""
            if not clean and not name:
                continue
            if clean:
                codes_count.setdefault(clean, []).append(i)
            if not name:
                issues.append(("EMPTY_NAME", i, code, tr("cons.empty_name", row=i)))
            if clean and len(name) < 2:
                issues.append(("SHORT_NAME", i, code, tr("cons.short_name", row=i, name=name)))
            for wh in WAREHOUSES.values():
                c_idx = wh["col_idx"]
                raw = str(r[c_idx]).strip() if len(r) > c_idx else "0"
                if raw and not raw.replace("-", "").replace(",", "").isdigit():
                    issues.append(("BAD_TYPE", i, code,
                                   tr("cons.bad_type", row=i, col=wh["col_idx"] + 1, val=raw)))
                elif raw.startswith("-") and self.get_safe_int(raw) < 0:
                    issues.append(("NEGATIVE", i, code,
                                   tr("cons.negative", row=i, val=raw)))
        for clean, sheet_rows in codes_count.items():
            if len(sheet_rows) > 1:
                issues.append(("DUPLICATE", 0, clean,
                               tr("cons.duplicate", code=clean, rows=", ".join(map(str, sheet_rows)))))

        win = tb.Toplevel(title=tr("cons.title"))
        win.geometry("900x520+220+140")
        tb.Label(win, text=tr("cons.summary", n=len(issues)), font=("Segoe UI", 11, "bold"),
                 bootstyle=("success" if not issues else "danger")).pack(padx=12, pady=(12, 6))
        cols = ("typ", "wiersz", "kod", "opis")
        tree = ttk.Treeview(win, columns=cols, show="headings")
        for c, w in zip(cols, (110, 80, 140, 480)):
            tree.heading(c, text=c)
            tree.column(c, width=w, anchor="w")
        tree.pack(fill=tk.BOTH, expand=True, padx=10, pady=6)
        for typ, row_no, code, desc in issues:
            tree.insert("", tk.END, values=(typ, row_no, code, desc))

        def _export_issues():
            path = ExportManager.export([list(tree.item(i, "values")) for i in tree.get_children()],
                                        ["Typ", "Wiersz", "Kod", "Opis"], fmt="xlsx",
                                        suggested_name="kontrola_spójności")
            if path:
                self.show_toast(tr("ctrl.consistency"), str(path))

        tb.Button(win, text=tr("report.export"), command=_export_issues,
                  bootstyle="secondary-outline").pack(pady=10)
        self.log_operation("KONTROLA_SPÓJNOŚCI", f"{len(issues)} problemow")

    def run_diagnostics(self):
        lines = []

        def _ok(cond, label_ok, label_bad):
            lines.append(("✔ " + label_ok) if cond else ("✘ " + label_bad))
            return cond

        _ok(os.path.exists(TOKEN_FILE), tr("diag.token_ok"), tr("diag.token_missing"))
        _ok(os.path.exists("credentials.json"), tr("diag.creds_ok"), tr("diag.creds_missing"))
        _ok(bool(self.spreadsheet), tr("diag.sheet_ok"), tr("diag.sheet_missing"))
        if self.spreadsheet:
            try:
                titles = {w.title for w in self.spreadsheet.worksheets()}
                missing = [t for t in SHEET_SCHEMAS if t not in titles]
                if missing:
                    lines.append(("✘ " + tr("diag.missing_sheets", sheets=", ".join(missing))))
                else:
                    lines.append("✔ " + tr("diag.all_sheets"))
                if self.ws_arkusz1:
                    hdr = [str(h).strip().upper() for h in (self.arkusz1_data[0] if self.arkusz1_data else [])]
                    bad = [h for c, h in ARKUSZ1_HEADERS.items() if h not in hdr]
                    lines.append(("✘ " + tr("diag.bad_headers", cols=", ".join(bad)))
                                 if bad else ("✔ " + tr("diag.headers_ok")))
            except Exception as e:
                lines.append(f"✘ {tr('diag.sheet_error')}: {e}")
        lines.append(("✔ " + tr("diag.online")) if self.is_online else ("✘ " + tr("diag.offline")))
        q = len(self.db.get("offline_queue", []))
        c = len(self.db.get("conflicts", []))
        lines.append(tr("diag.queue", n=q))
        lines.append(tr("diag.conflicts", n=c))

        win = tb.Toplevel(title=tr("diag.title"))
        win.geometry("640x440+260+160")
        txt = tk.Text(win, font=("Consolas", 10), height=18)
        txt.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        txt.insert("1.0", "\n".join(lines))
        txt.configure(state="disabled")
        tb.Button(win, text=tr("btn.ok"), command=win.destroy, bootstyle="secondary-outline").pack(pady=8)
        self.log_operation("DIAGNOSTYKA", f"{len(lines)} linii")

    def export_database_full(self):
        path = filedialog.asksaveasfilename(
            defaultextension=".zip", filetypes=[("ZIP", "*.zip")],
            initialfile=f"eksport_bazy_{datetime.now().strftime('%Y%m%d_%H%M')}.zip", parent=self)
        if not path:
            return
        try:
            dump = {}
            if self.spreadsheet:
                for ws in self.spreadsheet.worksheets():
                    try:
                        dump[ws.title] = self.gw.get_all_values(ws)
                    except Exception as e:
                        self.log_error(f"Dump {ws.title}: {e}")
            data = {
                "magazyn_local.json": json.dumps(self.db, ensure_ascii=False, indent=1),
                "produkty.json": json.dumps(self.products_db, ensure_ascii=False, indent=1),
                "meta.json": json.dumps({"exported": datetime.now().isoformat(),
                                         "lang": get_language()}, ensure_ascii=False),
            }
            buf = io.BytesIO()
            with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
                for fname, content in data.items():
                    zf.writestr(fname, content)
                if dump:
                    xlsx_buf = export_sheets_to_xlsx_dict(dump)
                    if xlsx_buf:
                        zf.writestr("arkusze.xlsx", xlsx_buf.getvalue())
            with open(path, "wb") as f:
                f.write(buf.getvalue())
            self.show_toast(tr("ctrl.export_db"), str(path))
            self.log_operation("EKSPORT_BAZY", path)
        except Exception as e:
            self.log_error(f"Eksport bazy: {e}")
            messagebox.showerror(tr("ctrl.export_db"), str(e), parent=self)

    # =========================================================================
    # GLOBALNA WYSZUKIWARKA CZĘŚCI
    # =========================================================================

    def open_global_search(self, event=None):
        win = tb.Toplevel(title=tr("gsearch.title"))
        win.geometry("920x560+200+130")
        top = tb.Frame(win)
        top.pack(fill=tk.X, padx=10, pady=(12, 4))
        tb.Label(top, text=tr("gsearch.prompt"), font=("Segoe UI", 10, "bold")).pack(side=tk.LEFT, padx=(0, 8))
        var_q = tk.StringVar()
        ent = tb.Entry(top, textvariable=var_q, width=40)
        ent.pack(side=tk.LEFT)
        ent.focus_set()
        lbl_count = tb.Label(win, text="", bootstyle="info")
        lbl_count.pack(anchor="w", padx=10)

        cols = ("kod", "nazwa", "lokalizacja", "stany", "koszt")
        tree = ttk.Treeview(win, columns=cols, show="headings")
        for c, w in zip(cols, (140, 300, 180, 200, 90)):
            tree.heading(c, text=tr("gsearch." + c))
            tree.column(c, width=w, anchor="w")
        tree.pack(fill=tk.BOTH, expand=True, padx=10, pady=6)

        def _do_search(event=None):
            q = var_q.get().strip().lower()
            tree.delete(*tree.get_children())
            if len(q) < 2:
                lbl_count.config(text="")
                return
            tokens = [t for t in q.split() if t]
            n = 0
            for clean, info in self.products_db.items():
                name = str(info.get("name", ""))
                locs = self._format_locations_display(info.get("locations", {}))
                alts = [str(a) for a in info.get("alts", [])]
                hay = f"{clean} {name} {locs} {' '.join(alts)}".lower()
                if tokens:
                    if not all(t in hay for t in tokens):
                        continue
                elif q not in hay:
                    continue
                stocks = " | ".join(f"{w.split('ILOŚĆ_')[1]}: {self.get_safe_int(v)}"
                                    for w, v in info.get("stocks", {}).items())
                tree.insert("", tk.END, values=(clean, name, locs, stocks,
                                                f"{self.get_safe_float(info.get('cost', 0)):.2f}"))
                n += 1
                for alt in [a for a in alts if tokens and all(t in a.lower() for t in tokens)][:3]:
                    tree.insert("", tk.END, values=(alt, tr("gsearch.alt_of", code=clean) + " " + name,
                                                    locs, stocks, "-"))
                    n += 1
                if n >= 200:
                    break
            lbl_count.config(text=tr("gsearch.found", n=n))

        var_q.trace_add("write", lambda *_: _do_search())
        ent.bind("<Return>", _do_search)

    # =========================================================================
    # ETYKIETY — DRUK WIELU NARAZ
    # =========================================================================

    def _label_qt_modules(self):
        try:
            from PySide6 import QtCore, QtGui, QtWidgets
            from PySide6.QtPrintSupport import QPrinter, QPrinterInfo
        except ImportError as exc:
            raise RuntimeError(
                "Bezpośredni druk wymaga PySide6. Zainstaluj: pip install PySide6"
            ) from exc
        if QtWidgets.QApplication.instance() is None:
            self._label_qt_app = QtWidgets.QApplication([])
        return QtCore, QtGui, QPrinter, QPrinterInfo

    def _label_printer_info(self, QPrinterInfo):
        names = list(QPrinterInfo.availablePrinterNames())
        configured = str(self.db.get("settings", {}).get("label_printer", "") or "").strip()
        printer_name = configured or next(
            (name for name in names if "QL-600" in name.upper() or "BROTHER" in name.upper()), "")
        if not printer_name:
            raise RuntimeError(
                "Nie wykryto Brother QL-600. Wybierz drukarkę w Ustawienia → Drukarka etykiet.")
        info = QPrinterInfo.printerInfo(printer_name)
        if info.isNull():
            raise RuntimeError(f"Drukarka „{printer_name}” jest niedostępna na tym stanowisku.")
        return printer_name, info

    def _label_page_size(self, info, QtCore, QtGui, image_width_mm, image_height_mm):
        candidates = []
        for page_size in info.supportedPageSizes():
            try:
                size_mm = page_size.size(QtGui.QPageSize.Unit.Millimeter)
            except Exception:
                continue
            if not (58.0 <= min(size_mm.width(), size_mm.height()) <= 64.0):
                continue
            candidates.append((page_size, size_mm))
        named = [item for item in candidates
                 if "62" in item[0].name() and "100" not in item[0].name()
                 and "29" not in item[0].name()]
        pool = named or candidates
        if pool:
            chosen = min(
                pool,
                key=lambda item: abs(item[1].width() - image_width_mm)
                + abs(item[1].height() - image_height_mm),
            )
            size_mm = chosen[1]
            tolerance_mm = 2 * 25.4 / 300.0
            if (abs(size_mm.width() - image_width_mm) <= tolerance_mm
                    and abs(size_mm.height() - image_height_mm) <= tolerance_mm):
                return chosen[0]
        return QtGui.QPageSize(
            QtCore.QSizeF(image_width_mm, image_height_mm),
            QtGui.QPageSize.Unit.Millimeter, "Brother QL-600 — dynamiczna etykieta 62 mm",
            QtGui.QPageSize.SizeMatchPolicy.ExactMatch)

    def _label_raster_image(self, image):
        if image is None:
            raise RuntimeError("Etykieta ma pusty obraz.")
        normalized = image
        if normalized.width > LABEL_PRINT_HEIGHT_PX:
            if normalized.width != LABEL_TAPE_WIDTH_PX:
                raise RuntimeError(
                    f"Obraz etykiety ma nieobsługiwaną szerokość {normalized.width} px; "
                    "nie będę go pomniejszał ani przycinał.")
            extra = normalized.width - LABEL_PRINT_HEIGHT_PX
            left = extra // 2
            normalized = normalized.crop((left, 0, left + LABEL_PRINT_HEIGHT_PX, normalized.height))
        elif normalized.width < LABEL_PRINT_HEIGHT_PX:
            canvas = Image.new("RGB", (LABEL_PRINT_HEIGHT_PX, normalized.height), "white")
            canvas.paste(normalized, ((LABEL_PRINT_HEIGHT_PX - normalized.width) // 2, 0))
            normalized = canvas
        if normalized.height < LABEL_QL_MIN_HEIGHT_PX:
            canvas = Image.new("RGB", (LABEL_PRINT_HEIGHT_PX, LABEL_QL_MIN_HEIGHT_PX), "white")
            canvas.paste(normalized, (0, 0))
            normalized = canvas
        if normalized.height > LABEL_QL_MAX_HEIGHT_PX:
            raise RuntimeError(
                f"Długość etykiety {normalized.height} px przekracza limit QL-600 "
                f"({LABEL_QL_MAX_HEIGHT_PX} px).")
        device = Image.new("RGB", (LABEL_QL_DEVICE_WIDTH_PX, normalized.height), "white")
        device.paste(normalized, ((LABEL_QL_DEVICE_WIDTH_PX - LABEL_PRINT_HEIGHT_PX) // 2, 0))
        inverted = ImageChops.invert(device.convert("L"))
        binary = inverted.point(lambda value: 0 if value < 76 else 255, mode="1")
        transpose = getattr(Image, "Transpose", Image).FLIP_LEFT_RIGHT
        return binary.transpose(transpose)

    def _label_raster_job(self, image):
        raster = self._label_raster_image(image)
        height = raster.height
        row_size = LABEL_QL_DEVICE_WIDTH_PX // 8
        data = bytearray(b"\x1b\x69\x61\x01")
        data += b"\x00" * 200
        data += b"\x1b\x40"
        data += b"\x1b\x69\x61\x01"
        data += b"\x1b\x69\x53"
        data += b"\x1b\x69\x7a"
        data += bytes([0xCE, 0x0A, 62, 0x00])
        data += struct.pack("<L", height)
        data += b"\x00\x00"
        data += b"\x1b\x69\x4d\x40"
        data += b"\x1b\x69\x41\x01"
        data += b"\x1b\x69\x4b\x08"
        data += b"\x1b\x69\x64\x23\x00"
        pixels = raster.tobytes("raw")
        for row_no in range(height):
            row = pixels[row_no * row_size:(row_no + 1) * row_size]
            data += b"\x67\x00" + bytes([len(row)]) + row
        data += b"\x1a"
        return bytes(data)

    def _label_raw_write(self, printer_name, data):
        if os.name != "nt":
            raise RuntimeError("Natywny raster QL-600 jest dostępny tylko w Windows.")
        import ctypes
        from ctypes import wintypes

        class DocInfo(ctypes.Structure):
            _fields_ = [
                ("pDocName", wintypes.LPWSTR),
                ("pOutputFile", wintypes.LPWSTR),
                ("pDataType", wintypes.LPWSTR),
            ]

        spooler = ctypes.WinDLL("winspool.drv", use_last_error=True)
        handle_type = wintypes.HANDLE
        spooler.OpenPrinterW.argtypes = [wintypes.LPCWSTR, ctypes.POINTER(handle_type), ctypes.c_void_p]
        spooler.OpenPrinterW.restype = wintypes.BOOL
        spooler.StartDocPrinterW.argtypes = [handle_type, wintypes.DWORD, ctypes.POINTER(DocInfo)]
        spooler.StartDocPrinterW.restype = wintypes.DWORD
        spooler.StartPagePrinter.argtypes = [handle_type]
        spooler.StartPagePrinter.restype = wintypes.BOOL
        spooler.WritePrinter.argtypes = [handle_type, ctypes.c_void_p, wintypes.DWORD,
                                         ctypes.POINTER(wintypes.DWORD)]
        spooler.WritePrinter.restype = wintypes.BOOL
        spooler.EndPagePrinter.argtypes = [handle_type]
        spooler.EndPagePrinter.restype = wintypes.BOOL
        spooler.EndDocPrinter.argtypes = [handle_type]
        spooler.EndDocPrinter.restype = wintypes.BOOL
        spooler.AbortPrinter.argtypes = [handle_type]
        spooler.AbortPrinter.restype = wintypes.BOOL
        spooler.ClosePrinter.argtypes = [handle_type]
        spooler.ClosePrinter.restype = wintypes.BOOL

        def error(operation):
            return RuntimeError(
                f"{operation} nie powiodło się dla „{printer_name}” "
                f"(kod Windows {ctypes.get_last_error()}).")

        handle = handle_type()
        if not spooler.OpenPrinterW(printer_name, ctypes.byref(handle), None):
            raise error("OpenPrinterW")
        doc = DocInfo()
        doc.pDocName = "Magazyn — etykieta QL-600"
        doc.pOutputFile = None
        doc.pDataType = "RAW"
        doc_started = False
        page_started = False
        completed = False
        try:
            if not spooler.StartDocPrinterW(handle, 1, ctypes.byref(doc)):
                raise error("StartDocPrinterW")
            doc_started = True
            if not spooler.StartPagePrinter(handle):
                raise error("StartPagePrinter")
            page_started = True
            buffer = ctypes.create_string_buffer(data)
            written = wintypes.DWORD()
            if not spooler.WritePrinter(handle, ctypes.cast(buffer, ctypes.c_void_p),
                                        len(data), ctypes.byref(written)):
                raise error("WritePrinter")
            if written.value != len(data):
                raise RuntimeError(
                    f"Zapisano tylko {written.value} z {len(data)} bajtów rasteru QL-600.")
            if not spooler.EndPagePrinter(handle):
                raise error("EndPagePrinter")
            page_started = False
            if not spooler.EndDocPrinter(handle):
                raise error("EndDocPrinter")
            doc_started = False
            completed = True
        finally:
            if not completed and doc_started:
                spooler.AbortPrinter(handle)
            if page_started:
                spooler.EndPagePrinter(handle)
            if doc_started:
                spooler.EndDocPrinter(handle)
            spooler.ClosePrinter(handle)

    def _print_label_images_raw(self, printer_name, images):
        jobs = [self._label_raster_job(image) for image in images]
        for job in jobs:
            self._label_raw_write(printer_name, job)
        return len(jobs)

    def _pil_to_label_qimage(self, QtGui, image):
        rgb = image.convert("RGB")
        width, height = rgb.size
        data = rgb.tobytes("raw", "RGB")
        qimage = QtGui.QImage(data, width, height, width * 3,
                              QtGui.QImage.Format.Format_RGB888)
        return qimage.copy()

    def print_label_images_direct(self, images):
        """Drukuje obraz 1:1; kreator, podgląd i druk używają tego samego obrazu."""
        if not images:
            return 0
        QtCore, QtGui, QPrinter, QPrinterInfo = self._label_qt_modules()
        printer_name, info = self._label_printer_info(QPrinterInfo)
        printer_key = re.sub(r"[^A-Z0-9]", "", printer_name.upper())
        if os.name == "nt" and "QL600" in printer_key:
            return self._print_label_images_raw(printer_name, images)
        printed = 0
        for image in images:
            if image is None or image.width < 1 or image.height < 1:
                raise RuntimeError("Etykieta ma pusty obraz.")
            image_width_mm = image.width * 25.4 / 300.0
            image_height_mm = image.height * 25.4 / 300.0
            printer = QPrinter(info, QPrinter.PrinterMode.ScreenResolution)
            printer.setPrinterName(printer_name)
            printer.setResolution(300)
            page_size = self._label_page_size(
                info, QtCore, QtGui, image_width_mm, image_height_mm)
            layout = QtGui.QPageLayout(
                page_size,
                QtGui.QPageLayout.Orientation.Portrait,
                QtCore.QMarginsF(0.0, 0.0, 0.0, 0.0),
                QtGui.QPageLayout.Unit.Millimeter)
            printer.setPageLayout(layout)
            try:
                printer.setFullPage(True)
            except Exception:
                pass
            painter = QtGui.QPainter()
            if not painter.begin(printer):
                raise RuntimeError(f"Nie można otworzyć zadania drukowania dla „{printer_name}”.")
            try:
                rect = printer.pageLayout().paintRectPixels(printer.resolution())
                if rect.width() <= 0 or rect.height() <= 0:
                    raise RuntimeError("Sterownik drukarki zwrócił pusty obszar druku.")
                qimage = self._pil_to_label_qimage(QtGui, image)
                expected_width, expected_height = qimage.width(), qimage.height()
                if (abs(rect.width() - expected_width) > 2
                        or abs(rect.height() - expected_height) > 2):
                    raise RuntimeError(
                        "Sterownik drukarki nie obsługuje dynamicznej długości etykiety "
                        f"({image_width_mm:.1f} × {image_height_mm:.1f} mm). "
                        "Nie drukuję pomniejszonej lub obciętej etykiety. "
                        "Wybierz w sterowniku Brother taśmę ciągłą 62 mm i format niestandardowy."
                    )
                x = int(rect.x() + (rect.width() - qimage.width()) / 2)
                y = int(rect.y() + (rect.height() - qimage.height()) / 2)
                painter.fillRect(rect, QtGui.QColor("white"))
                painter.drawImage(x, y, qimage)
            finally:
                painter.end()
            printed += 1
        return printed

    def open_label_printer_settings(self):
        settings = self.db.setdefault("settings", {})
        discovery_error = ""
        try:
            _QtCore, _QtGui, _QPrinter, QPrinterInfo = self._label_qt_modules()
            names = list(QPrinterInfo.availablePrinterNames())
        except Exception as exc:
            names = []
            discovery_error = str(exc)
        current = str(settings.get("label_printer", "") or "").strip()
        if current and current not in names:
            names.insert(0, current)

        win = tb.Toplevel(self)
        win.title("Drukarka etykiet Brother — druk bez okna Windows")
        win.geometry("620x300")
        win.grab_set()
        tb.Label(win, text=discovery_error or
                 "Wybierz drukarkę Brother QL-600 zainstalowaną w systemie.",
                 bootstyle="secondary", wraplength=580, justify=tk.LEFT).pack(
                     anchor="w", padx=14, pady=(14, 6))
        tb.Label(win, text="Nazwa drukarki:").pack(anchor="w", padx=14)
        var_name = tk.StringVar(value=current)
        tb.Combobox(win, textvariable=var_name, values=names, state="normal", width=52).pack(
            fill=tk.X, padx=14, pady=6)
        tb.Label(win, text="Druk bezpośredni bez QPrintDialog i bez okna „Dopasuj do rozmiaru”.",
                 bootstyle="info", wraplength=580, justify=tk.LEFT).pack(
                     anchor="w", padx=14, pady=6)

        def _save():
            settings["label_printer"] = var_name.get().strip()
            save_local_db(self.db)
            win.destroy()
            self.show_toast("Drukarka etykiet", "Ustawienia zapisane lokalnie na tym stanowisku.", "success")

        def _test():
            try:
                image = self._render_label_image(
                    "TEST-001", "Test drukarki", "STOK", "A-01", zamiennik="")
                if image is None:
                    raise RuntimeError("Brak Pillow — nie można wygenerować etykiety testowej.")
                self.print_label_images_direct([image])
                messagebox.showinfo("Test druku", "Zadanie wysłane bezpośrednio do drukarki.", parent=win)
            except Exception as exc:
                self.log_error(f"Test drukarki etykiet: {exc}")
                messagebox.showerror("Test druku", str(exc), parent=win)

        buttons = tb.Frame(win)
        buttons.pack(pady=12)
        tb.Button(buttons, text="Zapisz", command=_save, bootstyle="success").pack(side=tk.LEFT, padx=6)
        tb.Button(buttons, text="Test druku", command=_test, bootstyle="info-outline").pack(side=tk.LEFT, padx=6)
        tb.Button(buttons, text="Anuluj", command=win.destroy, bootstyle="secondary-outline").pack(side=tk.LEFT, padx=6)

    def _render_label_image(self, kod, nazwa, mag_txt, loc_txt, template=None, zamiennik=""):
        if Image is None:
            return None
        t = dict(template) if template else _default_label_templates()[0]
        rotation = _label_content_rotation(t.get("content_rotation", 0))
        zamiennik = str(zamiennik or "").strip()
        number_mode = t.get("number_mode", "numer")
        barcode_mode = t.get("barcode_mode", "numer")
        align = t.get("text_align", "center")
        if align not in ("left", "center", "right"):
            align = "center"
        try:
            line_spacing = max(0, int(float(t.get("line_spacing", 0) or 0)))
        except Exception:
            line_spacing = 0
        margin = 40
        printable_width = LABEL_PRINT_HEIGHT_PX
        content_width = printable_width - 2 * margin

        def _pos(key):
            p = t.get("pos") or {}
            v = p.get(key) or [0, 0]
            try:
                return int(v[0]), int(v[1])
            except Exception:
                return 0, 0

        def _scale(key):
            sc_map = t.get("scale") or {}
            try:
                sc = float(sc_map.get(key, 100) or 100)
            except Exception:
                sc = 100.0
            return max(30.0, min(300.0, sc)) / 100.0

        def _font_px(base_sz, key):
            return max(8, int(base_sz * _scale(key)))

        badge_txt = str(t.get("badge_text", "") or "").strip()
        if not badge_txt and t.get("show_warehouse", True):
            badge_txt = mag_txt or ""
        main_code = kod
        zam_line = ""
        if number_mode == "zamienny":
            main_code = zamiennik or kod
            if not zamiennik:
                zam_line = "(brak zamiennika — numer części)"
        if zamiennik and zamiennik != main_code:
            zam_line = f"ZAMIENNIK: {zamiennik}"
        name_txt = str(nazwa or "") if t.get("show_name", True) else ""
        loc_text = str(loc_txt or "") if t.get("show_location", True) else ""
        text_elements = []
        if badge_txt:
            text_elements.append((badge_txt, int(t.get("font_badge", 52)), True, "badge"))
        if name_txt:
            text_elements.append((name_txt, int(t.get("font_info", 38)), False, "name"))
        text_elements.append((main_code, int(t.get("font_part", 42)), True, "part"))
        if zam_line:
            text_elements.append((zam_line, int(t.get("font_info", 38)), False, "zam"))
        if loc_text:
            text_elements.append((loc_text, int(t.get("font_info", 38)), False, "loc"))

        meas_img = Image.new("RGB", (8, 8), "white")
        meas_draw = ImageDraw.Draw(meas_img)

        def _text_width(draw, txt, font):
            value = str(txt)
            try:
                advance = draw.textlength(value, font=font)
            except Exception:
                advance = 0
            try:
                bb = draw.textbbox((0, 0), value, font=font)
                return max(advance, bb[2] - bb[0]) + 4
            except Exception:
                return advance + 4

        elements = []
        no_wrap = rotation in (90, 270)
        for txt, base_sz, bold, pkey in text_elements:
            font = _label_font(_font_px(base_sz, pkey), bold)
            for line in str(txt).split("\n"):
                if not line:
                    element = Image.new("RGB", (1, max(8, _font_px(base_sz, pkey))), "white")
                else:
                    bb = meas_draw.textbbox((0, 0), line, font=font)
                    w = max(1, int(math.ceil(bb[2] - bb[0])) + 4)
                    h = max(1, int(math.ceil(bb[3] - bb[1])) + 4)
                    element = Image.new("RGB", (w, h), "white")
                    element_draw = ImageDraw.Draw(element)
                    element_draw.text((2 - bb[0], 2 - bb[1]), line, font=font, fill="black")
                element_rotation = rotation
                if not no_wrap and _text_width(meas_draw, line, font) > content_width:
                    element_rotation = (rotation + 90) % 360
                if element_rotation:
                    element = element.rotate(-element_rotation, expand=True)
                if element.width > content_width:
                    raise RuntimeError(
                        "Znak lub element tekstu jest szerszy niż obszar druku taśmy 62 mm. "
                        "Zmniejsz rozmiar fontu; nie obcinam treści.")
                elements.append((element, pkey))

        bc_codes = []
        if barcode and ImageWriter:
            if barcode_mode == "zamienny":
                bc_codes = [zamiennik or kod]
            elif number_mode == "oba" and zamiennik:
                bc_codes = [kod, zamiennik]
            else:
                bc_codes = [kod]
        for idx, code in enumerate(bc_codes):
            pkey = "barcode" if idx == 0 else "barcode2"
            max_w = content_width if len(bc_codes) == 1 else (content_width - 20) // 2
            sc = _scale(pkey)
            bw = max(40, min(max_w, int(min(max_w, 640) * sc)))
            try:
                bh_cfg = int(t.get("barcode_h", 0) or 0)
            except Exception:
                bh_cfg = 0
            bh = max(40, min(content_width, bh_cfg or 180))
            bh = max(40, min(content_width, int(bh * sc)))
            bc_img = Image.new("RGB", (bw, bh), "white")
            self._paste_barcode(bc_img, code, (0, 0, bw, bh))
            if rotation:
                bc_img = bc_img.rotate(-rotation, expand=True)
            elements.append((bc_img, pkey))

        show_qr = bool(t.get("show_qr", True)) and qrcode is not None
        if show_qr:
            try:
                qr_side_cfg = int(t.get("qr_size", 0) or 0)
            except Exception:
                qr_side_cfg = 0
            qr_w = qr_side_cfg if qr_side_cfg > 0 else 230
            qr_w = max(120, min(240, qr_w))
            qr_side = max(120, min(240, int(qr_w * _scale("qr"))))
            qr_img = Image.new("RGB", (qr_side + 40, qr_side + 40), "white")
            self._paste_qr_on_label(qr_img, kod, loc_text, zamiennik=zamiennik,
                                    size=qr_side, ox=-20, oy=-30)
            if rotation:
                qr_img = qr_img.rotate(-rotation, expand=True)
            elements.append((qr_img, "qr"))

        gap = line_spacing if line_spacing > 0 else 8
        section_gap = max(20, gap + 12)
        packed = []
        row = []
        row_width = 0
        row_height = 0
        y = margin
        swap_axis = rotation in (90, 270)
        if rotation == 180:
            elements.reverse()

        def flush_row(extra_gap=0):
            nonlocal row, row_width, row_height, y
            if not row:
                return
            if swap_axis:
                band_h = row_height
                x = printable_width - margin if rotation == 90 else margin
                for element, pkey in row:
                    if rotation == 90:
                        x -= element.width
                    dx, dy = _pos(pkey)
                    if align == "left":
                        ey = y if rotation == 90 else y + band_h - element.height
                    elif align == "right":
                        ey = y + band_h - element.height if rotation == 90 else y
                    else:
                        ey = y + (band_h - element.height) // 2
                    max_x = max(margin, printable_width - margin - element.width)
                    px = max(margin, min(max_x, x + dx))
                    py = max(0, ey + dy)
                    packed.append((element, px, py))
                    x += -gap if rotation == 90 else element.width + gap
                y += band_h + gap + extra_gap
                row = []
                row_width = 0
                row_height = 0
                return
            if align == "left":
                x = margin
            elif align == "right":
                x = margin + content_width - row_width
            else:
                x = margin + (content_width - row_width) // 2
            for element, pkey in row:
                dx, dy = _pos(pkey)
                max_x = max(margin, printable_width - margin - element.width)
                px = max(margin, min(max_x, x + dx))
                py = max(0, y + dy)
                packed.append((element, px, py))
                x += element.width + gap
            y += row_height + gap + extra_gap
            row = []
            row_width = 0
            row_height = 0

        previous_pkey = None
        for element, pkey in elements:
            extra = section_gap if previous_pkey is not None and pkey != previous_pkey else 0
            if swap_axis:
                if row and row_width + element.width > content_width:
                    flush_row(extra_gap=extra)
                    extra = 0
                row.append((element, pkey))
                row_width += element.width + gap
                row_height = max(row_height, element.height)
            else:
                if row:
                    flush_row()
                row.append((element, pkey))
                row_width = element.width
                row_height = element.height
                flush_row(extra_gap=extra)
            previous_pkey = pkey
        if row:
            flush_row()
        bottom = max((py + element.height for element, _px, py in packed), default=margin)
        pack_height = max(300, int(math.ceil(bottom + margin)))
        try:
            manual_length_mm = float(str(t.get("manual_length_mm", 0) or 0).replace(",", "."))
        except Exception:
            manual_length_mm = 0
        if manual_length_mm > 0:
            pack_height = max(pack_height, int(math.ceil(manual_length_mm * 300 / 25.4)))
        if pack_height > LABEL_QL_MAX_HEIGHT_PX:
            raise RuntimeError(
                f"Długość etykiety przekracza limit QL-600 ({LABEL_QL_MAX_HEIGHT_PX} px). "
                "Skróć treść lub ręcznie wpisaną długość.")
        pack = Image.new("RGB", (printable_width, pack_height), "white")
        for element, px, py in packed:
            pack.paste(element, (int(px), int(py)))
        pack = _postprocess_label_image(pack, t)
        pack = _pad_label_to_tape(pack, rotation)
        pack.info["label_content_rotation"] = rotation
        return pack

    def _paste_barcode(self, img, code, box):
        x0, y0, tw, th = box
        nearest = getattr(Image, "Resampling", Image).NEAREST
        try:
            clean_c = re.sub(r'[^\x20-\x7E]', '', str(code)).strip() or "000000"
            bc_class = barcode.get_barcode_class('code128')
            bc_img = None
            fallback = None
            for module_px in (3, 2):
                dpi = module_px * 127
                try:
                    candidate = bc_class(clean_c, writer=ImageWriter(dpi=dpi)).render({
                        "write_text": False, "module_width": 0.2,
                        "module_height": th * 25.4 / dpi, "quiet_zone": 2.0, "dpi": dpi,
                    }).convert("RGB")
                except Exception:
                    continue
                if candidate.height != th:
                    candidate = candidate.resize((candidate.width, th), nearest)
                if fallback is None or candidate.width < fallback.width:
                    fallback = candidate
                if candidate.width <= tw:
                    bc_img = candidate
                    break
            if bc_img is None and fallback is not None:
                bc_img = fallback.resize((tw, th), nearest)
            if bc_img is None:
                self.log_error(f"Kod kreskowy etykiety ({code}): nie udalo sie wyrenderowac")
                return
            px = x0 + max(0, (tw - bc_img.width) // 2)
            py = y0 + max(0, (th - bc_img.height) // 2)
            img.paste(bc_img, (int(px), int(py)))
        except Exception as e:
            self.log_error(f"Kod kreskowy etykiety ({code}): {e}")

    def print_labels_from_selection(self):
        sel = self.tree_stan.selection()
        if not sel:
            return messagebox.showinfo(tr("labels.multi"), tr("labels.select"), parent=self)
        items = []
        for iid in sel:
            vals = self.tree_stan.item(iid, "values")
            items.append((str(vals[0]).strip(), str(vals[1]).strip(), str(vals[8]).strip()))
        templates = self.get_label_templates()
        win = tb.Toplevel(title=tr("labels.queue_title"))
        win.geometry("800x620+260+90")
        tb.Label(win, text=tr("labels.queue_title"), font=("Segoe UI", 11, "bold")).pack(pady=(12, 4))
        lbl_wh = tb.Label(win, text=tr("labels.pick_wh"), bootstyle="info")
        lbl_wh.pack(anchor="w", padx=14)
        var_wh = tk.StringVar(value=list(WAREHOUSES.keys())[0])
        combo_wh = tb.Combobox(win, textvariable=var_wh, values=list(WAREHOUSES.keys()),
                               state="readonly", width=18)
        combo_wh.pack(anchor="w", padx=14, pady=4)

        row_t = tb.Frame(win)
        row_t.pack(fill=tk.X, padx=14, pady=4)
        tb.Label(row_t, text="Szablon:").pack(side=tk.LEFT)
        var_tmpl = tk.StringVar(value=(templates[0].get("name", "") if templates else ""))
        combo_tmpl = tb.Combobox(row_t, textvariable=var_tmpl,
                                 values=[t.get("name", "?") for t in templates],
                                 state="readonly", width=32)
        combo_tmpl.pack(side=tk.LEFT, padx=6)
        tb.Button(row_t, text="Kreator szablonów...", command=self.open_label_templates_manager,
                  bootstyle="secondary-outline").pack(side=tk.LEFT, padx=6)

        row_m = tb.Frame(win)
        row_m.pack(fill=tk.X, padx=14, pady=2)
        tb.Label(row_m, text="Treść na etykiecie:").pack(side=tk.LEFT)
        var_mode = tk.StringVar(value="numer")
        var_manual_length = tk.IntVar(value=(templates[0].get("manual_length_mm", 0) if templates else 0))
        for txt, val in (("Numer części", "numer"), ("Zamiennik", "zamienny"), ("Oba", "oba")):
            tb.Radiobutton(row_m, text=txt, value=val, variable=var_mode).pack(side=tk.LEFT, padx=6)
        tb.Label(row_m, text="Długość [mm] (0=auto):").pack(side=tk.LEFT, padx=(12, 4))
        tb.Spinbox(row_m, from_=0, to=1000, increment=5, textvariable=var_manual_length,
                   width=7).pack(side=tk.LEFT, padx=4)

        def on_tmpl(evt=None):
            t = next((x for x in templates if x.get("name") == var_tmpl.get()), None)
            if t:
                var_mode.set(t.get("number_mode", "numer"))
                var_manual_length.set(t.get("manual_length_mm", 0) or 0)
        combo_tmpl.bind("<<ComboboxSelected>>", on_tmpl)
        on_tmpl()

        tb.Label(win, text=(f"Drukarka: {LABEL_PRINTER_INFO}. Druk bezpośredni — bez okna Windows. "
                            "Taśma 62 mm; wymiary etykiety są dynamiczne i zależą od treści oraz obrotu. "
                            "Kod kreskowy podąża za wybraną treścią "
                            "(Oba = kod części + mniejszy kod zamiennika). QR zawiera zamiennik."),
                 bootstyle="secondary", wraplength=730, justify=tk.LEFT).pack(anchor="w", padx=14, pady=(2, 4))

        lst = tk.Listbox(win, height=12)
        lst.pack(fill=tk.BOTH, expand=True, padx=14, pady=6)
        for kod, nazwa, _loc in items:
            lst.insert(tk.END, f"{kod} | {nazwa}")

        def _print_queue():
            out_dir = os.path.join(os.getcwd(), "etykiety")
            os.makedirs(out_dir, exist_ok=True)
            wh = var_wh.get()
            short = WAREHOUSES.get(wh, {}).get("short", wh)
            t = next((x for x in self.get_label_templates() if x.get("name") == var_tmpl.get()), None) or {}
            t = dict(t)
            mode = var_mode.get()
            t["number_mode"] = mode
            if mode == "zamienny":
                t["barcode_mode"] = "zamienny"
            elif mode == "numer":
                t["barcode_mode"] = "numer"
            t["manual_length_mm"] = max(0, _var_int(var_manual_length, 0))
            images = []
            for idx in lst.curselection() or range(lst.size()):
                kod, nazwa, _loc = items[idx]
                clean = norm_code(kod)
                info = self.products_db.get(clean, {})
                loc_txt = self._format_locations_display(info.get("locations", {}),
                                                         filter_warehouses=[wh])
                img = self._render_label_image(kod, nazwa, short, loc_txt,
                                               template=t, zamiennik=info.get("zamiennik", ""))
                if img is None:
                    break
                images.append(img)
                safe = re.sub(r'[^A-Za-z0-9_-]', '_', kod)
                out_path = os.path.join(out_dir, f"etykieta_{safe}_{short}.png")
                img.save(out_path, dpi=(300, 300))
            if not images:
                return messagebox.showwarning(
                    tr("labels.multi"), "Nie wygenerowano etykiet do druku.", parent=win)

            try:
                done = self.print_label_images_direct(images)
            except Exception as exc:
                self.log_error(f"Bezpośredni druk wielu etykiet: {exc}")
                return messagebox.showerror("Bezpośredni druk", str(exc), parent=win)
            self.show_toast(tr("labels.multi"), tr("labels.done", n=done))
            win.destroy()

        btns = tb.Frame(win)
        btns.pack(pady=10)
        tb.Button(btns, text=tr("labels.print_all"), command=_print_queue,
                  bootstyle="success").pack(side=tk.LEFT, padx=6)
        tb.Button(btns, text=tr("btn.cancel"), command=win.destroy,
                  bootstyle="secondary-outline").pack(side=tk.LEFT, padx=6)

    # -------------------------------------------------------------------------
    # KREATOR SZABLONÓW ETYKIET (Brother QL-600, taśma DK-22212 62 mm)
    # -------------------------------------------------------------------------
    def get_label_templates(self):
        saved = self.db.get("settings", {}).get("label_templates")
        if isinstance(saved, list) and saved:
            base = _default_label_templates()[0]
            out = []
            for t in saved:
                merged = dict(base)
                if isinstance(t, dict):
                    merged.update(t)
                out.append(merged)
            return out
        return _default_label_templates()

    def save_label_templates(self, templates, reason=""):
        self.db.setdefault("settings", {})["label_templates"] = templates
        save_local_db(self.db)
        threading.Thread(target=self.sync_settings_to_cloud, daemon=True).start()
        self.log_operation("SZABLONY_ETYKIET", reason or f"zapis {len(templates)} szablonów")

    def open_label_templates_manager(self):
        if not self.can_write():
            return messagebox.showwarning("Tryb tylko do odczytu",
                                          "Twoja rola nie pozwala na edycję szablonów etykiet.")
        templates = [dict(t) for t in self.get_label_templates()]
        win = tb.Toplevel(self)
        win.title(f"Kreator szablonów etykiet ({LABEL_PRINTER_INFO})")
        win.geometry("1360x900")
        win.minsize(1100, 640)
        try:
            win.state("zoomed")
        except Exception:
            pass
        try:
            win.grab_set()
        except Exception:
            pass

        # Przesuwne przegrody jak dynamiczne okna: lista ↔ ustawienia/podgląd,
        # a w prawym panelu ustawienia ↔ podgląd. Podgląd jest nad zapisem/drukiem.
        hpan = ttk.PanedWindow(win, orient=tk.HORIZONTAL)
        hpan.pack(fill=tk.BOTH, expand=True, padx=12, pady=12)
        left = tb.Frame(hpan)
        right = tb.Frame(hpan)
        hpan.add(left, weight=0)
        hpan.add(right, weight=1)

        tb.Label(left, text="Szablony:", font=("Segoe UI", 10, "bold")).pack(anchor="w")
        lb = tk.Listbox(left, width=30, height=20)
        lb.pack(fill=tk.Y, expand=True, pady=4)

        save_bar = tb.Frame(right)
        save_bar.pack(side=tk.BOTTOM, fill=tk.X, pady=(6, 0))
        vpan = ttk.PanedWindow(right, orient=tk.VERTICAL)
        vpan.pack(fill=tk.BOTH, expand=True)

        editor_wrap = tb.Labelframe(vpan, text=" Ustawienia szablonu ", padding=4)
        vpan.add(editor_wrap, weight=3)

        ed_canvas = tk.Canvas(editor_wrap, highlightthickness=0, width=470)
        ed_vsb = tb.Scrollbar(editor_wrap, orient="vertical", command=ed_canvas.yview)
        ed_hsb = tb.Scrollbar(editor_wrap, orient="horizontal", command=ed_canvas.xview)
        ed_inner = tb.Frame(ed_canvas)
        ed_inner.bind("<Configure>",
                      lambda _e: ed_canvas.configure(scrollregion=ed_canvas.bbox("all")))
        ed_canvas.create_window((0, 0), window=ed_inner, anchor="nw")
        ed_canvas.configure(yscrollcommand=ed_vsb.set, xscrollcommand=ed_hsb.set)
        ed_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        ed_vsb.pack(side=tk.RIGHT, fill=tk.Y)
        ed_hsb.pack(side=tk.BOTTOM, fill=tk.X)

        def _ed_wheel(event):
            try:
                num = getattr(event, "num", None)
                delta = getattr(event, "delta", 0) or 0
                if num == 4 or delta > 0:
                    ed_canvas.yview_scroll(-2, "units")
                elif num == 5 or delta < 0:
                    ed_canvas.yview_scroll(2, "units")
            except Exception:
                pass
        for _w in (ed_canvas, ed_inner):
            _w.bind("<MouseWheel>", _ed_wheel)
            _w.bind("<Button-4>", _ed_wheel)
            _w.bind("<Button-5>", _ed_wheel)

        def refresh_listbox(select_name=None):
            lb.delete(0, tk.END)
            for t in templates:
                lb.insert(tk.END, t.get("name", "?"))
            names = [t.get("name") for t in templates]
            target = select_name or (templates[0].get("name") if templates else None)
            if target in names:
                lb.selection_clear(0, tk.END)
                lb.selection_set(names.index(target))

        vars_ = {
            "name": tk.StringVar(),
            "font_badge": tk.IntVar(value=52), "font_part": tk.IntVar(value=42),
            "font_info": tk.IntVar(value=38),
            "number_mode": tk.StringVar(value="numer"), "barcode_mode": tk.StringVar(value="numer"),
            "show_name": tk.BooleanVar(value=True), "show_warehouse": tk.BooleanVar(value=True),
            "show_location": tk.BooleanVar(value=True), "show_qr": tk.BooleanVar(value=True),
            "badge_text": tk.StringVar(),
            "text_align": tk.StringVar(value="center"),
            "content_rotation": tk.IntVar(value=0),
            "center_h": tk.BooleanVar(value=False),
            "center_v": tk.BooleanVar(value=False),
            "line_spacing": tk.IntVar(value=0),
            "manual_length_mm": tk.IntVar(value=0),
            "barcode_h": tk.IntVar(value=0), "qr_size": tk.IntVar(value=0),
        }
        for _k in ("badge", "part", "zam", "name", "loc", "barcode", "barcode2", "qr"):
            vars_[f"pos_{_k}_x"] = tk.IntVar(value=0)
            vars_[f"pos_{_k}_y"] = tk.IntVar(value=0)
            vars_[f"scale_{_k}"] = tk.IntVar(value=100)
        cur = {"name": None}

        def load_editor(t):
            vars_["name"].set(t.get("name", ""))
            try:
                vars_["font_badge"].set(int(float(t.get("font_badge", 52))))
                vars_["font_part"].set(int(float(t.get("font_part", 42))))
                vars_["font_info"].set(int(float(t.get("font_info", 38))))
            except Exception:
                pass
            vars_["number_mode"].set(t.get("number_mode", "numer"))
            vars_["barcode_mode"].set(t.get("barcode_mode", "numer"))
            vars_["show_name"].set(bool(t.get("show_name", True)))
            vars_["show_warehouse"].set(bool(t.get("show_warehouse", True)))
            vars_["show_location"].set(bool(t.get("show_location", True)))
            vars_["show_qr"].set(bool(t.get("show_qr", True)))
            vars_["badge_text"].set(t.get("badge_text", "") or "")
            vars_["text_align"].set(t.get("text_align", "center"))
            vars_["content_rotation"].set(_label_content_rotation(t.get("content_rotation", 0)))
            vars_["center_h"].set(bool(t.get("center_h", False)))
            vars_["center_v"].set(bool(t.get("center_v", False)))
            try:
                vars_["line_spacing"].set(max(0, int(float(t.get("line_spacing", 0) or 0))))
            except Exception:
                vars_["line_spacing"].set(0)
            try:
                vars_["manual_length_mm"].set(max(0, int(float(t.get("manual_length_mm", 0) or 0))))
            except Exception:
                vars_["manual_length_mm"].set(0)
            try:
                vars_["barcode_h"].set(int(float(t.get("barcode_h", 0) or 0)))
                vars_["qr_size"].set(int(float(t.get("qr_size", 0) or 0)))
            except Exception:
                vars_["barcode_h"].set(0)
                vars_["qr_size"].set(0)
            p = t.get("pos") or {}
            sc_map = t.get("scale") or {}
            for _k in ("badge", "part", "zam", "name", "loc", "barcode", "barcode2", "qr"):
                v = p.get(_k) or [0, 0]
                try:
                    vars_[f"pos_{_k}_x"].set(int(v[0]))
                    vars_[f"pos_{_k}_y"].set(int(v[1]))
                except Exception:
                    vars_[f"pos_{_k}_x"].set(0)
                    vars_[f"pos_{_k}_y"].set(0)
                try:
                    vars_[f"scale_{_k}"].set(int(float(sc_map.get(_k, 100) or 100)))
                except Exception:
                    vars_[f"scale_{_k}"].set(100)

        def current_edited():
            return {
                "name": vars_["name"].get().strip() or "Szablon",
                "font_badge": max(12, min(110, _var_int(vars_["font_badge"], 52))),
                "font_part": max(12, min(110, _var_int(vars_["font_part"], 42))),
                "font_info": max(10, min(110, _var_int(vars_["font_info"], 38))),
                "number_mode": vars_["number_mode"].get(),
                "barcode_mode": vars_["barcode_mode"].get(),
                "show_name": vars_["show_name"].get(),
                "show_warehouse": vars_["show_warehouse"].get(),
                "show_location": vars_["show_location"].get(),
                "show_qr": vars_["show_qr"].get(),
                "badge_text": vars_["badge_text"].get().strip(),
                "text_align": vars_["text_align"].get(),
                "content_rotation": _label_content_rotation(vars_["content_rotation"].get()),
                "center_h": bool(vars_["center_h"].get()),
                "center_v": bool(vars_["center_v"].get()),
                "line_spacing": max(0, min(500, _var_int(vars_["line_spacing"], 0))),
                "manual_length_mm": max(0, min(1000, _var_int(vars_["manual_length_mm"], 0))),
                "barcode_h": max(0, min(400, _var_int(vars_["barcode_h"], 0))),
                "qr_size": max(0, min(400, _var_int(vars_["qr_size"], 0))),
                "pos": {k: [max(-250, min(250, _var_int(vars_[f"pos_{k}_x"], 0))),
                            max(-250, min(250, _var_int(vars_[f"pos_{k}_y"], 0)))]
                        for k in ("badge", "part", "zam", "name", "loc", "barcode", "barcode2", "qr")},
                "scale": {k: max(30, min(300, _var_int(vars_[f"scale_{k}"], 100)))
                          for k in ("badge", "part", "zam", "name", "loc", "barcode", "barcode2", "qr")},
            }

        f = tb.Frame(ed_inner)
        f.pack(fill=tk.X)

        def grid_row(r, label, widget):
            tb.Label(f, text=label).grid(row=r, column=0, sticky="w", padx=4, pady=2)
            widget.grid(row=r, column=1, sticky="w", padx=4, pady=2)

        grid_row(0, "Nazwa szablonu:", tb.Entry(f, textvariable=vars_["name"], width=28))
        tb.Label(f, text="Wymiary etykiety zależą od treści i obrotu.\n"
                         "Taśma 62 mm; długość jest dynamiczna, bez dopasowywania obrazu.",
                 bootstyle="info", wraplength=440, justify=tk.LEFT).grid(row=1, column=0, columnspan=2,
                                                                         sticky="w", padx=4, pady=2)
        grid_row(2, "Font nagłówka (magazyn/napis):", tb.Spinbox(f, from_=16, to=110,
                                                                   textvariable=vars_["font_badge"], width=8))
        grid_row(3, "Font numeru części:", tb.Spinbox(f, from_=16, to=110,
                                                        textvariable=vars_["font_part"], width=8))
        grid_row(4, "Font nazwy/lokalizacji:", tb.Spinbox(f, from_=10, to=110,
                                                            textvariable=vars_["font_info"], width=8))
        row5 = tb.Frame(f)
        for txt, val in (("Numer części", "numer"), ("Zamiennik", "zamienny"), ("Oba", "oba")):
            tb.Radiobutton(row5, text=txt, value=val, variable=vars_["number_mode"]).pack(side=tk.LEFT, padx=4)
        grid_row(5, "Treść na etykiecie:", row5)
        row6 = tb.Frame(f)
        for txt, val in (("Numer części", "numer"), ("Zamiennik", "zamienny")):
            tb.Radiobutton(row6, text=txt, value=val, variable=vars_["barcode_mode"]).pack(side=tk.LEFT, padx=4)
        grid_row(6, "Kod kreskowy z:", row6)
        row7 = tb.Frame(f)
        tb.Checkbutton(row7, text="Nazwa", variable=vars_["show_name"]).pack(side=tk.LEFT, padx=4)
        tb.Checkbutton(row7, text="Magazyn", variable=vars_["show_warehouse"]).pack(side=tk.LEFT, padx=4)
        tb.Checkbutton(row7, text="Lokalizacja", variable=vars_["show_location"]).pack(side=tk.LEFT, padx=4)
        tb.Checkbutton(row7, text="QR", variable=vars_["show_qr"]).pack(side=tk.LEFT, padx=4)
        grid_row(7, "Pokaż:", row7)
        grid_row(8, "Napis dodatkowy (np. STOK):", tb.Entry(f, textvariable=vars_["badge_text"], width=28))
        row9 = tb.Frame(f)
        for txt, val in (("Do lewej", "left"), ("Do środka", "center"), ("Do prawej", "right")):
            tb.Radiobutton(row9, text=txt, value=val, variable=vars_["text_align"]).pack(side=tk.LEFT, padx=4)
        grid_row(9, "Wyrównanie tekstu:", row9)
        grid_row(10, "Obrót treści [°]:", tb.Combobox(
            f, textvariable=vars_["content_rotation"], values=[0, 90, 180, 270],
            state="readonly", width=8))
        grid_row(11, "Odstęp między wierszami [px] (0 = auto):", tb.Spinbox(
            f, from_=0, to=500, increment=5, textvariable=vars_["line_spacing"], width=8))
        center_row = tb.Frame(f)
        tb.Checkbutton(center_row, text="Wyśrodkuj w poziomie",
                       variable=vars_["center_h"]).pack(side=tk.LEFT, padx=4)
        tb.Checkbutton(center_row, text="Wyśrodkuj w pionie",
                       variable=vars_["center_v"]).pack(side=tk.LEFT, padx=4)
        grid_row(12, "Wyśrodkowanie treści:", center_row)
        grid_row(13, "Wysokość kodu kresk. [px] (0 = auto):", tb.Spinbox(f, from_=0, to=400, increment=10,
                                                                          textvariable=vars_["barcode_h"], width=8))
        grid_row(14, "Rozmiar QR [px] (0 = auto):", tb.Spinbox(f, from_=0, to=400, increment=10,
                                                                textvariable=vars_["qr_size"], width=8))
        grid_row(15, "Minimalna długość [mm] (0 = auto):", tb.Spinbox(
            f, from_=0, to=1000, increment=5, textvariable=vars_["manual_length_mm"], width=8))

        pos_frame = tb.Labelframe(ed_inner, text=" Przesuwanie elementów (px: X = w bok, Y = w dół) ", padding=6)
        pos_frame.pack(fill=tk.X, pady=(6, 0))
        elems = [("Nagłówek", "badge"), ("Numer części", "part"), ("Zamiennik", "zam"), ("Nazwa", "name"),
                 ("Lokalizacja", "loc"), ("Kod kreskowy 1", "barcode"), ("Kod kreskowy 2", "barcode2"), ("Kod QR", "qr")]
        tb.Label(pos_frame, text="Element").grid(row=0, column=0, sticky="w", padx=4)
        tb.Label(pos_frame, text="X").grid(row=0, column=1, padx=4)
        tb.Label(pos_frame, text="Y").grid(row=0, column=2, padx=4)
        tb.Label(pos_frame, text="Skala [%]").grid(row=0, column=3, padx=4)
        for r_i, (lbl_e, key_e) in enumerate(elems, start=1):
            tb.Label(pos_frame, text=lbl_e).grid(row=r_i, column=0, sticky="w", padx=4, pady=1)
            tb.Spinbox(pos_frame, from_=-250, to=250, increment=5,
                       textvariable=vars_[f"pos_{key_e}_x"], width=7).grid(row=r_i, column=1, padx=4, pady=1)
            tb.Spinbox(pos_frame, from_=-250, to=250, increment=5,
                       textvariable=vars_[f"pos_{key_e}_y"], width=7).grid(row=r_i, column=2, padx=4, pady=1)
            tb.Spinbox(pos_frame, from_=30, to=300, increment=5,
                       textvariable=vars_[f"scale_{key_e}"], width=7).grid(row=r_i, column=3, padx=4, pady=1)

        def align_one_level():
            for _k in ("badge", "part", "zam", "name", "loc", "barcode", "barcode2", "qr"):
                vars_[f"pos_{_k}_x"].set(0)
                vars_[f"pos_{_k}_y"].set(0)
        tb.Button(pos_frame, text="Wyrównaj do jednego poziomu (zeruje przesunięcia)",
                  command=align_one_level, bootstyle="info-outline").grid(row=len(elems) + 1, column=0,
                                                                          columnspan=3, sticky="we", pady=4)

        def reset_scales():
            for _k in ("badge", "part", "zam", "name", "loc", "barcode", "barcode2", "qr"):
                vars_[f"scale_{_k}"].set(100)
        tb.Button(pos_frame, text="Skala 100% (reset rozmiarów)",
                  command=reset_scales, bootstyle="secondary-outline").grid(row=len(elems) + 1, column=3,
                                                                            sticky="we", pady=4)

        prev_frame = tb.Labelframe(vpan, text=" Podgląd wydruku (dane przykładowe: PRT-001, zamiennik ALT-777) ", padding=6)
        vpan.add(prev_frame, weight=2)
        prev_lbl = tb.Label(prev_frame, text="(brak podglądu)", anchor="center")
        prev_lbl.pack(fill=tk.BOTH, expand=True)
        self._lbl_preview_photo = None

        def render_preview():
            try:
                t = current_edited()
                img = self._render_label_image("PRT-001", "Część testowa — łożysko 6204", "STOK",
                                               "R2-04 | PÓŁKA 3", template=t, zamiennik="ALT-777")
                if img is None:
                    prev_lbl.config(image="", text="Silnik graficzny niedostępny (brak Pillow).")
                    return
                try:
                    from PIL import ImageTk
                    scale = min(1.0, 620.0 / img.width, (prev_frame.winfo_height() - 40) / img.height) \
                        if prev_frame.winfo_height() > 80 else min(1.0, 620.0 / img.width)
                    self._lbl_preview_photo = ImageTk.PhotoImage(
                        image=img.resize((max(1, int(img.width * scale)), max(1, int(img.height * scale)))))
                    prev_lbl.config(image=self._lbl_preview_photo, text="")
                except Exception:
                    pth = os.path.join(os.getcwd(), "etykiety", "_podglad_szablonu.png")
                    os.makedirs(os.path.dirname(pth), exist_ok=True)
                    img.save(pth, dpi=(300, 300))
                    prev_lbl.config(image="", text=f"Podgląd zapisano do pliku:\n{pth}")
            except Exception as e:
                try:
                    prev_lbl.config(image="", text=f"Podgląd niedostępny: {e}")
                except Exception:
                    pass

        def on_change(*_a):
            if cur["name"] is None:
                return
            try:
                edited = current_edited()
                for i, t in enumerate(templates):
                    if t.get("name") == cur["name"]:
                        templates[i] = edited
                        break
                cur["name"] = edited["name"]
                render_preview()
            except Exception as e:
                self.log_error(f"Kreator etykiet (on_change): {e}")

        for v in vars_.values():
            try:
                v.trace_add("write", on_change)
            except Exception:
                pass

        def on_select(evt=None):
            try:
                sel = lb.curselection()
                if not sel:
                    return
                t = templates[sel[0]]
                cur["name"] = None
                load_editor(t)
                cur["name"] = t.get("name")
                render_preview()
            except Exception as exc:
                self.log_error(f"Kreator etykiet (wybór szablonu): {exc}")
                messagebox.showerror("Szablony", f"Nie udało się otworzyć szablonu:\n{exc}", parent=win)
        lb.bind("<<ListboxSelect>>", on_select)

        def new_template():
            base = dict(templates[lb.curselection()[0]]) if lb.curselection() else dict(_default_label_templates()[0])
            base["name"] = f"Nowy szablon {len(templates) + 1}"
            templates.append(base)
            refresh_listbox(base["name"])
            on_select()

        def del_template():
            sel = lb.curselection()
            if not sel or len(templates) <= 1:
                return messagebox.showinfo("Szablony", "Zaznacz szablon do usunięcia (musi zostać co najmniej jeden).")
            name = templates[sel[0]].get("name")
            if not messagebox.askyesno("Usuwanie", f"Usunąć szablon '{name}'?"):
                return
            templates.pop(sel[0])
            refresh_listbox(templates[0].get("name"))
            on_select()

        def reset_builtin():
            if not messagebox.askyesno("Przywracanie", "Przywrócić wbudowane szablony? Własne zostaną utracone."):
                return
            templates.clear()
            templates.extend([dict(t) for t in _default_label_templates()])
            refresh_listbox(templates[0]["name"])
            on_select()

        def save_all():
            try:
                if cur["name"] is not None:
                    edited = current_edited()
                    for i, t in enumerate(templates):
                        if t.get("name") == cur["name"]:
                            templates[i] = edited
                            break
                names = [t.get("name", "") for t in templates]
                if len(set(names)) != len(names):
                    return messagebox.showerror("Szablony", "Nazwy szablonów muszą być unikalne.")
                self.save_label_templates(templates, reason="zapis kreatora szablonów etykiet")
                refresh_listbox(cur["name"])
                messagebox.showinfo("Szablony", f"Zapisano {len(templates)} szablonów.\n"
                                                "Dane trafiły do USTAWIENIA — będą widoczne na każdym stanowisku.")
            except Exception as exc:
                self.log_error(f"Kreator etykiet (zapis): {exc}")
                messagebox.showerror("Szablony", f"Nie udało się zapisać szablonów:\n{exc}", parent=win)

        def print_sample():
            path = os.path.join(os.getcwd(), "etykiety", "etykieta_probna.png")
            try:
                t = current_edited()
                out_dir = os.path.dirname(path)
                os.makedirs(out_dir, exist_ok=True)
                img = self._render_label_image("PRT-001", "Część testowa — łożysko 6204", "STOK",
                                               "R2-04 | PÓŁKA 3", template=t, zamiennik="ALT-777")
                if img is None:
                    return messagebox.showinfo("Wydruk próbny", "Silnik graficzny niedostępny (brak Pillow).")
                img.save(path, dpi=(300, 300))
                self.print_label_images_direct([img])
            except Exception as exc:
                self.log_error(f"Wydruk próbny etykiety: {exc}")
                messagebox.showerror(
                    "Wydruk próbny",
                    f"Nie udało się przygotować lub wysłać etykiety:\n{exc}\n\nPNG: {path}",
                    parent=win)
            else:
                self.log_operation("ETYKIETA_PROBNA", f"szablon: {t.get('name', '')}")

        btns = tb.Frame(left)
        btns.pack(fill=tk.X, pady=4)
        for txt, cmd, style in (("Nowy (kopia zaznaczonego)", new_template, "primary-outline"),
                                ("Usuń zaznaczony", del_template, "danger-outline"),
                                ("Przywróć wbudowane", reset_builtin, "warning-outline")):
            tb.Button(btns, text=txt, command=cmd, bootstyle=style).pack(fill=tk.X, pady=2)

        tb.Button(save_bar, text="Zapisz szablony (wszystkie stanowiska)", command=save_all,
                  bootstyle="success").pack(side=tk.LEFT, padx=6)
        tb.Button(save_bar, text="Wydruk próbny", command=print_sample,
                  bootstyle="info-outline").pack(side=tk.LEFT, padx=6)
        tb.Button(save_bar, text="Odśwież podgląd", command=render_preview,
                  bootstyle="secondary-outline").pack(side=tk.LEFT, padx=6)

        refresh_listbox(templates[0].get("name") if templates else None)
        if templates:
            lb.selection_set(0)
            on_select()

    # =========================================================================
    # WYCENA ZE SCHOWKA I HISTORIA CEN
    # =========================================================================    # =========================================================================
    # WYCENA ZE SCHOWKA I HISTORIA CEN
    # =========================================================================

    def valuation_from_clipboard(self):
        try:
            raw = self.clipboard_get()
        except Exception:
            return messagebox.showwarning(tr("clipval.title"), tr("clipval.empty"), parent=self)
        codes = []
        for line in raw.splitlines():
            token = line.strip().split("|")[0].strip().split(";")[0].strip()
            if token:
                codes.append(norm_code(token))
        codes = [c for c in codes if c]
        if not codes:
            return messagebox.showwarning(tr("clipval.title"), tr("clipval.empty"), parent=self)

        results = []
        for code in codes[:500]:
            info = self.products_db.get(code, {})
            cost = self.get_safe_float(info.get("cost", 0.0))
            if cost <= 0:
                cost = self.get_safe_float(self.db.get("part_costs", {}).get(code, 0.0))
            if cost <= 0:
                cost = self.get_safe_float(self.db.get("pricer_costs", {}).get(code, 0.0))
            net, gross = self._compute_sell_price(cost, code=code)
            results.append((code, info.get("name", tr("clipval.not_in_db")), f"{cost:.2f}",
                            f"{net:.2f}", f"{gross:.2f}"))
        win = tb.Toplevel(title=tr("clipval.title"))
        win.geometry("820x560+220+130")
        tb.Label(win, text=tr("clipval.title"), font=("Segoe UI", 11, "bold")).pack(pady=(12, 2))
        tb.Label(win, text=tr("clipval.count", n=len(results)), bootstyle="info").pack()
        cols = ("kod", "nazwa", "koszt", "netto", "brutto")
        tree = ttk.Treeview(win, columns=cols, show="headings", height=18)
        heads = (tr("gsearch.kod"), tr("gsearch.nazwa"), tr("clipval.cost"),
                 tr("clipval.net"), tr("clipval.gross"))
        for c, h, w in zip(cols, heads, (140, 300, 100, 100, 100)):
            tree.heading(c, text=h)
            tree.column(c, width=w, anchor="w")
        tree.pack(fill=tk.BOTH, expand=True, padx=10, pady=6)
        for r in results:
            tree.insert("", tk.END, values=r)

        def _export():
            path = ExportManager.export(results, list(heads), fmt="xlsx",
                                        suggested_name="wycena_ze_schowka")
            if path:
                self.show_toast(tr("clipval.title"), str(path))

        bf = tb.Frame(win)
        bf.pack(pady=8)
        tb.Button(bf, text=tr("report.export"), command=_export, bootstyle="success-outline").pack(side=tk.LEFT, padx=6)
        tb.Button(bf, text=tr("btn.ok"), command=win.destroy, bootstyle="secondary-outline").pack(side=tk.LEFT, padx=6)
        self.log_operation("WYCENA_ZE_SCHOWKA", f"{len(results)} pozycji")

    def open_price_history(self, event=None):
        sel = self.tree_stan.selection()
        code = ""
        if sel:
            code = norm_code(self.tree_stan.item(sel[0], "values")[0])
        else:
            code = (simpledialog.askstring(tr("pricehist.title"), tr("pricehist.prompt"), parent=self) or "").strip()
            code = norm_code(code)
        if not code:
            return

        def _work():
            hist = []
            try:
                if self.ws_hist_wyc:
                    for r in self.gw.get_all_values(self.ws_hist_wyc)[1:]:
                        if len(r) > 2 and norm_code(r[1]) == code:
                            hist.append(r)
            except Exception as e:
                self.log_error(f"Historia cen: {e}")
            self._ui_after(0, lambda: self._show_price_history(code, hist))

        threading.Thread(target=_work, daemon=True).start()

    def _show_price_history(self, code, hist):
        win = tb.Toplevel(title=tr("pricehist.title"))
        win.geometry("900x560+200+120")
        tb.Label(win, text=tr("pricehist.title2", code=code), font=("Segoe UI", 11, "bold")).pack(pady=(12, 4))
        if not hist:
            tb.Label(win, text=tr("pricehist.none"), bootstyle="warning").pack(pady=20)
            tb.Button(win, text=tr("btn.ok"), command=win.destroy,
                      bootstyle="secondary-outline").pack(pady=8)
            return
        rows = sorted(hist, key=lambda r: str(r[0]))
        dates, costs, nets = [], [], []
        for r in rows:
            try:
                dates.append(datetime.strptime(str(r[0])[:10], "%Y-%m-%d"))
            except Exception:
                continue
            kind = str(r[2]).upper()
            try:
                old_v, new_v = self.get_safe_float(r[3]), self.get_safe_float(r[4])
            except Exception:
                old_v = new_v = 0.0
            if "KOSZT" in kind:
                costs.append(new_v if new_v else old_v)
                nets.append(nets[-1] if nets else 0.0)
            elif "NETTO" in kind or "CENA" in kind:
                nets.append(new_v if new_v else old_v)
                costs.append(costs[-1] if costs else 0.0)
        big_jump = False
        if matplotlib is not None:
            try:
                fig, ax = plt.subplots(figsize=(8.4, 4.6), dpi=100)
                ax.plot(dates, costs, marker="o", label=tr("pricehist.cost"))
                ax.plot(dates, nets, marker="s", label=tr("pricehist.net"))
                for series in (costs, nets):
                    for i in range(1, len(series)):
                        if series[i - 1] > 0 and abs(series[i] - series[i - 1]) / series[i - 1] > 0.25:
                            big_jump = True
                ax.set_title(tr("pricehist.title2", code=code))
                ax.legend()
                ax.grid(True, alpha=0.3)
                fig.autofmt_xdate()
                canvas = FigureCanvasTkAgg(fig, master=win)
                canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True, padx=10, pady=6)
            except Exception as e:
                self.log_error(f"Wykres cen: {e}")
                tb.Label(win, text=tr("pricehist.no_matplotlib"), bootstyle="warning").pack(pady=20)
        if big_jump:
            tb.Label(win, text=tr("pricehist.jump"), bootstyle="danger",
                     font=("Segoe UI", 10, "bold")).pack(pady=(0, 10))

    # =========================================================================
    # SZABLONY WIADOMOŚCI PANASONIC
    # =========================================================================

    def refresh_panasonic_templates(self):
        if not hasattr(self, "panasonic_template_combo"):
            return
        tpl = self.db.get("settings", {}).get("panasonic_templates", [])
        names = [t.get("name", "?") for t in tpl]
        self.panasonic_template_combo["values"] = names
        if names and not self.panasonic_template_combo.get():
            self.panasonic_template_combo.set(names[0])

    def _get_active_panasonic_template(self):
        name = self.panasonic_template_combo.get().strip()
        for t in self.db.get("settings", {}).get("panasonic_templates", []):
            if t.get("name") == name:
                return t
        return None

    def apply_panasonic_template(self):
        tpl = self._get_active_panasonic_template()
        if not tpl or not hasattr(self, "panasonic_text_res"):
            return messagebox.showinfo(tr("ptpl.title"), tr("ptpl.none"), parent=self)
        current = self.panasonic_text_res.get("1.0", tk.END).strip()
        text = tpl.get("text", "")
        if current and not messagebox.askyesno(tr("ptpl.title"), tr("ptpl.overwrite"), parent=self):
            text = current + "\n\n" + text
        self.panasonic_text_res.delete("1.0", tk.END)
        self.panasonic_text_res.insert("1.0", text)
        self.show_toast(tr("ptpl.title"), tr("ptpl.applied", name=tpl.get("name", "")))

    def save_panasonic_template_from_ui(self):
        if not hasattr(self, "panasonic_text_res"):
            return
        name = simpledialog.askstring(tr("ptpl.title"), tr("ptpl.name_prompt"), parent=self)
        if not name or not name.strip():
            return
        text = self.panasonic_text_res.get("1.0", tk.END).strip()
        tpl = self.db.setdefault("settings", {}).setdefault("panasonic_templates", [])
        for t in tpl:
            if t.get("name") == name.strip():
                t["text"] = text
                break
        else:
            tpl.append({"name": name.strip(), "text": text})
        save_local_db(self.db)
        self.sync_settings_to_cloud()
        self.refresh_panasonic_templates()
        self.show_toast(tr("ptpl.title"), tr("ptpl.saved", name=name.strip()))

    def open_panasonic_templates(self):
        tpl = self.db.get("settings", {}).get("panasonic_templates", [])
        win = tb.Toplevel(title=tr("ptpl.manage"))
        win.geometry("720x480+240+140")
        cols = ("name", "preview")
        tree = ttk.Treeview(win, columns=cols, show="headings", height=14)
        tree.heading("name", text=tr("ptpl.name"))
        tree.heading("preview", text=tr("ptpl.preview"))
        tree.column("name", width=180, anchor="w")
        tree.column("preview", width=480, anchor="w")
        tree.pack(fill=tk.BOTH, expand=True, padx=10, pady=8)
        for t in tpl:
            tree.insert("", tk.END, iid=t.get("name", "?"),
                        values=(t.get("name", ""), t.get("text", "")[:90].replace("\n", " ")))

        def _edit():
            sel = tree.selection()
            if not sel:
                return
            name = sel[0]
            new_text = simpledialog.askstring(tr("ptpl.manage"), tr("ptpl.edit_prompt", name=name),
                                              initialvalue=next((t["text"] for t in tpl
                                                                 if t.get("name") == name), ""),
                                              parent=self)
            if new_text is None:
                return
            for t in self.db["settings"]["panasonic_templates"]:
                if t.get("name") == name:
                    t["text"] = new_text
            save_local_db(self.db)
            self.sync_settings_to_cloud()
            self.refresh_panasonic_templates()
            tree.item(name, values=(name, new_text[:90].replace("\n", " ")))

        def _delete():
            sel = tree.selection()
            if not sel:
                return
            if not messagebox.askyesno(tr("ptpl.manage"), tr("ptpl.delete_confirm", name=sel[0]), parent=self):
                return
            self.db["settings"]["panasonic_templates"] = [
                t for t in self.db["settings"].get("panasonic_templates", []) if t.get("name") != sel[0]]
            save_local_db(self.db)
            self.sync_settings_to_cloud()
            self.refresh_panasonic_templates()
            tree.delete(sel[0])

        btns = tb.Frame(win)
        btns.pack(pady=8)
        tb.Button(btns, text=tr("ptpl.edit"), command=_edit, bootstyle="warning-outline").pack(side=tk.LEFT, padx=6)
        tb.Button(btns, text=tr("ptpl.delete"), command=_delete, bootstyle="danger-outline").pack(side=tk.LEFT, padx=6)
        tb.Button(btns, text=tr("btn.ok"), command=win.destroy, bootstyle="secondary-outline").pack(side=tk.LEFT, padx=6)


    # =========================================================================
    # KODY ZAMIENNE — ALTERNATYWNE KODY KRESKOWE
    # =========================================================================

    def _rebuild_alt_map(self):
        self.alt_barcode_map = {}
        for code, info in self.products_db.items():
            for alt in info.get("alts", []):
                alt = str(alt).strip().upper()
                if alt and alt != code:
                    self.alt_barcode_map[alt] = code

    def resolve_barcode(self, raw_sel):
        """Zwraca (kod_główny, kod_czysty, part_info). Rozpoznaje też kody zamienne."""
        raw = str(raw_sel or "").split("|")[0].strip()
        clean = norm_code(raw)
        info = self.products_db.get(clean)
        if info is None and clean in self.alt_barcode_map:
            primary = self.alt_barcode_map[clean]
            info = self.products_db.get(primary)
            if info is not None:
                return primary, primary, info
        return raw, clean, info

    def get_alt_codes(self, code):
        info = self.products_db.get(code, {})
        return [str(a).strip().upper() for a in info.get("alts", []) if str(a).strip()]

    def edit_selected_stan_alt_codes(self):
        if not self._require_write("stan", "edycji zamienników"):
            return
        sel = self.tree_stan.selection()
        if not sel:
            return messagebox.showinfo(tr("alt.title"), tr("alt.select"), parent=self)
        vals = self.tree_stan.item(sel[0], "values")
        code = str(vals[0]).strip()
        info = self.products_db.get(code, {})
        old_val = ", ".join(info.get("alts", []))

        win = tb.Toplevel(self)
        win.title(tr("alt.title"))
        win.geometry("540x240")
        win.grab_set()
        tb.Label(win, text=tr("alt.prompt", code=code, name=info.get("name", "")),
                 wraplength=500, justify=tk.LEFT).pack(padx=14, pady=(14, 6), anchor="w")
        tb.Label(win, text=tr("alt.csv_hint"), bootstyle="secondary").pack(anchor="w", padx=14)
        var_alt = tk.StringVar(value=old_val)
        ent = tb.Entry(win, textvariable=var_alt, width=56)
        ent.pack(padx=14, pady=8)
        ent.focus_set()

        def _save():
            new_val = var_alt.get().strip()
            alts = [norm_code(a) for a in new_val.split(",") if a.strip()]
            alts = [a for a in alts if a != code]
            info["alts"] = alts
            self._rebuild_alt_map()
            row_idx = info.get("row_index", -1)
            cloud_val = ", ".join(alts)
            if self.is_online and self.ws_arkusz1 and row_idx >= 1:
                def _cloud():
                    try:
                        with self.gsheets_lock:
                            self.gw.update_cell(self.ws_arkusz1, row_idx, 14, cloud_val)
                    except Exception as e:
                        self._queue_offline({
                            "type": "CELL_UPDATE", "row_idx": row_idx, "col_idx": 14,
                            "value": cloud_val, "code": code})
                        save_local_db(self.db)
                        self.log_error(f"Zamienniki -> kolejka offline: {e}")
                threading.Thread(target=_cloud, daemon=True).start()
            else:
                self._queue_offline({
                    "type": "CELL_UPDATE", "row_idx": row_idx, "col_idx": 14,
                    "value": cloud_val, "code": code})
                save_local_db(self.db)
            self.add_journal_entry(code, "KODY_ZAMIENNE", {"kody": old_val}, {"kody": cloud_val})
            self.refresh_stan_magazynowy()
            win.destroy()
            self.show_toast(tr("alt.title"), tr("alt.saved", code=code))

        btns = tb.Frame(win)
        btns.pack(pady=10)
        tb.Button(btns, text=tr("btn.save"), command=_save, bootstyle="success").pack(side=tk.LEFT, padx=6)
        tb.Button(btns, text=tr("btn.cancel"), command=win.destroy, bootstyle="secondary-outline").pack(side=tk.LEFT, padx=6)

    # =========================================================================
    # REZERWACJE SERWISOWE (PV/REP)
    # =========================================================================

    def _load_reservations(self):
        try:
            if self.is_online and self.ws_rezerwacje:
                vals = self.gw.get_all_values(self.ws_rezerwacje) or []
                rows = []
                for i, r in enumerate(vals[1:], start=2):
                    if not r or not str(r[0]).strip():
                        continue
                    rows.append({
                        "kod": str(r[0]).strip().upper(),
                        "nazwa": str(r[1]) if len(r) > 1 else "",
                        "pv": str(r[2]) if len(r) > 2 else "",
                        "ilosc": self.get_safe_int(r[3]) if len(r) > 3 else 0,
                        "magazyn": str(r[4]) if len(r) > 4 else "",
                        "data": str(r[5]) if len(r) > 5 else "",
                        "status": str(r[6]) if len(r) > 6 else "AKTYWNA",
                        "uwagi": str(r[7]) if len(r) > 7 else "",
                        "row_idx": i,
                    })
                self.db["reservations"] = rows
                save_local_db(self.db)
        except Exception as e:
            self.log_error(f"Rezerwacje (odczyt chmury): {e}")
        self.reservations_cache = self.db.get("reservations", [])
        return self.reservations_cache

    def get_reserved_qty(self, code):
        total = 0
        for r in self.reservations_cache:
            if str(r.get("kod", "")).upper() == str(code).upper() and r.get("status", "") == "AKTYWNA":
                total += self.get_safe_int(r.get("ilosc", 0))
        return total

    def _create_reservation(self, code, name, pv, qty, wh):
        try:
            now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
            row = [code, name, pv, qty, wh, now_str, "AKTYWNA", ""]
            cache = self.db.setdefault("reservations", [])
            cache.append({"kod": str(code).upper(), "nazwa": name, "pv": pv, "ilosc": qty,
                          "magazyn": wh, "data": now_str, "status": "AKTYWNA", "uwagi": "", "row_idx": -1})
            self.reservations_cache = cache
            save_local_db(self.db)
            if self.is_online and self.ws_rezerwacje:
                def _cloud():
                    try:
                        with self.gsheets_lock:
                            self.gw.append_row(self.ws_rezerwacje, row)
                    except Exception as e:
                        self._queue_offline({
                            "type": "REZERWACJA", "row": row})
                        save_local_db(self.db)
                        self.log_error(f"Rezerwacja -> kolejka offline: {e}")
                threading.Thread(target=_cloud, daemon=True).start()
            self.log_operation("REZERWACJA", f"{pv} | {code} | {qty} szt. | {wh}")
            self.show_toast(tr("res.title"), tr("res.created", pv=pv, code=code, qty=qty))
        except Exception as e:
            self.log_error(f"Rezerwacja: {e}")

    def _confirm_reservation_availability(self, code, name, wh, qty):
        info = self.products_db.get(code, {})
        stock = self.get_safe_int(info.get("stocks", {}).get(wh, 0))
        reserved = self.get_reserved_qty(code)
        if qty <= stock - reserved:
            return True
        detail_lines = []
        for r in self.reservations_cache:
            if str(r.get("kod", "")).upper() == str(code).upper() and r.get("status") == "AKTYWNA":
                detail_lines.append(
                    f"   • {r.get('pv', '?')}: {r.get('ilosc', 0)} szt. "
                    f"({r.get('magazyn', '-')}, {r.get('data', '')})")
        msg = tr("res.warn_msg", code=code, name=name,
                 wh=WAREHOUSES.get(wh, {}).get("short", wh), stock=stock,
                 reserved=reserved, avail=max(0, stock - reserved), qty=qty)
        if detail_lines:
            msg += "\n" + "\n".join(detail_lines)
        msg += "\n\n" + tr("res.warn_question")
        return messagebox.askyesno(tr("res.title"), msg, parent=self)

    def open_reservations_window(self):
        self._load_reservations()
        win = tb.Toplevel(title=tr("res.title"))
        win.geometry("1020x540+160+110")
        cols = ("kod", "nazwa", "pv", "ilosc", "magazyn", "data", "status", "uwagi")
        heads = (tr("res.col_code"), tr("res.col_name"), tr("res.col_pv"), tr("res.col_qty"),
                 tr("res.col_wh"), tr("res.col_date"), tr("res.col_status"), tr("res.col_note"))
        tree = ttk.Treeview(win, columns=cols, show="headings", height=16)
        for c, h, w in zip(cols, heads, (130, 240, 130, 60, 90, 120, 90, 140)):
            tree.heading(c, text=h)
            tree.column(c, width=w, anchor="w" if c in ("nazwa", "uwagi") else "center")
        tree.pack(fill=tk.BOTH, expand=True, padx=10, pady=6)

        def _fill():
            tree.delete(*tree.get_children())
            for r in self.reservations_cache:
                tree.insert("", tk.END, values=(r.get("kod", ""), r.get("nazwa", ""), r.get("pv", ""),
                                                r.get("ilosc", 0), r.get("magazyn", ""), r.get("data", ""),
                                                r.get("status", ""), r.get("uwagi", "")))
        _fill()

        def _release():
            sel = tree.selection()
            if not sel:
                return messagebox.showinfo(tr("res.title"), tr("res.select"), parent=win)
            vals = tree.item(sel[0], "values")
            kod, pv = str(vals[0]), str(vals[2])
            if not messagebox.askyesno(tr("res.title"), tr("res.release_confirm", pv=pv, code=kod), parent=win):
                return
            for r in self.reservations_cache:
                if r.get("kod", "") == kod and r.get("pv", "") == pv and r.get("status") == "AKTYWNA":
                    r["status"] = "ZWOLNIONA"
                    row_idx = r.get("row_idx", -1)
                    if self.is_online and self.ws_rezerwacje and row_idx >= 2:
                        def _cloud(idx=row_idx):
                            try:
                                with self.gsheets_lock:
                                    self.gw.update_cell(self.ws_rezerwacje, idx, 7, "ZWOLNIONA")
                            except Exception as e:
                                self.log_error(f"Zwolnienie rezerwacji: {e}")
                        threading.Thread(target=_cloud, daemon=True).start()
                    self.log_operation("REZERWACJA_ZWOLNIENIE", f"{pv} | {kod}")
            save_local_db(self.db)
            _fill()

        bar = tb.Frame(win)
        bar.pack(pady=8)
        tb.Button(bar, text=tr("res.release_btn"), command=_release, bootstyle="warning").pack(side=tk.LEFT, padx=6)
        tb.Button(bar, text=tr("btn.refresh"), command=lambda: (self._load_reservations(), _fill()),
                  bootstyle="secondary-outline").pack(side=tk.LEFT, padx=6)
        tb.Button(bar, text=tr("btn.cancel"), command=win.destroy, bootstyle="secondary-outline").pack(side=tk.LEFT, padx=6)

    # =========================================================================
    # PROFESJONALNE DOKUMENTY PDF (logo, nagłówek, stopka, podpisy)
    # =========================================================================

    def _pdf_txt(self, doc, s):
        s = str(s)
        if getattr(doc, "_pl_ok", False):
            return s
        table = str.maketrans("ąćęłńóśźżĄĆĘŁŃÓŚŹŻ", "acelnoszzACELNOSZZ")
        return s.translate(table).encode("latin-1", "replace").decode("latin-1")

    def _pdf_setup_doc(self, title, subtitle=""):
        if not FPDF:
            return None
        font_name, font_bold, pl_ok = "Helvetica", False, False
        font_path = r"C:\Windows\Fonts\arial.ttf"
        font_bold_path = r"C:\Windows\Fonts\arialbd.ttf"
        try:
            if os.path.exists(font_path):
                FPDF_FONT = font_path
                font_name, pl_ok = "ArialPL", True

                class _ProPDF(FPDF):
                    def header(inner):
                        if os.path.exists(LOGO_FILE):
                            try:
                                inner.image(LOGO_FILE, x=10, y=8, w=34)
                            except Exception:
                                pass
                        inner.set_font(inner._font_name, "B" if inner._font_bold else "", 15)
                        inner.set_text_color(0, 85, 164)
                        inner.cell(0, 10, self._pdf_txt(inner, COMPANY_NAME), align="R")
                        inner.ln(11)
                        inner.set_text_color(0, 0, 0)
                        inner.set_font(inner._font_name, "B" if inner._font_bold else "", 13)
                        inner.cell(0, 8, self._pdf_txt(inner, title), align="L")
                        inner.ln()
                        if subtitle:
                            inner.set_font(inner._font_name, "", 9)
                            inner.cell(0, 6, self._pdf_txt(inner, subtitle), align="L")
                            inner.ln()
                        inner.set_draw_color(0, 85, 164)
                        inner.set_line_width(0.5)
                        inner.line(10, inner.get_y() + 1, 200, inner.get_y() + 1)
                        inner.ln(5)

                    def footer(inner):
                        inner.set_y(-15)
                        inner.set_font(inner._font_name, "", 8)
                        inner.set_text_color(130, 130, 130)
                        inner.cell(0, 8, self._pdf_txt(
                            inner, f"{COMPANY_NAME}  |  {datetime.now().strftime('%Y-%m-%d %H:%M')}"), align="L")
                        inner.cell(0, 8, self._pdf_txt(inner, f"Str. {inner.page_no()}/{{nb}}"), align="R")

                new_doc = _ProPDF()
                new_doc.add_font("ArialPL", "", FPDF_FONT)
                if os.path.exists(font_bold_path):
                    try:
                        new_doc.add_font("ArialPL", "B", font_bold_path)
                        font_bold = True
                    except Exception:
                        font_bold = False
                new_doc._font_name = font_name
                new_doc._font_bold = font_bold
                new_doc._pl_ok = pl_ok
                new_doc.alias_nb_pages()
                new_doc.add_page()
                new_doc.set_font(font_name, "", 9)
                return new_doc
        except Exception as e:
            self.log_error(f"PDF init: {e}")
        doc = FPDF()
        doc._font_name, doc._font_bold, doc._pl_ok = "Helvetica", False, False
        doc.alias_nb_pages()
        doc.add_page()
        doc.set_font("Helvetica", "", 9)
        return doc

    def _pdf_signatures(self, doc, titles):
        try:
            if doc.get_y() > 235:
                doc.add_page()
            doc.ln(12)
            y0 = doc.get_y()
            n = max(1, len(titles))
            line_w = (190 - 8 * (n - 1)) / n
            doc.set_font(doc._font_name, "", 9)
            doc.set_text_color(60, 60, 60)
            for i, t in enumerate(titles):
                x = 10 + i * (line_w + 8)
                doc.set_xy(x, y0 + 16)
                doc.cell(line_w, 0, "", border="T")
                doc.set_xy(x, y0 + 18)
                doc.cell(line_w, 5, self._pdf_txt(doc, t), align="C")
            doc.set_text_color(0, 0, 0)
        except Exception as e:
            self.log_error(f"PDF podpisy: {e}")

    def generate_issue_pdf(self):
        sel = self.tree_wydania.selection()
        if not sel:
            return messagebox.showinfo(tr("issuepdf.title"), tr("issuepdf.select"), parent=self)
        vals = self.tree_wydania.item(sel[0], "values")
        doc_id, doc_date = str(vals[0]), str(vals[1])
        pv, fv = str(vals[4]), str(vals[5])
        items = []
        try:
            for r in self._get_historia_rows(force=True):
                if len(r) > 6 and str(r[2]).strip() == doc_id:
                    items.append((str(r[3]), str(r[4]), str(r[5]), self.get_safe_int(r[6])))
        except Exception as e:
            self.log_error(f"PDF wydania (pozycje): {e}")
        if not items:
            items.append((str(vals[2]), str(vals[3]), "-", 1))
        doc = self._pdf_setup_doc(
            tr("issuepdf.doc_title"),
            f"{tr('issuepdf.doc_id')}: {doc_id}    {tr('issuepdf.date')}: {doc_date}    PV/REP: {pv}    FV/REP: {fv}")
        if doc is None:
            return messagebox.showwarning(tr("common.nolib"), tr("issuepdf.need_fpdf"), parent=self)
        doc.set_font(doc._font_name, "", 10)
        doc.cell(0, 7, self._pdf_txt(doc, tr("issuepdf.items", n=len(items))), ln=True)
        doc.ln(2)
        doc.set_font(doc._font_name, "B" if doc._font_bold else "", 9)
        w_cols = [38, 78, 28, 18, 28]
        for h, w in zip((tr("issuepdf.col_code"), tr("issuepdf.col_name"), tr("issuepdf.col_wh"),
                         tr("issuepdf.col_qty"), tr("issuepdf.col_state")), w_cols):
            self._pdf_cell_fit(doc, w, 7, h, 9, bold=True, align="C")
        doc.ln()
        for code, name, wh, qty in items:
            self._pdf_cell_fit(doc, w_cols[0], 7, code, 9)
            self._pdf_cell_fit(doc, w_cols[1], 7, name, 9)
            self._pdf_cell_fit(doc, w_cols[2], 7, wh, 9, align="C")
            self._pdf_cell_fit(doc, w_cols[3], 7, str(qty), 9, align="C")
            self._pdf_cell_fit(doc, w_cols[4], 7, "", 9, align="C")
            doc.ln()
        self._pdf_signatures(doc, [tr("issuepdf.sign_issued_by"), tr("issuepdf.sign_warehouseman"),
                                   tr("issuepdf.sign_boss"), tr("issuepdf.sign_receiver")])
        path = filedialog.asksaveasfilename(
            defaultextension=".pdf", filetypes=[("PDF", "*.pdf")],
            initialfile=f"WZ_{re.sub(r'[^A-Za-z0-9_-]', '_', doc_id)}.pdf")
        if not path:
            return
        try:
            doc.output(path)
        except Exception as e:
            return messagebox.showerror(tr("issuepdf.title"), str(e), parent=self)
        messagebox.showinfo(tr("issuepdf.title"), f"{tr('offer.saved')}:\n{path}", parent=self)

    def export_report_pdf_pro(self):
        cols = [self.report_tree.heading(c)["text"] for c in self.report_tree["columns"]]
        rows = [list(self.report_tree.item(iid, "values")) for iid in self.report_tree.get_children()]
        if not rows:
            return messagebox.showinfo(tr("report.export"), tr("report.nothing"), parent=self)
        title = str(self.lbl_report_info.cget("text"))[:90] or tr("report.pdf_pro")
        doc = self._pdf_setup_doc(title, f"{datetime.now().strftime('%d.%m.%Y %H:%M')} — {len(rows)} {tr('report.items')}")
        if doc is None:
            return messagebox.showwarning(tr("common.nolib"), tr("issuepdf.need_fpdf"), parent=self)
        n = max(1, len(cols))
        w = round(190 / n, 1)
        doc.set_font(doc._font_name, "B" if doc._font_bold else "", 8)
        for h in cols:
            doc.cell(w, 6, self._pdf_txt(doc, h)[:18], border=1, align="C")
        doc.ln()
        doc.set_font(doc._font_name, "", 8)
        for row in rows[:400]:
            for val in row:
                doc.cell(w, 6, self._pdf_txt(doc, str(val))[:20], border=1)
            doc.ln()
        self._pdf_signatures(doc, [tr("issuepdf.sign_prepared"), tr("issuepdf.sign_boss")])
        path = filedialog.asksaveasfilename(
            defaultextension=".pdf", filetypes=[("PDF", "*.pdf")],
            initialfile=f"Raport_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf")
        if not path:
            return
        try:
            doc.output(path)
            self.show_toast(tr("report.export"), path)
        except Exception as e:
            messagebox.showerror(tr("report.export"), str(e), parent=self)

    # =========================================================================
    # OFERTA / KOSZTORYS PDF DLA KLIENTA (WYCIENIARKA)
    # =========================================================================

    def generate_offer_pdf(self):
        items = list(getattr(self, "multi_val_items", []) or [])
        if not items and getattr(self, "calculated_data", None):
            code, cost, net, gross = self.calculated_data
            items = [{"code": code, "name": self.products_db.get(code, {}).get("name", "Wycena"),
                      "qty": 1, "cost": cost, "multi": 0.0, "net": net, "gross": gross}]
        if not items:
            return messagebox.showinfo(tr("offer.title"), tr("offer.no_items"), parent=self)

        win = tb.Toplevel(title=tr("offer.title"))
        win.geometry("430x280")
        win.grab_set()
        var_client = tk.StringVar(value=self.db.get("settings", {}).get("last_offer_client", ""))
        var_repair = tk.StringVar(value="")
        var_days = tk.StringVar(value="14")
        for label_key, var in (("offer.client", var_client), ("offer.repair", var_repair), ("offer.valid_days", var_days)):
            row = tb.Frame(win)
            row.pack(fill="x", padx=14, pady=5)
            tb.Label(row, text=tr(label_key), width=24).pack(side="left")
            tb.Entry(row, textvariable=var).pack(side="left", fill="x", expand=True)

        def _save():
            path = filedialog.asksaveasfilename(
                defaultextension=".pdf", filetypes=[("PDF", "*.pdf")],
                initialfile=f"Oferta_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf")
            if not path:
                return
            doc = self._build_offer_pdf(items, var_client.get().strip(),
                                        var_repair.get().strip(), var_days.get().strip())
            if doc is None:
                return messagebox.showwarning(tr("common.nolib"), tr("issuepdf.need_fpdf"), parent=win)
            try:
                doc.output(path)
            except Exception as e:
                return messagebox.showerror(tr("offer.title"), str(e), parent=win)
            self.db.setdefault("settings", {})["last_offer_client"] = var_client.get().strip()
            save_local_db(self.db)
            win.destroy()
            messagebox.showinfo(tr("offer.title"), f"{tr('offer.saved')}:\n{path}", parent=self)

        btns = tb.Frame(win)
        btns.pack(pady=12)
        tb.Button(btns, text=tr("offer.generate"), command=_save, bootstyle="success").pack(side=tk.LEFT, padx=6)
        tb.Button(btns, text=tr("btn.cancel"), command=win.destroy, bootstyle="secondary-outline").pack(side=tk.LEFT, padx=6)

    def _build_offer_pdf(self, items, client, repair, days):
        doc = self._pdf_setup_doc(tr("offer.doc_title"), tr("offer.doc_subtitle"))
        if doc is None:
            return None
        valid_days = 14
        try:
            if str(days).strip().isdigit():
                valid_days = int(days)
        except Exception:
            pass
        valid_until = (datetime.now() + timedelta(days=valid_days)).strftime("%d.%m.%Y")
        doc.set_font(doc._font_name, "", 10)
        doc.cell(0, 6, self._pdf_txt(doc, f"{tr('offer.client')}: {client or '-'}"), ln=True)
        if repair:
            doc.cell(0, 6, self._pdf_txt(doc, f"{tr('offer.repair')}: {repair}"), ln=True)
        doc.cell(0, 6, self._pdf_txt(doc, f"{tr('offer.valid_until')}: {valid_until}"), ln=True)
        doc.ln(4)
        doc.set_font(doc._font_name, "B" if doc._font_bold else "", 9)
        w_cols = [32, 66, 14, 26, 24, 28]
        for h, w in zip((tr("issuepdf.col_code"), tr("offer.col_name"), tr("offer.col_qty"),
                         tr("offer.col_cost"), tr("offer.col_net"), tr("offer.col_gross")), w_cols):
            doc.cell(w, 7, self._pdf_txt(doc, h), border=1, align="C")
        doc.ln()
        doc.set_font(doc._font_name, "", 9)
        tot_net = tot_gross = 0.0
        for it in items:
            qty = max(1, self.get_safe_int(it.get("qty", 1)))
            net = self.get_safe_float(it.get("net", 0)) * qty
            gross = self.get_safe_float(it.get("gross", 0)) * qty
            tot_net += net
            tot_gross += gross
            doc.cell(w_cols[0], 7, self._pdf_txt(doc, str(it.get("code", ""))[:22]), border=1)
            doc.cell(w_cols[1], 7, self._pdf_txt(doc, str(it.get("name", ""))[:40]), border=1)
            doc.cell(w_cols[2], 7, str(qty), border=1, align="C")
            doc.cell(w_cols[3], 7, f"{self.get_safe_float(it.get('cost', 0)):.2f}", border=1, align="R")
            doc.cell(w_cols[4], 7, f"{net:.2f}", border=1, align="R")
            doc.cell(w_cols[5], 7, f"{gross:.2f}", border=1, align="R")
            doc.ln()
        doc.ln(3)
        doc.set_font(doc._font_name, "B" if doc._font_bold else "", 11)
        doc.cell(0, 7, self._pdf_txt(doc, f"{tr('offer.net_total')}: {tot_net:.2f} PLN"), ln=True, align="R")
        doc.cell(0, 7, self._pdf_txt(doc, f"{tr('offer.gross_total')}: {tot_gross:.2f} PLN"), ln=True, align="R")
        self._pdf_signatures(doc, [tr("offer.sign_issued"), tr("offer.sign_client")])
        return doc

    # =========================================================================
    # ANALIZA ROTACJI ABC
    # =========================================================================

    def report_abc_analysis(self):
        hist = self._get_historia_rows(force=True)
        value_by_code = {}
        for r in hist:
            try:
                typ = str(r[1]).upper()
                if "WYDANIE" not in typ:
                    continue
                code = str(r[3]).strip().upper()
                qty = self.get_safe_int(r[6]) if len(r) > 6 else 0
                if not code or qty <= 0:
                    continue
                cost = self.get_safe_float(self.products_db.get(code, {}).get("cost", 0))
                value_by_code[code] = value_by_code.get(code, 0) + qty * cost
            except Exception:
                continue
        ranked = sorted(value_by_code.items(), key=lambda kv: kv[1], reverse=True)
        total_val = sum(v for _, v in ranked)
        rows_out = []
        cum = 0.0
        for code, val in ranked:
            cum += val
            share = (val / total_val * 100) if total_val else 0.0
            cum_share = (cum / total_val * 100) if total_val else 0.0
            cls = "A" if cum_share <= 80 else ("B" if cum_share <= 95 else "C")
            info = self.products_db.get(code, {})
            stok = self.get_safe_int(info.get("stocks", {}).get("ILOŚĆ_STOK", 0))
            rows_out.append((cls, code, info.get("name", ""), f"{val:,.2f}", f"{share:.1f}%",
                             f"{cum_share:.1f}%", stok))
        for code, info in self.products_db.items():
            if code not in value_by_code:
                stok = self.get_safe_int(info.get("stocks", {}).get("ILOŚĆ_STOK", 0))
                rows_out.append(("C", code, info.get("name", ""), "0.00", "0.0%", "0.0%", stok))
        self._set_report_headers(
            (tr("abc.cls"), tr("shop.col_code"), tr("shop.col_name"), tr("abc.value"),
             tr("abc.share"), tr("abc.cumul"), tr("abc.stok")),
            tr("abc.title"))
        order = {"A": 0, "B": 1, "C": 2}
        for r in sorted(rows_out, key=lambda x: (order.get(x[0], 9), -self._safe_float(x[3]))):
            self.report_tree.insert("", tk.END, values=r)
        counts = {c: sum(1 for r in rows_out if r[0] == c) for c in "ABC"}
        self.lbl_report_info.config(
            text=f"{tr('abc.title')} — A: {counts['A']} | B: {counts['B']} | C: {counts['C']}")

    # =========================================================================
    # QR NA ETYKIECIE (BROTHER QL-600)
    # =========================================================================

    def _paste_qr_on_label(self, img, kod, loc_txt, zamiennik="", size=None, ox=0, oy=0):
        if qrcode is None or img is None:
            return
        try:
            payload = json.dumps({
                "kod": kod,
                "zamiennik": str(zamiennik or ""),
                "lokalizacja": loc_txt or "",
            }, ensure_ascii=False)
            qr = qrcode.QRCode(box_size=6, border=2)
            qr.add_data(payload)
            qr.make(fit=True)
            qr_img = qr.make_image(fill_color="black", back_color="white").convert("RGB")
            side = max(120, min(240, int(size) if size else 230))
            qr_img = qr_img.resize((side, side))
            img.paste(qr_img, (int(img.width - side - 20 + ox), int(30 + oy)))
        except Exception as e:
            self.log_error(f"QR na etykiecie: {e}")


    # =========================================================================
    # RAPORT REMANENTOWY

    # =========================================================================
    # RAPORT REMANENTOWY PDF — SEKCJE A-F (stok / magazyn / S2I3 / SPR / podsumowanie / podpisy)
    # =========================================================================
    def _pdf_parse_dt(self, raw):
        s = str(raw or "").strip()
        for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
            try:
                return datetime.strptime(s[:len(datetime.now().strftime(fmt))], fmt)
            except Exception:
                continue
        return None

    def _choose_finished_session(self):
        sessions = sorted(self.get_finished_sessions(), key=lambda s: s.get("updated_at", ""), reverse=True)
        if not sessions:
            messagebox.showinfo("Raport remanentowy", "Brak zako\u0144czonych sesji remanentowych do raportu.")
            return None
        if len(sessions) == 1:
            return sessions[0]["id"]
        win = tb.Toplevel(self)
        win.title("Wybierz sesj\u0119 remanentow\u0105")
        win.geometry("640x380")
        tb.Label(win, text="Zako\u0144czone sesje remanentowe:", font=("Segoe UI", 10, "bold")).pack(anchor="w", padx=12, pady=(12, 4))
        lb = tk.Listbox(win, font=("Segoe UI", 10))
        lb.pack(fill=tk.BOTH, expand=True, padx=12, pady=4)
        for s in sessions:
            lb.insert(tk.END, f"{s['id']}  |  {s.get('title', '')}  |  {s.get('updated_at', '')}")
        lb.selection_set(0)
        result = {"sess_id": None}

        def ok():
            sel = lb.curselection()
            if sel:
                result["sess_id"] = sessions[sel[0]]["id"]
            win.destroy()

        tb.Button(win, text="Generuj raport PDF", command=ok, bootstyle="success").pack(pady=8)
        lb.bind("<Double-1>", lambda e: ok())
        win.transient(self)
        win.grab_set()
        win.wait_window()
        return result["sess_id"]

    def _pdf_cell_fit(self, doc, w, h, txt, size, bold=False, align="L", border=1, min_size=4.0):
        """Rysuje komorkę z fontem dopasowanym do szerokości (bez ucinania tekstu,
        o ile da się zmieścić zmniejszając font; ostatecznie skraca z '...')."""
        txt = self._pdf_txt(doc, txt)
        size = max(min_size, float(size))
        bold_flag = "B" if bold and doc._font_bold else ""
        doc.set_font(doc._font_name, bold_flag, size)
        try:
            while size > min_size and doc.get_string_width(txt) > (w - 2):
                size -= 0.25
                doc.set_font(doc._font_name, bold_flag, size)
            if doc.get_string_width(txt) > (w - 2):
                while len(txt) > 1 and doc.get_string_width(txt + "...") > (w - 2):
                    txt = txt[:-1]
                txt += "..."
        except Exception:
            doc.set_font(doc._font_name, bold_flag, size)
        doc.cell(w, h, txt, border=border, align=align)

    def _pdf_table(self, doc, headers, widths, rows, font_size=7.5, align_map=None):
        if doc.get_y() > 262:
            doc.add_page()
        for h, w in zip(headers, widths):
            self._pdf_cell_fit(doc, w, 5.5, h, font_size, bold=True, align="C")
        doc.ln()
        for r in rows:
            if doc.get_y() > 270:
                doc.add_page()
                for h, w in zip(headers, widths):
                    self._pdf_cell_fit(doc, w, 5.5, h, font_size, bold=True, align="C")
                doc.ln()
            for i, (val, w) in enumerate(zip(r, widths)):
                al = (align_map or {}).get(i, "L")
                self._pdf_cell_fit(doc, w, 5.5, val, font_size, align=al)
            doc.ln()

    def _pdf_section(self, doc, title):
        if doc.get_y() > 240:
            doc.add_page()
        doc.ln(3)
        doc.set_font(doc._font_name, "B" if doc._font_bold else "", 11)
        doc.set_text_color(0, 85, 164)
        doc.cell(0, 7, self._pdf_txt(doc, title), ln=True)
        doc.set_text_color(0, 0, 0)
        doc.set_draw_color(0, 85, 164)
        doc.set_line_width(0.3)
        doc.line(10, doc.get_y(), 200, doc.get_y())
        doc.ln(2)

    def _collect_issued_since(self, wh_key, since_dt):
        rows = []
        short = WAREHOUSES.get(wh_key, {}).get("short", "")
        for r in self._get_historia_rows(force=True):
            if len(r) < 7 or str(r[1]).strip().upper() != "WYDANIE":
                continue
            mag_raw = str(r[5]).strip()
            if mag_raw not in (wh_key, short):
                continue
            dt = self._pdf_parse_dt(r[0])
            if since_dt and dt and dt < since_dt:
                continue
            rows.append((str(r[0])[:16], str(r[2]), str(r[3]), str(r[4]), str(r[6])))
        rows.sort(key=lambda x: x[0], reverse=True)
        return rows

    def _warehouse_substitute_rows(self, wh_key):
        rows = []
        for code, info in self.products_db.items():
            qty = self.get_safe_int(info.get("stocks", {}).get(wh_key, 0))
            if qty <= 0:
                continue
            subs = []
            for alt in info.get("alts", []) or []:
                subs.append(alt)
            for s in self._get_substitutes(code):
                if s.get("code") and s["code"] not in subs:
                    subs.append(s["code"])
            if subs:
                rows.append((code, info.get("name", ""), ", ".join(subs[:6])))
        rows.sort(key=lambda x: x[0])
        return rows

    def generate_remanent_pdf_report(self, sess_id=None):
        if not FPDF:
            return messagebox.showwarning("Raport PDF", "Zainstaluj bibliotek\u0119 fpdf2 (pip install fpdf2), aby generowa\u0107 PDF.")
        if sess_id is None:
            sess_id = self._choose_finished_session()
        if not sess_id:
            return
        sess = self.db.get("remanent_sessions", {}).get(sess_id)
        if not sess:
            return messagebox.showerror("Raport remanentowy", f"Nie znaleziono sesji {sess_id}.")

        finished = sorted(self.get_finished_sessions(), key=lambda s: s.get("updated_at", ""))
        idx = next((i for i, s in enumerate(finished) if s.get("id") == sess_id), None)
        prev_sess = finished[idx - 1] if (idx is not None and idx > 0) else None
        end_dt = self._pdf_parse_dt(sess.get("updated_at", ""))

        doc = self._pdf_setup_doc(
            "Raport remanentowy",
            f"Sesja: {sess_id}  |  {sess.get('title', '')}  |  zako\u0144czono: {sess.get('updated_at', '')}  |  "
            f"poprzedni remanent: {prev_sess.get('id', 'brak') if prev_sess else 'brak danych'}")
        if doc is None:
            return messagebox.showwarning("Raport PDF", "Brak biblioteki fpdf2.")

        section_letters = {"ILO\u015a\u0106_STOK": "A", "ILO\u015a\u0106_MAGAZYN": "B", "ILO\u015a\u0106_S2I3": "C", "ILO\u015a\u0106_SPR": "D"}
        wh_titles = {"ILO\u015a\u0106_STOK": "RAPORT STOKU", "ILO\u015a\u0106_MAGAZYN": "RAPORT MAGAZYNU",
                     "ILO\u015a\u0106_S2I3": "RAPORT S2I3", "ILO\u015a\u0106_SPR": "RAPORT SPR"}
        summary = {}

        report_whs = list(WAREHOUSES.keys())
        for wh_key in report_whs:
            letter = section_letters.get(wh_key, "")
            self._pdf_section(doc, f"{letter}) {wh_titles.get(wh_key, wh_key)}")
            wh_short = WAREHOUSES[wh_key]["short"]
            items = []
            for code, info in self.products_db.items():
                qty = self.get_safe_int(info.get("stocks", {}).get(wh_key, 0))
                if qty > 0:
                    items.append((code, info.get("name", ""), qty, info.get("cost", 0.0) or 0.0, info.get("locations", {})))
            items.sort(key=lambda x: x[0])
            total_qty = sum(i[2] for i in items)
            total_val = sum(i[2] * i[3] for i in items)

            # 1. Por\u00f3wnanie z poprzednim stanem
            prev_scans = (prev_sess or {}).get("scans", {}).get(wh_key, {}) if prev_sess else {}
            diff_rows = []
            codes_cmp = set(prev_scans.keys())
            for code, name, qty, _c, _l in items:
                codes_cmp.add(code)
            for code in sorted(codes_cmp):
                info = self.products_db.get(code, {})
                cur_q = self.get_safe_int(info.get("stocks", {}).get(wh_key, 0))
                prev_q = self.get_safe_int(prev_scans.get(code, 0))
                if prev_q != cur_q:
                    diff_rows.append((code, info.get("name", ""), prev_q, cur_q, cur_q - prev_q))
            diff_rows.sort(key=lambda r: abs(r[4]), reverse=True)
            if prev_sess:
                doc.set_font(doc._font_name, "B" if doc._font_bold else "", 9)
                doc.cell(0, 6, self._pdf_txt(doc, f"Por\u00f3wnanie z poprzednim remanentem ({len(diff_rows)} r\u00f3\u017cnic):"), ln=True)
                self._pdf_table(doc, ["Kod", "Nazwa", "Poprzednio", "Obecnie", "R\u00f3\u017cnica"], [36, 92, 22, 22, 18],
                                [(c, n[:45], p, k, f"{d:+d}") for c, n, p, k, d in diff_rows[:250]],
                                align_map={2: "C", 3: "C", 4: "C"})
            else:
                doc.set_font(doc._font_name, "", 8)
                doc.cell(0, 5, self._pdf_txt(doc, "Brak poprzedniej sesji do por\u00f3wnania."), ln=True)

            # 2. (STOK) Por\u00f3wnanie posiadanych z wymaganymi + lista brak\u00f3w
            shortage_rows = []
            if wh_key == "ILO\u015a\u0106_STOK":
                doc.set_font(doc._font_name, "B" if doc._font_bold else "", 9)
                doc.cell(0, 6, self._pdf_txt(doc, "Posiadane vs wymagane (lista brak\u00f3w):"), ln=True)
                for code, name, qty, cost, _l in items:
                    req = self.get_safe_int(self.stok_wymagane_dict.get(code, self.stock_limits.get(code, {}).get("ILO\u015a\u0106_STOK", 0)))
                    if req > 0 and qty < req:
                        shortage_rows.append((code, name[:45], qty, req, req - qty, (req - qty) * cost))
                shortage_rows.sort(key=lambda r: r[5], reverse=True)
                self._pdf_table(doc, ["Kod", "Nazwa", "Stan", "Wymagane", "Brak", "Warto\u015b\u0107 braku [PLN]"],
                                [36, 78, 16, 20, 14, 26],
                                [(c, n, s, wq, b, f"{v:.2f}") for c, n, s, wq, b, v in shortage_rows[:250]],
                                align_map={2: "C", 3: "C", 4: "C", 5: "R"})
                if not shortage_rows:
                    doc.set_font(doc._font_name, "", 8)
                    doc.cell(0, 5, self._pdf_txt(doc, "Brak brak\u00f3w \u2014 wszystkie pozycje z wymaganym minimum s\u0105 na stanie."), ln=True)

            # 3. Lista wszystkiego co na magazynie
            doc.set_font(doc._font_name, "B" if doc._font_bold else "", 9)
            doc.cell(0, 6, self._pdf_txt(doc, f"Stan obecny \u2014 wszystko co na {wh_short} ({len(items)} pozycji, {total_qty} szt.):"), ln=True)
            self._pdf_table(doc, ["Kod", "Nazwa", f"Ilo\u015b\u0107 ({wh_short})", "Lokalizacja", "Cena [PLN]", "Warto\u015b\u0107 [PLN]"],
                            [36, 72, 16, 30, 18, 18],
                            [(c, n, q, self._format_locations_display(l, [wh_key])[:16], f"{ct:.2f}", f"{q * ct:.2f}")
                             for c, n, q, ct, l in items[:400]],
                            align_map={2: "C", 4: "R", 5: "R"})

            # 4. Wydania od ostatniego remanentu
            issued = self._collect_issued_since(wh_key, end_dt)
            doc.set_font(doc._font_name, "B" if doc._font_bold else "", 9)
            doc.cell(0, 6, self._pdf_txt(doc, f"Wydania z {wh_short} od ostatniego remanentu ({len(issued)} poz.):"), ln=True)
            if issued:
                self._pdf_table(doc, ["Data", "Dokument", "Kod", "Nazwa", "Ilo\u015b\u0107"], [28, 26, 38, 80, 18],
                                [(d, docid, c, n[:44], q) for d, docid, c, n, q in issued[:300]],
                                align_map={4: "C"})
            else:
                doc.set_font(doc._font_name, "", 8)
                doc.cell(0, 5, self._pdf_txt(doc, "Brak wyda\u0144 w tym okresie."), ln=True)

            # 5. Cz\u0119\u015bci z zamiennikami (STOK / MAG / S2I3)
            if wh_key != "ILO\u015a\u0106_SPR":
                sub_rows = self._warehouse_substitute_rows(wh_key)
                doc.set_font(doc._font_name, "B" if doc._font_bold else "", 9)
                doc.cell(0, 6, self._pdf_txt(doc, f"Cz\u0119\u015bci z zamiennikami na {wh_short} ({len(sub_rows)} poz.):"), ln=True)
                if sub_rows:
                    self._pdf_table(doc, ["Kod", "Nazwa", "Numery zamiennne / zamienniki"], [36, 72, 82],
                                    [(c, n[:40], z) for c, n, z in sub_rows[:200]])
                else:
                    doc.set_font(doc._font_name, "", 8)
                    doc.cell(0, 5, self._pdf_txt(doc, "Brak pozycji z przypisanymi zamiennikami."), ln=True)

            summary[wh_key] = {
                "positions": len(items), "qty": total_qty, "value": total_val,
                "shortages": len(shortage_rows), "shortage_value": sum(r[5] for r in shortage_rows),
                "diffs": len(diff_rows) if prev_sess else None,
                "issued": len(issued),
            }

        # E) Podsumowanie
        self._pdf_section(doc, "E) PODSUMOWANIE")
        sum_rows = []
        for wh_key, d in summary.items():
            row = [
                WAREHOUSES[wh_key]["short"],
                d["positions"], d["qty"], f"{d['value']:.2f}",
                (f"{d['diffs']}" if d["diffs"] is not None else "brak danych"),
                d["issued"],
                (f"{d['shortages']} ({d['shortage_value']:.2f} PLN)" if wh_key == "ILO\u015a\u0106_STOK" else "-"),
            ]
            sum_rows.append(row)
        self._pdf_table(doc, ["Magazyn", "Pozycje", "Sztuki", "Warto\u015b\u0107 [PLN]", "R\u00f3\u017cnice vs poprzedni", "Wydania od remanentu", "Braki (warto\u015b\u0107)"],
                        [20, 18, 18, 28, 38, 36, 32], sum_rows,
                        align_map={1: "C", 2: "C", 3: "R", 4: "C", 5: "C", 6: "C"})
        doc.ln(2)
        doc.set_font(doc._font_name, "", 8)
        doc.cell(0, 5, self._pdf_txt(
            doc, f"Wygenerowano: {datetime.now().strftime('%Y-%m-%d %H:%M')}  |  Sesja: {sess_id}  |  "
                 f"Operator: {self.get_operator_signature()}"), ln=True)

        # F) Miejsca na podpisy
        self._pdf_signatures(doc, [
            "Osoba robi\u0105ca remanent",
            "Szef",
            "Osoba zamawiaj\u0105ca brakuj\u0105ce cz\u0119\u015bci",
        ])

        path = filedialog.asksaveasfilename(
            defaultextension=".pdf", filetypes=[("PDF", "*.pdf")],
            initialfile=f"Raport_Remanent_{re.sub(r'[^A-Za-z0-9_-]', '_', sess_id)}.pdf")
        if not path:
            return
        try:
            doc.output(path)
            self.show_toast("Raport remanentowy", f"Zapisano: {path}", "success")
        except Exception as e:
            messagebox.showerror("Raport remanentowy", str(e), parent=self)

# =============================================================================
# MODUŁ F-GAZY (port aplikacji fgaz.py jako zakładka)
# Baza: refrigerant_compliance.db (SQLite). Chmura: TEN SAM arkusz Google
# Sheets co reszta programu (SHEET_ID); brakujące arkusze/kolumny są
# tworzone automatycznie przy pierwszej synchronizacji.
# =============================================================================
FGAZ_DB_FILE = os.path.join(APP_DIR, "refrigerant_compliance.db")

FGAZ_SHEETS = {
    "Czynniki": ["name", "formula", "gwp", "flammability", "boiling_point",
                 "critical_point", "press_4c", "press_40c"],
    "Butle": ["id", "gas_name", "status", "capacity_kg", "current_weight_kg",
              "tare_weight_kg", "type_pool", "vendor", "last_update"],
    "Ksiega_Operacji": ["id", "timestamp", "operator", "action_type", "cylinder_id",
                        "gas_name", "weight_delta", "co2_eq_delta", "client_details",
                        "device_sn", "notes"],
    "Szablony_FGaz": ["id", "template_name", "client_details", "device_model", "device_sn"],
    "Audyt_FGaz": ["id", "timestamp", "user", "table_affected", "action", "details"],
}

FGAZ_TABLES = {
    "Czynniki": ("gases", "name", FGAZ_SHEETS["Czynniki"], False),
    "Butle": ("cylinders", "id", FGAZ_SHEETS["Butle"], False),
    "Ksiega_Operacji": ("operations_log", "id", FGAZ_SHEETS["Ksiega_Operacji"], True),
    "Szablony_FGaz": ("quick_templates", "id", FGAZ_SHEETS["Szablony_FGaz"], False),
}


class FGazPanel:
    """Pełna aplikacja F-GAZ osadzona w zakładce systemu magazynowego."""

    AUTO_SYNC_MS = 30000

    def __init__(self, app, parent):
        self.app = app
        self.parent = parent
        self.db_name = FGAZ_DB_FILE
        self.current_operator = app.current_user or app.get_operator_signature()
        self.sync_enabled = True
        self.last_sync_status = "Oczekiwanie..."
        self._sync_lock = threading.Lock()
        self._periodic_sync_job = None

        self.init_database()
        self.seed_database()
        self._build_ui()
        self.refresh_all()
        self.trigger_background_sync()
        self._schedule_periodic_sync()
        self._log_audit("SYSTEM", "START", "Moduł F-GAZ uruchomiony")

    # ------------------------------------------------------------- baza danych
    def get_db(self):
        conn = sqlite3.connect(self.db_name)
        conn.row_factory = sqlite3.Row
        return conn

    def init_database(self):
        with closing(self.get_db()) as conn:
            conn.execute("""CREATE TABLE IF NOT EXISTS gases (
                name TEXT PRIMARY KEY, formula TEXT, gwp INTEGER, flammability TEXT,
                boiling_point REAL, critical_point REAL, press_4c REAL, press_40c REAL)""")
            conn.execute("""CREATE TABLE IF NOT EXISTS cylinders (
                id TEXT PRIMARY KEY, gas_name TEXT, status TEXT,
                capacity_kg REAL, current_weight_kg REAL, tare_weight_kg REAL,
                type_pool TEXT, vendor TEXT, last_update TEXT)""")
            conn.execute("""CREATE TABLE IF NOT EXISTS operations_log (
                id INTEGER PRIMARY KEY AUTOINCREMENT, timestamp TEXT, operator TEXT,
                action_type TEXT, cylinder_id TEXT, gas_name TEXT, weight_delta REAL,
                co2_eq_delta REAL, client_details TEXT, device_sn TEXT, notes TEXT)""")
            conn.execute("""CREATE TABLE IF NOT EXISTS quick_templates (
                id INTEGER PRIMARY KEY AUTOINCREMENT, template_name TEXT,
                client_details TEXT, device_model TEXT, device_sn TEXT)""")
            conn.execute("""CREATE TABLE IF NOT EXISTS audit_trail (
                id INTEGER PRIMARY KEY AUTOINCREMENT, timestamp TEXT,
                user TEXT, table_affected TEXT, action TEXT, details TEXT)""")

    def seed_database(self):
        gases = [
            ("R-32", "CH2F2", 675, "A2L", -51.7, 78.1, 8.1, 24.3),
            ("R-410A", "R-32/R-125", 2088, "A1", -48.5, 71.4, 8.9, 24.2),
            ("R-290", "C3H8", 3, "A3", -42.1, 96.7, 5.3, 13.7),
            ("R-134a", "CH2FCF3", 1430, "A1", -26.3, 101.1, 2.4, 9.1),
        ]
        with closing(self.get_db()) as conn:
            for g in gases:
                conn.execute("INSERT OR IGNORE INTO gases VALUES (?,?,?,?,?,?,?,?)", g)

    def _log_audit(self, table, action, details):
        ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with closing(self.get_db()) as conn:
            conn.execute(
                "INSERT INTO audit_trail (timestamp, user, table_affected, action, details) VALUES (?,?,?,?,?)",
                (ts, self.app.current_user or "system", table, action, details))
            conn.commit()

    # ------------------------------------------------------------- synchronizacja
    def _ensure_sheets(self):
        """Tworzy brakujace arkusze FGaz i uzupelnia naglowki.
        Dopasowanie arkuszy jest case-insensitive (np. istniejacy "BUTLE" zostaje
        uzyty dla "Butle" zamiast proby tworzenia duplikatu). Naglowki NIE sa
        nadpisywane pozycyjnie - brakujace sa dokladane za ostatnia kolumna,
        zeby nie zniszczyc starych danych. Zwraca {tytul_fgaz: Worksheet}."""
        sp = self.app.spreadsheet
        if sp is None:
            return {}

        def refresh_existing():
            mapping = {}
            for ws in self.app.gw.retry(sp.worksheets):
                mapping[str(ws.title).strip().casefold()] = ws
            return mapping

        try:
            existing = refresh_existing()
        except Exception as e:
            self.app.log_error(f"FGaz lista arkuszy: {e}")
            return {}

        resolved = {}
        for title, headers in FGAZ_SHEETS.items():
            key = title.strip().casefold()
            ws = existing.get(key)
            if ws is None:
                try:
                    ws = self.app.gw.retry(sp.add_worksheet, title=title,
                                           rows=200, cols=max(10, len(headers)))
                    self.app.gw.append_row(ws, headers)
                    resolved[title] = ws
                    continue
                except Exception as e:
                    err_txt = str(e)
                    if "już istnieje" in err_txt or "already exist" in err_txt.lower():
                        try:
                            existing = refresh_existing()
                            ws = existing.get(key)
                        except Exception:
                            ws = None
                        if ws is None:
                            self.app.log_error(f"FGaz: arkusz {title} istnieje, ale nie widoczny: {e}")
                            continue
                    else:
                        self.app.log_error(f"FGaz: tworzenie arkusza {title}: {e}")
                        continue
            resolved[title] = ws
            try:
                header_row = self.app.gw.retry(ws.row_values, 1)
            except Exception as e:
                self.app.log_error(f"FGaz odczyt naglowkow {title}: {e}")
                header_row = []
            present = [str(h).strip() for h in header_row]
            present_cf = {h.casefold() for h in present if h}
            missing = [h for h in headers if h.casefold() not in present_cf]
            if missing:
                start = len(present) + 1
                while start > 1 and present[start - 2] == "":
                    start -= 1
                try:
                    rng = self.app.gspread_a1(start, 1)
                    self.app.gw.update_ranges(ws, [{"range": rng, "values": [missing]}],
                                              value_input_option="RAW")
                except Exception as e:
                    self.app.log_error(f"FGaz nagłówki {title}: {e}")
        return resolved

    def sync_now(self):
        """Synchronizacja dwukierunkowa SQLite <-> Google Sheets (ten sam plik)."""
        if not (self.app.is_online and self.app.spreadsheet):
            self.last_sync_status = "Offline — praca lokalna"
            return
        if not self._sync_lock.acquire(blocking=False):
            self.last_sync_status = "Poprzednia synchronizacja w toku..."
            return
        try:
            resolved = self._ensure_sheets()
            changes = False
            for sheet_title, (table, pk, cols, append_only) in FGAZ_TABLES.items():
                try:
                    ws = resolved.get(sheet_title)
                    if ws is None:
                        raise RuntimeError("arkusz niedostepny (blad tworzenia/dopasowania)")
                    rows = self.app.gw.get_all_values(ws)
                except Exception as e:
                    self.app.log_error(f"FGaz sync {sheet_title}: {e}")
                    continue
                header = rows[0] if rows else cols
                remote = {}
                for r in rows[1:]:
                    if not r or not str(r[0]).strip():
                        continue
                    rec = {}
                    for i, h in enumerate(header):
                        if i < len(r):
                            rec[h] = r[i]
                    remote[str(rec.get(pk, "")).strip()] = rec

                with closing(self.get_db()) as conn:
                    local_rows = conn.execute(f"SELECT * FROM {table}").fetchall()
                    local = {str(dict(r)[pk]): dict(r) for r in local_rows}

                header_now = header if header and header[0] else cols
                for key, rec in remote.items():
                    if not key or key not in local:
                        with closing(self.get_db()) as conn:
                            insert_cols = [c for c in header_now]
                            vals = []
                            for c in insert_cols:
                                v = rec.get(c, "")
                                vals.append(self._cast(table, c, v))
                            if insert_cols and str(vals[0]).strip():
                                ph = ",".join(["?"] * len(insert_cols))
                                try:
                                    with closing(self.get_db()) as conn:
                                        conn.execute(
                                            f"INSERT OR IGNORE INTO {table} ({','.join(insert_cols)}) VALUES ({ph})", vals)
                                        conn.commit()
                                    changes = True
                                except sqlite3.Error as e:
                                    self.app.log_error(f"FGaz pull {sheet_title}: {e}")
                for key, rec in local.items():
                    if key not in remote:
                        row_vals = []
                        for c in header_now:
                            v = rec.get(c, "")
                            if isinstance(v, float):
                                v = f"{v:.4f}".rstrip("0").rstrip(".")
                            row_vals.append("" if v is None else str(v))
                        while len(row_vals) < len(header_now):
                            row_vals.append("")
                        if append_only and self._sheet_has_row(ws, str(rec.get(pk, ""))):
                            continue
                        try:
                            self.app.gw.append_row(ws, row_vals)
                            changes = True
                        except Exception as e:
                            self.app.log_error(f"FGaz push {sheet_title}: {e}")
                self._sync_updates(ws, sheet_title, table, pk, header_now, remote, local)
            self.last_sync_status = f"OK ({datetime.now().strftime('%H:%M:%S')})"
            if changes:
                self.app._ui_after(0, self.refresh_all)
        except Exception as e:
            self.last_sync_status = f"Błąd: {e}"
            self.app.log_error(f"FGaz sync: {e}")
        finally:
            self._sync_lock.release()

    def _sheet_has_row(self, ws, pk_value) -> bool:
        try:
            with self.app.gsheets_lock:
                rows = self.app.gw.get_all_values(ws)
        except Exception as e:
            self.app.log_error(f"FGaz odczyt {getattr(ws, 'title', '?')}: {e}")
            raise
        for r in rows[1:]:
            if r and str(r[0]).strip() == str(pk_value).strip():
                return True
        return False

    def _cast(self, table, col, val):
        try:
            if col in ("gwp",):
                return int(float(val)) if str(val).strip() else 0
            if col in ("capacity_kg", "current_weight_kg", "tare_weight_kg",
                       "boiling_point", "critical_point", "press_4c", "press_40c",
                       "weight_delta", "co2_eq_delta"):
                return float(str(val).replace(",", ".")) if str(val).strip() else 0.0
        except (ValueError, TypeError):
            pass
        return val

    def _sync_updates(self, ws, sheet_title, table, pk, header, remote, local):
        """Aktualizacja zmienionych lokalnie rekordów (update po pk)."""
        with self.app.gsheets_lock:
            rows = self.app.gw.get_all_values(ws)
        col_of = {h: i + 1 for i, h in enumerate(header)}
        for key, rec in local.items():
            if key not in remote:
                continue
            rref = remote[key]
            diff = []
            for c in header:
                lv = rec.get(c, "")
                rv = rref.get(c, "")
                lvs = f"{lv:.4f}".rstrip("0").rstrip(".") if isinstance(lv, float) else ("" if lv is None else str(lv))
                rvs = "" if rv is None else str(rv).strip()
                if lvs != rvs and rvs != "":
                    diff.append((col_of.get(c), lvs))
            for col_idx, val in diff:
                row_no = None
                for i, r in enumerate(rows[1:], start=2):
                    if r and str(r[0]).strip() == str(key).strip():
                        row_no = i
                        break
                if row_no and col_idx:
                    try:
                        self.app.gw.update_cell(ws, row_no, col_idx, val)
                    except Exception as e:
                        self.app.log_error(f"FGaz update {sheet_title} {key}: {e}")

    def trigger_background_sync(self):
        if not self.sync_enabled:
            return
        def _worker():
            self.sync_now()
            self.app._ui_after(0, lambda: self.lbl_sync.config(text=f"Status: {self.last_sync_status}"))
        threading.Thread(target=_worker, daemon=True).start()

    def _schedule_periodic_sync(self):
        self._periodic_sync_job = None
        if self.app.closing or getattr(self.parent, "closing", False):
            return
        if self.sync_enabled:
            self.trigger_background_sync()
        try:
            if not self.app.closing and not getattr(self.parent, "closing", False):
                self._periodic_sync_job = self.parent.after(
                    self.AUTO_SYNC_MS, self._schedule_periodic_sync)
        except Exception:
            self._periodic_sync_job = None

    # ------------------------------------------------------------- UI
    def _build_ui(self):
        bar = tb.Frame(self.parent, padding=4)
        bar.pack(fill=tk.X)
        self.var_sync_enabled = tk.BooleanVar(value=True)
        tb.Checkbutton(bar, text="Synchronizacja Google Sheets (F-Gazy) WŁĄCZONA",
                       variable=self.var_sync_enabled, command=self._toggle_sync,
                       bootstyle="info-round-toggle").pack(side=tk.LEFT)
        self.lbl_sync = tb.Label(bar, text="Status: Oczekiwanie...", bootstyle="warning")
        self.lbl_sync.pack(side=tk.LEFT, padx=12)
        tb.Button(bar, text="Synchronizuj teraz", command=self.trigger_background_sync,
                  bootstyle="info-outline").pack(side=tk.RIGHT, padx=4)
        tb.Button(bar, text="Eksport Excel", command=self.export_excel, bootstyle="success-outline").pack(side=tk.RIGHT, padx=4)
        tb.Button(bar, text="Raport UE 2024/573", command=self.export_eu_report, bootstyle="secondary-outline").pack(side=tk.RIGHT, padx=4)

        self.nb = tb.Notebook(self.parent, bootstyle="secondary")
        self.nb.pack(fill=tk.BOTH, expand=True)

        self.t1 = tb.Frame(self.nb, padding=8)
        self.t2 = tb.Frame(self.nb, padding=8)
        self.t3 = tb.Frame(self.nb, padding=8)
        self.t4 = tb.Frame(self.nb, padding=8)
        self.t5 = tb.Frame(self.nb, padding=8)
        self.nb.add(self.t1, text=" 1. Przyjęcie butli ")
        self.nb.add(self.t2, text=" 2. Operacje terenowe ")
        self.nb.add(self.t3, text=" 3. Ewidencja butli ")
        self.nb.add(self.t4, text=" 4. Księga F-Gaz i audyt ")
        self.nb.add(self.t5, text=" 5. Narzędzia i szablony ")

        self._build_tab_intake()
        self._build_tab_field()
        self._build_tab_registry()
        self._build_tab_ledger()
        self._build_tab_tools()

    def _toggle_sync(self):
        self.sync_enabled = self.var_sync_enabled.get()
        self.lbl_sync.config(text="Status: Wznawianie..." if self.sync_enabled else "Status: WSTRZYMANA (offline)")

    # --- zakładka 1: przyjęcie butli ---
    def _build_tab_intake(self):
        f = tb.Labelframe(self.t1, text=" Nowa butla (chain of custody) ", padding=10)
        f.pack(fill=tk.X)
        self.intake_vars = {}
        fields = [("id", "ID butli (np. BUT-001):"), ("gas_name", "Czynnik:"),
                  ("capacity_kg", "Pojemność [kg]:"), ("tare_weight_kg", "Tara [kg]:"),
                  ("initial_weight_kg", "Masa brutto przy przyjęciu [kg]:"),
                  ("type_pool", "Pula (własna/klient):"), ("vendor", "Dostawca:")]
        for i, (key, lbl) in enumerate(fields):
            tb.Label(f, text=lbl).grid(row=i // 2, column=(i % 2) * 2, sticky="w", padx=6, pady=3)
            var = tk.StringVar()
            self.intake_vars[key] = var
            tb.Entry(f, textvariable=var, width=26).grid(row=i // 2, column=(i % 2) * 2 + 1, padx=6, pady=3)
        with closing(self.get_db()) as conn:
            gases = [r["name"] for r in conn.execute("SELECT name FROM gases ORDER BY name")]
        self.intake_vars["gas_name"].set(gases[0] if gases else "")
        cb = tb.Combobox(f, textvariable=self.intake_vars["gas_name"], values=gases, width=24)
        cb.grid(row=1, column=3, padx=6, pady=3)
        tb.Button(self.t1, text="PRZYJMIJ BUTLĘ", command=self.save_new_cylinder,
                  bootstyle="success").pack(pady=10)

    def save_new_cylinder(self):
        v = {k: var.get().strip() for k, var in self.intake_vars.items()}
        if not v["id"] or not v["gas_name"]:
            messagebox.showwarning("F-GAZ", "ID butli i czynnik są wymagane.", parent=self.parent)
            return
        try:
            capacity = float(str(v["capacity_kg"]).replace(",", ".") or 0)
            tare = float(str(v["tare_weight_kg"]).replace(",", ".") or 0)
            initial = float(str(v["initial_weight_kg"]).replace(",", ".") or 0)
        except ValueError:
            messagebox.showwarning("F-GAZ", "Pojemność, tara i masa muszą być liczbami.", parent=self.parent)
            return
        ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with closing(self.get_db()) as conn:
            conn.execute("""INSERT OR REPLACE INTO cylinders
                            (id, gas_name, status, capacity_kg, current_weight_kg, tare_weight_kg,
                             type_pool, vendor, last_update) VALUES (?,?,?,?,?,?,?,?,?)""",
                         (v["id"], v["gas_name"], "PEŁNA", capacity, initial, tare,
                          v["type_pool"] or "własna", v["vendor"], ts))
            conn.commit()
        self._log_audit("cylinders", "INSERT", f"{v['id']} ({v['gas_name']}, {initial} kg)")
        with closing(self.get_db()) as conn:
            conn.execute("""INSERT INTO operations_log (timestamp, operator, action_type, cylinder_id,
                            gas_name, weight_delta, co2_eq_delta, client_details, device_sn, notes)
                            VALUES (?,?,?,?,?,?,?,?,?,?)""",
                         (ts, self.current_operator, "PRZYJECIE", v["id"], v["gas_name"],
                          initial, 0.0, v["vendor"], "", "Przyjęcie nowej butli"))
            conn.commit()
        self.app.log_operation("FGAZ_PRZYJECIE_BUTLI", f"{v['id']} | {v['gas_name']} | {initial} kg")
        self.trigger_background_sync()
        self.refresh_all()
        messagebox.showinfo("F-GAZ", f"Butla {v['id']} przyjęta.", parent=self.parent)

    # --- zakładka 2: operacje terenowe ---
    def _build_tab_field(self):
        f = tb.Labelframe(self.t2, text=" Operacja terenowa (pobór / odzysk / uzupełnienie) ", padding=10)
        f.pack(fill=tk.X)
        self.field_vars = {}
        rows = [("cylinder", "Butla (ID):"), ("op_type", "Typ operacji:"),
                ("net_weight", "Waga netto po operacji [kg]:"), ("client", "Klient / lokalizacja:"),
                ("device", "Urządzenie / SN:")]
        for i, (key, lbl) in enumerate(rows):
            tb.Label(f, text=lbl).grid(row=i, column=0, sticky="w", padx=6, pady=4)
            var = tk.StringVar()
            self.field_vars[key] = var
            tb.Entry(f, textvariable=var, width=32).grid(row=i, column=1, padx=6, pady=4)
        with closing(self.get_db()) as conn:
            cyls = [r["id"] for r in conn.execute("SELECT id FROM cylinders ORDER BY id")]
        self.field_vars["cylinder"].set(cyls[0] if cyls else "")
        tb.Combobox(f, textvariable=self.field_vars["cylinder"], values=cyls, width=30).grid(row=0, column=1, padx=6)
        self.field_vars["op_type"].set("POBÓR")
        tb.Combobox(f, textvariable=self.field_vars["op_type"],
                    values=["POBÓR", "ODZYSK", "UZUPEŁNIENIE", "UTYLIZACJA"], width=28).grid(row=1, column=1, padx=6)
        info = tb.Label(self.t2, text="", bootstyle="info", wraplength=760, justify="left")
        info.pack(anchor="w", padx=10)
        self.lbl_field_info = info
        tb.Button(self.t2, text="ZAPISZ OPERACJĘ TERENOWĄ", command=self.execute_field_operation,
                  bootstyle="primary").pack(pady=10)

    def execute_field_operation(self):
        v = {k: var.get().strip() for k, var in self.field_vars.items()}
        if not v["cylinder"]:
            messagebox.showwarning("F-GAZ", "Wybierz butlę.", parent=self.parent)
            return
        try:
            new_weight = float(str(v["net_weight"]).replace(",", "."))
        except ValueError:
            messagebox.showwarning("F-GAZ", "Waga netto musi być liczbą.", parent=self.parent)
            return
        with closing(self.get_db()) as conn:
            row = conn.execute("SELECT * FROM cylinders WHERE id=?", (v["cylinder"],)).fetchone()
            gases = {r["name"]: dict(r) for r in conn.execute("SELECT * FROM gases")}
        if not row:
            messagebox.showwarning("F-GAZ", "Nie ma takiej butli w ewidencji.", parent=self.parent)
            return
        cyl = dict(row)
        tare = float(cyl.get("tare_weight_kg") or 0)
        old_net = float(cyl.get("current_weight_kg") or 0) - tare
        new_net = new_weight - tare
        delta = round(new_net - old_net, 3)
        gwp = float(gases.get(cyl["gas_name"], {}).get("gwp") or 0)
        co2 = round(abs(delta) * gwp, 2)
        ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        status = "PUSTA" if new_net <= 0.5 else "W_UŻYCIU"
        with closing(self.get_db()) as conn:
            conn.execute("UPDATE cylinders SET current_weight_kg=?, status=?, last_update=? WHERE id=?",
                         (new_weight, status, ts, v["cylinder"]))
            conn.execute("""INSERT INTO operations_log (timestamp, operator, action_type, cylinder_id,
                            gas_name, weight_delta, co2_eq_delta, client_details, device_sn, notes)
                            VALUES (?,?,?,?,?,?,?,?,?,?)""",
                         (ts, self.current_operator, v["op_type"], v["cylinder"], cyl["gas_name"],
                          delta, co2, v["client"], v["device"], ""))
            conn.commit()
        self._log_audit("cylinders", "UPDATE", f"{v['cylinder']}: waga netto {old_net} -> {new_net} kg ({v['op_type']})")
        self.app.log_operation("FGAZ_OPERACJA", f"{v['cylinder']} | {v['op_type']} | {delta:+.2f} kg | CO2eq {co2} kg")
        self.lbl_field_info.config(text=f"Zapisano: {v['op_type']} butli {v['cylinder']} ({cyl['gas_name']}): "
                                        f"{delta:+.3f} kg czynnika, ekwiwalent CO2: {co2} kg. Status: {status}.")
        self.trigger_background_sync()
        self.refresh_all()

    # --- zakładka 3: ewidencja butli ---
    def _build_tab_registry(self):
        cols = ("id", "gas_name", "status", "capacity_kg", "current_weight_kg", "tare_weight_kg", "type_pool", "vendor", "last_update")
        heads = ("ID", "Czynnik", "Status", "Pojemność", "Waga brutto", "Tara", "Pula", "Dostawca", "Aktualizacja")
        self.tree_reg = tb.Treeview(self.t3, columns=cols, show="headings", height=16)
        for c, h in zip(cols, heads):
            self.tree_reg.heading(c, text=h)
            self.tree_reg.column(c, width=110)
        self.tree_reg.pack(fill=tk.BOTH, expand=True)
        bar = tb.Frame(self.t3, padding=4); bar.pack(fill=tk.X)
        tb.Button(bar, text="Oznacz UTYLIZACJA (wycofaj)", command=self.dispose_cylinder_action,
                  bootstyle="danger-outline").pack(side=tk.LEFT, padx=4)
        tb.Button(bar, text="Odśwież", command=self.refresh_all, bootstyle="info-outline").pack(side=tk.LEFT, padx=4)

    def dispose_cylinder_action(self):
        sel = self.tree_reg.selection()
        if not sel:
            messagebox.showinfo("F-GAZ", "Zaznacz butlę na liście.", parent=self.parent)
            return
        vals = self.tree_reg.item(sel[0], "values")
        cyl_id = vals[0]
        if not messagebox.askyesno("F-GAZ", f"Wycofać butlę {cyl_id} (status UTYLIZACJA)?", parent=self.parent):
            return
        ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with closing(self.get_db()) as conn:
            conn.execute("UPDATE cylinders SET status='UTYLIZACJA', last_update=? WHERE id=?", (ts, cyl_id))
            conn.commit()
        self._log_audit("cylinders", "DISPOSE", f"{cyl_id} -> UTYLIZACJA")
        self.trigger_background_sync()
        self.refresh_all()

    # --- zakładka 4: księga operacji + audyt ---
    def _build_tab_ledger(self):
        nb = tb.Notebook(self.t4, bootstyle="secondary")
        nb.pack(fill=tk.BOTH, expand=True)
        f1 = tb.Frame(nb, padding=6); f2 = tb.Frame(nb, padding=6)
        nb.add(f1, text=" Księga operacji (niezmienna) ")
        nb.add(f2, text=" Audyt bazy ")
        cols = ("id", "timestamp", "operator", "action_type", "cylinder_id", "gas_name",
                "weight_delta", "co2_eq_delta", "client_details", "device_sn")
        heads = ("ID", "Data", "Operator", "Operacja", "Butla", "Czynnik", "Δ kg", "CO2eq kg", "Klient", "SN")
        self.tree_ledger = tb.Treeview(f1, columns=cols, show="headings", height=18)
        for c, h in zip(cols, heads):
            self.tree_ledger.heading(c, text=h)
            self.tree_ledger.column(c, width=100 if c != "client_details" else 180)
        self.tree_ledger.pack(fill=tk.BOTH, expand=True)
        self.tree_audit = tb.Treeview(f2, columns=("id", "timestamp", "user", "table_affected", "action", "details"),
                                      show="headings", height=18)
        for c, h in zip(("id", "timestamp", "user", "table_affected", "action", "details"),
                        ("ID", "Data", "Użytkownik", "Tabela", "Akcja", "Szczegóły")):
            self.tree_audit.heading(c, text=h)
            self.tree_audit.column(c, width=140)
        self.tree_audit.pack(fill=tk.BOTH, expand=True)

    # --- zakładka 5: szablony i TEWI ---
    def _build_tab_tools(self):
        f = tb.Labelframe(self.t5, text=" Szablony szybkiego wpisu ", padding=10)
        f.pack(fill=tk.X)
        cols = ("id", "template_name", "client_details", "device_model", "device_sn")
        self.tree_tpl = tb.Treeview(f, columns=cols, show="headings", height=6)
        for c, h in zip(cols, ("ID", "Nazwa szablonu", "Klient", "Urządzenie", "SN")):
            self.tree_tpl.heading(c, text=h)
            self.tree_tpl.column(c, width=160)
        self.tree_tpl.pack(fill=tk.X)
        f2 = tb.Labelframe(self.t5, text=" Kalkulator TEWI (total equivalent warming impact) ", padding=10)
        f2.pack(fill=tk.X, pady=8)
        self.tewi_vars = {}
        for i, (key, lbl) in enumerate([("leak", "Wyciek roczny [kg/rok]:"), ("gwp", "GWP czynnika:"),
                                        ("life", "Żywotność [lat]:"), ("energy", "Zużycie energii [kWh/rok]:"),
                                        ("grid", "Emisja sieci [kg CO2/kWh] (EU ~0.25):")]):
            tb.Label(f2, text=lbl).grid(row=i, column=0, sticky="w", padx=6, pady=3)
            var = tk.StringVar()
            self.tewi_vars[key] = var
            tb.Entry(f2, textvariable=var, width=14).grid(row=i, column=1, padx=6, pady=3)
        self.lbl_tewi = tb.Label(self.t5, text="", bootstyle="info", font=("Segoe UI", 11, "bold"))
        self.lbl_tewi.pack(anchor="w", padx=10, pady=6)
        tb.Button(self.t5, text="Oblicz TEWI", command=self.calculate_tewi, bootstyle="primary-outline").pack(anchor="w", padx=10)

    def calculate_tewi(self):
        try:
            leak = float(str(self.tewi_vars["leak"].get()).replace(",", "."))
            gwp = float(str(self.tewi_vars["gwp"].get()).replace(",", "."))
            life = float(str(self.tewi_vars["life"].get()).replace(",", ".") or 1)
            energy = float(str(self.tewi_vars["energy"].get()).replace(",", ".") or 0)
            grid = float(str(self.tewi_vars["grid"].get()).replace(",", ".") or 0.25)
        except ValueError:
            messagebox.showwarning("TEWI", "Wszystkie pola muszą być liczbami.", parent=self.parent)
            return
        leak_tewi = leak * gwp * life
        energy_tewi = energy * grid * life
        self.lbl_tewi.config(text=f"TEWI = {leak_tewi + energy_tewi:,.0f} kg CO2eq "
                                  f"(czynnik: {leak_tewi:,.0f} + energia: {energy_tewi:,.0f})")

    # ------------------------------------------------------------- eksporty
    def export_excel(self):
        data = {}
        with closing(self.get_db()) as conn:
            for t in ("cylinders", "operations_log", "gases", "audit_trail"):
                data[t] = [dict(r) for r in conn.execute(f"SELECT * FROM {t}")]
        rows = [[str(v) for v in r.values()] for r in data.get("cylinders", [])]
        path = ExportManager.export(rows, list(data["cylinders"][0].keys()) if data.get("cylinders") else ["brak danych"],
                                    fmt="xlsx", suggested_name="fgaz_butle")
        if path:
            messagebox.showinfo("F-GAZ", f"Wyeksportowano: {path}", parent=self.parent)

    def export_eu_report(self):
        with closing(self.get_db()) as conn:
            ops = [dict(r) for r in conn.execute(
                "SELECT * FROM operations_log ORDER BY timestamp DESC LIMIT 1000")]
        lines = ["RAPORT ZGODNOŚCI F-GAZ (ROZPORZĄDZENIE UE 2024/573)",
                 f"Wygenerowano: {datetime.now().strftime('%Y-%m-%d %H:%M')}",
                 f"Operator: {self.current_operator}", "",
                 "DATA | OPERACJA | BUTLA | CZYNNIK | Δ kg | CO2eq kg | KLIENT | SN"]
        for o in ops:
            lines.append(f"{o['timestamp']} | {o['action_type']} | {o['cylinder_id']} | {o['gas_name']} | "
                         f"{o['weight_delta']} | {o['co2_eq_delta']} | {o['client_details']} | {o['device_sn']}")
        path = filedialog.asksaveasfilename(defaultextension=".txt", initialfile="raport_fgaz_ue.txt",
                                            parent=self.parent)
        if path:
            with open(path, "w", encoding="utf-8") as fh:
                fh.write("\n".join(lines))
            messagebox.showinfo("F-GAZ", f"Raport UE zapisany: {path}", parent=self.parent)

    # ------------------------------------------------------------- odświeżanie
    def refresh_all(self):
        try:
            for i in self.tree_reg.get_children():
                self.tree_reg.delete(i)
            with closing(self.get_db()) as conn:
                for r in conn.execute("SELECT * FROM cylinders ORDER BY id"):
                    self.tree_reg.insert("", tk.END, values=tuple(
                        ("" if r[c] is None else r[c]) for c in
                        ("id", "gas_name", "status", "capacity_kg", "current_weight_kg",
                         "tare_weight_kg", "type_pool", "vendor", "last_update")))
            for i in self.tree_ledger.get_children():
                self.tree_ledger.delete(i)
            with closing(self.get_db()) as conn:
                for r in conn.execute("SELECT * FROM operations_log ORDER BY timestamp DESC LIMIT 300"):
                    self.tree_ledger.insert("", tk.END, values=tuple(
                        ("" if r[c] is None else r[c]) for c in
                        ("id", "timestamp", "operator", "action_type", "cylinder_id", "gas_name",
                         "weight_delta", "co2_eq_delta", "client_details", "device_sn")))
            for i in self.tree_audit.get_children():
                self.tree_audit.delete(i)
            with closing(self.get_db()) as conn:
                for r in conn.execute("SELECT * FROM audit_trail ORDER BY timestamp DESC LIMIT 300"):
                    self.tree_audit.insert("", tk.END, values=tuple(
                        ("" if r[c] is None else r[c]) for c in
                        ("id", "timestamp", "user", "table_affected", "action", "details")))
            for i in self.tree_tpl.get_children():
                self.tree_tpl.delete(i)
            with closing(self.get_db()) as conn:
                for r in conn.execute("SELECT * FROM quick_templates ORDER BY id"):
                    self.tree_tpl.insert("", tk.END, values=tuple(
                        ("" if r[c] is None else r[c]) for c in
                        ("id", "template_name", "client_details", "device_model", "device_sn")))
        except Exception as e:
            self.app.log_error(f"FGaz refresh: {e}")

# =============================================================================
# URUCHOMIENIE APLIKACJI
# =============================================================================
if __name__ == "__main__":
    app = ZintegrowanySystemMagazynowyApp()
    app.mainloop()