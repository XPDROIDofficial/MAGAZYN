#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
MAGAZYN – system magazynowy (części z napraw, jednostki, utylizacje)
====================================================================
Architektura (wariant B ze specyfikacji):
  * Google Sheets = główne źródło danych (Sheets API, autoryzacja OAuth przez token.json),
  * SQLite (lokalnie) = replika danych + kolejka operacji + przygotowane utylizacje (praca offline),
  * cała logika biznesowa w jednym silniku (Engine) działającym na zbiorze danych (Dataset);
    ten sam silnik waliduje operację lokalnie i ponownie na świeżym stanie z chmury,
  * zapis do arkusza = jedno atomowe żądanie spreadsheets.batchUpdate, pod blokadą (arkusz SYS_LOCK),
  * interfejs: PySide6 (sidebar + formularze).

Uruchomienie:
    pip install PySide6 google-api-python-client google-auth-oauthlib google-auth-httplib2 reportlab openpyxl
    python magazyn.py                 # program (wymaga credentials.json w katalogu ~/.magazyn)
    python magazyn.py --selftest      # testy automatyczne rdzenia (symulowany Google Sheets)
    python magazyn.py --selftest --perf   # dodatkowo testy wydajności 100/1000/5000/10000 rekordów
Katalog danych: ~/.magazyn (zmienna MAGAZYN_HOME): credentials.json, token.json, magazyn.db, config.json.
"""
from __future__ import annotations
import argparse, copy, datetime as dt, io, json, os, random, re, sqlite3, sys, threading, time, uuid
from contextlib import contextmanager
from pathlib import Path

# =============================================================================
# CONFIG – stałe
# =============================================================================
APP_NAME = "MAGAZYN"
DEFAULT_SPREADSHEET_ID = "13F1-4S94rqom4ZNKwdFezC2LtG3fVffxM-bHqPCM_J0"
APP_DIR = Path(os.environ.get("MAGAZYN_HOME") or (Path.home() / ".magazyn"))
SCOPES = ["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive",
          "https://www.googleapis.com/auth/userinfo.email", "openid"]
LEASE_SEC = 90          # czas ważności blokady zapisu w chmurze
OPS_WINDOW = 500        # ile ostatnich operacji dziennika pobieramy z chmury
CHUNK = 300             # ile operacji z kolejki wysyłamy jednym atomowym zapisem
PAGE_SIZE = 200         # paginacja list w interfejsie
UNDO_DEFAULT_MIN = 10

ST_OK, ST_PREP, ST_ARCH, ST_ISSUED = "NA STANIE", "DO UTYLIZACJI", "ARCHIWUM", "WYDANA"
REQ_NEW, REQ_PREP, REQ_ISSUED = "NOWE", "PRZYGOTOWANE", "WYDANE"
ORD_PENDING, ORD_RECEIVED = "OCZEKUJE", "PRZYJĘTE"
CLAIM_NEW, CLAIM_SENT, CLAIM_DONE = "NOWA", "WYSŁANA", "ZAMKNIĘTA"
OPS_PENDING, OPS_RUN, OPS_DONE, OPS_ERR, OPS_UNDONE, OPS_SYNC, OPS_CONFLICT = (
    "OCZEKUJE", "W TRAKCIE", "ZAKOŃCZONA", "BŁĄD", "COFNIĘTA", "OCZEKUJE NA SYNCHRONIZACJĘ", "KONFLIKT")
ROLE_RANK = {"MAGAZYNIER": 1, "KIEROWNIK": 2, "ADMIN": 3}
SETTING_KEYS = {"undo_minutes", "backup_folder_id"}

# minimalna rola dla operacji (sprawdzane w silniku, nie tylko w interfejsie)
PERM = {"ADD_PART": 1, "ADD_REPAIR_UNIT": 1, "ADD_NEW_UNIT": 1, "ADD_MISC": 1, "EDIT": 1, "ISSUE_UNIT": 1,
        "CREATE_BOX": 1, "CREATE_PALLET": 1, "MOVE_BOX": 1, "MOVE_PARTS": 1, "DELETE_BOX": 1, "DELETE_PALLET": 1,
        "PREP_ADD": 1, "PREP_REMOVE": 1, "LOG_EVENT": 1, "BACKUP_DONE": 1,
        "APPROVE_DISPOSAL": 2, "RESTORE": 2, "UNDO": 2, "SET_USER": 3, "SET_SETTING": 3,
        "ISSUE_PART": 1, "RETURN_PART": 1, "DELETE_PART": 1, "ISSUE_REPAIR_UNIT": 1, "RETURN_REPAIR_UNIT": 1,
        "REQUEST_ADD": 1, "REQUEST_UPDATE": 1, "RESERVE_ADD": 1, "RESERVE_REMOVE": 1,
        "ORDER_ADD": 1, "ORDER_RECEIVE": 1, "CLAIM_ADD": 1, "CLAIM_UPDATE": 1, "CATALOG_SET": 1}
ONLINE_ONLY = {"APPROVE_DISPOSAL", "RESTORE", "UNDO", "SET_USER", "SET_SETTING", "BACKUP_DONE"}
UNDOABLE_GENERIC = {"ADD_PART", "ADD_REPAIR_UNIT", "ADD_NEW_UNIT", "ADD_MISC", "EDIT", "ISSUE_UNIT", "CREATE_BOX",
                    "CREATE_PALLET", "MOVE_BOX", "MOVE_PARTS", "DELETE_BOX", "DELETE_PALLET", "ISSUE_PART", "RETURN_PART", "DELETE_PART"}


class EngineError(Exception): pass
class ValidationError(EngineError): pass
class ConflictError(EngineError): pass
class PermissionDenied(EngineError): pass
class NeedsLocation(EngineError):
    def __init__(self, msg, ids): super().__init__(msg); self.ids = ids
class Offline(Exception): pass
class LockLost(Offline): pass
class RemoteError(Exception): pass
class LockTimeout(Offline): pass


# =============================================================================
# Narzędzia
# =============================================================================
_TIME_OFFSET = [0.0]


def now_dt() -> dt.datetime:
    return dt.datetime.now() + dt.timedelta(seconds=_TIME_OFFSET[0])


def now_ts() -> str: return now_dt().strftime("%Y-%m-%d %H:%M:%S")
def today_iso() -> str: return now_dt().strftime("%Y-%m-%d")
def new_id(prefix: str) -> str: return f"{prefix}-{uuid.uuid4().hex[:12].upper()}"


def up(s) -> str:
    """Normalizacja zapisu: wielkie litery, bez zbędnych spacji (logika zapisu, nie formatowanie komórek)."""
    return re.sub(r"\s+", " ", "" if s is None else str(s)).strip().upper()


def fmt_date(iso: str) -> str:
    return f"{iso[8:10]}-{iso[5:7]}-{iso[0:4]}" if iso and len(iso) >= 10 else ""


_EPOCH = dt.date(1899, 12, 30)


def iso_to_serial(iso: str) -> int: return (dt.date.fromisoformat(iso[:10]) - _EPOCH).days
def serial_to_iso(n) -> str: return (_EPOCH + dt.timedelta(days=int(float(n)))).isoformat()


def parse_date_any(v) -> str:
    if v is None or v == "": return ""
    if isinstance(v, (int, float)): return serial_to_iso(v)
    s = str(v).strip()
    iso = ""
    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})", s)
    if m: iso = f"{m[1]}-{m[2]}-{m[3]}"
    else:
        m = re.match(r"^(\d{1,2})[-./](\d{1,2})[-./](\d{4})$", s)
        if m: iso = f"{m[3]}-{int(m[2]):02d}-{int(m[1]):02d}"
    if not iso: return ""
    try: dt.date.fromisoformat(iso)
    except ValueError: return ""
    return iso


def to_text(v) -> str:
    if v is None or v == "": return ""
    if isinstance(v, float) and v.is_integer(): return str(int(v))
    return str(v).strip()


def to_int(v) -> int:
    try: return int(float(v))
    except (TypeError, ValueError): return 0


def colname(i: int) -> str:
    s = ""
    i += 1
    while i: i, r = divmod(i - 1, 26); s = chr(65 + r) + s
    return s


# =============================================================================
# DATABASE – schemat arkuszy (widoczne kolumny wg specyfikacji + ukryte kolumny techniczne)
# =============================================================================
def C(h, f, k="s", t=False): return (h, f, k, t)   # nagłówek, pole, rodzaj (s/date/i), techniczna(ukryta)


SCHEMA = {
    "parts": dict(sheet="AKTUALNY STAN", c0=0, idcol=5, cols=[
        C("NAPRAWA", "rep"), C("NUMER CZĘŚCI", "part_no"), C("PUDŁO", "@box_no"), C("PALETA", "@pal_no"),
        C("DATA DODANIA", "added", "date"), C("ID", "id", t=True), C("ID PUDŁA", "box_id", t=True),
        C("STATUS", "status", t=True), C("NOTATKA", "note", t=True), C("REZERWACJA", "prep_by", t=True),
        C("WER", "ver", "i", True)]),
    "archive": dict(sheet="ARCHIWUM", c0=0, idcol=7, cols=[
        C("NAPRAWA", "rep"), C("NUMER CZĘŚCI", "part_no"), C("PUDŁO", "box_no"), C("PALETA", "pal_no"),
        C("DATA DODANIA", "added", "date"), C("DATA UTYLIZACJI", "disposed", "date"),
        C("NUMER UTYLIZACJI", "disposal_no"), C("ID", "id", t=True), C("ID CZĘŚCI", "orig_id", t=True),
        C("ID PUDŁA", "box_id", t=True), C("ID PALETY", "pallet_id", t=True), C("NOTATKA", "note", t=True),
        C("PRZYWRÓCONA", "restored", "i", True), C("DATA PRZYWRÓCENIA", "restored_ts", t=True),
        C("WER", "ver", "i", True)]),
    "repair_units": dict(sheet="JEDNOSTKI Z NAPRAW", c0=0, idcol=8, cols=[
        C("MODEL", "model"), C("NUMER SERYJNY", "serial"), C("FIRMA", "company"),
        C("USTERKA", "fault"), C("LOKALIZACJA", "location"),
        C("PRZYJĘCIE", "received", "date"), C("N/U", "nu"),
        C("NUMER UTYLIZACJI", "@disp"), C("ID", "id", t=True), C("STATUS", "status", t=True),
        C("NR UTYLIZACJI (DANE)", "disposal_no", t=True), C("REZERWACJA", "prep_by", t=True),
        C("WER", "ver", "i", True), C("REP", "rep")]),
    "new_units": dict(sheet="JEDNOSTKI NOWE", c0=0, idcol=5, cols=[
        C("MODEL", "model"), C("NUMER SERYJNY", "serial"), C("FIRMA", "company"),
        C("DATA", "issue_date", "date"), C("APPROVAL", "approval"),
        C("ID", "id", t=True), C("STATUS", "status", t=True), C("DATA PRZYJĘCIA", "added", "date", True),
        C("WER", "ver", "i", True), C("REP", "rep")]),
    "misc": dict(sheet="CZĘŚCI", c0=0, idcol=4, cols=[
        C("NUMER REP / NUMER SERYJNY", "rep_serial"), C("DATA DODANIA", "added", "date"), C("CZĘŚĆ", "part_no"),
        C("NOTATKA", "note"), C("ID", "id", t=True), C("WER", "ver", "i", True)]),
    "disp_headers": dict(sheet="HISTORIE UTYLIZACJI", c0=0, idcol=1, cols=[
        C("LP", "lp", "i"), C("UTYLIZACJA", "number"), C("DATA", "date", "date"), C("UŻYTKOWNIK", "user"),
        C("LICZBA JEDNOSTEK", "n_units", "i"), C("LICZBA CZĘŚCI", "n_parts", "i"), C("LICZBA PUDEŁ", "n_boxes", "i"),
        C("LICZBA PALET", "n_pallets", "i"), C("STATUS", "status"), C("WER", "ver", "i", True)]),
    "disp_details": dict(sheet="HISTORIE UTYLIZACJI", c0=11, idcol=0, cols=[
        C("ID SZCZEGÓŁU", "id"), C("NUMER UTYLIZACJI", "disposal_no"), C("TYP", "type"), C("DATA", "date", "date"),
        C("REP", "rep"), C("NUMER CZĘŚCI", "part_no"), C("NUMER SERYJNY", "serial"), C("MODEL", "model"),
        C("PUDŁO", "box_no"), C("PALETA", "pal_no"), C("ID ELEMENTU", "orig_id", t=True),
        C("ID PUDŁA", "box_id", t=True), C("ID PALETY", "pallet_id", t=True), C("PRZYWRÓCONY", "restored", "i", True),
        C("WER", "ver", "i", True)]),
    "boxes": dict(sheet="SYS_PUDLA", c0=0, idcol=0, cols=[
        C("ID", "id"), C("NUMER PUDŁA", "number"), C("ID PALETY", "pallet_id"), C("AKTYWNE", "active", "i"),
        C("ZAMKNIĘCIE", "closed"), C("UTWORZONO", "created", "date"), C("NUMER PALETY", "@pallet_no"),
        C("WER", "ver", "i")]),
    "pallets": dict(sheet="SYS_PALETY", c0=0, idcol=0, cols=[
        C("ID", "id"), C("NUMER PALETY", "number"), C("AKTYWNE", "active", "i"), C("ZAMKNIĘCIE", "closed"),
        C("UTWORZONO", "created", "date"), C("WER", "ver", "i")]),
    "prepared": dict(sheet="SYS_PRZYGOTOWANE", c0=0, idcol=0, cols=[
        C("ID", "id"), C("RODZAJ", "kind"), C("ID ELEMENTU", "ref_id"), C("DODAŁ", "added_by"),
        C("KIEDY", "added_ts"), C("LOKALIZACJA", "loc"), C("WER", "ver", "i")]),
    "users": dict(sheet="UZYTKOWNICY", c0=0, idcol=0, cols=[
        C("E-MAIL", "id"), C("ROLA", "role"), C("MOŻE PRZENOSIĆ PUDŁA", "can_move", "i"), C("AKTYWNY", "active", "i"),
        C("WER", "ver", "i")]),
    "settings": dict(sheet="CONFIG", c0=0, idcol=0, cols=[C("KLUCZ", "id"), C("WARTOŚĆ", "value"), C("WER", "ver", "i")]),
    "numbers": dict(sheet="NUMERY_UTYLIZACJI", c0=0, idcol=0, cols=[
        C("NR PORZĄDKOWY", "id"), C("OSTATNI NUMER", "seq", "i"), C("DATA", "date", "date"),
        C("NUMER UTYLIZACJI", "number"), C("ID OPERACJI", "op_id"), C("WER", "ver", "i")]),
    "ops_journal": dict(sheet="SYS_OPERACJE", c0=0, idcol=0, window=True, cols=[
        C("ID OPERACJI", "id"), C("SEQ", "seq", "i"), C("DATA I GODZINA", "ts"), C("UŻYTKOWNIK", "user"),
        C("TYP", "type"), C("STATUS", "status"), C("OPIS", "desc"), C("COFNIĘCIE", "undo"),
        C("NUMER UTYLIZACJI", "disposal_no"), C("WER", "ver", "i")]),
    "issues": dict(sheet="WYDANIA", c0=0, idcol=0, cols=[
        C("ID", "id"), C("DATA I GODZINA", "ts"), C("RODZAJ", "kind"), C("ŹRÓDŁO", "src_table"),
        C("ID ELEMENTU", "ref_id", t=True), C("REP", "rep"), C("ODBIORCA", "recipient"),
        C("DOKUMENT", "document"), C("DATA DOKUMENTU", "doc_date", "date"), C("CZĘŚĆ / S/N", "part_no"),
        C("NOTATKA", "note"), C("ZWRÓCONA", "returned", "i", True), C("DATA ZWROTU", "return_ts", t=True),
        C("STAN I MIEJSCE ZWROTU", "return_condition", t=True), C("WER", "ver", "i", True)]),
    "requests": dict(sheet="ZAPOTRZEBOWANIA", c0=0, idcol=0, cols=[
        C("ID", "id"), C("DATA", "created"), C("SERWISANT", "requester"), C("REP", "rep"),
        C("POZYCJE", "items"), C("STATUS", "status"), C("NOTATKA", "note"), C("WER", "ver", "i", True)]),
    "reservations": dict(sheet="REZERWACJE", c0=0, idcol=0, cols=[
        C("ID", "id"), C("REP", "rep"), C("ŹRÓDŁO", "src_table"), C("ID ELEMENTU", "ref_id", t=True),
        C("CZĘŚĆ / NR", "part_no"), C("ZAREZERWOWAŁ", "reserved_by"), C("KDY", "created"), C("WER", "ver", "i", True)]),
    "orders": dict(sheet="ZAMOWIENIA", c0=0, idcol=0, cols=[
        C("ID", "id"), C("REP", "rep"), C("CZĘŚĆ", "part_no"), C("ILOŚĆ", "qty", "i"),
        C("OCZEKIWANA DATA", "expected", "date"), C("STATUS", "status"), C("UTWORZONO", "created"),
        C("NOTATKA", "note"), C("PRZYJĘTO", "received", "date", True), C("WER", "ver", "i", True)]),
    "claims": dict(sheet="REKLAMACJE", c0=0, idcol=0, cols=[
        C("ID", "id"), C("DOSTAWCA", "supplier"), C("CZĘŚĆ", "part_no"), C("STATUS", "status"),
        C("DATA WYSYŁKI", "ship_date", "date"), C("NR PRZESYŁKI", "tracking_no"), C("NOTATKA", "note"),
        C("WER", "ver", "i", True)]),
    "catalog": dict(sheet="KATALOG", c0=0, idcol=0, cols=[
        C("NUMER CZĘŚCI", "id"), C("NAZWA", "name"), C("ZAMIENNIKI", "substitutes"),
        C("ZDJĘCIE", "photo"), C("NOTATKA", "note"), C("WER", "ver", "i", True)]),
    "log": dict(sheet="LOG", c0=0, idcol=0, append=True, cols=[
        C("ID OPERACJI", "id"), C("DATA I GODZINA", "ts"), C("UŻYTKOWNIK", "user"), C("TYP OPERACJI", "op_type"),
        C("TYP OBIEKTU", "obj_type"), C("ID OBIEKTU", "obj_id"), C("POPRZEDNIA WARTOŚĆ", "old"),
        C("NOWA WARTOŚĆ", "new"), C("OPIS", "desc"), C("WYNIK", "result"), C("NUMER UTYLIZACJI", "disposal_no")]),
}
TABLES = list(SCHEMA)
VISIBLE_SHEETS = ["AKTUALNY STAN", "ARCHIWUM", "JEDNOSTKI Z NAPRAW", "JEDNOSTKI NOWE", "CZĘŚCI", "HISTORIE UTYLIZACJI",
                  "WYDANIA", "ZAPOTRZEBOWANIA", "REZERWACJE", "ZAMOWIENIA", "REKLAMACJE", "KATALOG"]
LOCK_SHEET = "SYS_LOCK"
TECH_SHEETS = ["CONFIG", "UZYTKOWNICY", "LOG", "NUMERY_UTYLIZACJI", "SYS_PUDLA", "SYS_PALETY", "SYS_PRZYGOTOWANE",
               "SYS_OPERACJE", LOCK_SHEET]
for _t, _s in SCHEMA.items(): _s["ncols"] = len(_s["cols"])


class Dataset:
    """Zbiór tabel w pamięci (id -> wiersz) z indeksami, dziennikiem zmian i rejestrem zależności (wersji)."""

    def __init__(self):
        self.t = {n: {} for n in TABLES}
        self.journal = None; self.reads = None; self.created = None
        self._idx_reset()

    def _idx_reset(self):
        self.parts_by_box = {}; self.box_num = {}; self.pal_num = {}; self.serials = {}
        self.prep_ref = {}; self.boxes_by_pal = {}

    def _ix(self, tb, b, a):
        if tb == "parts":
            if b: self.parts_by_box.get(b["box_id"], set()).discard(b["id"])
            if a: self.parts_by_box.setdefault(a["box_id"], set()).add(a["id"])
        elif tb == "boxes":
            if b:
                if self.box_num.get(b["number"]) == b["id"]: del self.box_num[b["number"]]
                self.boxes_by_pal.get(b["pallet_id"], set()).discard(b["id"])
            if a and a["active"]:
                self.box_num[a["number"]] = a["id"]
                self.boxes_by_pal.setdefault(a["pallet_id"], set()).add(a["id"])
        elif tb == "pallets":
            if b and self.pal_num.get(b["number"]) == b["id"]: del self.pal_num[b["number"]]
            if a and a["active"]: self.pal_num[a["number"]] = a["id"]
        elif tb in ("repair_units", "new_units"):
            if b and self.serials.get(b["serial"]) == (tb, b["id"]): del self.serials[b["serial"]]
            if a: self.serials[a["serial"]] = (tb, a["id"])
        elif tb == "prepared":
            if b: self.prep_ref.pop((b["kind"], b["ref_id"]), None)
            if a: self.prep_ref[(a["kind"], a["ref_id"])] = a["id"]

    def reindex(self):
        self._idx_reset()
        for tb in ("parts", "boxes", "pallets", "repair_units", "new_units", "prepared"):
            for r in self.t[tb].values(): self._ix(tb, None, r)

    def load_rows(self, tb, rows):
        self.t[tb] = {r["id"]: r for r in rows}

    def peek(self, tb, id_): return self.t[tb].get(id_)

    def get(self, tb, id_):
        r = self.t[tb].get(id_)
        if r is not None and self.reads is not None and (tb, id_) not in self.created:
            self.reads.setdefault((tb, id_), r["ver"])
        return r

    def put(self, tb, row):
        id_ = row["id"]; b = self.t[tb].get(id_)
        r = dict(row); r["ver"] = (b["ver"] if b else 0) + 1
        if self.journal is not None:
            if b is not None and (tb, id_) not in self.created: self.reads.setdefault((tb, id_), b["ver"])
            if b is None: self.created.add((tb, id_))
            self.journal.append((tb, id_, b, r))
        self.t[tb][id_] = r; self._ix(tb, b, r)
        return r

    def upd(self, tb, id_, **kw):
        r = dict(self.get(tb, id_)); r.update(kw); return self.put(tb, r)

    def delete(self, tb, id_):
        b = self.t[tb].pop(id_, None)
        if b is None: return
        if self.journal is not None:
            if (tb, id_) not in self.created: self.reads.setdefault((tb, id_), b["ver"])
            self.journal.append((tb, id_, b, None))
        self._ix(tb, b, None)

    def next_seq(self):
        return max((r["seq"] for r in self.t["ops_journal"].values()), default=0) + 1

    def transact(self, fn):
        """Wykonuje fn atomowo w pamięci: przy wyjątku cofa wszystkie zmiany. Zwraca (wynik, zmiany, zależności)."""
        assert self.journal is None, "zagnieżdżona transakcja"
        self.journal, self.reads, self.created = [], {}, set()
        try:
            res = fn()
        except BaseException:
            for tb, id_, b, a in reversed(self.journal):
                cur = self.t[tb].get(id_)
                if b is None: self.t[tb].pop(id_, None)
                else: self.t[tb][id_] = b
                self._ix(tb, cur, b)
            raise
        finally:
            ch, rd = self.journal, self.reads
            self.journal = self.reads = self.created = None
        return res, ch, [[tb, id_, v] for (tb, id_), v in rd.items()]


def net_changes(changes):
    """Łączy zmiany tego samego wiersza: (tb,id) -> [pierwszy_stan, ostatni_stan]."""
    net = {}
    for tb, id_, b, a in changes:
        k = (tb, id_)
        if k in net: net[k][1] = a
        else: net[k] = [b, a]
    return net


def derived(tn, f, row, ds):
    if tn == "parts":
        bx = ds.t["boxes"].get(row.get("box_id"))
        if f == "@box_no": return bx["number"] if bx else ""
        if f == "@pal_no":
            p = ds.t["pallets"].get(bx["pallet_id"]) if bx and bx["pallet_id"] else None
            return p["number"] if p else ""
    if tn == "repair_units" and f == "@disp":
        return row["disposal_no"] if row.get("status") == ST_ARCH else ST_OK
    if tn == "boxes" and f == "@pallet_no":
        p = ds.t["pallets"].get(row.get("pallet_id")); return p["number"] if p else ""
    return ""


def render_row(tn, row, ds):
    out = []
    for h, f, k, t in SCHEMA[tn]["cols"]:
        v = derived(tn, f, row, ds) if f[0] == "@" else row.get(f, "")
        if k == "date": v = iso_to_serial(v) if v else ""
        elif k == "i": v = int(v or 0)
        else: v = "" if v is None else str(v)
        out.append(v)
    return out


def parse_row(tn, vals):
    cols = SCHEMA[tn]["cols"]; row = {}
    for i, (h, f, k, t) in enumerate(cols):
        if f[0] == "@": continue
        v = vals[i] if i < len(vals) else ""
        row[f] = parse_date_any(v) if k == "date" else (to_int(v) if k == "i" else to_text(v))
    row["id"] = row[cols[SCHEMA[tn]["idcol"]][1]]
    return row


def norm_cell(v):
    if v is None or v == "": return ""
    if isinstance(v, float) and v.is_integer(): return str(int(v))
    return str(v)


# =============================================================================
# INVENTORY / BOXES / UNITS / DISPOSAL / ARCHIVE / HISTORY / AUDIT – silnik logiki biznesowej
# =============================================================================
EDITABLE = {
    "parts": {"rep", "part_no", "note"},
    "repair_units": {"model", "serial", "company", "fault", "location", "nu"},
    "new_units": {"model", "serial", "company"},
    "misc": {"rep_serial", "part_no", "note"}
}
EDIT_ADMIN = {"parts": {"added"}, "repair_units": {"received"}, "new_units": {"issue_date", "approval"},
              "misc": {"added"}}
DATE_FIELDS = {"added", "received", "issue_date"}


class Engine:
    """Silnik: apply(ds, op) wykonuje operację na zbiorze danych. Musi być wywołany wewnątrz ds.transact()."""

    # ---------- wspólne ----------
    def apply(self, ds, op):
        op["_n"] = 0
        if op["op_id"] in ds.t["ops_journal"]:
            return {"dup": True, "msg": "Operacja była już wykonana"}
        t = op["type"]
        op["_role"] = self._role(ds, op, t)
        h = getattr(self, "h_" + t, None)
        if not h: raise ValidationError(f"Nieznana operacja: {t}")
        res = h(ds, op, op.get("p") or {}) or {}
        undo = res.get("undo")
        if undo is None and t in UNDOABLE_GENERIC: undo = self._changeset(ds)
        if isinstance(undo, dict): undo = json.dumps(undo, ensure_ascii=False)
        ds.put("ops_journal", {"id": op["op_id"], "seq": ds.next_seq(), "ts": op["ts"], "user": op["user"], "type": t,
                               "status": OPS_DONE, "desc": (res.get("desc") or res.get("msg") or "")[:500],
                               "undo": undo or "", "disposal_no": res.get("disposal_no", "")})
        return res

    def _role(self, ds, op, t):
        if not ds.t["users"]:
            if t == "SET_USER" and (op.get("p") or {}).get("email", "").lower() == op["user"]: return 3
            raise PermissionDenied("Brak zdefiniowanych użytkowników – pierwsze uruchomienie musi wykonać ADMIN.")
        u = ds.peek("users", op["user"])
        if not u or not u["active"]: raise PermissionDenied(f"Użytkownik {op['user']} nie ma dostępu do programu.")
        r = ROLE_RANK[u["role"]]
        if r < PERM[t]: raise PermissionDenied(f"Brak uprawnień do operacji {t} (rola: {u['role']}).")
        if t == "MOVE_BOX" and r == 1 and not u["can_move"]:
            raise PermissionDenied("Brak uprawnienia do przenoszenia pudeł.")
        return r

    def _log(self, ds, op, op_type, obj_type, obj_id, old, new, desc, result="OK", disposal=""):
        op["_n"] += 1
        ds.put("log", {"id": f"{op['op_id']}:{op['_n']}", "ts": op["ts"], "user": op["user"], "op_type": op_type,
                       "obj_type": obj_type, "obj_id": obj_id, "old": str(old)[:3000], "new": str(new)[:3000],
                       "desc": desc[:2000], "result": result, "disposal_no": disposal})

    def _changeset(self, ds):
        net = {}
        for tb, id_, b, a in ds.journal:
            if tb in ("log", "ops_journal", "prepared", "numbers"): continue
            if (tb, id_) in net: net[(tb, id_)][1] = a
            else: net[(tb, id_)] = [b, a]
        ch = [[tb, id_, b, (a["ver"] if a else None)] for (tb, id_), (b, a) in net.items() if not (b is None and a is None)]
        s = json.dumps({"k": "cs", "ch": ch}, ensure_ascii=False)
        return s if len(ch) <= 150 and len(s) <= 45000 else ""

    @staticmethod
    def loc(ds, part):
        bx = ds.t["boxes"].get(part["box_id"]); pal = ds.t["pallets"].get(bx["pallet_id"]) if bx and bx["pallet_id"] else None
        return f"{pal['number'] if pal else '-'}/{bx['number'] if bx else '?'}"

    def _req(self, v, name):
        v = up(v)
        if not v: raise ValidationError(f"Pole „{name}” jest wymagane.")
        return v

    def _check_serial(self, ds, serial, exclude=None):
        cur = ds.serials.get(serial)
        if cur and cur != exclude:
            r = ds.t[cur[0]][cur[1]]
            raise ValidationError(f"Numer seryjny {serial} już istnieje ({r.get('status', '')}).")

    def _create_pallet(self, ds, np_, ts):
        num = self._req(np_.get("number"), "Numer palety")
        if num in ds.pal_num: raise ValidationError(f"Paleta {num} już istnieje (aktywna).")
        return ds.put("pallets", {"id": np_["id"], "number": num, "active": 1, "closed": "", "created": ts[:10]})

    def _create_box(self, ds, nb, ts):
        num = self._req(nb.get("number"), "Numer pudła")
        if num in ds.box_num: raise ValidationError(f"Pudło {num} już istnieje (aktywne).")
        pal_id = ""
        if nb.get("pallet_id"):
            pal = ds.get("pallets", nb["pallet_id"])
            if not pal or not pal["active"]: raise ConflictError("Wybrana paleta nie istnieje lub została zamknięta.")
            pal_id = pal["id"]
        elif nb.get("new_pallet"): pal_id = self._create_pallet(ds, nb["new_pallet"], ts)["id"]
        if pal_id and ("PALLET", pal_id) in ds.prep_ref: raise ValidationError("Paleta jest przygotowana do utylizacji.")
        return ds.put("boxes", {"id": nb["id"], "number": num, "pallet_id": pal_id, "active": 1, "closed": "",
                                "created": ts[:10]})

    def _target_box(self, ds, p, ts):
        if p.get("box_id"):
            b = ds.get("boxes", p["box_id"])
            if not b or not b["active"]: raise ConflictError("Pudło nie istnieje lub zostało zamknięte (zmiana innego użytkownika).")
            if ("BOX", b["id"]) in ds.prep_ref: raise ValidationError(f"Pudło {b['number']} jest przygotowane do utylizacji.")
            return b
        if p.get("new_box"): return self._create_box(ds, p["new_box"], ts)
        raise ValidationError("Wybierz pudło.")

    # ---------- INVENTORY ----------
    def h_ADD_PART(self, ds, op, p):
        rep, pn = self._req(p.get("rep"), "Numer naprawy (REP)"), self._req(p.get("part_no"), "Numer części")
        b = self._target_box(ds, p, op["ts"])
        ds.put("parts", {"id": p["id"], "rep": rep, "part_no": pn, "box_id": b["id"], "added": op["ts"][:10],
                         "note": up(p.get("note")), "status": ST_OK, "prep_by": ""})
        loc = self.loc(ds, {"box_id": b["id"]})
        self._log(ds, op, "DODANIE CZĘŚCI", "CZĘŚĆ", p["id"], "", f"{rep}|{pn}|{loc}", f"Dodano część {pn} (REP {rep}) do {loc}")
        return {"msg": f"Dodano część {pn} do {loc}", "desc": f"Dodano część {pn} (REP {rep}) do {loc}", "id": p["id"]}

    def h_ADD_MISC(self, ds, op, p):
        pn = self._req(p.get("part_no"), "Część")
        ds.put("misc", {"id": p["id"], "rep_serial": up(p.get("rep_serial")), "added": op["ts"][:10], "part_no": pn,
                        "note": up(p.get("note"))})
        self._log(ds, op, "DODANIE CZĘŚCI (DEMOBIL/INNE)", "CZĘŚĆ INNA", p["id"], "", pn, f"Dodano część {pn} do arkusza CZĘŚCI")
        return {"msg": f"Dodano część {pn} (demobil / błędne zamówienie)", "id": p["id"]}

    def h_CREATE_PALLET(self, ds, op, p):
        r = self._create_pallet(ds, p, op["ts"])
        self._log(ds, op, "UTWORZENIE PALETY", "PALETA", r["id"], "", r["number"], f"Utworzono paletę {r['number']}")
        return {"msg": f"Utworzono paletę {r['number']}"}

    def h_CREATE_BOX(self, ds, op, p):
        r = self._create_box(ds, p, op["ts"])
        self._log(ds, op, "UTWORZENIE PUDŁA", "PUDŁO", r["id"], "", r["number"], f"Utworzono pudło {r['number']}")
        return {"msg": f"Utworzono pudło {r['number']}"}

    def _pallet_no(self, ds, pid):
        pal = ds.t["pallets"].get(pid); return pal["number"] if pal else "(BRAK)"

    def h_MOVE_BOX(self, ds, op, p):
        b = ds.get("boxes", p["box_id"])
        if not b or not b["active"]: raise ConflictError("Pudło nie istnieje lub zostało zamknięte.")
        if ("BOX", b["id"]) in ds.prep_ref or any(ds.t["parts"][i]["status"] != ST_OK for i in ds.parts_by_box.get(b["id"], ())):
            raise ValidationError("Pudło zawiera elementy przygotowane do utylizacji – nie można go przenieść.")
        if p.get("pallet_id"):
            pal = ds.get("pallets", p["pallet_id"])
            if not pal or not pal["active"]: raise ConflictError("Paleta docelowa nie istnieje lub została zamknięta.")
            new_id_ = pal["id"]
        elif p.get("new_pallet"): new_id_ = self._create_pallet(ds, p["new_pallet"], op["ts"])["id"]
        else: new_id_ = ""
        if new_id_ and ("PALLET", new_id_) in ds.prep_ref: raise ValidationError("Paleta docelowa jest przygotowana do utylizacji.")
        if new_id_ == b["pallet_id"]: raise ValidationError("Pudło już znajduje się w tym miejscu.")
        n = len(ds.parts_by_box.get(b["id"], ()))
        old, new = self._pallet_no(ds, b["pallet_id"]) if b["pallet_id"] else "(BEZ PALETY)", \
            self._pallet_no(ds, new_id_) if new_id_ else "(BEZ PALETY)"
        ds.put("boxes", {**b, "pallet_id": new_id_})
        self._log(ds, op, "PRZENIESIENIE PUDŁA", "PUDŁO", b["id"], old, new,
                  f"Pudło {b['number']} ({n} części): {old} → {new}")
        return {"msg": f"Przeniesiono pudło {b['number']} ({n} części) na {new}", "desc": f"Pudło {b['number']}: {old} → {new}"}

    def h_MOVE_PARTS(self, ds, op, p):
        ids = list(dict.fromkeys(p.get("part_ids") or []))
        if not ids: raise ValidationError("Nie zaznaczono żadnych części.")
        b = self._target_box(ds, p, op["ts"]); old = {}
        for pid in ids:
            pt = ds.get("parts", pid)
            if not pt: raise ConflictError("Część nie istnieje (zmiana innego użytkownika).")
            if pt["status"] != ST_OK: raise ValidationError(f"Część {pt['part_no']} jest przygotowana do utylizacji.")
            if pt["box_id"] == b["id"]: continue
            old[pid] = pt["box_id"]; ds.put("parts", {**pt, "box_id": b["id"]})
        if not old: raise ValidationError("Wszystkie wskazane części są już w tym pudle.")
        self._log(ds, op, "PRZENIESIENIE CZĘŚCI DO PUDŁA", "CZĘŚĆ", f"{len(old)} szt.", json.dumps(dict(list(old.items())[:20])),
                  b["number"], f"Przeniesiono {len(old)} części do pudła {b['number']}")
        return {"msg": f"Przeniesiono {len(old)} części do pudła {b['number']}"}

    def h_DELETE_BOX(self, ds, op, p):
        b = ds.get("boxes", p["box_id"])
        if not b or not b["active"]: raise ConflictError("Pudło nie istnieje lub zostało już zamknięte.")
        if ds.parts_by_box.get(b["id"]): raise ValidationError("Nie można usunąć pudła zawierającego aktywne części.")
        if ("BOX", b["id"]) in ds.prep_ref: raise ValidationError("Pudło jest przygotowane do utylizacji.")
        ds.put("boxes", {**b, "active": 0, "closed": "USUNIĘTE"})
        self._log(ds, op, "USUNIĘCIE PUDŁA", "PUDŁO", b["id"], b["number"], "", f"Usunięto puste pudło {b['number']}")
        return {"msg": f"Usunięto puste pudło {b['number']}"}

    def h_DELETE_PALLET(self, ds, op, p):
        pal = ds.get("pallets", p["pallet_id"])
        if not pal or not pal["active"]: raise ConflictError("Paleta nie istnieje lub została zamknięta.")
        if ds.boxes_by_pal.get(pal["id"]): raise ValidationError("Nie można usunąć palety zawierającej pudła.")
        if ("PALLET", pal["id"]) in ds.prep_ref: raise ValidationError("Paleta jest przygotowana do utylizacji.")
        ds.put("pallets", {**pal, "active": 0, "closed": "USUNIĘTA"})
        self._log(ds, op, "USUNIĘCIE PALETY", "PALETA", pal["id"], pal["number"], "", f"Usunięto pustą paletę {pal['number']}")
        return {"msg": f"Usunięto pustą paletę {pal['number']}"}

    # ---------- UNITS ----------
    def h_ADD_REPAIR_UNIT(self, ds, op, p):
        model, serial = self._req(p.get("model"), "Model"), self._req(p.get("serial"), "Numer seryjny")
        company = up(p.get("company"))
        fault = up(p.get("fault"))
        location = up(p.get("location"))
        nu = up(p.get("nu"))
        if nu not in ("N", "U"): raise ValidationError("Wybierz: NAPRAWA lub UTYLIZACJA.")
        self._check_serial(ds, serial)
        ds.put("repair_units", {
            "id": p["id"], "model": model, "serial": serial,
            "company": company, "fault": fault, "location": location,
            "received": op["ts"][:10], "nu": nu,
            "status": ST_OK, "disposal_no": "", "prep_by": ""
        })
        self._log(ds, op, "DODANIE JEDNOSTKI", "JEDNOSTKA", p["id"], "",
                  f"{model}|{serial}|{company}|{fault}|{location}|{nu}",
                  f"Dodano jednostkę {model} {serial} ({'NAPRAWA' if nu == 'N' else 'UTYLIZACJA'})")
        return {"msg": f"Dodano jednostkę {model} / {serial}", "id": p["id"]}

    def h_ADD_NEW_UNIT(self, ds, op, p):
        model, serial = self._req(p.get("model"), "Model"), self._req(p.get("serial"), "Numer seryjny")
        company = self._req(p.get("company"), "Firma")
        if company not in ("STOK PANASONIC", "NASZE"):
            raise ValidationError("Wybierz firmę: STOK PANASONIC lub NASZE.")
        self._check_serial(ds, serial)
        ds.put("new_units", {
            "id": p["id"], "model": model, "serial": serial, "company": company,
            "issue_date": "", "approval": "", "status": ST_OK, "added": op["ts"][:10]
        })
        self._log(ds, op, "DODANIE JEDNOSTKI NOWEJ", "JEDNOSTKA NOWA", p["id"], "",
                  f"{model}|{serial}|{company}", f"Dodano nową jednostkę {model} {serial} ({company})")
        return {"msg": f"Dodano nową jednostkę {model} / {serial}", "id": p["id"]}

    def h_ISSUE_UNIT(self, ds, op, p):
        u = ds.get("new_units", p["id"])
        if not u: raise ConflictError("Jednostka nie istnieje.")
        if u["status"] != ST_OK: raise ValidationError(f"Jednostka {u['serial']} została już wydana.")
        approval = self._req(p.get("approval"), "Approval")
        raw_date = str(p.get("date") or "").strip(); date = parse_date_any(p.get("date"))
        if raw_date and not date: raise ValidationError("Nieprawidłowa data wydania.")
        if not date: date = op["ts"][:10]
        ds.put("new_units", {**u, "status": ST_ISSUED, "issue_date": date, "approval": approval})
        self._log(ds, op, "WYDANIE JEDNOSTKI", "JEDNOSTKA NOWA", u["id"], ST_OK, f"{ST_ISSUED}|{date}|{approval}",
                  f"Wydano {u['model']} {u['serial']}, approval {approval}")
        return {"msg": f"Wydano jednostkę {u['serial']} (approval {approval})"}

    def h_EDIT(self, ds, op, p):
        tb = p["table"]; r = ds.get(tb, p["id"])
        if not r: raise ConflictError("Rekord nie istnieje (został zmieniony lub usunięty).")
        allowed = set(EDITABLE.get(tb, ())) | (EDIT_ADMIN.get(tb, set()) if op["_role"] >= 3 else set())
        if tb in ("repair_units",) and r["status"] == ST_ARCH and op["_role"] < 3:
            raise ValidationError("Jednostki zutylizowanej nie można edytować (historia).")
        new = dict(r); ch = []
        for f, v in (p.get("fields") or {}).items():
            if f not in allowed: raise PermissionDenied(f"Pole „{f}” nie podlega edycji.")
            if f in DATE_FIELDS:
                raw = str(v or "").strip(); v = parse_date_any(v)
                if raw and not v: raise ValidationError(f"Pole „{f}”: nieprawidłowa data.")
            else: v = up(v)
            if f in ("rep", "part_no", "model", "serial") and not v: raise ValidationError(f"Pole „{f}” jest wymagane.")
            if f == "nu" and v not in ("N", "U"): raise ValidationError("Wybierz: NAPRAWA lub UTYLIZACJA.")
            if f == "serial": self._check_serial(ds, v, (tb, r["id"]))
            if v != r.get(f): ch.append((f, r.get(f), v)); new[f] = v
        if not ch: raise ValidationError("Brak zmian do zapisania.")
        ds.put(tb, new)
        for f, o, n in ch:
            self._log(ds, op, "EDYCJA DANYCH", tb.upper(), r["id"], f"{f}={o}", f"{f}={n}", f"Zmieniono {f}: {o} → {n}")
        return {"msg": "Zapisano zmiany", "desc": f"Edycja {tb}: " + ", ".join(f"{f}" for f, _, _ in ch)}

    # ---------- DISPOSAL: przygotowanie ----------
    def _prep_row(self, ds, op, kind, ref, loc=""):
        ds.put("prepared", {"id": f"{kind}:{ref}", "kind": kind, "ref_id": ref, "added_by": op["user"],
                            "added_ts": op["ts"], "loc": loc})

    def _prep_part(self, ds, op, pid):
        pt = ds.get("parts", pid)
        if not pt: raise ConflictError("Część nie istnieje (została zutylizowana lub usunięta).")
        if pt["status"] != ST_OK: return False
        ds.put("parts", {**pt, "status": ST_PREP, "prep_by": op["user"]})
        self._prep_row(ds, op, "PART", pid, self.loc(ds, pt)); return True

    def _prep_box(self, ds, op, bid):
        b = ds.get("boxes", bid)
        if not b or not b["active"]: raise ConflictError("Pudło nie istnieje lub zostało zamknięte.")
        n = 0
        for pid in sorted(ds.parts_by_box.get(bid, ())): n += self._prep_part(ds, op, pid)
        if ("BOX", bid) not in ds.prep_ref: self._prep_row(ds, op, "BOX", bid)
        return n

    def h_PREP_ADD(self, ds, op, p):
        added = skipped = 0; units = 0
        for it in p.get("items") or []:
            k, rid = it["kind"], it["id"]
            if k == "PART":
                if self._prep_part(ds, op, rid): added += 1
                else: skipped += 1
            elif k == "UNIT":
                u = ds.get("repair_units", rid)
                if not u: raise ConflictError("Jednostka nie istnieje.")
                if u["status"] == ST_ARCH: raise ValidationError(f"Jednostka {u['serial']} została już zutylizowana.")
                if u["status"] == ST_PREP: skipped += 1; continue
                ds.put("repair_units", {**u, "status": ST_PREP, "prep_by": op["user"]})
                self._prep_row(ds, op, "UNIT", rid); units += 1
            elif k == "BOX":
                tot = len(ds.parts_by_box.get(rid, ())); n = self._prep_box(ds, op, rid); added += n; skipped += tot - n
            elif k == "PALLET":
                pal = ds.get("pallets", rid)
                if not pal or not pal["active"]: raise ConflictError("Paleta nie istnieje lub została zamknięta.")
                for bid in sorted(ds.boxes_by_pal.get(rid, ())):
                    tot = len(ds.parts_by_box.get(bid, ())); n = self._prep_box(ds, op, bid); added += n; skipped += tot - n
                if ("PALLET", rid) not in ds.prep_ref: self._prep_row(ds, op, "PALLET", rid)
            else: raise ValidationError("Nieznany rodzaj elementu.")
        if not (added or units or skipped): raise ValidationError("Nie wskazano żadnych elementów.")
        msg = f"Do utylizacji dodano: części {added}, jednostki {units}; pominięto duplikaty: {skipped}"
        self._log(ds, op, "PRZYGOTOWANIE UTYLIZACJI", "UTYLIZACJA", "PRZYGOTOWANE", "", f"+{added}c +{units}j", msg)
        return {"msg": msg, "added": added + units, "skipped": skipped}

    def _own_check(self, op, row):
        if op["_role"] < 2 and row["added_by"] != op["user"]:
            raise PermissionDenied("Element dodał inny użytkownik – usunąć go z listy może KIEROWNIK.")

    def _unprep_part(self, ds, op, pid):
        row = ds.get("prepared", f"PART:{pid}")
        if not row: return 0
        self._own_check(op, row); ds.delete("prepared", row["id"])
        pt = ds.get("parts", pid)
        if pt:
            ds.put("parts", {**pt, "status": ST_OK, "prep_by": ""})
            bx = ds.t["boxes"].get(pt["box_id"])
            for key in (f"BOX:{pt['box_id']}", f"PALLET:{bx['pallet_id']}" if bx and bx["pallet_id"] else None):
                if key and ds.peek("prepared", key): ds.delete("prepared", key)
        return 1

    def _unprep_box(self, ds, op, bid):
        n = 0
        if ds.peek("prepared", f"BOX:{bid}"):
            self._own_check(op, ds.peek("prepared", f"BOX:{bid}")); ds.delete("prepared", f"BOX:{bid}")
        for pid in sorted(ds.parts_by_box.get(bid, ())): n += self._unprep_part(ds, op, pid)
        return n

    def h_PREP_REMOVE(self, ds, op, p):
        n = 0
        for it in p.get("items") or []:
            k, rid = it["kind"], it["id"]
            if k == "PART": n += self._unprep_part(ds, op, rid)
            elif k == "UNIT":
                row = ds.get("prepared", f"UNIT:{rid}")
                if row:
                    self._own_check(op, row); ds.delete("prepared", row["id"]); u = ds.get("repair_units", rid)
                    if u and u["status"] == ST_PREP: ds.put("repair_units", {**u, "status": ST_OK, "prep_by": ""})
                    n += 1
            elif k == "BOX": n += self._unprep_box(ds, op, rid)
            elif k == "PALLET":
                if ds.peek("prepared", f"PALLET:{rid}"): ds.delete("prepared", f"PALLET:{rid}")
                for bid in sorted(ds.boxes_by_pal.get(rid, ())): n += self._unprep_box(ds, op, bid)
        self._log(ds, op, "USUNIĘCIE Z PRZYGOTOWANEJ UTYLIZACJI", "UTYLIZACJA", "PRZYGOTOWANE", n, "", f"Usunięto z listy: {n}")
        return {"msg": f"Usunięto z listy do utylizacji: {n}"}

    # ---------- DISPOSAL: zatwierdzenie ----------
    def h_APPROVE_DISPOSAL(self, ds, op, p):
        prep = list(ds.t["prepared"].values())
        if not prep: raise ValidationError("Brak elementów do zatwierdzenia.")
        prow = [r for r in prep if r["kind"] == "PART"]; urow = [r for r in prep if r["kind"] == "UNIT"]
        scopes = [r for r in prep if r["kind"] in ("BOX", "PALLET")]
        exp = p.get("expect")
        if exp and (exp.get("parts"), exp.get("units")) != (len(prow), len(urow)):
            raise ConflictError("Lista przygotowanej utylizacji została zmieniona przez innego użytkownika – odśwież i sprawdź ją ponownie.")
        parts = []
        for r in prow:
            pt = ds.get("parts", r["ref_id"])
            if not pt or pt["status"] != ST_PREP: raise ConflictError("Część z listy została zmieniona lub usunięta przez innego użytkownika.")
            if self.loc(ds, pt) != r["loc"]:
                raise ConflictError(f"Lokalizacja części {pt['part_no']} zmieniła się ({r['loc']} → {self.loc(ds, pt)}). Przygotuj utylizację ponownie.")
            parts.append(pt)
        units = []
        for r in urow:
            u = ds.get("repair_units", r["ref_id"])
            if not u or u["status"] != ST_PREP: raise ConflictError("Jednostka z listy została zmieniona przez innego użytkownika.")
            units.append(u)
        for s in scopes:
            if s["kind"] == "BOX":
                b = ds.get("boxes", s["ref_id"])
                if not b or not b["active"]: raise ConflictError("Pudło z listy zostało zamknięte lub usunięte.")
                if any(f"PART:{i}" not in ds.t["prepared"] for i in ds.parts_by_box.get(b["id"], ())):
                    raise ConflictError(f"Zawartość pudła {b['number']} zmieniła się po przygotowaniu utylizacji.")
            else:
                pal = ds.get("pallets", s["ref_id"])
                if not pal or not pal["active"]: raise ConflictError("Paleta z listy została zamknięta lub usunięta.")
                if any(f"BOX:{i}" not in ds.t["prepared"] for i in ds.boxes_by_pal.get(pal["id"], ())):
                    raise ConflictError(f"Zawartość palety {pal['number']} zmieniła się po przygotowaniu utylizacji.")
        date = op["ts"][:10]
        seq = max((n["seq"] for n in ds.t["numbers"].values()), default=0) + 1
        no = f"{fmt_date(date)}-{seq:04d}"
        if any(n["number"] == no for n in ds.t["numbers"].values()): raise ConflictError("Numer utylizacji już istnieje.")
        ds.put("numbers", {"id": str(seq), "seq": seq, "date": date, "number": no, "op_id": op["op_id"]})
        boxes = {pt["box_id"] for pt in parts} | {s["ref_id"] for s in scopes if s["kind"] == "BOX"}
        pallets = {ds.t["boxes"][b]["pallet_id"] for b in boxes if b in ds.t["boxes"] and ds.t["boxes"][b]["pallet_id"]}
        pallets |= {s["ref_id"] for s in scopes if s["kind"] == "PALLET"}
        ds.put("disp_headers", {"id": no, "lp": len(ds.t["disp_headers"]) + 1, "number": no, "date": date,
                                "user": op["user"], "n_units": len(units), "n_parts": len(parts), "n_boxes": len(boxes),
                                "n_pallets": len(pallets), "status": "ZATWIERDZONA"})
        for u in units:
            ds.put("repair_units", {**u, "status": ST_ARCH, "disposal_no": no, "prep_by": ""})
            ds.put("disp_details", {"id": f"D:{no}:{u['id']}", "disposal_no": no, "type": "JEDNOSTKA", "date": date,
                                    "rep": "", "part_no": "", "serial": u["serial"], "model": u["model"], "box_no": "",
                                    "pal_no": "", "orig_id": u["id"], "box_id": "", "pallet_id": "", "restored": 0})
        for pt in parts:
            bx = ds.t["boxes"].get(pt["box_id"]); pal = ds.t["pallets"].get(bx["pallet_id"]) if bx and bx["pallet_id"] else None
            bno, pno = (bx["number"] if bx else ""), (pal["number"] if pal else "")
            ds.put("archive", {"id": f"{pt['id']}@{no}", "orig_id": pt["id"], "rep": pt["rep"], "part_no": pt["part_no"],
                               "box_no": bno, "pal_no": pno, "added": pt["added"], "disposed": date, "disposal_no": no,
                               "box_id": pt["box_id"], "pallet_id": bx["pallet_id"] if bx else "", "note": pt["note"],
                               "restored": 0, "restored_ts": ""})
            ds.put("disp_details", {"id": f"D:{no}:{pt['id']}", "disposal_no": no, "type": "CZĘŚĆ", "date": date,
                                    "rep": pt["rep"], "part_no": pt["part_no"], "serial": "", "model": "", "box_no": bno,
                                    "pal_no": pno, "orig_id": pt["id"], "box_id": pt["box_id"],
                                    "pallet_id": bx["pallet_id"] if bx else "", "restored": 0})
            ds.delete("parts", pt["id"])
        for s in scopes:
            if s["kind"] == "BOX": ds.upd("boxes", s["ref_id"], active=0, closed="UTYLIZACJA")
        for s in scopes:
            if s["kind"] == "PALLET": ds.upd("pallets", s["ref_id"], active=0, closed="UTYLIZACJA")
        for r in prep: ds.delete("prepared", r["id"])
        desc = f"Zatwierdzono utylizację {no}: jednostki {len(units)}, części {len(parts)}, pudła {len(boxes)}, palety {len(pallets)}"
        self._log(ds, op, "ZATWIERDZENIE UTYLIZACJI", "UTYLIZACJA", no, "", f"{len(units)}j/{len(parts)}c", desc, disposal=no)
        return {"msg": desc, "desc": desc, "disposal_no": no, "undo": {"k": "disp", "no": no}}

    # ---------- ARCHIVE: dostępność pudeł, przywracanie ----------
    def _box_available(self, ds, bid):
        b = ds.t["boxes"].get(bid)
        if not b: return False
        if b["active"]: return True
        if b["number"] in ds.box_num: return False
        if b["pallet_id"]:
            pal = ds.t["pallets"].get(b["pallet_id"])
            if not pal or (not pal["active"] and pal["number"] in ds.pal_num): return False
        return True

    def _reopen_box(self, ds, bid):
        b = ds.get("boxes", bid)
        if b["active"]: return b
        if b["pallet_id"]:
            pal = ds.get("pallets", b["pallet_id"])
            if not pal["active"]: ds.put("pallets", {**pal, "active": 1, "closed": ""})
        return ds.put("boxes", {**b, "active": 1, "closed": ""})

    def _recompute_header(self, ds, no):
        det = [d for d in ds.t["disp_details"].values() if d["disposal_no"] == no]
        n = sum(1 for d in det if d["restored"])
        st = "PRZYWRÓCONA" if det and n == len(det) else ("CZĘŚCIOWO PRZYWRÓCONA" if n else "ZATWIERDZONA")
        h = ds.get("disp_headers", no)
        if h and h["status"] != st: ds.put("disp_headers", {**h, "status": st})

    def _restore_item(self, ds, d, box_id, ts):
        if d["type"] == "JEDNOSTKA":
            u = ds.get("repair_units", d["orig_id"])
            if not u or u["status"] != ST_ARCH: raise ConflictError(f"Jednostka {d['serial']} nie jest zarchiwizowana.")
            ds.put("repair_units", {**u, "status": ST_OK, "disposal_no": "", "prep_by": ""})
        else:
            ar = ds.get("archive", f"{d['orig_id']}@{d['disposal_no']}")
            if not ar: raise ConflictError("Brak wpisu archiwalnego dla części.")
            if ds.peek("parts", d["orig_id"]): raise ConflictError(f"Część {d['part_no']} jest już na stanie.")
            ds.put("parts", {"id": d["orig_id"], "rep": ar["rep"], "part_no": ar["part_no"], "box_id": box_id,
                             "added": ar["added"], "note": ar["note"], "status": ST_OK, "prep_by": ""})
            ds.put("archive", {**ar, "restored": 1, "restored_ts": ts})
        ds.put("disp_details", {**ds.get("disp_details", d["id"]), "restored": 1})

    def plan_restore(self, ds, no, detail_ids):
        """Dla interfejsu: które elementy wymagają wskazania nowej lokalizacji."""
        need = []
        for did in detail_ids:
            d = ds.t["disp_details"].get(did)
            if d and d["type"] == "CZĘŚĆ" and not d["restored"] and not self._box_available(ds, d["box_id"]): need.append(did)
        return need

    def h_RESTORE(self, ds, op, p):
        no = p["disposal_no"]; ids = list(dict.fromkeys(p.get("detail_ids") or []))
        if not ids: raise ValidationError("Nie wskazano elementów do przywrócenia.")
        items = []
        for did in ids:
            d = ds.get("disp_details", did)
            if not d or d["disposal_no"] != no: raise ConflictError("Element nie należy do tej utylizacji.")
            if d["restored"]: raise ValidationError("Element został już przywrócony.")
            items.append(d)
        need = [d["id"] for d in items if d["type"] == "CZĘŚĆ" and not self._box_available(ds, d["box_id"])]
        reloc_box = None
        if need:
            rl = p.get("relocation")
            if not rl: raise NeedsLocation("Pierwotne pudło jest niedostępne – wskaż nowe pudło i paletę.", need)
            reloc_box = self._target_box(ds, {"box_id": rl.get("box_id"), "new_box": rl.get("new_box")}, op["ts"])
        parts_n = units_n = 0
        for d in items:
            if d["type"] == "JEDNOSTKA": self._restore_item(ds, d, "", op["ts"]); units_n += 1
            else:
                if d["id"] in need: bid = reloc_box["id"]
                else: bid = self._reopen_box(ds, d["box_id"])["id"]
                self._restore_item(ds, d, bid, op["ts"]); parts_n += 1
        self._recompute_header(ds, no)
        desc = f"Przywrócono z utylizacji {no}: części {parts_n}, jednostki {units_n}"
        self._log(ds, op, "PRZYWRÓCENIE Z ARCHIWUM", "UTYLIZACJA", no, "", f"{parts_n}c/{units_n}j", desc, disposal=no)
        return {"msg": desc, "desc": desc, "disposal_no": no}

    # ---------- COFANIE ----------
    def h_UNDO(self, ds, op, p):
        window = to_int((ds.peek("settings", "undo_minutes") or {}).get("value")) or UNDO_DEFAULT_MIN
        cands = sorted((j for j in ds.t["ops_journal"].values() if j["status"] == OPS_DONE and j["undo"]),
                       key=lambda j: -j["seq"])
        if not cands: raise ValidationError("Brak operacji możliwej do cofnięcia.")
        j = cands[0]
        age = (dt.datetime.fromisoformat(op["ts"].replace(" ", "T")) - dt.datetime.fromisoformat(j["ts"].replace(" ", "T"))).total_seconds() / 60
        if age > window:
            raise ConflictError(f"Minął limit czasu na cofnięcie ({window} min). Użyj funkcji przywracania z historii utylizacji.")
        data = json.loads(j["undo"])
        if data["k"] == "disp": self._undo_disposal(ds, op, data["no"])
        else: self._undo_changeset(ds, data["ch"])
        ds.put("ops_journal", {**ds.get("ops_journal", j["id"]), "status": OPS_UNDONE})
        self._log(ds, op, "COFNIĘCIE OPERACJI", "OPERACJA", j["id"], j["type"], OPS_UNDONE,
                  f"Cofnięto: {j['desc']}", disposal=j["disposal_no"])
        return {"msg": f"Cofnięto operację: {j['desc']}", "desc": f"Cofnięto: {j['desc']}", "disposal_no": j["disposal_no"]}

    def _undo_changeset(self, ds, ch):
        unsafe = "Cofnięcie niemożliwe – dane zostały zmienione po tej operacji. Użyj odpowiedniej funkcji zamiast cofania."
        for tb, id_, before, after_ver in reversed(ch):
            cur = ds.get(tb, id_)
            if after_ver is None:
                if cur is not None: raise ConflictError(unsafe)
                ds.put(tb, before)
            else:
                if cur is None or cur["ver"] != after_ver: raise ConflictError(unsafe)
                if before is None: ds.delete(tb, id_)
                else: ds.put(tb, before)
        for tb, id_, before, after_ver in ch:   # kontrola spójności odwołań
            r = ds.peek(tb, id_)
            if tb == "parts" and r:
                b = ds.t["boxes"].get(r["box_id"])
                if not b or not b["active"]: raise ConflictError(unsafe)
            if tb == "boxes" and r and r["active"] and r["pallet_id"]:
                pal = ds.t["pallets"].get(r["pallet_id"])
                if not pal or not pal["active"]: raise ConflictError(unsafe)
            if tb in ("pallets", "boxes") and r is None and before is None:
                if (tb == "pallets" and ds.boxes_by_pal.get(id_)) or (tb == "boxes" and ds.parts_by_box.get(id_)):
                    raise ConflictError(unsafe)

    def _undo_disposal(self, ds, op, no):
        unsafe = ("Cofnięcie utylizacji niemożliwe, bo dane zmieniły się po operacji "
                  "(np. numer pudła użyto ponownie). Użyj przywracania z historii utylizacji.")
        det = [d for d in ds.t["disp_details"].values() if d["disposal_no"] == no and not d["restored"]]
        for d in det:
            if d["type"] == "CZĘŚĆ":
                if ds.peek("parts", d["orig_id"]) or not self._box_available(ds, d["box_id"]): raise ConflictError(unsafe)
            else:
                u = ds.peek("repair_units", d["orig_id"])
                if not u or u["status"] != ST_ARCH or u["disposal_no"] != no: raise ConflictError(unsafe)
        for d in det:
            bid = self._reopen_box(ds, d["box_id"])["id"] if d["type"] == "CZĘŚĆ" else ""
            self._restore_item(ds, d, bid, op["ts"])
        # zamknięte pudła/palety bez części (całe pudło/paleta) też wracają
        for bid in {d["box_id"] for d in ds.t["disp_details"].values() if d["disposal_no"] == no and d["box_id"]}:
            b = ds.t["boxes"].get(bid)
            if b and not b["active"] and b["closed"] == "UTYLIZACJA" and self._box_available(ds, bid): self._reopen_box(ds, bid)
        self._recompute_header(ds, no)

    # ---------- WYDANIA I ZWROTY (magazyn, demobil, serwis) ----------
    def _date_param(self, p, key, op, required=False):
        raw = str(p.get(key) or "").strip(); d = parse_date_any(p.get(key))
        if raw and not d: raise ValidationError(f"Nieprawidłowa data ({key}).")
        if required and not d: raise ValidationError(f"Podaj poprawną datę ({key}).")
        return d or (op["ts"][:10] if not required else "")

    def h_ISSUE_PART(self, ds, op, p):
        tb = p.get("table")
        if tb not in ("parts", "misc"): raise ValidationError("Nieznana tabela źródła (parts lub misc).")
        r = ds.get(tb, p["id"])
        if not r: raise ConflictError("Część nie istnieje (zmiana innego użytkownika).")
        if tb == "parts" and r["status"] != ST_OK: raise ValidationError("Część przygotowana do utylizacji – nie można jej wydać.")
        recipient = self._req(p.get("recipient"), "Odbiorca")
        rep = up(p.get("rep")); date = self._date_param(p, "date", op); document = up(p.get("document"))
        for rv in ds.t["reservations"].values():
            if rv["src_table"] == tb and rv["ref_id"] == r["id"] and rv["rep"] != rep:
                raise ValidationError(f"Część zarezerwowana dla naprawy {rv['rep']} – najpierw usuń rezerwację.")
        part_no = r.get("part_no", "")
        ds.delete(tb, r["id"])
        for rv in list(ds.t["reservations"].values()):
            if rv["src_table"] == tb and rv["ref_id"] == r["id"]: ds.delete("reservations", rv["id"])
        iid = f"I:{op['op_id']}"
        ds.put("issues", {"id": iid, "ts": op["ts"], "kind": "DEMOBIL" if tb == "misc" else "CZĘŚĆ",
                          "src_table": tb, "ref_id": r["id"], "rep": rep, "recipient": recipient,
                          "document": document, "doc_date": date, "part_no": part_no, "note": up(p.get("note")),
                          "returned": 0, "return_ts": "", "return_condition": ""})
        self._log(ds, op, "WYDANIE CZĘŚCI", "CZĘŚĆ", r["id"], tb, f"{recipient}|{rep}|{document}",
                  f"Wydano {part_no} ({'demobil' if tb == 'misc' else 'magazyn'}) dla {recipient}, REP {rep or '-'}, dok. {document or '-'}")
        return {"msg": f"Wydano część {part_no} dla {recipient}", "id": iid}

    def h_DELETE_PART(self, ds, op, p):
        tb = p.get("table")
        if tb not in ("parts", "misc"): raise ValidationError("Nieznana tabela (parts lub misc).")
        r = ds.get(tb, p["id"])
        if not r: raise ConflictError("Część nie istnieje (zmiana innego użytkownika).")
        if tb == "parts":
            if r["status"] != ST_OK: raise ValidationError("Część przygotowana do utylizacji – najpierw zdejmij ją z listy utylizacji.")
            if any(rv["src_table"] == tb and rv["ref_id"] == r["id"] for rv in ds.t["reservations"].values()):
                raise ValidationError("Część jest zarezerwowana pod naprawę – najpierw zdejmij rezerwację.")
        ds.delete(tb, r["id"])
        for rv in list(ds.t["reservations"].values()):
            if rv["src_table"] == tb and rv["ref_id"] == r["id"]: ds.delete("reservations", rv["id"])
        self._log(ds, op, "USUNIĘCIE CZĘŚCI", "CZĘŚĆ", r["id"], tb, r.get("part_no", ""),
                  f"Usunięto {r.get('part_no', '')} z {'magazynu' if tb == 'parts' else 'demobilu'} (powód: {up(p.get('reason')) or '-'})")
        return {"msg": f"Usunięto część {r.get('part_no', '')}"}

    def h_RETURN_PART(self, ds, op, p):
        issue = ds.get("issues", p["issue_id"])
        if not issue: raise ConflictError("Pozycja wydania nie istnieje.")
        if issue["returned"]: raise ValidationError("Ta pozycja została już zwrócona.")
        cond = up(p.get("condition")) or "OK"
        if cond not in ("OK", "DAMAGED"): raise ValidationError("Stan zwrotu: OK lub DAMAGED.")
        to = up(p.get("to")) or ("DEMOBIL" if issue["src_table"] == "misc" else "STOCK")
        if to not in ("STOCK", "DEMOBIL"): raise ValidationError("Miejsce zwrotu: STOCK lub DEMOBIL.")
        box = self._target_box(ds, p, op["ts"]) if (to == "STOCK" or cond == "DAMAGED") else None
        part_no = issue["part_no"]; note = up(p.get("note"))
        if cond == "OK":
            if to == "DEMOBIL":
                if ds.peek("misc", issue["ref_id"]): raise ConflictError("Część demobilu już istnieje w CZĘŚCI.")
                ds.put("misc", {"id": issue["ref_id"], "rep_serial": issue["rep"], "added": op["ts"][:10],
                                "part_no": part_no, "note": note})
            else:
                if ds.peek("parts", issue["ref_id"]): raise ConflictError("Część już jest na stanie.")
                ds.put("parts", {"id": issue["ref_id"], "rep": issue["rep"], "part_no": part_no, "box_id": box["id"],
                                 "added": op["ts"][:10], "note": note, "status": ST_OK, "prep_by": ""})
            ret_to = to
        else:
            new_pid = issue["ref_id"] if issue["src_table"] == "parts" else f"P:{op['op_id']}"
            if ds.peek("parts", new_pid): raise ConflictError("Część już jest na stanie.")
            ds.put("parts", {"id": new_pid, "rep": issue["rep"], "part_no": part_no, "box_id": box["id"],
                             "added": op["ts"][:10], "note": (note + " " if note else "") + "USZKODZONA PRZY ZWROCIE",
                             "status": ST_PREP, "prep_by": op["user"]})
            ds.put("prepared", {"id": f"PART:{new_pid}", "kind": "PART", "ref_id": new_pid, "added_by": op["user"],
                                "added_ts": op["ts"], "loc": self.loc(ds, {"box_id": box["id"]})})
            ret_to = "UTYLIZACJA"
        ds.put("issues", {**issue, "returned": 1, "return_ts": op["ts"], "return_condition": f"{cond}|{ret_to}"})
        self._log(ds, op, "ZWROT CZĘŚCI", "CZĘŚĆ", issue["ref_id"], issue["recipient"], f"{cond}|{ret_to}",
                  f"Zwrot {part_no} od {issue['recipient']}: {cond}, do {ret_to}")
        return {"msg": f"Przyjęto zwrot {part_no} ({cond}, do {ret_to})"}

    def h_ISSUE_REPAIR_UNIT(self, ds, op, p):
        u = ds.get("repair_units", p["id"])
        if not u: raise ConflictError("Jednostka nie istnieje.")
        if u["status"] != ST_OK: raise ValidationError(f"Jednostka ma status {u['status']} – nie można jej wydać.")
        recipient = self._req(p.get("recipient"), "Odbiorca")
        document = self._req(p.get("document"), "Numer dokumentu")
        rep = up(p.get("rep")); date = self._date_param(p, "date", op)
        ds.put("repair_units", {**u, "status": ST_ISSUED, "rep": rep})
        iid = f"I:{op['op_id']}"
        ds.put("issues", {"id": iid, "ts": op["ts"], "kind": "JEDNOSTKA NAPRAWY", "src_table": "repair_units",
                          "ref_id": u["id"], "rep": rep, "recipient": recipient, "document": document, "doc_date": date,
                          "part_no": f"{u['model']} / {u['serial']}", "note": up(p.get("note")),
                          "returned": 0, "return_ts": "", "return_condition": ""})
        self._log(ds, op, "WYDANIE JEDNOSTKI Z NAPRAWY", "JEDNOSTKA", u["id"], ST_OK,
                  f"{ST_ISSUED}|{recipient}|{document}", f"Wydano jednostkę {u['model']} {u['serial']} dla {recipient}, dok. {document}")
        return {"msg": f"Wydano jednostkę {u['serial']} dla {recipient}", "id": iid}

    def h_RETURN_REPAIR_UNIT(self, ds, op, p):
        issue = ds.get("issues", p["issue_id"])
        if not issue or issue["src_table"] != "repair_units": raise ConflictError("Pozycja wydania jednostki nie istnieje.")
        if issue["returned"]: raise ValidationError("Jednostka została już zwrócona.")
        u = ds.get("repair_units", issue["ref_id"])
        if not u: raise ConflictError("Jednostka nie istnieje.")
        ds.put("repair_units", {**u, "status": ST_OK})
        ds.put("issues", {**issue, "returned": 1, "return_ts": op["ts"], "return_condition": "OK|NAPRAWA"})
        self._log(ds, op, "ZWROT JEDNOSTKI Z NAPRAWY", "JEDNOSTKA", u["id"], ST_ISSUED, ST_OK,
                  f"Przyjęto zwrot jednostki {u['model']} {u['serial']} od {issue['recipient']}")
        return {"msg": f"Przyjęto zwrot jednostki {u['serial']}"}

    # ---------- ZAPOTRZEBOWANIA, REZERWACJE, ZAMÓWIENIA, REKLAMACJE, KATALOG ----------
    def h_REQUEST_ADD(self, ds, op, p):
        rep = self._req(p.get("rep"), "Numer REP"); requester = self._req(p.get("requester"), "Serwisant")
        items = p.get("items") or []
        if not items: raise ValidationError("Dodaj przynajmniej jedną pozycję zapotrzebowania.")
        rid = f"Q:{op['op_id']}"
        ds.put("requests", {"id": rid, "created": op["ts"], "requester": requester, "rep": rep,
                            "items": json.dumps(items, ensure_ascii=False), "status": REQ_NEW, "note": up(p.get("note"))})
        self._log(ds, op, "ZAPOTRZEBOWANIE", "ZAPOTRZEBOWANIE", rid, "", rep, f"Zapotrzebowanie {requester} do REP {rep} ({len(items)} poz.)")
        return {"msg": f"Dodano zapotrzebowanie do REP {rep}", "id": rid}

    def h_REQUEST_UPDATE(self, ds, op, p):
        r = ds.get("requests", p["id"])
        if not r: raise ConflictError("Zapotrzebowanie nie istnieje.")
        st = up(p.get("status"))
        if st not in (REQ_NEW, REQ_PREP, REQ_ISSUED): raise ValidationError("Status: NOWE, PRZYGOTOWANE lub WYDANE.")
        ds.put("requests", {**r, "status": st})
        self._log(ds, op, "ZMIANA ZAPOTRZEBOWANIA", "ZAPOTRZEBOWANIE", r["id"], r["status"], st, f"Zapotrzebowanie {r['id']}: {r['status']} → {st}")
        return {"msg": f"Status zapotrzebowania: {st}"}

    def h_RESERVE_ADD(self, ds, op, p):
        tb = p.get("table")
        if tb not in ("parts", "misc"): raise ValidationError("Nieznana tabela (parts lub misc).")
        r = ds.get(tb, p["id"])
        if not r: raise ConflictError("Część nie istnieje.")
        rep = self._req(p.get("rep"), "Numer REP")
        for rv in ds.t["reservations"].values():
            if rv["src_table"] == tb and rv["ref_id"] == r["id"]:
                raise ValidationError(f"Część już zarezerwowana dla naprawy {rv['rep']}.")
        ds.put("reservations", {"id": f"R:{op['op_id']}", "rep": rep, "src_table": tb, "ref_id": r["id"],
                                "part_no": r.get("part_no", ""), "reserved_by": op["user"], "created": op["ts"]})
        self._log(ds, op, "REZERWACJA CZĘŚCI", "CZĘŚĆ", r["id"], "", rep, f"Zarezerwowano {r.get('part_no', '')} dla REP {rep}")
        return {"msg": f"Zarezerwowano część dla REP {rep}"}

    def h_RESERVE_REMOVE(self, ds, op, p):
        rv = ds.get("reservations", p["id"])
        if not rv: raise ConflictError("Rezerwacja nie istnieje.")
        ds.delete("reservations", rv["id"])
        self._log(ds, op, "ZDJĘCIE REZERWACJI", "CZĘŚĆ", rv["ref_id"], rv["rep"], "", f"Zdjęto rezerwację {rv['part_no']} z REP {rv['rep']}")
        return {"msg": "Zdjęto rezerwację"}

    def h_ORDER_ADD(self, ds, op, p):
        rep = self._req(p.get("rep"), "Numer REP"); part_no = self._req(p.get("part_no"), "Numer części")
        expected = self._date_param(p, "expected", op, required=True)
        oid = f"Z:{op['op_id']}"
        ds.put("orders", {"id": oid, "rep": rep, "part_no": part_no, "qty": max(1, to_int(p.get("qty"))),
                          "expected": expected, "status": ORD_PENDING, "created": op["ts"][:10], "note": up(p.get("note"))})
        self._log(ds, op, "ZAMÓWIENIE CZĘŚCI", "ZAMÓWIENIE", oid, "", part_no, f"Zamówiono {part_no} ({p.get('qty', 1)} szt.) do REP {rep}, oczekiwana {expected}")
        return {"msg": f"Dodano zamówienie: {part_no} do REP {rep}", "id": oid}

    def h_ORDER_RECEIVE(self, ds, op, p):
        o = ds.get("orders", p["id"])
        if not o: raise ConflictError("Zamówienie nie istnieje.")
        if o["status"] == ORD_RECEIVED: raise ValidationError("Zamówienie już przyjęte.")
        box = self._target_box(ds, p, op["ts"])
        n = max(1, to_int(o["qty"]))
        for i in range(n):
            ds.put("parts", {"id": f"P:{op['op_id']}:{i}", "rep": o["rep"], "part_no": o["part_no"], "box_id": box["id"],
                             "added": op["ts"][:10], "note": up(p.get("note")) or f"Przyjęcie zamówienia {o['id']}",
                             "status": ST_OK, "prep_by": ""})
        ds.put("orders", {**o, "status": ORD_RECEIVED, "received": op["ts"][:10]})
        self._log(ds, op, "PRZYJĘCIE ZAMÓWIENIA", "ZAMÓWIENIE", o["id"], ORD_PENDING, ORD_RECEIVED,
                  f"Przyjęto {n} szt. {o['part_no']} do REP {o['rep']} do pudła {box['number']}")
        return {"msg": f"Przyjęto {n} szt. {o['part_no']} dla REP {o['rep']}"}

    def h_CLAIM_ADD(self, ds, op, p):
        supplier = self._req(p.get("supplier"), "Dostawca"); part_no = self._req(p.get("part_no"), "Numer części")
        ship = self._date_param(p, "ship_date", op)
        cid = f"K:{op['op_id']}"
        ds.put("claims", {"id": cid, "supplier": supplier, "part_no": part_no, "status": CLAIM_NEW,
                          "ship_date": ship, "tracking_no": up(p.get("tracking_no")), "note": up(p.get("note"))})
        self._log(ds, op, "REKLAMACJA", "REKLAMACJA", cid, "", part_no, f"Reklamacja {part_no} do dostawcy {supplier}")
        return {"msg": f"Dodano reklamację: {part_no} ({supplier})", "id": cid}

    def h_CLAIM_UPDATE(self, ds, op, p):
        c = ds.get("claims", p["id"])
        if not c: raise ConflictError("Reklamacja nie istnieje.")
        st = up(p.get("status")) or c["status"]
        if st not in (CLAIM_NEW, CLAIM_SENT, CLAIM_DONE): raise ValidationError("Status: NOWA, WYSŁANA lub ZAMKNIĘTA.")
        ship = c["ship_date"]
        if str(p.get("ship_date") or "").strip():
            ship = self._date_param(p, "ship_date", op)
        tracking = up(p.get("tracking_no")) if p.get("tracking_no") is not None else c["tracking_no"]
        note = up(p.get("note")) if p.get("note") is not None else c["note"]
        ds.put("claims", {**c, "status": st, "ship_date": ship, "tracking_no": tracking, "note": note})
        self._log(ds, op, "AKTUALIZACJA REKLAMACJI", "REKLAMACJA", c["id"], c["status"], st, f"Reklamacja {c['part_no']}: status {st}")
        return {"msg": f"Zaktualizowano reklamację: {st}"}

    def h_CATALOG_SET(self, ds, op, p):
        part_no = self._req(p.get("part_no"), "Numer części")
        ds.put("catalog", {"id": part_no, "name": up(p.get("name")), "substitutes": up(p.get("substitutes")),
                           "photo": up(p.get("photo")), "note": up(p.get("note"))})
        self._log(ds, op, "KATALOG CZĘŚCI", "KATALOG", part_no, "", up(p.get("name")), f"Zapisano katalog części {part_no}")
        return {"msg": f"Zapisano katalog części {part_no}"}

    # ---------- administracja ----------
    def h_SET_USER(self, ds, op, p):
        email = up(p.get("email")).lower()
        if "@" not in email: raise ValidationError("Podaj poprawny adres e-mail.")
        role = up(p.get("role"))
        if role not in ROLE_RANK: raise ValidationError("Nieznana rola.")
        boot = not ds.t["users"]
        if boot and role != "ADMIN": raise ValidationError("Pierwszy użytkownik musi mieć rolę ADMIN.")
        old = ds.peek("users", email)
        ds.put("users", {"id": email, "role": role, "can_move": int(bool(p.get("can_move"))), "active": int(p.get("active", 1))})
        if not any(u["role"] == "ADMIN" and u["active"] for u in ds.t["users"].values()):
            raise ValidationError("W systemie musi pozostać co najmniej jeden aktywny ADMIN.")
        self._log(ds, op, "ZARZĄDZANIE UŻYTKOWNIKAMI", "UŻYTKOWNIK", email, (old or {}).get("role", ""), role, f"Użytkownik {email}: {role}")
        return {"msg": f"Zapisano użytkownika {email} ({role})"}

    def h_SET_SETTING(self, ds, op, p):
        k, v = p.get("key"), str(p.get("value", "")).strip()
        if k not in SETTING_KEYS: raise ValidationError("Nieznane ustawienie.")
        if k == "undo_minutes" and not (v.isdigit() and 1 <= int(v) <= 1440): raise ValidationError("Czas cofania: 1–1440 minut.")
        old = (ds.peek("settings", k) or {}).get("value", "")
        ds.put("settings", {"id": k, "value": v})
        self._log(ds, op, "ZMIANA USTAWIEŃ", "USTAWIENIE", k, old, v, f"Ustawienie {k}: {old} → {v}")
        return {"msg": "Zapisano ustawienie"}

    def h_LOG_EVENT(self, ds, op, p):
        self._log(ds, op, p.get("op_type", "ZDARZENIE"), p.get("obj_type", "SYSTEM"), p.get("obj_id", ""), "", "",
                  p.get("desc", ""), p.get("result", "OK"))
        return {"msg": p.get("desc", "")}

    def h_BACKUP_DONE(self, ds, op, p):
        ok = p.get("result") == "OK"
        if ok: ds.put("settings", {"id": "last_backup_ts", "value": op["ts"]})
        self._log(ds, op, "KOPIA ZAPASOWA", "BACKUP", p.get("file", ""), "", "", p.get("desc", ""), "OK" if ok else "BŁĄD")
        return {"msg": p.get("desc", "")}


ENGINE = Engine()


def counters(ds: Dataset) -> dict:
    """Liczniki liczone z rzeczywistych danych (nigdy nie przechowywane)."""
    ru = ds.t["repair_units"].values(); nu = ds.t["new_units"].values()
    return {"CZĘŚCI NA STANIE": len(ds.t["parts"]),
            "JEDNOSTKI Z NAPRAW": sum(1 for u in ru if u["status"] != ST_ARCH),
            "JEDNOSTKI NOWE": sum(1 for u in nu if u["status"] == ST_OK),
            "JEDNOSTKI WYDANE": sum(1 for u in nu if u["status"] == ST_ISSUED),
            "PUDŁA": sum(1 for b in ds.t["boxes"].values() if b["active"]),
            "PALETY": sum(1 for p in ds.t["pallets"].values() if p["active"]),
            "DO UTYLIZACJI": sum(1 for r in ds.t["prepared"].values() if r["kind"] in ("PART", "UNIT"))}


# =============================================================================
# DATABASE (lokalna) – SQLite: replika danych, kolejka operacji, metadane
# =============================================================================
class Store:
    def __init__(self, path, durable=True):
        self.path = str(path)
        self.db = sqlite3.connect(self.path, check_same_thread=False, isolation_level=None)
        self.db.execute("PRAGMA journal_mode=WAL")
        self.db.execute(f"PRAGMA synchronous={'FULL' if durable else 'OFF'}")
        self.db.executescript("""
            CREATE TABLE IF NOT EXISTS rows(tbl TEXT NOT NULL, id TEXT NOT NULL, data TEXT NOT NULL, PRIMARY KEY(tbl,id)) WITHOUT ROWID;
            CREATE TABLE IF NOT EXISTS ops(seq INTEGER PRIMARY KEY AUTOINCREMENT, op_id TEXT UNIQUE NOT NULL, type TEXT,
                user TEXT, ts TEXT, payload TEXT, deps TEXT, status TEXT, error TEXT DEFAULT '');
            CREATE TABLE IF NOT EXISTS meta(k TEXT PRIMARY KEY, v TEXT);
            CREATE TABLE IF NOT EXISTS sync_log(id INTEGER PRIMARY KEY AUTOINCREMENT, ts TEXT, level TEXT, msg TEXT);""")

    @contextmanager
    def tx(self):
        self.db.execute("BEGIN IMMEDIATE")
        try:
            yield
            self.db.execute("COMMIT")
        except BaseException:
            self.db.execute("ROLLBACK"); raise

    def close(self): self.db.close()

    def meta_get(self, k, default=None):
        r = self.db.execute("SELECT v FROM meta WHERE k=?", (k,)).fetchone(); return r[0] if r else default

    def meta_set(self, k, v): self.db.execute("INSERT OR REPLACE INTO meta(k,v) VALUES(?,?)", (k, str(v)))

    def _apply_changes(self, changes):
        for (tb, id_), (b, a) in net_changes(changes).items():
            if a is None: self.db.execute("DELETE FROM rows WHERE tbl=? AND id=?", (tb, id_))
            else: self.db.execute("INSERT OR REPLACE INTO rows VALUES(?,?,?)", (tb, id_, json.dumps(a, ensure_ascii=False)))

    def load_dataset(self) -> Dataset:
        ds = Dataset()
        for tb, data in self.db.execute("SELECT tbl,data FROM rows"):
            if tb in ds.t:
                r = json.loads(data); ds.t[tb][r["id"]] = r
        ds.reindex(); return ds

    def replace_all(self, ds: Dataset):
        with self.tx():
            self.db.execute("DELETE FROM rows")
            self.db.executemany("INSERT INTO rows VALUES(?,?,?)",
                                [(tb, id_, json.dumps(r, ensure_ascii=False)) for tb in TABLES for id_, r in ds.t[tb].items()])

    def commit_local(self, op, deps, changes):
        """Atomowo: zapis operacji do kolejki + zmian w lokalnej replice."""
        with self.tx():
            self.db.execute("INSERT INTO ops(op_id,type,user,ts,payload,deps,status) VALUES(?,?,?,?,?,?,?)",
                            (op["op_id"], op["type"], op["user"], op["ts"], json.dumps(op["p"], ensure_ascii=False),
                             json.dumps(deps), OPS_SYNC))
            self._apply_changes(changes)

    def _op(self, r):
        return {"seq": r[0], "op_id": r[1], "type": r[2], "user": r[3], "ts": r[4], "p": json.loads(r[5]),
                "deps": json.loads(r[6]), "status": r[7], "error": r[8]}

    def list_ops(self, statuses=None, limit=1000):
        q = "SELECT seq,op_id,type,user,ts,payload,deps,status,error FROM ops"
        args = ()
        if statuses: q += " WHERE status IN (%s)" % ",".join("?" * len(statuses)); args = tuple(statuses)
        return [self._op(r) for r in self.db.execute(q + " ORDER BY seq DESC LIMIT ?", args + (limit,))][::-1]

    def get_op(self, op_id):
        r = self.db.execute("SELECT seq,op_id,type,user,ts,payload,deps,status,error FROM ops WHERE op_id=?", (op_id,)).fetchone()
        return self._op(r) if r else None

    def pending(self): return self.list_ops([OPS_SYNC, OPS_RUN], 100000)

    def set_status(self, items):  # [(op_id,status,error)]
        with self.tx():
            self.db.executemany("UPDATE ops SET status=?, error=? WHERE op_id=?", [(s, e, i) for i, s, e in items])

    def reset_inflight(self): self.db.execute("UPDATE ops SET status=? WHERE status=?", (OPS_SYNC, OPS_RUN))

    def update_op(self, op_id, payload, deps, status, changes):
        with self.tx():
            self.db.execute("UPDATE ops SET payload=?, deps=?, status=?, error='' WHERE op_id=?",
                            (json.dumps(payload, ensure_ascii=False), json.dumps(deps), status, op_id))
            self._apply_changes(changes)

    def prune(self):
        self.db.execute("DELETE FROM ops WHERE status IN (?,?) AND seq NOT IN (SELECT seq FROM ops ORDER BY seq DESC LIMIT 1000)",
                        (OPS_DONE, OPS_UNDONE))

    def slog(self, level, msg):
        self.db.execute("INSERT INTO sync_log(ts,level,msg) VALUES(?,?,?)", (now_ts(), level, msg))


# =============================================================================
# DATABASE (zdalna) – API Google Sheets: implementacja prawdziwa i symulowana (do testów)
# =============================================================================
def is_net_error(e) -> bool:
    n = type(e).__name__
    return isinstance(e, (OSError, TimeoutError)) or n in ("ServerNotFoundError", "TransportError", "HttpLib2Error",
                                                           "SSLError", "ConnectionError", "RemoteDisconnected")


class GoogleAPI:
    """Cienka warstwa nad Google Sheets/Drive API v4/v3. Błędy sieci -> Offline, pozostałe -> RemoteError."""

    def __init__(self, creds, book_id):
        from googleapiclient.discovery import build
        self.creds, self.book_id = creds, book_id
        self.svc = build("sheets", "v4", credentials=creds, cache_discovery=False)
        self.drv = build("drive", "v3", credentials=creds, cache_discovery=False)
        self._meta = None

    def _x(self, req):
        try:
            return req.execute(num_retries=2)
        except Exception as e:
            st = getattr(getattr(e, "resp", None), "status", None)
            if is_net_error(e) or st in (429, 500, 502, 503, 504): raise Offline(f"Brak połączenia z Google: {e}")
            raise RemoteError(f"Błąd Google API: {e}")

    def for_book(self, book_id): return GoogleAPI(self.creds, book_id)

    def sheet_meta(self, refresh=True):
        r = self._x(self.svc.spreadsheets().get(spreadsheetId=self.book_id, fields=(
            "properties.title,sheets(properties(sheetId,title,hidden,gridProperties(rowCount,columnCount)),protectedRanges.protectedRangeId)")))
        self._meta = {s["properties"]["title"]: {"id": s["properties"]["sheetId"], "rows": s["properties"]["gridProperties"]["rowCount"],
                                                 "cols": s["properties"]["gridProperties"]["columnCount"],
                                                 "hidden": s["properties"].get("hidden", False),
                                                 "protected": len(s.get("protectedRanges", []))} for s in r["sheets"]}
        return self._meta

    def ensure_sheets(self, items):
        meta = self.sheet_meta(); reqs = [{"addSheet": {"properties": {"title": n, "hidden": h}}} for n, h in items if n not in meta]
        if reqs:
            self._x(self.svc.spreadsheets().batchUpdate(spreadsheetId=self.book_id, body={"requests": reqs}))
        return self.sheet_meta()

    def batch_get(self, ranges):
        r = self._x(self.svc.spreadsheets().values().batchGet(
            spreadsheetId=self.book_id, ranges=ranges, majorDimension="ROWS",
            valueRenderOption="UNFORMATTED_VALUE", dateTimeRenderOption="SERIAL_NUMBER"))
        return [vr.get("values", []) for vr in r.get("valueRanges", [])]

    @staticmethod
    def _cell(v):
        if v is None or v == "": return {}
        if isinstance(v, (int, float)) and not isinstance(v, bool): return {"userEnteredValue": {"numberValue": v}}
        return {"userEnteredValue": {"stringValue": str(v)}}

    def batch_update(self, reqs):
        meta = self._meta or self.sheet_meta(); raw = []
        for r in reqs:
            if r[1] not in meta: meta = self.sheet_meta()
            sid = meta[r[1]]["id"]
            if r[0] == "set":
                _, _, row0, col0, rows = r
                for i in range(0, len(rows), 2000):
                    raw.append({"updateCells": {"rows": [{"values": [self._cell(v) for v in row]} for row in rows[i:i + 2000]],
                                                "fields": "userEnteredValue",
                                                "start": {"sheetId": sid, "rowIndex": row0 + i, "columnIndex": col0}}})
            elif r[0] == "delrows":
                raw.append({"deleteDimension": {"range": {"sheetId": sid, "dimension": "ROWS", "startIndex": r[2], "endIndex": r[3]}}})
            elif r[0] == "append":
                for i in range(0, len(r[2]), 2000):
                    raw.append({"appendCells": {"sheetId": sid, "fields": "userEnteredValue",
                                                "rows": [{"values": [self._cell(v) for v in row]} for row in r[2][i:i + 2000]]}})
            elif r[0] == "grow":
                raw.append({"appendDimension": {"sheetId": sid, "dimension": "ROWS", "length": r[2]}})
        self._x(self.svc.spreadsheets().batchUpdate(spreadsheetId=self.book_id, body={"requests": raw}))
        self._meta = None

    def raw_batch(self, requests):
        if requests: self._x(self.svc.spreadsheets().batchUpdate(spreadsheetId=self.book_id, body={"requests": requests}))
        self._meta = None

    def append_values(self, sheet, row):
        self._x(self.svc.spreadsheets().values().append(spreadsheetId=self.book_id, range=f"'{sheet}'!A:A",
                valueInputOption="RAW", insertDataOption="INSERT_ROWS", body={"values": [row]}))

    def clear(self, rng): self._x(self.svc.spreadsheets().values().clear(spreadsheetId=self.book_id, range=rng, body={}))

    def copy_file(self, name, folder_id=None):
        body = {"name": name}
        if folder_id: body["parents"] = [folder_id]
        return self._x(self.drv.files().copy(fileId=self.book_id, body=body, fields="id,name"))["id"]

    def list_backups(self, folder_id=None):
        q = "name contains 'BACKUP_MAGAZYN_' and trashed=false" + (f" and '{folder_id}' in parents" if folder_id else "")
        r = self._x(self.drv.files().list(q=q, orderBy="createdTime desc", pageSize=50, fields="files(id,name,createdTime)"))
        return [{"id": f["id"], "name": f["name"], "created": f.get("createdTime", "")} for f in r.get("files", [])]


class FakeDrive:
    def __init__(self): self.books = {}; self.files = []


class FakeAPI:
    """Symulowany Google Sheets (pamięć) o tej samej semantyce co GoogleAPI – do testów automatycznych."""

    def __init__(self, drive=None, book_id=None):
        self.drive = drive or FakeDrive()
        self.book_id = book_id or "FAKE-" + uuid.uuid4().hex[:8]
        if self.book_id not in self.drive.books:
            self.drive.books[self.book_id] = {n: self._new_sheet(i, n in TECH_SHEETS) for i, n in enumerate(VISIBLE_SHEETS)}
        self.fail = None; self.calls = 0; self.offline = False

    @staticmethod
    def _new_sheet(i, hidden): return {"id": i + 1, "grid": [[] for _ in range(1000)], "hidden": hidden, "protected": 0}

    @property
    def book(self): return self.drive.books[self.book_id]

    def for_book(self, book_id): return FakeAPI(self.drive, book_id)

    def _chk(self):
        self.calls += 1
        if self.offline: raise Offline("symulowany brak sieci")

    def sheet_meta(self, refresh=True):
        self._chk()
        return {n: {"id": s["id"], "rows": len(s["grid"]), "cols": 26, "hidden": s["hidden"], "protected": s["protected"]}
                for n, s in self.book.items()}

    def ensure_sheets(self, items):
        self._chk()
        for n, h in items:
            if n not in self.book: self.book[n] = self._new_sheet(len(self.book), h)
        return self.sheet_meta()

    @staticmethod
    def _col(s):
        n = 0
        for ch in s: n = n * 26 + ord(ch) - 64
        return n - 1

    def _range(self, rng):
        m = re.match(r"^'?(.+?)'?!([A-Z]+)(\d*)(?::([A-Z]+)(\d*))?$", rng)
        sheet, c1, r1, c2, r2 = m.groups()
        return sheet, self._col(c1), int(r1 or 1), self._col(c2 or c1), (int(r2) if r2 else (int(r1) if (r1 and not c2) else None))

    def batch_get(self, ranges):
        self._chk(); out = []
        for rng in ranges:
            sheet, c1, r1, c2, r2 = self._range(rng)
            grid = self.book[sheet]["grid"]; rows = grid[r1 - 1:(r2 or len(grid))]
            res = [list(r[c1:c2 + 1]) for r in rows]
            for r in res:
                while r and r[-1] in ("", None): r.pop()
            while res and not res[-1]: res.pop()
            out.append(res)
        return out

    @staticmethod
    def _last(grid):
        for i in range(len(grid) - 1, -1, -1):
            if any(c not in ("", None) for c in grid[i]): return i
        return -1

    def batch_update(self, reqs):
        self._chk()
        if self.fail == "before": self.fail = None; raise Offline("symulowane przerwanie (przed zapisem)")
        snap = copy.deepcopy(self.book)
        try:
            for r in reqs:
                g = self.book[r[1]]["grid"]
                if r[0] == "set":
                    _, _, row0, col0, rows = r
                    if row0 + len(rows) > len(g): raise RemoteError("Range exceeds grid limits")
                    for i, row in enumerate(rows):
                        line = g[row0 + i]
                        while len(line) < col0 + len(row): line.append("")
                        line[col0:col0 + len(row)] = list(row)
                elif r[0] == "delrows": del g[r[2]:r[3]]
                elif r[0] == "append":
                    at = self._last(g) + 1
                    while at + len(r[2]) > len(g): g.append([])
                    for i, row in enumerate(r[2]): g[at + i] = list(row)
                elif r[0] == "grow": g.extend([] for _ in range(r[2]))
        except BaseException:
            self.drive.books[self.book_id] = snap; raise
        if self.fail == "after": self.fail = None; raise Offline("symulowane przerwanie (odpowiedź utracona po zapisie)")

    def raw_batch(self, requests): self._chk()

    def append_values(self, sheet, row):
        self._chk(); g = self.book[sheet]["grid"]; at = self._last(g) + 1
        while at >= len(g): g.append([])
        g[at] = list(row)

    def clear(self, rng):
        self._chk(); sheet, c1, r1, c2, r2 = self._range(rng); g = self.book[sheet]["grid"]
        for i in range(r1 - 1, min(r2 or len(g), len(g))):
            for c in range(c1, min(c2 + 1, len(g[i]))): g[i][c] = ""

    def copy_file(self, name, folder_id=None):
        self._chk(); fid = "FAKE-" + uuid.uuid4().hex[:8]
        self.drive.books[fid] = copy.deepcopy(self.book)
        self.drive.files.append({"id": fid, "name": name, "folder": folder_id, "created": now_ts()}); return fid

    def list_backups(self, folder_id=None):
        self._chk()
        return [{"id": f["id"], "name": f["name"], "created": f["created"]} for f in reversed(self.drive.files)
                if folder_id is None or f["folder"] == folder_id]


class Snapshot:
    def __init__(self):
        self.ds = Dataset(); self.raw = {}; self.used = {}; self.orphans = {}; self.dups = []


def _same(a, b): return [norm_cell(x) for x in a] == [norm_cell(x) for x in b]


class Remote:
    """Odczyt/zapis arkuszy Google Sheets: pobranie stanu, atomowy zapis zmian, blokada zapisu, struktura arkuszy."""

    def __init__(self, api, user):
        self.api, self.user, self._tok = api, user.lower(), None

    # ---------- blokada (kolejka biletów w arkuszu SYS_LOCK) ----------
    def _lock_rows(self):
        rows = self.api.batch_get([f"'{LOCK_SHEET}'!A2:D500"])[0]; now = time.time(); out = []
        for i, r in enumerate(rows):
            r = list(r) + [""] * (4 - len(r))
            if r[0] and to_int(r[3]) > now: out.append((to_int(r[2]), str(r[0]), 2 + i))
        return sorted(out)

    def _first(self):
        rows = self._lock_rows(); return rows[0][1] if rows else None

    @contextmanager
    def lock(self, timeout=60):
        tok = uuid.uuid4().hex
        self.api.append_values(LOCK_SHEET, [tok, self.user, int(time.time() * 1000), int(time.time()) + LEASE_SEC])
        self._tok = tok; deadline = time.time() + timeout
        try:
            while self._first() != tok:
                if time.time() > deadline: raise LockTimeout("Inny użytkownik zapisuje dane – spróbuj ponownie za chwilę.")
                time.sleep(0.2 + random.random() * 0.3)
            yield
        finally:
            try:
                for _, t, rn in self._lock_rows():
                    if t == tok: self.api.clear(f"'{LOCK_SHEET}'!A{rn}:D{rn}")
            except Offline:
                pass
            self._tok = None

    def verify_lock(self):
        if self._tok and self._first() != self._tok: raise LockLost("Utracono blokadę zapisu – operacje pozostają w kolejce.")

    # ---------- odczyt ----------
    def read_rev(self):
        for r in self.api.batch_get(["'CONFIG'!A:B"])[0][1:]:
            if r and r[0] == "rev": return to_text(r[1] if len(r) > 1 else "")
        return ""

    def _parse_table(self, snap, t, rows, first):
        s = SCHEMA[t]; n, idc = s["ncols"], s["idcol"]; raw = {}; used = 1; orph = []
        for i, vals in enumerate(rows):
            rn = first + i
            if rn < 2: continue
            vals = (list(vals) + [""] * n)[:n]
            if not any(norm_cell(v) != "" for v in vals): continue
            used = max(used, rn); rid = to_text(vals[idc])
            if not rid: orph.append((rn, vals)); continue
            if rid in raw: snap.dups.append((t, rid, rn)); continue
            raw[rid] = (rn, [norm_cell(v) for v in vals]); snap.ds.t[t][rid] = parse_row(t, vals)
        snap.raw[t], snap.used[t], snap.orphans[t] = raw, used, orph

    def pull(self) -> Snapshot:
        names = [t for t in TABLES if t not in ("log", "ops_journal")]
        rng = [f"'{SCHEMA[t]['sheet']}'!{colname(SCHEMA[t]['c0'])}:{colname(SCHEMA[t]['c0'] + SCHEMA[t]['ncols'] - 1)}" for t in names]
        oj = SCHEMA["ops_journal"]
        res = self.api.batch_get(rng + [f"'{oj['sheet']}'!A:A"])
        snap = Snapshot()
        for t, rows in zip(names, res): self._parse_table(snap, t, rows, 1)
        n = len(res[-1]); snap.raw["ops_journal"], snap.used["ops_journal"], snap.orphans["ops_journal"] = {}, 1, []
        if n >= 2:
            start = max(2, n - OPS_WINDOW + 1)
            rows = self.api.batch_get([f"'{oj['sheet']}'!A{start}:{colname(oj['ncols'] - 1)}{n}"])[0]
            self._parse_table(snap, "ops_journal", rows, start)
        for r in self.read_tail("log", 500): snap.ds.t["log"][r["id"]] = r
        snap.raw["log"], snap.used["log"], snap.orphans["log"] = {}, 1, []
        snap.ds.reindex(); return snap

    def read_tail(self, t, n=500):
        s = SCHEMA[t]; total = len(self.api.batch_get([f"'{s['sheet']}'!A:A"])[0])
        if total < 2: return []
        start = max(2, total - n + 1)
        rows = self.api.batch_get([f"'{s['sheet']}'!A{start}:{colname(s['ncols'] - 1)}{total}"])[0]
        return [parse_row(t, (list(r) + [""] * s["ncols"])[:s["ncols"]]) for r in rows if any(norm_cell(v) for v in r)][::-1]

    # ---------- zapis ----------
    def build_requests(self, snap, ds, net):
        touched = {tb for tb, _ in net}
        if touched & {"boxes", "pallets"}: touched |= {"parts", "boxes"}
        meta = self.api.sheet_meta(); sets, dels, creates, appends = [], [], [], []; sheet_ndel = {}; sheet_need = {}
        for t in sorted(touched):
            s = SCHEMA[t]; sheet, c0 = s["sheet"], s["c0"]; cur = snap.raw.get(t, {})
            if s.get("append"):
                rows = [render_row(t, a, ds) for (tb, _), (b, a) in net.items() if tb == t and b is None and a is not None]
                if rows: appends.append(("append", sheet, rows))
                continue
            if s.get("window"):
                upd, new = [], []
                for (tb, id_), (b, a) in net.items():
                    if tb != t or a is None: continue
                    vals = render_row(t, a, ds)
                    if id_ in cur: upd.append((cur[id_][0], vals))
                    elif b is None: new.append(vals)
                desired_new = new; ndel = 0; delrows = []
            else:
                desired = {rid: render_row(t, r, ds) for rid, r in ds.t[t].items()}
                upd = [(cur[rid][0], v) for rid, v in desired.items() if rid in cur and not _same(v, cur[rid][1])]
                delrows = sorted((cur[rid][0] for rid in cur if rid not in desired), reverse=True)
                desired_new = [v for rid, v in desired.items() if rid not in cur]; ndel = len(delrows)
            if delrows and sum(1 for x in SCHEMA.values() if x["sheet"] == sheet) > 1:
                # arkusz współdzielony przez dwie tabele (HISTORIE UTYLIZACJI): nie usuwamy wierszy, tylko czyścimy komórki
                for rn in delrows: sets.append(("set", sheet, rn - 1, c0, [[""] * s["ncols"]]))
                delrows = []; ndel = 0
            runs = []
            for rn, vals in sorted(upd):
                if runs and runs[-1][0] + len(runs[-1][1]) == rn: runs[-1][1].append(vals)
                else: runs.append([rn, [vals]])
            sets += [("set", sheet, rn - 1, c0, rows) for rn, rows in runs]
            i = 0
            while i < len(delrows):   # kolejne wiersze do usunięcia łączone w zakresy (od dołu do góry)
                j = i
                while j + 1 < len(delrows) and delrows[j + 1] == delrows[j] - 1: j += 1
                dels.append(("delrows", sheet, delrows[j] - 1, delrows[i])); i = j + 1
            sheet_ndel[sheet] = sheet_ndel.get(sheet, 0) + ndel
            if desired_new and not s.get("window"):
                start = snap.used[t] - ndel; creates.append(("set", sheet, start, c0, desired_new))
                sheet_need[sheet] = max(sheet_need.get(sheet, 0), start + len(desired_new))
            elif desired_new:
                appends.append(("append", sheet, desired_new))
        grows = []
        for sheet, need in sheet_need.items():
            have = meta[sheet]["rows"] - sheet_ndel.get(sheet, 0)
            if need > have: grows.append(("grow", sheet, need - have + 200))
        return sets + dels + grows + creates + appends

    def write(self, snap, ds, net):
        reqs = self.build_requests(snap, ds, net)
        if reqs:
            self.verify_lock(); self.api.batch_update(reqs)

    # ---------- struktura arkuszy ----------
    def init_structure(self):
        """Tworzy brakujące arkusze, automatycznie dodaje brakujące kolumny i aktualizuje formatowanie."""
        meta = self.api.ensure_sheets([(n, False) for n in VISIBLE_SHEETS] + [(n, True) for n in TECH_SHEETS])
        for t in ("repair_units", "new_units"):
            s = SCHEMA[t]; sheet = s["sheet"]; sid = meta[sheet]["id"]
            exp = [c[0] for c in s["cols"]]
            raw = self.api.batch_get([f"'{sheet}'!A:Z"])[0]
            if raw and raw[0] != exp:
                old_hdr = raw[0]
                col_map = {h: idx for idx, h in enumerate(old_hdr)}
                new_grid = [exp]
                for r in raw[1:]:
                    if not any(norm_cell(x) != "" for x in r): continue
                    new_row = [r[col_map[h]] if h in col_map and col_map[h] < len(r) else "" for h in exp]
                    new_grid.append(new_row)
                self.api.clear(f"'{sheet}'!A1:Z{max(len(raw) + 5, 20)}")
                self.api.batch_update([("set", sheet, 0, 0, new_grid)])

        sets = []
        for t in TABLES:
            s = SCHEMA[t]; exp = [c[0] for c in s["cols"]]; c0 = s["c0"]
            got = self.api.batch_get([f"'{s['sheet']}'!{colname(c0)}1:{colname(c0 + len(exp) - 1)}1"])[0]
            got = (got[0] if got else []) + [""] * len(exp)
            if any(got[i] != exp[i] for i in range(len(exp))):
                sets.append(("set", s["sheet"], 0, c0, [exp]))
        sets.append(("set", LOCK_SHEET, 0, 0, [["TOKEN", "UŻYTKOWNIK", "CZAS (MS)", "WAŻNA DO (S)"]]))
        self.api.batch_update(sets)
        self.api.raw_batch(self._format_requests(self.api.sheet_meta()))

    def _format_requests(self, meta):
        R = []; filt_done = set()
        for t, scol in (("parts", "H"), ("repair_units", "J"), ("new_units", "G")):
            s = SCHEMA[t]; sheet = s["sheet"]; sid = meta[sheet]["id"]; c0 = s["c0"]; cols = s["cols"]
            vis = sheet in VISIBLE_SHEETS
            if t != "log" and not s.get("append") or True:
                if sheet not in filt_done:
                    filt_done.add(sheet)
                    R.append({"updateSheetProperties": {"properties": {"sheetId": sid, "gridProperties": {"frozenRowCount": 1}},
                                                        "fields": "gridProperties.frozenRowCount"}})
                    if vis:
                        R.append({"setBasicFilter": {"filter": {"range": {"sheetId": sid, "startRowIndex": 0, "startColumnIndex": c0,
                                                                          "endColumnIndex": c0 + len(cols)}}}})
                        if not meta[sheet].get("protected"):
                            R.append({"addProtectedRange": {"protectedRange": {"range": {"sheetId": sid}, "warningOnly": True,
                                                            "description": "Dane zmieniaj przez program MAGAZYN"}}})
            R.append({"repeatCell": {"range": {"sheetId": sid, "startRowIndex": 0, "endRowIndex": 1, "startColumnIndex": c0,
                                               "endColumnIndex": c0 + len(cols)},
                                     "cell": {"userEnteredFormat": {"textFormat": {"bold": True},
                                                                    "backgroundColor": {"red": .9, "green": .9, "blue": .93}}},
                                     "fields": "userEnteredFormat(textFormat,backgroundColor)"}})
            for i, (h, f, k, tech) in enumerate(cols):
                rng = {"sheetId": sid, "dimension": "COLUMNS", "startIndex": c0 + i, "endIndex": c0 + i + 1}
                R.append({"updateDimensionProperties": {"range": rng, "fields": "pixelSize,hiddenByUser",
                          "properties": {"pixelSize": 150 if len(h) < 18 else 190, "hiddenByUser": bool(tech and vis)}}})
                if k == "date":
                    R.append({"repeatCell": {"range": {"sheetId": sid, "startRowIndex": 1, "startColumnIndex": c0 + i, "endColumnIndex": c0 + i + 1},
                                             "cell": {"userEnteredFormat": {"numberFormat": {"type": "DATE", "pattern": "dd-mm-yyyy"}}},
                                             "fields": "userEnteredFormat.numberFormat"}})
        colors = {ST_OK: (.80, .94, .80), ST_PREP: (.96, .78, .78), ST_ARCH: (.85, .85, .85), ST_ISSUED: (.80, .86, .98)}
        for t, scol in (("parts", "H"), ("repair_units", "G"), ("new_units", "F")):
            s = SCHEMA[t]; sid = meta[s["sheet"]]["id"]; nv = sum(1 for c in s["cols"] if not c[3])
            for st, (r_, g_, b_) in colors.items():
                R.append({"addConditionalFormatRule": {"index": 0, "rule": {
                    "ranges": [{"sheetId": sid, "startRowIndex": 1, "startColumnIndex": 0, "endColumnIndex": nv}],
                    "booleanRule": {"condition": {"type": "CUSTOM_FORMULA", "values": [{"userEnteredValue": f'=${scol}2="{st}"'}]},
                                    "format": {"backgroundColor": {"red": r_, "green": g_, "blue": b_}}}}}})
        sid = meta["ARCHIWUM"]["id"]
        R.append({"addConditionalFormatRule": {"index": 0, "rule": {
            "ranges": [{"sheetId": sid, "startRowIndex": 1, "startColumnIndex": 0, "endColumnIndex": 7}],
            "booleanRule": {"condition": {"type": "CUSTOM_FORMULA", "values": [{"userEnteredValue": '=$A2&$B2<>""'}]},
                            "format": {"backgroundColor": {"red": .85, "green": .85, "blue": .85}}}}}})
        return R


def migrate_orphans(snap, user, ts):
    """Bezpieczna migracja: wiersze wpisane ręcznie (bez ID) dostają ID w miejscu; dane nie są usuwane ani przenoszone.
    Zwraca listę komunikatów. Musi być wywołana wewnątrz ds.transact()."""
    ds = snap.ds; rep = []

    def reg(t, row, rn): snap.raw[t][row["id"]] = (rn, [])

    def pallet(pno):
        if not pno: return ""
        pid = ds.pal_num.get(pno)
        if not pid: pid = ds.put("pallets", {"id": new_id("L"), "number": pno, "active": 1, "closed": "", "created": ts[:10]})["id"]
        return pid

    def box(bno, pno, where):
        bid = ds.box_num.get(bno)
        if bid:
            have = ds.t["pallets"].get(ds.t["boxes"][bid]["pallet_id"], {}).get("number", "")
            if pno and have != pno: rep.append(f"{where}: pudło {bno} jest na palecie „{have or 'BRAK'}”, w wierszu „{pno}” – zachowano pierwszą lokalizację")
            return bid
        return ds.put("boxes", {"id": new_id("B"), "number": bno, "pallet_id": pallet(pno), "active": 1, "closed": "", "created": ts[:10]})["id"]

    for rn, v in snap.orphans.get("parts", []):
        pn = up(v[1])
        if not pn: rep.append(f"AKTUALNY STAN, wiersz {rn}: brak numeru części – pominięto"); continue
        bid = box(up(v[2]) or "BEZ PUDŁA", up(v[3]), f"AKTUALNY STAN, wiersz {rn}")
        r = ds.put("parts", {"id": new_id("P"), "rep": up(v[0]), "part_no": pn, "box_id": bid, "added": parse_date_any(v[4]) or ts[:10],
                             "note": "", "status": ST_OK, "prep_by": ""}); reg("parts", r, rn)
    for rn, v in snap.orphans.get("repair_units", []):
        model, serial = up(v[0]), up(v[1]); e = up(v[7])
        if not serial or serial in ds.serials:
            rep.append(f"JEDNOSTKI Z NAPRAW, wiersz {rn}: pusty lub zdublowany numer seryjny „{serial}” – pominięto"); continue
        arch = e not in ("", ST_OK)
        r = ds.put("repair_units", {"id": new_id("U"), "model": model, "serial": serial, "company": up(v[2]), "fault": up(v[3]),
                                    "location": up(v[4]), "received": parse_date_any(v[5]) or ts[:10],
                                    "nu": "U" if up(v[6]) in ("U", "UTYLIZACJA") else "N", "status": ST_ARCH if arch else ST_OK,
                                    "disposal_no": e if arch else "", "prep_by": "", "rep": ""}); reg("repair_units", r, rn)
    for rn, v in snap.orphans.get("new_units", []):
        serial = up(v[1])
        if not serial or serial in ds.serials:
            rep.append(f"JEDNOSTKI NOWE, wiersz {rn}: pusty lub zdublowany numer seryjny „{serial}” – pominięto"); continue
        issued = bool(parse_date_any(v[3]) or up(v[4]))
        r = ds.put("new_units", {"id": new_id("N"), "model": up(v[0]), "serial": serial, "company": up(v[2]),
                                 "issue_date": parse_date_any(v[3]), "approval": up(v[4]),
                                 "status": ST_ISSUED if issued else ST_OK, "added": ts[:10], "rep": ""}); reg("new_units", r, rn)
    for rn, v in snap.orphans.get("misc", []):
        r = ds.put("misc", {"id": new_id("M"), "rep_serial": up(v[0]), "added": parse_date_any(v[1]) or ts[:10], "part_no": up(v[2]),
                            "note": up(v[3])}); reg("misc", r, rn)
    per = {}
    for rn, v in snap.orphans.get("archive", []):
        no = up(v[6])
        if not no: rep.append(f"ARCHIWUM, wiersz {rn}: brak numeru utylizacji – pominięto"); continue
        oid = new_id("P"); disp = parse_date_any(v[5]) or ts[:10]
        r = ds.put("archive", {"id": f"{oid}@{no}", "orig_id": oid, "rep": up(v[0]), "part_no": up(v[1]), "box_no": up(v[2]),
                               "pal_no": up(v[3]), "added": parse_date_any(v[4]), "disposed": disp, "disposal_no": no, "box_id": "",
                               "pallet_id": "", "note": "", "restored": 0, "restored_ts": ""}); reg("archive", r, rn)
        per.setdefault(no, []).append(r)
        ds.put("disp_details", {"id": f"D:{no}:{oid}", "disposal_no": no, "type": "CZĘŚĆ", "date": disp, "rep": r["rep"],
                                "part_no": r["part_no"], "serial": "", "model": "", "box_no": r["box_no"], "pal_no": r["pal_no"],
                                "orig_id": oid, "box_id": "", "pallet_id": "", "restored": 0})
    for no, rows in per.items():
        if ds.peek("disp_headers", no): continue
        m = re.search(r"-(\d{4})$", no); seq = int(m[1]) if m else max((n["seq"] for n in ds.t["numbers"].values()), default=0) + 1
        if str(seq) in ds.t["numbers"]: seq = max(n["seq"] for n in ds.t["numbers"].values()) + 1
        ds.put("numbers", {"id": str(seq), "seq": seq, "date": rows[0]["disposed"], "number": no, "op_id": "MIGRACJA"})
        ds.put("disp_headers", {"id": no, "lp": len(ds.t["disp_headers"]) + 1, "number": no, "date": rows[0]["disposed"], "user": "MIGRACJA",
                                "n_units": 0, "n_parts": len(rows), "n_boxes": len({r["box_no"] for r in rows}),
                                "n_pallets": len({r["pal_no"] for r in rows if r["pal_no"]}), "status": "ZATWIERDZONA"})
    for t in ("disp_headers", "disp_details"):
        if snap.orphans.get(t): rep.append(f"HISTORIE UTYLIZACJI: {len(snap.orphans[t])} wierszy bez ID ({t}) – nie można ich zaimportować automatycznie")
    return rep


# =============================================================================
# SYNC / BACKUP / HISTORY – warstwa usługowa (Warehouse)
# =============================================================================
class Warehouse:
    """Fasada dla interfejsu: wykonywanie operacji lokalnie (offline-first), kolejka, synchronizacja, kopie zapasowe."""

    def __init__(self, store: Store, remote: Remote | None = None, user: str = ""):
        self.store, self.remote, self.user = store, remote, user.lower()
        self.lock = threading.RLock(); self.ds = store.load_dataset(); self.online = False
        self.last_error = ""; self.listeners = []; store.reset_inflight()

    # ---- zdarzenia / uprawnienia ----
    def on_change(self, fn): self.listeners.append(fn)

    def _notify(self):
        for fn in list(self.listeners):
            try: fn()
            except Exception: pass

    def role(self) -> str:
        u = self.ds.peek("users", self.user); return u["role"] if u and u["active"] else ""

    def has(self, role: str) -> bool: return ROLE_RANK.get(self.role(), 0) >= ROLE_RANK[role]

    def require(self, rank: int):
        if ROLE_RANK.get(self.role(), 0) < rank: raise PermissionDenied("Brak uprawnień do tej funkcji.")

    def pending_count(self): return len(self.store.pending())

    # ---- operacje ----
    def _mk(self, typ, p): return {"op_id": new_id("O"), "type": typ, "user": self.user, "ts": now_ts(), "p": p}

    def submit(self, typ, p, sync=True):
        """Wykonuje operację. Operacje 'online-only' (zatwierdzenie utylizacji, przywracanie, cofanie, administracja)
        idą prosto na świeży stan z chmury; pozostałe najpierw lokalnie (offline-first), potem synchronizacja."""
        if typ in ONLINE_ONLY: return self.sync(extra=self._mk(typ, p))
        with self.lock:
            op = self._mk(typ, p)
            res, ch, deps = self.ds.transact(lambda: ENGINE.apply(self.ds, op))
            self.store.commit_local(op, deps, ch)
        if sync and self.remote: self.try_sync()
        self._notify(); return res

    # ---- synchronizacja ----
    def try_sync(self) -> bool:
        try:
            self.sync(); return True
        except Offline as e:
            self.last_error = str(e); return False
        except (RemoteError, EngineError) as e:
            self.last_error = str(e); self.store.slog("BŁĄD", str(e)); return False

    def sync(self, extra=None):
        if not self.remote: raise Offline("Tryb offline – brak połączenia z Google Sheets.")
        with self.lock:
            try:
                with self.remote.lock():
                    res, err = self._sync_locked(extra)
            except Offline:
                self.online = False; self.store.reset_inflight(); self._notify(); raise
            self.online = True; self.last_error = ""; self._notify()
            if err: raise err
            return res

    def _remote_apply(self, rem, o, allch):
        op = {"op_id": o["op_id"], "type": o["type"], "user": o["user"], "ts": o["ts"], "p": copy.deepcopy(o["p"])}
        if op["op_id"] in rem.t["ops_journal"]: return "OK", "już zapisana w chmurze"
        for tb, id_, ver in o["deps"]:
            cur = rem.t[tb].get(id_)
            if cur is None or cur["ver"] != ver:
                return OPS_CONFLICT, f"Dane ({tb}) zostały zmienione przez innego użytkownika po utworzeniu tej operacji."
        try:
            _, ch, _ = rem.transact(lambda: ENGINE.apply(rem, op)); allch.extend(ch); return "OK", ""
        except PermissionDenied as e: return OPS_ERR, str(e)
        except EngineError as e: return OPS_CONFLICT, str(e)

    def _log_sync(self, rem, done, conf):
        ps = {"op_id": "SYNC-" + uuid.uuid4().hex[:12].upper(), "user": self.user, "ts": now_ts(), "_n": 0}
        ENGINE._log(rem, ps, "SYNCHRONIZACJA", "SYSTEM", "", "", "", f"Zsynchronizowano operacji: {len(done)}, konfliktów/błędów: {len(conf)}")
        for o, st, msg in conf:
            ENGINE._log(rem, ps, "KONFLIKT SYNCHRONIZACJI" if st == OPS_CONFLICT else "ODRZUCONA OPERACJA", "OPERACJA", o["op_id"],
                        o["type"], "", f"{o['type']} ({o['user']}): {msg}", "KONFLIKT" if st == OPS_CONFLICT else "BŁĄD")

    @staticmethod
    def _bump(rem):
        rem.put("settings", {"id": "rev", "value": str(to_int((rem.peek("settings", "rev") or {}).get("value")) + 1)})

    def _sync_locked(self, extra):
        pend = self.store.pending(); snap = self.remote.pull(); res = err = None; i = 0; first = True
        while True:
            chunk = pend[i:i + CHUNK]; i += CHUNK; last = i >= len(pend)
            if not first: snap = self.remote.pull()
            first = False; rem = snap.ds
            if chunk: self.store.set_status([(o["op_id"], OPS_RUN, "") for o in chunk])
            allch, done, conf = [], [], []
            for o in chunk:
                st, msg = self._remote_apply(rem, o, allch)
                (done if st == "OK" else conf).append((o, st, msg))
            if last and extra is not None:
                try:
                    res, ch, _ = rem.transact(lambda: ENGINE.apply(rem, extra)); allch += ch
                except EngineError as e: err = e
            if chunk:
                allch += rem.transact(lambda: self._log_sync(rem, done, conf))[1]
            if allch:
                allch += rem.transact(lambda: self._bump(rem))[1]
                self.remote.write(snap, rem, net_changes(allch))
            if chunk:
                self.store.set_status([(o["op_id"], OPS_DONE if st == "OK" else st, msg) for o, st, msg in done + conf])
            if last: break
        self.ds = rem; self.store.replace_all(rem)
        self.store.meta_set("rev", (rem.peek("settings", "rev") or {}).get("value", "")); self.store.prune()
        return res, err

    def refresh(self) -> bool:
        """Odświeża lokalną replikę, jeśli w chmurze coś się zmieniło (tania kontrola numeru wersji)."""
        if not self.remote: return False
        with self.lock:
            if self.store.pending(): return self.try_sync()
            try:
                rev = self.remote.read_rev()
                if rev != self.store.meta_get("rev") or not self.ds.t["users"]:
                    snap = self.remote.pull(); self.ds = snap.ds; self.store.replace_all(snap.ds); self.store.meta_set("rev", rev)
                self.online = True
            except Offline as e:
                self.online = False; self.last_error = str(e); return False
        self._notify(); return True

    # ---- konflikty ----
    def conflicts(self): return self.store.list_ops([OPS_CONFLICT, OPS_ERR], 500)

    def discard(self, op_id):
        with self.lock: self.store.set_status([(op_id, OPS_UNDONE, "odrzucona przez użytkownika")])
        self._notify()

    def retry(self, op_id, patch=None):
        with self.lock:
            o = self.store.get_op(op_id); p = copy.deepcopy(o["p"]); p.update(patch or {})
            op = {"op_id": o["op_id"], "type": o["type"], "user": o["user"], "ts": o["ts"], "p": p}
            res, ch, deps = self.ds.transact(lambda: ENGINE.apply(self.ds, op))
            self.store.update_op(op_id, p, deps, OPS_SYNC, ch)
        if self.remote: self.try_sync()
        self._notify(); return res

    # ---- administracja arkuszem ----
    def init_remote(self):
        self.require(3) if self.ds.t["users"] else None
        if not self.remote: raise Offline("Inicjalizacja wymaga połączenia z Google Sheets.")
        with self.lock:
            self.remote.init_structure()
            with self.remote.lock():
                snap = self.remote.pull(); rem = snap.ds

                def defaults():
                    if not rem.peek("settings", "undo_minutes"): rem.put("settings", {"id": "undo_minutes", "value": str(UNDO_DEFAULT_MIN)})
                    if not rem.peek("settings", "rev"): rem.put("settings", {"id": "rev", "value": "0"})
                _, ch, _ = rem.transact(defaults)
                if ch: self.remote.write(snap, rem, net_changes(ch))

    def bootstrap_admin(self):
        """Pierwsze uruchomienie: gdy lista użytkowników jest pusta, zalogowany użytkownik zostaje ADMIN."""
        return self.submit("SET_USER", {"email": self.user, "role": "ADMIN", "can_move": 1, "active": 1})

    def orphan_report(self):
        if not self.remote: raise Offline("Wymaga połączenia z Google Sheets.")
        snap = self.remote.pull()
        return {SCHEMA[t]["sheet"] + ("" if t != "disp_headers" else " (nagłówki)"): len(v) for t, v in snap.orphans.items() if v}, snap.dups

    def migrate(self):
        self.require(3)
        if not self.remote: raise Offline("Migracja wymaga połączenia z Google Sheets.")
        self.sync(); self.backup_now("PRZED MIGRACJĄ")
        with self.lock, self.remote.lock():
            snap = self.remote.pull(); rem = snap.ds; rep = []
            if not any(snap.orphans.get(t) for t in snap.orphans): return ["Brak wierszy bez ID – migracja niepotrzebna."]

            def run():
                rep.extend(migrate_orphans(snap, self.user, now_ts()))
                ps = {"op_id": "MIGR-" + uuid.uuid4().hex[:12].upper(), "user": self.user, "ts": now_ts(), "_n": 0}
                ENGINE._log(rem, ps, "MIGRACJA DANYCH", "SYSTEM", "", "", "", "Nadano ID wierszom wprowadzonym ręcznie")
                self._bump(rem)
            _, ch, _ = rem.transact(run)
            self.remote.write(snap, rem, net_changes(ch)); self.ds = rem; self.store.replace_all(rem)
        self._notify(); return rep or ["Migracja zakończona bez uwag."]

    # ---- kopie zapasowe ----
    def backup_now(self, reason="RĘCZNA"):
        if not self.remote: raise Offline("Kopia zapasowa wymaga połączenia z Google Drive.")
        name = f"BACKUP_MAGAZYN_{now_dt():%d-%m-%Y_%H%M%S}"
        folder = (self.ds.peek("settings", "backup_folder_id") or {}).get("value") or None
        try:
            fid = self.remote.api.copy_file(name, folder); result, desc = "OK", f"Kopia zapasowa {name} ({reason}) wykonana"
        except (Offline, RemoteError) as e:
            fid, result, desc = "", "BŁĄD", f"Błąd kopii zapasowej: {e}"
        self.store.meta_set("last_backup_try", now_ts())
        try: self.submit("BACKUP_DONE", {"file": fid or name, "desc": desc, "result": result})
        except Exception: pass
        if result != "OK": raise RemoteError(desc)
        return name

    def maybe_backup(self) -> bool:
        """Automatyczna kopia raz na dobę (wywoływana okresowo przez program)."""
        if not self.remote or not self.online: return False
        last = (self.ds.peek("settings", "last_backup_ts") or {}).get("value", "")
        if last and (now_dt() - dt.datetime.fromisoformat(last.replace(" ", "T"))).total_seconds() < 86400: return False
        tr = self.store.meta_get("last_backup_try")
        if tr and (now_dt() - dt.datetime.fromisoformat(tr.replace(" ", "T"))).total_seconds() < 3600: return False
        self.backup_now("AUTOMATYCZNA"); return True

    def list_backups(self):
        folder = (self.ds.peek("settings", "backup_folder_id") or {}).get("value") or None
        return self.remote.api.list_backups(folder)

    def restore_backup(self, file_id):
        """ADMIN: odtwarza dane z wybranej kopii. Zachowuje użytkowników, ustawienia, LOG i wszystkie użyte numery
        utylizacji (numeracja nigdy się nie cofa); wyłącza możliwość cofania starszych operacji."""
        self.require(3)
        if not self.remote: raise Offline("Odtwarzanie wymaga połączenia z Google Sheets.")
        self.sync(); self.backup_now("PRZED ODTWORZENIEM")
        src = Remote(self.remote.api.for_book(file_id), self.user)
        with self.lock, self.remote.lock():
            sb = src.pull(); snap = self.remote.pull(); cur = snap.ds; new = sb.ds
            new.t["users"], new.t["settings"] = cur.t["users"], cur.t["settings"]
            nums = dict(new.t["numbers"]); nums.update(cur.t["numbers"]); new.t["numbers"] = nums
            old_j = cur.t["ops_journal"]; new.t["ops_journal"] = {k: ({**v, "undo": ""} if v["undo"] else v) for k, v in old_j.items()}
            new.reindex()

            def run():
                ps = {"op_id": "REST-" + uuid.uuid4().hex[:12].upper(), "user": self.user, "ts": now_ts(), "_n": 0}
                ENGINE._log(new, ps, "ODTWORZENIE KOPII", "BACKUP", file_id, "", "", f"Odtworzono dane z kopii {file_id}")
                new.put("ops_journal", {"id": ps["op_id"], "seq": new.next_seq(), "ts": ps["ts"], "user": self.user, "type": "RESTORE_BACKUP",
                                        "status": OPS_DONE, "desc": f"Odtworzono kopię {file_id}", "undo": "", "disposal_no": ""})
                self._bump(new)
            _, ch, _ = new.transact(run); net = net_changes(ch)
            for t in TABLES:
                if t not in ("log", "ops_journal"): net.setdefault((t, "_"), [None, None])
            for k, v in old_j.items():
                if v["undo"]: net[("ops_journal", k)] = [v, new.t["ops_journal"][k]]
            self.remote.write(snap, new, net); self.ds = new; self.store.replace_all(new)
        self._notify()

    def read_log(self, n=500):
        self.require(3)
        if self.remote:
            try: return self.remote.read_tail("log", n)
            except Offline: pass
        return sorted(self.ds.t["log"].values(), key=lambda r: r["ts"], reverse=True)[:n]


# =============================================================================
# AUTH – autoryzacja Google (OAuth, token.json) i konfiguracja
# =============================================================================
def load_config() -> dict:
    p = APP_DIR / "config.json"
    return json.loads(p.read_text("utf-8")) if p.exists() else {}


def save_config(cfg: dict):
    APP_DIR.mkdir(parents=True, exist_ok=True); (APP_DIR / "config.json").write_text(json.dumps(cfg, indent=2), "utf-8")


def google_credentials(interactive=True):
    """token.json = zapisany token OAuth użytkownika (nigdy nie wypisywany ani nie trzymany w kodzie).
    credentials.json = dane klienta OAuth pobrane z Google Cloud Console."""
    from google.oauth2.credentials import Credentials
    from google.auth.transport.requests import Request
    from google_auth_oauthlib.flow import InstalledAppFlow
    token, secret = APP_DIR / "token.json", APP_DIR / "credentials.json"
    creds = Credentials.from_authorized_user_file(str(token), SCOPES) if token.exists() else None
    if creds and not creds.valid and creds.refresh_token:
        try:
            creds.refresh(Request())
        except Exception as e:
            if is_net_error(e): return creds          # offline: użyj zapisanego tokenu, odświeży się po powrocie sieci
            creds = None
    if not creds or not (creds.valid or creds.refresh_token):
        if not interactive: raise RemoteError("Brak ważnego tokenu – uruchom program i zaloguj się.")
        if not secret.exists(): raise RemoteError(f"Brak pliku {secret} (dane klienta OAuth z Google Cloud Console).")
        creds = InstalledAppFlow.from_client_secrets_file(str(secret), SCOPES).run_local_server(port=0)
    APP_DIR.mkdir(parents=True, exist_ok=True); token.write_text(creds.to_json(), "utf-8")
    try: os.chmod(token, 0o600)
    except OSError: pass
    return creds


def google_email(creds) -> str:
    from googleapiclient.discovery import build
    return build("oauth2", "v2", credentials=creds, cache_discovery=False).userinfo().get().execute()["email"].lower()


def open_warehouse(spreadsheet_id=None, durable=True) -> tuple[Warehouse, str]:
    """Tworzy Warehouse: lokalna baza + (jeśli się da) połączenie z Google Sheets. Zwraca (wh, komunikat)."""
    APP_DIR.mkdir(parents=True, exist_ok=True)
    store = Store(APP_DIR / "magazyn.db", durable); cfg = load_config()
    sid = spreadsheet_id or cfg.get("spreadsheet_id") or DEFAULT_SPREADSHEET_ID; msg = ""
    email = store.meta_get("user", ""); remote = None
    try:
        creds = google_credentials()
        if not email:
            email = google_email(creds)
        store.meta_set("user", email)
        remote = Remote(GoogleAPI(creds, sid), email)
    except ImportError:
        msg = "Brak bibliotek Google (pip install google-api-python-client google-auth-oauthlib) – tryb offline."
    except (Offline, RemoteError) as e:
        msg = f"Tryb offline: {e}"
    except Exception as e:
        msg = f"Tryb offline: {e}" if is_net_error(e) else f"Błąd logowania: {e}"
    if not email: raise RemoteError("Pierwsze uruchomienie wymaga logowania do Google i dostępu do internetu. " + msg)
    return Warehouse(store, remote, email), msg


# =============================================================================
# SEARCH – wyszukiwanie globalne (z archiwum i historią)
# =============================================================================
def search(ds: Dataset, text: str, limit: int = 2000) -> list:
    q = up(text); out = []
    if not q: return out

    def add(kind, elem, status, loc, tb, id_, hay):
        if len(out) < limit and q in up(hay):
            out.append({"kind": kind, "element": elem, "status": status, "location": loc, "table": tb, "id": id_,
                        "exact": up(elem) == q})
    for p in ds.t["parts"].values():
        loc = ENGINE.loc(ds, p)
        add("CZĘŚĆ", p["part_no"], p["status"], loc, "parts", p["id"], f"{p['rep']} {p['part_no']} {p['note']} {loc.replace('/', ' ')}")
    for a in ds.t["archive"].values():
        add("CZĘŚĆ", a["part_no"], "ARCHIWUM" + (" (PRZYWRÓCONA)" if a["restored"] else ""), f"ARCHIWUM / {a['disposal_no']}",
            "archive", a["id"], f"{a['rep']} {a['part_no']} {a['box_no']} {a['pal_no']} {a['disposal_no']} {a['note']}")
    for u in ds.t["repair_units"].values():
        add("JEDNOSTKA Z NAPRAWY", u["serial"], u["status"], u.get("location") or u["disposal_no"] or u["model"], "repair_units", u["id"],
            f"{u['model']} {u['serial']} {u.get('company', '')} {u.get('fault', '')} {u.get('location', '')} {u['disposal_no']}")
    for u in ds.t["new_units"].values():
        add("JEDNOSTKA NOWA", u["serial"], u["status"], u.get("company") or u["approval"] or u["model"], "new_units", u["id"],
            f"{u['model']} {u['serial']} {u.get('company', '')} {u['approval']}")
    for m in ds.t["misc"].values():
        add("CZĘŚĆ (DEMOBIL/INNE)", m["part_no"], "NA STANIE", m["rep_serial"], "misc", m["id"], f"{m['rep_serial']} {m['part_no']} {m['note']}")
    for i in ds.t["issues"].values():
        add(i["kind"], i["part_no"], "ZWRÓCONA" if i["returned"] else "WYDANA", f"{i['recipient']} / {i['rep']}", "issues", i["id"],
            f"{i['part_no']} {i['rep']} {i['recipient']} {i['document']} {i['note']}")
    for c in ds.t["catalog"].values():
        add("KATALOG", c["id"], c["name"] or "(bez nazwy)", c["substitutes"], "catalog", c["id"], f"{c['id']} {c['name']} {c['substitutes']} {c['note']}")
    for r in ds.t["reservations"].values():
        add("REZERWACJA", r["part_no"], f"DLA REP {r['rep']}", r["reserved_by"], "reservations", r["id"], f"{r['part_no']} {r['rep']}")
    for o in ds.t["orders"].values():
        add("ZAMÓWIENIE", o["part_no"], o["status"], f"REP {o['rep']} / oczekiwana {o['expected']}", "orders", o["id"], f"{o['part_no']} {o['rep']} {o['note']}")
    for h in ds.t["disp_headers"].values():
        add("UTYLIZACJA", h["number"], h["status"], fmt_date(h["date"]), "disp_headers", h["id"], f"{h['number']} {h['user']}")
    for d in ds.t["disp_details"].values():
        add("SZCZEGÓŁ UTYLIZACJI", d["part_no"] or d["serial"], "PRZYWRÓCONY" if d["restored"] else "ZUTYLIZOWANY", d["disposal_no"],
            "disp_details", d["id"], f"{d['rep']} {d['part_no']} {d['serial']} {d['model']} {d['box_no']} {d['pal_no']} {d['disposal_no']}")
    out.sort(key=lambda r: (not r["exact"], r["kind"], r["status"], r["element"]))
    return out


# =============================================================================
# REPORTS – raport utylizacji: PDF / XLSX / TXT
# =============================================================================
def report_data(ds: Dataset, no: str) -> dict:
    h = ds.t["disp_headers"].get(no)
    if not h: raise ValidationError(f"Nie znaleziono utylizacji {no}.")
    det = [d for d in ds.t["disp_details"].values() if d["disposal_no"] == no]
    units = sorted((d for d in det if d["type"] == "JEDNOSTKA"), key=lambda d: (d["model"], d["serial"]))
    groups = {}
    for d in det:
        if d["type"] == "CZĘŚĆ": groups.setdefault((d["pal_no"] or "(BEZ PALETY)", d["box_no"] or "(BEZ PUDŁA)"), []).append(d)
    for g in groups.values(): g.sort(key=lambda d: (d["rep"], d["part_no"]))
    n_parts = sum(len(g) for g in groups.values())
    return {"header": h, "units": units, "groups": sorted(groups.items()), "n_units": len(units), "n_parts": n_parts,
            "n_boxes": h["n_boxes"], "n_pallets": h["n_pallets"], "total": len(units) + n_parts,
            "generated": now_dt().strftime("%d-%m-%Y %H:%M")}


def report_txt(data: dict) -> str:
    h = data["header"]; L = ["RAPORT UTYLIZACJI", "=" * 78, f"Numer utylizacji : {h['number']}", f"Data utylizacji  : {fmt_date(h['date'])}",
                             f"Wykonał          : {h['user']}", f"Status           : {h['status']}", ""]
    L += ["JEDNOSTKI", "-" * 78, f"{'LP':<5}{'MODEL':<32}{'NUMER SERYJNY':<30}"]
    for i, u in enumerate(data["units"], 1): L.append(f"{i:<5}{u['model']:<32}{u['serial']:<30}" + ("  [PRZYWRÓCONA]" if u["restored"] else ""))
    if not data["units"]: L.append("(brak)")
    L += ["", "CZĘŚCI (wg palet i pudeł)", "-" * 78]
    for (pal, box), items in data["groups"]:
        L += [f"PALETA: {pal}  /  PUDŁO: {box}   ({len(items)} szt.)", f"  {'LP':<5}{'REP':<26}{'NUMER CZĘŚCI':<30}"]
        for i, d in enumerate(items, 1): L.append(f"  {i:<5}{d['rep']:<26}{d['part_no']:<30}" + ("  [PRZYWRÓCONA]" if d["restored"] else ""))
        L.append("")
    if not data["groups"]: L += ["(brak)", ""]
    L += ["PODSUMOWANIE", "-" * 78, f"Jednostki : {data['n_units']}", f"Części    : {data['n_parts']}", f"Pudła     : {data['n_boxes']}",
          f"Palety    : {data['n_pallets']}", f"Łącznie elementów: {data['total']}", "", "",
          f"Osoba wykonująca operację: {h['user']}", "Podpis: ..............................................", f"Wygenerowano: {data['generated']}"]
    return "\n".join(L) + "\n"


def report_xlsx(data: dict, path: str):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    wb = Workbook(); ws = wb.active; ws.title = "UTYLIZACJA"; h = data["header"]
    F, FB = Font(name="Arial", size=10), Font(name="Arial", size=10, bold=True)
    fill = PatternFill("solid", fgColor="DDDDE8"); thin = Side(style="thin", color="999999"); box = Border(left=thin, right=thin, top=thin, bottom=thin)
    r = 1; ws.cell(r, 1, f"RAPORT UTYLIZACJI {h['number']}").font = Font(name="Arial", size=14, bold=True); r += 2
    for k, v in (("Numer utylizacji", h["number"]), ("Data utylizacji", fmt_date(h["date"])), ("Wykonał", h["user"]), ("Status", h["status"])):
        ws.cell(r, 1, k).font = FB; ws.cell(r, 2, v).font = F; r += 1

    def head(row, labels):
        for i, t in enumerate(labels, 1):
            c = ws.cell(row, i, t); c.font, c.fill, c.border = FB, fill, box
    r += 1; ws.cell(r, 1, "JEDNOSTKI").font = Font(name="Arial", size=11, bold=True); r += 1; head(r, ["LP", "MODEL", "NUMER SERYJNY", "UWAGI"]); r += 1
    for i, u in enumerate(data["units"], 1):
        for j, v in enumerate([i, u["model"], u["serial"], "PRZYWRÓCONA" if u["restored"] else ""], 1): ws.cell(r, j, v).font, ws.cell(r, j).border = F, box
        r += 1
    r += 1; ws.cell(r, 1, "CZĘŚCI").font = Font(name="Arial", size=11, bold=True); r += 1
    for (pal, bx), items in data["groups"]:
        ws.cell(r, 1, f"PALETA: {pal}   PUDŁO: {bx}   ({len(items)} szt.)").font = FB; r += 1; head(r, ["LP", "REP", "NUMER CZĘŚCI", "UWAGI"]); r += 1
        for i, d in enumerate(items, 1):
            for j, v in enumerate([i, d["rep"], d["part_no"], "PRZYWRÓCONA" if d["restored"] else ""], 1): ws.cell(r, j, v).font, ws.cell(r, j).border = F, box
            r += 1
        r += 1
    ws.cell(r, 1, "PODSUMOWANIE").font = Font(name="Arial", size=11, bold=True); r += 1
    for k, v in (("Jednostki", data["n_units"]), ("Części", data["n_parts"]), ("Pudła", data["n_boxes"]), ("Palety", data["n_pallets"]),
                 ("Łącznie elementów", data["total"])):
        ws.cell(r, 1, k).font = FB; ws.cell(r, 2, v).font = F; ws.cell(r, 2).alignment = Alignment(horizontal="left"); r += 1
    r += 2; ws.cell(r, 1, f"Osoba wykonująca operację: {h['user']}").font = F; r += 1
    ws.cell(r, 1, "Podpis: ..............................................").font = F; r += 1
    ws.cell(r, 1, f"Wygenerowano: {data['generated']}").font = F
    for col, w in zip("ABCD", (24, 30, 34, 18)): ws.column_dimensions[col].width = w
    wb.save(path)


_PDF_FONT = {}


def _pdf_fonts():
    """Rejestruje czcionkę z polskimi znakami (DejaVu/Arial/Liberation); bez niej usuwa ogonki."""
    if _PDF_FONT: return _PDF_FONT
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    cands = [("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
             ("C:/Windows/Fonts/arial.ttf", "C:/Windows/Fonts/arialbd.ttf"),
             ("/Library/Fonts/Arial.ttf", "/Library/Fonts/Arial Bold.ttf"),
             ("/System/Library/Fonts/Supplemental/Arial.ttf", "/System/Library/Fonts/Supplemental/Arial Bold.ttf"),
             ("/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf", "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf")]
    for reg, bold in cands:
        if os.path.exists(reg) and os.path.exists(bold):
            pdfmetrics.registerFont(TTFont("MAG", reg)); pdfmetrics.registerFont(TTFont("MAG-B", bold))
            _PDF_FONT.update(reg="MAG", bold="MAG-B", uni=True); return _PDF_FONT
    _PDF_FONT.update(reg="Helvetica", bold="Helvetica-Bold", uni=False); return _PDF_FONT


def report_pdf(data: dict, path: str):
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, KeepTogether
    import unicodedata
    f = _pdf_fonts(); h = data["header"]

    def T(s):
        s = "" if s is None else str(s).replace("&", "&amp;").replace("<", "&lt;")
        if f["uni"]: return s
        return unicodedata.normalize("NFKD", s.replace("Ł", "L").replace("ł", "l")).encode("ascii", "ignore").decode()
    st = lambda n, **k: ParagraphStyle(n, fontName=k.pop("fn", f["reg"]), **k)
    P, PB = st("p", fontSize=9, leading=11), st("pb", fn=f["bold"], fontSize=9, leading=11)
    H1, H2 = st("h1", fn=f["bold"], fontSize=16, leading=20, spaceAfter=6), st("h2", fn=f["bold"], fontSize=11, leading=14, spaceBefore=8, spaceAfter=4)

    def table(rows, widths, head=True):
        t = Table([[Paragraph(T(c), PB if (head and i == 0) else P) for c in r] for i, r in enumerate(rows)], colWidths=widths, repeatRows=1 if head else 0)
        sty = [("GRID", (0, 0), (-1, -1), 0.4, colors.grey), ("VALIGN", (0, 0), (-1, -1), "TOP"), ("TOPPADDING", (0, 0), (-1, -1), 2), ("BOTTOMPADDING", (0, 0), (-1, -1), 2)]
        if head: sty.append(("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#DDDDE8")))
        t.setStyle(TableStyle(sty)); return t
    W = A4[0] - 30 * mm; S = [Paragraph(T(f"RAPORT UTYLIZACJI {h['number']}"), H1)]
    S.append(table([["Numer utylizacji", h["number"]], ["Data utylizacji", fmt_date(h["date"])], ["Użytkownik wykonujący operację", h["user"]], ["Status", h["status"]]],
                   [60 * mm, W - 60 * mm], head=False))
    S.append(Paragraph("JEDNOSTKI", H2))
    rows = [["LP", "MODEL", "NUMER SERYJNY", "UWAGI"]] + [[i, u["model"], u["serial"], "PRZYWRÓCONA" if u["restored"] else ""] for i, u in enumerate(data["units"], 1)]
    S.append(table(rows, [12 * mm, 62 * mm, 62 * mm, W - 136 * mm]) if data["units"] else Paragraph("(brak jednostek)", P))
    S.append(Paragraph("CZĘŚCI (grupowane wg palet i pudeł – lokalizacja przed utylizacją)", H2))
    for (pal, bx), items in data["groups"]:
        rows = [["LP", "REP", "NUMER CZĘŚCI", "UWAGI"]] + [[i, d["rep"], d["part_no"], "PRZYWRÓCONA" if d["restored"] else ""] for i, d in enumerate(items, 1)]
        S.append(Paragraph(T(f"PALETA: {pal}   /   PUDŁO: {bx}   ({len(items)} szt.)"), PB)); S.append(Spacer(1, 2))
        S.append(table(rows, [12 * mm, 62 * mm, 62 * mm, W - 136 * mm])); S.append(Spacer(1, 6))
    if not data["groups"]: S.append(Paragraph("(brak części)", P))
    S.append(KeepTogether([Paragraph("PODSUMOWANIE", H2), table([["Jednostki", data["n_units"]], ["Części", data["n_parts"]], ["Pudła", data["n_boxes"]],
                           ["Palety", data["n_pallets"]], ["Łącznie elementów", data["total"]]], [60 * mm, W - 60 * mm], head=False),
                           Spacer(1, 22), Paragraph(T(f"Osoba wykonująca operację: {h['user']}"), P), Spacer(1, 18),
                           Paragraph("Podpis: ........................................................", P), Spacer(1, 6),
                           Paragraph(T(f"Wygenerowano: {data['generated']}"), P)]))

    def footer(c, d):
        c.saveState(); c.setFont(f["reg"], 8); c.drawString(15 * mm, 8 * mm, T(f"Raport utylizacji {h['number']}"))
        c.drawRightString(A4[0] - 15 * mm, 8 * mm, T(f"Strona {d.page}")); c.restoreState()
    SimpleDocTemplate(path, pagesize=A4, leftMargin=15 * mm, rightMargin=15 * mm, topMargin=15 * mm, bottomMargin=15 * mm,
                      title=f"Raport utylizacji {h['number']}").build(S, onFirstPage=footer, onLaterPages=footer)


def write_report(ds: Dataset, no: str, fmt: str, path: str):
    data = report_data(ds, no); fmt = fmt.lower()
    if fmt == "txt": Path(path).write_text(report_txt(data), "utf-8")
    elif fmt == "xlsx": report_xlsx(data, path)
    elif fmt == "pdf": report_pdf(data, path)
    else: raise ValidationError("Nieznany format raportu.")


# =============================================================================
# KONTROLA I ZESTAWIENIA – alerty, ekran „Na dziś”, widok REP, eksport, protokół
# =============================================================================
def stale_items(ds: Dataset, days: int = 90) -> list:
    """Części i jednostki leżące na stanie dłużej niż days dni (alerty zalegających pozycji)."""
    limit = now_dt().date() - dt.timedelta(days=days); out = []
    def age(d0):
        d0 = parse_date_any(d0)
        return (limit - dt.date.fromisoformat(d0)).days if d0 else 0
    for p in ds.t["parts"].values():
        if age(p.get("added")) > days:
            out.append({"table": "parts", "id": p["id"], "label": f"{p['part_no']} (REP {p['rep']})",
                        "since": p["added"], "days": age(p["added"])})
    for tb in ("repair_units", "new_units"):
        for u in ds.t[tb].values():
            if u["status"] == ST_ARCH: continue
            d0 = u.get("received") or u.get("added") or u.get("issue_date")
            if age(d0) > days:
                out.append({"table": tb, "id": u["id"], "label": f"{u['model']} / {u['serial']}", "since": d0, "days": age(d0)})
    return sorted(out, key=lambda x: -x["days"])


def overdue_orders(ds: Dataset) -> list:
    """Zamówienia oczekiwane, których termin minął."""
    today = now_dt().date(); out = []
    for o in ds.t["orders"].values():
        exp = parse_date_any(o.get("expected"))
        if o["status"] == ORD_PENDING and exp and dt.date.fromisoformat(exp) < today: out.append(o)
    return sorted(out, key=lambda o: o["expected"])


def unreturned_issues(ds: Dataset) -> list:
    """Wydane pozycje, które nie zostały jeszcze zwrócone."""
    return sorted((i for i in ds.t["issues"].values() if not i["returned"]), key=lambda i: i["ts"])


def today_screen(ds: Dataset) -> dict:
    """Dane dla ekranu „Na dziś”."""
    return {"to_prepare": sorted(ds.t["prepared"].values(), key=lambda r: r["added_ts"]),
            "expected": sorted((o for o in ds.t["orders"].values() if o["status"] == ORD_PENDING), key=lambda o: o["expected"]),
            "overdue": overdue_orders(ds), "unreturned": unreturned_issues(ds), "stale": stale_items(ds)}


def rep_view(ds: Dataset, rep: str) -> dict:
    """Widok jednej naprawy REP: przyjęte, wydane i zwrócone części oraz powiązane jednostki."""
    rep = up(rep)
    parts = [p for p in ds.t["parts"].values() if up(p.get("rep")) == rep]
    misc = [m for m in ds.t["misc"].values() if up(m.get("rep_serial")) == rep]
    units = [u for tb in ("repair_units", "new_units") for u in ds.t[tb].values() if up(u.get("rep")) == rep]
    issues = [i for i in ds.t["issues"].values() if up(i.get("rep")) == rep]
    archive = [a for a in ds.t["archive"].values() if up(a.get("rep")) == rep]
    return {"rep": rep, "parts": parts, "misc": misc, "units": units, "issues": issues, "archive": archive}


def export_period_xlsx(ds: Dataset, date_from: str, date_to: str, path: str):
    """Zestawienie do Excela: obecny stan, wydania i przyjęcia (w tym zwroty) z wybranego okresu."""
    from openpyxl import Workbook
    from openpyxl.styles import Font
    d0, d1 = parse_date_any(date_from), parse_date_any(date_to)
    if not d0 or not d1: raise ValidationError("Podaj poprawny zakres dat.")
    if d0 > d1: raise ValidationError("Data początkowa jest późniejsza niż końcowa.")
    def in_period(ts): return d0 <= (parse_date_any(ts) or "") <= d1
    wb = Workbook(); bold = Font(bold=True)
    def sheet(title, headers, rows):
        ws = wb.create_sheet(title); ws.append(headers)
        for c in ws[1]: c.font = bold
        for r in rows: ws.append(r)
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = max(12, min(40, max(len(str(c.value or "")) for c in col) + 2))
    sheet("STAN", ["NAPRAWA", "NUMER CZĘŚCI", "PUDŁO", "DATA DODANIA", "STATUS"],
          [[p["rep"], p["part_no"], (ds.t["boxes"].get(p["box_id"]) or {}).get("number", ""), p["added"], p["status"]]
           for p in sorted(ds.t["parts"].values(), key=lambda p: (p["rep"], p["part_no"]))])
    sheet("WYDANIA", ["DATA", "RODZAJ", "CZĘŚĆ / S/N", "REP", "ODBIORCA", "DOKUMENT", "ZWRÓCONA"],
          [[i["ts"], i["kind"], i["part_no"], i["rep"], i["recipient"], i["document"], "TAK" if i["returned"] else ""]
           for i in sorted(ds.t["issues"].values(), key=lambda i: i["ts"]) if in_period(i["ts"])])
    sheet("PRZYJĘCIA", ["DATA", "RODZAJ", "CZĘŚĆ / S/N", "REP", "OD / ŹRÓDŁO", "DOKUMENT"],
          [[i["return_ts"], "ZWROT", i["part_no"], i["rep"], i["recipient"], i["document"]]
           for i in sorted(ds.t["issues"].values(), key=lambda i: i["return_ts"]) if i["returned"] and in_period(i["return_ts"])]
          + [[o["received"], "ZAMÓWIENIE", o["part_no"], o["rep"], f"zamówienie {o['id']}", ""] for o in ds.t["orders"].values()
             if o["status"] == ORD_RECEIVED and in_period(o.get("received"))])
    del wb["Sheet"]; wb.save(path)


def issue_protocol_pdf(ds: Dataset, issue_ids: list, path: str):
    """Protokół wydania PDF: lista wydanych pozycji, data i miejsca na podpisy."""
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
    f = _pdf_fonts()
    items = [ds.t["issues"][i] for i in issue_ids if i in ds.t["issues"]]
    if not items: raise ValidationError("Brak pozycji do protokołu.")
    def T(s): return "" if s is None else str(s).replace("&", "&amp;").replace("<", "&lt;")
    st = lambda n, **k: ParagraphStyle(n, fontName=k.pop("fn", f["reg"]), **k)
    P, PB = st("p", fontSize=9, leading=11), st("pb", fn=f["bold"], fontSize=9, leading=11)
    H1 = st("h1", fn=f["bold"], fontSize=15, leading=19)
    rows = [["LP", "CZĘŚĆ / S/N", "REP", "ODBIORCA", "DOKUMENT", "DATA"]]
    for n, i in enumerate(items, 1):
        rows.append([n, i["part_no"], i["rep"], i["recipient"], i["document"], (i["doc_date"] or i["ts"][:10])])
    W = A4[0] - 30 * mm
    tbl = Table([[Paragraph(T(c), PB if r == 0 else P) for c in row] for r, row in enumerate(rows)],
                colWidths=[10 * mm, 52 * mm, 22 * mm, 42 * mm, 30 * mm, W - 156 * mm], repeatRows=1)
    tbl.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.4, colors.grey), ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#DDDDE8"))]))
    doc = SimpleDocTemplate(path, pagesize=A4, leftMargin=15 * mm, rightMargin=15 * mm, topMargin=15 * mm, bottomMargin=15 * mm,
                            title="Protokół wydania")
    doc.build([Paragraph("PROTOKÓŁ WYDANIA", H1), Spacer(1, 6 * mm), tbl, Spacer(1, 10 * mm),
               Paragraph(T(f"Data: {now_ts()[:10]}    Liczba pozycji: {len(items)}"), P), Spacer(1, 14 * mm),
               Paragraph("Wydał (magazyn): ______________________    Podpis: ______________________", P), Spacer(1, 10 * mm),
               Paragraph("Odebrał (serwisant): ______________________    Podpis: ______________________", P)])


# =============================================================================
# LABELS – generowanie etykiet QR (696 px / 300 DPI / 62 mm) i druk Brother QL
# =============================================================================
LABEL_WIDTH_PX = 696      # 62 mm @ 300 DPI (obszar zadruku ~54-58 mm, marginesy bezpieczne)
LABEL_100MM_PX = 1100     # ~93 mm / 100 mm w pionie dla etykiet BOX / PALLET


def _load_label_font(size: int, bold: bool = False):
    from PIL import ImageFont
    cands = [
        ("C:/Windows/Fonts/arialbd.ttf" if bold else "C:/Windows/Fonts/arial.ttf"),
        ("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf" if bold else "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
        ("/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf" if bold else "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf"),
    ]
    for p in cands:
        if os.path.exists(p):
            try: return ImageFont.truetype(p, size=size)
            except OSError: pass
    return ImageFont.load_default()

def _fit_text(draw, text: str, max_width: int, start_size: int, bold: bool = False, min_size: int = 12):
    """Dopasowuje rozmiar czcionki tak, aby tekst zmieścił się w max_width."""
    txt = str(text or "")
    size = start_size
    font = _load_label_font(size, bold=bold)
    while size > min_size:
        font = _load_label_font(size, bold=bold)
        bbox = draw.textbbox((0, 0), txt, font=font)
        if (bbox[2] - bbox[0]) <= max_width:
            break
        size -= 1

    bbox = draw.textbbox((0, 0), txt, font=font)
    w = bbox[2] - bbox[0]
    h = max(1, bbox[3] - bbox[1])
    if w > max_width and txt:
        ell = "…"
        eb = draw.textbbox((0, 0), ell, font=font)
        ew = eb[2] - eb[0]
        while len(txt) > 1:
            txt = txt[:-1]
            tb = draw.textbbox((0, 0), txt, font=font)
            if (tb[2] - tb[0]) + ew <= max_width:
                txt = txt + ell
                bbox = draw.textbbox((0, 0), txt, font=font)
                h = max(1, bbox[3] - bbox[1])
                break
    return txt, font, h

def _make_code128(data: str, module_height: float = 10.0, module_width: float = 0.35, quiet_zone: float = 3.0):
    """Generuje kod kreskowy Code-128 jako obraz PIL.Image (RGB)."""
    import barcode
    from barcode.writer import ImageWriter
    from PIL import Image

    txt = str(data or "").strip()
    if not txt:
        txt = "BRAK-ID"

    writer = ImageWriter()
    code = barcode.get("code128", txt, writer=writer)
    buf = io.BytesIO()
    options = {
        "module_width": module_width,
        "module_height": module_height,
        "quiet_zone": quiet_zone,
        "font_size": 0,       # brak podpisu pod kreskami w samej bibliotece (rysujemy go czysto sami)
        "text_distance": 1.0,
        "write_text": False,
    }
    code.write(buf, options=options)
    buf.seek(0)
    return Image.open(buf).convert("RGB")


def _paste_code128(target_img, data: str, box_rect: tuple[int, int, int, int], show_caption: bool = True, caption_size: int = 18):
    """Wpasowuje kod Code-128 w prostokąt (x0, y0, x1, y1) na etykiecie i opcjonalnie dopisuje wartość pod spodem."""
    from PIL import Image, ImageDraw

    x0, y0, x1, y1 = box_rect
    w_box = max(40, x1 - x0)
    h_box = max(30, y1 - y0)

    draw = ImageDraw.Draw(target_img)
    target_img.paste(Image.new("RGB", (w_box, h_box), "white"), (x0, y0))

    cap_h = 0
    cap_txt = str(data or "").strip()
    f_cap = None
    if show_caption and cap_txt:
        f_cap = _load_label_font(caption_size, bold=True)
        bbox = draw.textbbox((0, 0), cap_txt, font=f_cap)
        cap_h = (bbox[3] - bbox[1]) + 6

    bc_h_max = max(24, h_box - cap_h)
    raw_bc = _make_code128(cap_txt)
    scale = min(w_box / raw_bc.width, bc_h_max / raw_bc.height)
    new_w = max(20, int(raw_bc.width * scale))
    new_h = max(20, int(raw_bc.height * scale))
    bc = raw_bc.resize((new_w, new_h), Image.Resampling.NEAREST)

    bx = x0 + (w_box - new_w) // 2
    by = y0 + max(0, (bc_h_max - new_h) // 2)
    target_img.paste(bc, (bx, by))

    if show_caption and cap_txt and f_cap is not None:
        fit_cap, f_fit, _ = _fit_text(draw, cap_txt, w_box, caption_size, bold=True)
        tw = draw.textbbox((0, 0), fit_cap, font=f_fit)[2] - draw.textbbox((0, 0), fit_cap, font=f_fit)[0]
        draw.text((x0 + (w_box - tw) // 2, y0 + bc_h_max + 2), fit_cap, fill="black", font=f_fit)


def _smart_crop_label(img, pad: int = 24, min_height_px: int = 160, max_height_px: int | None = None, bottom_margin: int = 20):
    """Przycina etykietę do rzeczywistego obszaru z treścią (z marginesem), z zachowaniem min/max wysokości."""
    from PIL import Image
    rgb = img.convert("RGB")
    # Zamieniamy piksele nie-białe na maskę, aby znaleźć najniższy zadrukowany piksel
    gray = rgb.convert("L")
    # Piksele jaśniejsze niż 250 traktujemy jako tło
    non_white = gray.point(lambda p: 255 if p < 250 else 0, mode="L")
    bbox = non_white.getbbox()
    if not bbox:
        h = min(max_height_px or rgb.height, max(min_height_px, pad * 2 + 40))
        return rgb.crop((0, 0, rgb.width, h))

    _, _, _, bottom_y = bbox
    target_h = bottom_y + bottom_margin
    target_h = max(min_height_px, target_h)
    if max_height_px is not None:
        target_h = min(max_height_px, target_h)
    target_h = min(rgb.height, target_h)

    if target_h < rgb.height:
        return rgb.crop((0, 0, rgb.width, target_h))
    return rgb


def render_part_label(ds: Dataset, part_id: str):
    """Etykieta części (PART): kod Code-128 z ID, duży NUMER CZĘŚCI, REP, lokalizacja i data dodania."""
    from PIL import Image, ImageDraw
    pt = ds.t["parts"].get(part_id)
    if not pt:
        raise ValidationError(f"Nie znaleziono części {part_id}.")
    bx = ds.t["boxes"].get(pt.get("box_id"))
    pal = ds.t["pallets"].get(bx["pallet_id"]) if bx and bx.get("pallet_id") else None
    loc_str = f"PALETA: {pal['number'] if pal else '-'}  /  PUDŁO: {bx['number'] if bx else '?'}"
    added_str = f"DODANO: {fmt_date(pt.get('added', '')) or '-'}"

    W = LABEL_WIDTH_PX
    pad = 24
    bc_w = 250
    bc_h = 170
    img = Image.new("RGB", (W, 440), "white")
    draw = ImageDraw.Draw(img)

    _paste_code128(img, pt["id"], (pad, pad, pad + bc_w, pad + bc_h + 24), show_caption=True, caption_size=18)

    tx0 = pad + bc_w + 18
    max_tw = W - tx0 - pad
    f_tag = _load_label_font(22, bold=True)
    draw.text((tx0, pad), "CZĘŚĆ", fill="black", font=f_tag)

    pn_txt, f_pn, pn_h = _fit_text(draw, pt["part_no"], max_tw, 64, bold=True)
    draw.text((tx0, pad + 32), pn_txt, fill="black", font=f_pn)

    rep_txt, f_rep, _ = _fit_text(draw, f"REP: {pt['rep']}", max_tw, 38, bold=True)
    draw.text((tx0, pad + 44 + pn_h), rep_txt, fill="black", font=f_rep)

    y_bot = pad + bc_h + 40
    draw.line([(pad, y_bot - 8), (W - pad, y_bot - 8)], fill="black", width=2)
    loc_fit, f_loc, loc_h = _fit_text(draw, loc_str, W - 2 * pad, 34, bold=True)
    draw.text((pad, y_bot), loc_fit, fill="black", font=f_loc)

    f_dt = _load_label_font(28, bold=False)
    draw.text((pad, y_bot + loc_h + 14), added_str, fill="black", font=f_dt)

    return _smart_crop_label(img, pad=pad, min_height_px=240, max_height_px=440, bottom_margin=18)


def render_misc_label(ds: Dataset, misc_id: str):
    """Etykieta części demobilu: numer części, status NIEUŻYTA, numer REP i notatka + kod Code-128 z ID."""
    from PIL import Image, ImageDraw
    m = ds.t["misc"].get(misc_id)
    if not m: raise ValidationError(f"Nie znaleziono części demobilu {misc_id}.")
    cat = ds.t["catalog"].get(m["part_no"])
    W = LABEL_WIDTH_PX; pad = 24; bc_w = 250; bc_h = 170
    img = Image.new("RGB", (W, 480), "white"); draw = ImageDraw.Draw(img)
    _paste_code128(img, m["id"], (pad, pad, pad + bc_w, pad + bc_h + 24), show_caption=True, caption_size=18)
    tx0 = pad + bc_w + 18; max_tw = W - tx0 - pad
    f_tag = _load_label_font(22, bold=True); draw.text((tx0, pad), "DEMOBIL", fill="black", font=f_tag)
    pn_txt, f_pn, pn_h = _fit_text(draw, m["part_no"], max_tw, 64, bold=True)
    draw.text((tx0, pad + 32), pn_txt, fill="black", font=f_pn)
    y = pad + 40 + pn_h
    f_st = _load_label_font(40, bold=True); st_txt = "NIEUŻYTA"
    sb = draw.textbbox((0, 0), st_txt, font=f_st); stw = sb[2] - sb[0]; sth = sb[3] - sb[1]
    draw.rectangle([tx0, y, tx0 + stw + 18, y + sth + 12], outline="black", width=3)
    draw.text((tx0 + 9, y + 5), st_txt, fill="black", font=f_st)
    y += sth + 26
    if cat and cat["name"]:
        nm_txt, f_nm, nm_h = _fit_text(draw, cat["name"], max_tw, 30, bold=False)
        draw.text((tx0, y), nm_txt, fill="black", font=f_nm); y += nm_h + 8
    rs_txt, f_rs, rs_h = _fit_text(draw, f"REP: {m['rep_serial'] or '-'}", max_tw, 38, bold=True)
    draw.text((tx0, y), rs_txt, fill="black", font=f_rs)
    y_bot = max(pad + bc_h + 40, y + rs_h + 20)
    draw.line([(pad, y_bot - 8), (W - pad, y_bot - 8)], fill="black", width=2)
    note = m.get("note") or ""
    nt_txt, f_nt, nt_h = _fit_text(draw, note, W - 2 * pad, 32, bold=False)
    draw.text((pad, y_bot), nt_txt, fill="black", font=f_nt)
    f_dt = _load_label_font(32, bold=True)
    draw.text((pad, y_bot + nt_h + 14), f"DATA: {fmt_date(m.get('added', '')) or '-'}", fill="black", font=f_dt)
    f_pr = _load_label_font(20, bold=False)
    draw.text((W - pad - 210, y_bot + nt_h + 22), f"DRUK: {now_ts()[:10]}", fill="black", font=f_pr)
    return _smart_crop_label(img, pad=pad, min_height_px=260, max_height_px=480, bottom_margin=18)


def render_unit_label(ds: Dataset, unit_id: str, table: str = "repair_units"):
    """Etykieta jednostki (UNIT): kod Code-128 z S/N lub ID, MODEL, NUMER SERYJNY, status i data."""
    from PIL import Image, ImageDraw
    u = ds.t[table].get(unit_id) or ds.t["repair_units"].get(unit_id) or ds.t["new_units"].get(unit_id)
    if not u:
        raise ValidationError(f"Nie znaleziono jednostki {unit_id}.")
    if table == "new_units" or "received" not in u:
        mode_lbl = u.get("status", "NOWA")
        dt_lbl = f"DATA: {fmt_date(u.get('issue_date') or u.get('added', '')) or '-'}"
    else:
        mode_lbl = "UTYLIZACJA" if u.get("nu") == "U" else "NAPRAWA"
        if u.get("status") == ST_ARCH:
            mode_lbl = f"ARCHIWUM ({u.get('disposal_no', '')})"
        elif u.get("status") == ST_PREP:
            mode_lbl = f"{mode_lbl} [DO UTYLIZACJI]"
        dt_lbl = f"PRZYJĘCIE: {fmt_date(u.get('received', '')) or '-'}"

    W = LABEL_WIDTH_PX
    pad = 24
    bc_w = 250
    bc_h = 170
    img = Image.new("RGB", (W, 450), "white")
    draw = ImageDraw.Draw(img)

    code_val = u.get("serial") or u["id"]
    _paste_code128(img, code_val, (pad, pad, pad + bc_w, pad + bc_h + 24), show_caption=True, caption_size=18)

    tx0 = pad + bc_w + 18
    max_tw = W - tx0 - pad
    f_id = _load_label_font(22, bold=True)
    draw.text((tx0, pad), f"JEDNOSTKA  •  {u['id']}", fill="black", font=f_id)

    md_txt, f_md, md_h = _fit_text(draw, u.get("model", ""), max_tw, 52, bold=True)
    draw.text((tx0, pad + 32), md_txt, fill="black", font=f_md)

    sn_txt, f_sn, _ = _fit_text(draw, f"S/N: {u.get('serial', '')}", max_tw, 38, bold=True)
    draw.text((tx0, pad + 44 + md_h), sn_txt, fill="black", font=f_sn)

    y_bot = pad + bc_h + 40
    draw.line([(pad, y_bot - 8), (W - pad, y_bot - 8)], fill="black", width=2)
    st_txt, f_st, st_h = _fit_text(draw, f"STATUS: {mode_lbl}", W - 2 * pad, 34, bold=True)
    draw.text((pad, y_bot), st_txt, fill="black", font=f_st)

    f_dt = _load_label_font(28, bold=False)
    draw.text((pad, y_bot + st_h + 14), dt_lbl, fill="black", font=f_dt)

    return _smart_crop_label(img, pad=pad, min_height_px=240, max_height_px=450, bottom_margin=18)


def render_box_or_pallet_label(ds: Dataset, kind: str, obj_id: str, include_parts: bool = True):
    """Smart etykieta dla PUDŁA (BOX) lub PALETY (PALLET): dopasowuje długość do liczby pozycji."""
    from PIL import Image, ImageDraw
    kind = up(kind)
    if kind == "BOX":
        bx = ds.t["boxes"].get(obj_id)
        if not bx:
            raise ValidationError(f"Nie znaleziono pudła {obj_id}.")
        pal = ds.t["pallets"].get(bx.get("pallet_id")) if bx.get("pallet_id") else None
        pno = pal["number"] if pal else "BRAK"
        title_line = f"PUDŁO: {bx['number']}"
        sub_line = f"PALETA: {pno}"
        part_ids = sorted(ds.parts_by_box.get(bx["id"], ()))
    elif kind == "PALLET":
        pal = ds.t["pallets"].get(obj_id)
        if not pal:
            raise ValidationError(f"Nie znaleziono palety {obj_id}.")
        title_line = f"PALETA: {pal['number']}"
        n_boxes = len(ds.boxes_by_pal.get(pal["id"], ()))
        sub_line = f"PUDEŁ: {n_boxes}"
        part_ids = []
        for bid in sorted(ds.boxes_by_pal.get(pal["id"], ())):
            part_ids += sorted(ds.parts_by_box.get(bid, ()))
    else:
        raise ValidationError(f"Nieznany rodzaj etykiety: {kind}")

    parts = [ds.t["parts"][i] for i in part_ids if i in ds.t["parts"]]
    counts = {}
    for p in parts:
        counts[p["part_no"]] = counts.get(p["part_no"], 0) + 1

    n_items = len(counts) if (include_parts and counts) else 0
    # Szacowana wysokość: nagłówek + kod kreskowy + podsumowanie + po ~40 px na każdy numer części
    max_allowed_h = max(LABEL_100MM_PX, 700 + n_items * 40 + 90)
    # Bezpieczny sufit, aby nie generować przesadnie długich etykiet przy dziesiątkach pozycji
    hard_cap_h = 2600
    alloc_h = min(hard_cap_h, max(560, 640 + n_items * 40))

    W = LABEL_WIDTH_PX
    pad = 28
    img = Image.new("RGB", (W, alloc_h), "white")
    draw = ImageDraw.Draw(img)

    t_txt, f_t, t_h = _fit_text(draw, title_line, W - 2 * pad, 76, bold=True)
    draw.text((pad, pad), t_txt, fill="black", font=f_t)

    s_txt, f_s, s_h = _fit_text(draw, sub_line, W - 2 * pad, 56, bold=True)
    y = pad + t_h + 14
    draw.text((pad, y), s_txt, fill="black", font=f_s)

    y += s_h + 18
    draw.line([(pad, y), (W - pad, y)], fill="black", width=3)
    y += 18

    bc_h = 160
    _paste_code128(img, obj_id, (pad, y, W - pad, y + bc_h + 28), show_caption=True, caption_size=22)
    y += bc_h + 38

    draw.line([(pad, y), (W - pad, y)], fill="black", width=2)
    y += 14
    sum_txt, f_sum, sum_h = _fit_text(draw, f"CZĘŚCI W ŚRODKU: {len(parts)} szt. ({len(counts)} numerów)", W - 2 * pad, 34, bold=True)
    draw.text((pad, y), sum_txt, fill="black", font=f_sum)
    y += sum_h + 12

    if include_parts and counts:
        for pn, cnt in sorted(counts.items()):
            line = f"• {pn}  ×{cnt}"
            fit, fn_l, lh = _fit_text(draw, line, W - 2 * pad, 28, bold=False)
            if y + lh + 28 > alloc_h:
                draw.text((pad, y), "… (więcej pozycji)", fill="black", font=fn_l)
                y += lh + 8
                break
            draw.text((pad, y), fit, fill="black", font=fn_l)
            y += lh + 6

    return _smart_crop_label(img, pad=pad, min_height_px=480, max_height_px=max_allowed_h, bottom_margin=20)


def available_printers() -> list[str]:
    try:
        from PySide6.QtPrintSupport import QPrinterInfo
        return list(QPrinterInfo.availablePrinterNames())
    except Exception:
        return []


def _pil_to_qimage(im):
    rgb = im.convert("RGB")
    w, h = rgb.size
    data = rgb.tobytes("raw", "RGB")
    qimg = QtGui.QImage(data, w, h, w * 3, QtGui.QImage.Format.Format_RGB888)
    return qimg.copy()


def _pick_brother_page_size(info_obj, roll_mode: str, target_h_mm: float):
    """Wybiera z listy sterownika Brother QL rozmiar najbardziej zbliżony do 62 mm."""
    supported = info_obj.supportedPageSizes()
    # Szukamy formatów o szerokości ~62 mm (tolerancja 58..64 mm)
    w62 = []
    for ps in supported:
        sz_mm = ps.size(QtGui.QPageSize.Unit.Millimeter)
        if 58.0 <= sz_mm.width() <= 64.0:
            w62.append((ps, sz_mm.width(), sz_mm.height()))

    if not w62:
        return None

    if roll_mode == "diecut_62x100":
        # Preferuj 62x100 mm
        return min(w62, key=lambda x: abs(x[2] - 100.0))[0]

    # Taśma ciągła 62 mm: w sterowniku Brother ma albo nazwę z "62 mm" / bez "x",
    # albo wysokość bliską target_h_mm / najmniejszą dostępną wysokość ciągłą
    by_name = [
        x for x in w62
        if ("62" in x[0].name() and "100" not in x[0].name() and "29" not in x[0].name())
        or "CONTINUOUS" in x[0].name().upper()
        or "CIĄGŁ" in x[0].name().upper()
    ]
    pool = by_name or w62
    return min(pool, key=lambda x: abs(x[2] - target_h_mm))[0]


def print_label_images(images: list, parent=None, cfg: dict | None = None) -> int:
    """Wysyła listę obrazów PIL.Image na skonfigurowaną drukarkę (domyślnie Brother QL-600). Etykiety są obracane o 90° (druk poziomy)."""
    if not images:
        return 0
    images = [im.rotate(-90, expand=True) for im in images]
    try:
        from PySide6.QtPrintSupport import QPrinter, QPrinterInfo
    except ImportError as e:
        raise RemoteError(f"Brak PySide6.QtPrintSupport: {e}")

    c = cfg if cfg is not None else load_config()
    printer_name = (c.get("label_printer") or "").strip()
    roll_mode = (c.get("label_roll") or "continuous_62").strip()
    names = list(QPrinterInfo.availablePrinterNames())
    if not printer_name:
        printer_name = next((n for n in names if "QL-600" in n.upper() or "BROTHER" in n.upper()), "")
    if not printer_name:
        raise ValidationError("Nie wybrano drukarki etykiet w Ustawieniach (ani nie wykryto Brother QL-600).")

    info_obj = QPrinterInfo.printerInfo(printer_name)
    if info_obj.isNull():
        raise ValidationError(f"Drukarka „{printer_name}” jest niedostępna na tym stanowisku.")

    printer = QPrinter(info_obj, QPrinter.PrinterMode.ScreenResolution)
    printer.setPrinterName(printer_name)
    printer.setResolution(300)

    target_h_mm = 100.0 if roll_mode == "diecut_62x100" else max(35.0, max(im.height for im in images) * 25.4 / 300.0)
    matched_ps = _pick_brother_page_size(info_obj, roll_mode, target_h_mm)
    if matched_ps is not None:
        printer.setPageSize(matched_ps)
    else:
        sz = QtCore.QSizeF(62.0, target_h_mm)
        printer.setPageSize(
            QtGui.QPageSize(sz, QtGui.QPageSize.Unit.Millimeter, "", QtGui.QPageSize.SizeMatchPolicy.FuzzyMatch)
        )

    printer.setPageOrientation(QtGui.QPageLayout.Orientation.Portrait)
    printer.setPageMargins(QtCore.QMarginsF(0.0, 0.0, 0.0, 0.0), QtGui.QPageLayout.Unit.Millimeter)

    painter = QtGui.QPainter()
    if not painter.begin(printer):
        raise RemoteError(f"Nie można otworzyć zadania drukowania dla „{printer_name}”.")
    try:
        rect = printer.pageLayout().paintRectPixels(printer.resolution())
        for idx, im in enumerate(images):
            if idx > 0:
                printer.newPage()
            painter.fillRect(rect, QtGui.QColor("white"))
            qimg = _pil_to_qimage(im)
            scaled = qimg.scaled(
                int(rect.width()),
                int(rect.height()),
                Qt.AspectRatioMode.KeepAspectRatio,
                Qt.TransformationMode.SmoothTransformation,
            )
            x = int(rect.x() + (rect.width() - scaled.width()) / 2)
            y = int(rect.y() + (rect.height() - scaled.height()) / 2)
            painter.drawImage(x, y, scaled)
    finally:
        painter.end()
    return len(images)


def auto_print_labels(parent, images: list, silent_if_unconfigured: bool = True):
    """Pomocnik do automatycznego druku po zapisie w formularzu (nie przerywa zapisu w Engine/Store)."""
    if not images: return
    cfg = load_config()
    if not cfg.get("label_printer") and silent_if_unconfigured:
        return
    try:
        print_label_images(images, parent=parent, cfg=cfg)
    except (ValidationError, Offline, RemoteError) as e:
        warn(parent, f"Zapisano dane, ale nie udało się wydrukować etykiety:\n{e}")


# =============================================================================
# TESTY – scenariusze z sekcji 23 specyfikacji (symulowany Google Sheets, prawdziwy SQLite i silnik)
# =============================================================================
class _T:
    def __init__(self): self.ok = 0; self.fail = []; self.sec = ""

    def section(self, name): self.sec = name; print(f"\n== {name}")

    def check(self, name, cond, info=""):
        if cond: self.ok += 1; print(f"  OK    {name}")
        else: self.fail.append(f"{self.sec}: {name} {info}"); print(f"  BŁĄD  {name} {info}")

    def raises(self, name, exc, fn):
        try: fn()
        except exc as e: self.ok += 1; print(f"  OK    {name}  [{str(e)[:70]}]"); return e
        except Exception as e: self.fail.append(f"{self.sec}: {name} – zły wyjątek {type(e).__name__}: {e}"); print(f"  BŁĄD  {name} – {type(e).__name__}: {e}")
        else: self.fail.append(f"{self.sec}: {name} – brak wyjątku"); print(f"  BŁĄD  {name} – brak wyjątku")


def _env(tmp, drive, book=None, user="admin@x.pl", tag=None):
    api = FakeAPI(drive, book); st = Store(Path(tmp) / f"{tag or user}.db", durable=False)
    return Warehouse(st, Remote(api, user), user), api


def _addp(wh, rep, pn, box, pal=None, note="", sync=True):
    ds = wh.ds; p = {"id": new_id("P"), "rep": rep, "part_no": pn, "note": note}
    if up(box) in ds.box_num: p["box_id"] = ds.box_num[up(box)]
    else:
        nb = {"id": new_id("B"), "number": box}
        if pal:
            if up(pal) in ds.pal_num: nb["pallet_id"] = ds.pal_num[up(pal)]
            else: nb["new_pallet"] = {"id": new_id("L"), "number": pal}
        p["new_box"] = nb
    return wh.submit("ADD_PART", p, sync=sync)["id"]


def _perf_add(W, i):
    ds = W.ds; bno = f"B{(i // 50) % 20}"; p = {"id": new_id("P"), "rep": f"R{i % 50}", "part_no": str(100000 + i)}
    if bno in ds.box_num: p["box_id"] = ds.box_num[bno]
    else:
        nb = {"id": new_id("B"), "number": bno}
        if "PP" in ds.pal_num: nb["pallet_id"] = ds.pal_num["PP"]
        else: nb["new_pallet"] = {"id": new_id("L"), "number": "PP"}
        p["new_box"] = nb
    W.submit("ADD_PART", p, sync=False)


def _sheet(api, name, cols="A:Z"): return api.batch_get([f"'{name}'!{cols}"])[0]
def _ids(wh): return {r["part_no"] for r in wh.ds.t["parts"].values()}


def selftest(perf=False) -> int:
    import tempfile, shutil
    T = _T(); tmp = tempfile.mkdtemp(prefix="magazyn_test_"); t0 = time.time()
    drive = FakeDrive(); A, api = _env(tmp, drive, user="admin@x.pl"); book = api.book_id
    A.init_remote(); A.bootstrap_admin()
    for em, role, mv in (("kier@x.pl", "KIEROWNIK", 1), ("mag@x.pl", "MAGAZYNIER", 0), ("mag2@x.pl", "MAGAZYNIER", 1)):
        A.submit("SET_USER", {"email": em, "role": role, "can_move": mv, "active": 1})
    K, _ = _env(tmp, drive, book, "kier@x.pl"); M, _ = _env(tmp, drive, book, "mag@x.pl"); M2, _ = _env(tmp, drive, book, "mag2@x.pl")
    for w in (K, M, M2): w.refresh()

    T.section("0. Struktura arkuszy i role")
    names = set(api.book)
    T.check("6 arkuszy podstawowych istnieje", set(VISIBLE_SHEETS) <= names)
    T.check("arkusze techniczne utworzone i ukryte", all(n in names and api.book[n]["hidden"] for n in TECH_SHEETS))
    T.check("nagłówki AKTUALNY STAN zgodne ze specyfikacją", _sheet(api, "AKTUALNY STAN", "A1:E1")[0] == ["NAPRAWA", "NUMER CZĘŚCI", "PUDŁO", "PALETA", "DATA DODANIA"])
    T.check("ADMIN/KIEROWNIK/MAGAZYNIER rozpoznani", (A.role(), K.role(), M.role()) == ("ADMIN", "KIEROWNIK", "MAGAZYNIER"))
    stranger, _ = _env(tmp, drive, book, "obcy@x.pl"); stranger.refresh()
    T.raises("obcy adres e-mail nie ma dostępu", PermissionDenied, lambda: _addp(stranger, "R", "1", "PX"))
    T.raises("MAGAZYNIER nie zarządza użytkownikami", PermissionDenied, lambda: M.submit("SET_USER", {"email": "z@x.pl", "role": "ADMIN"}))
    bad = FakeAPI(FakeDrive()); bad.book["JEDNOSTKI NOWE"]["grid"][0] = ["FOO"]
    Remote(bad, "a@x.pl").init_structure()
    T.check("niezgodny nagłówek JEDNOSTKI NOWE jest naprawiany przez init_structure",
            _sheet(bad, "JEDNOSTKI NOWE", f"A1:{colname(SCHEMA['new_units']['ncols'] - 1)}1")[0] == [c[0] for c in SCHEMA["new_units"]["cols"]])

    T.section("23.1 Testy magazynowe")
    p1 = _addp(A, "rep001", "123456", "pudlo01", "pal01")
    row = _sheet(api, "AKTUALNY STAN")[1]
    T.check("dodanie części: wielkie litery i wpis w arkuszu", row[:4] == ["REP001", "123456", "PUDLO01", "PAL01"] and row[5] == p1)
    T.check("data dodania zapisana jako data (numer seryjny)", isinstance(row[4], int) and serial_to_iso(row[4]) == today_iso())
    _addp(A, "REP002", "123456", "PUDLO01"); _addp(A, "REP003", "123456", "PUDLO02", "PAL01"); _addp(A, "REP004", "123456", "PUDLO03")
    T.check("4 identyczne numery części = 4 osobne części", len([r for r in A.ds.t["parts"].values() if r["part_no"] == "123456"]) == 4)
    T.check("każda część ma unikalne ID", len({r["id"] for r in A.ds.t["parts"].values()}) == 4)
    T.check("pudło bez palety dozwolone", A.ds.t["boxes"][A.ds.box_num["PUDLO03"]]["pallet_id"] == "")
    T.raises("duplikat numeru aktywnego pudła", ValidationError, lambda: A.submit("CREATE_BOX", {"id": new_id("B"), "number": "pudlo01"}))
    T.raises("brak REP – walidacja", ValidationError, lambda: _addp(A, " ", "1", "PUDLO01"))
    A.submit("CREATE_PALLET", {"id": new_id("L"), "number": "pal02"})
    T.check("nowa paleta utworzona", "PAL02" in A.ds.pal_num)
    b1 = A.ds.box_num["PUDLO01"]
    A.submit("MOVE_BOX", {"box_id": b1, "pallet_id": A.ds.pal_num["PAL02"]})
    sh = _sheet(api, "AKTUALNY STAN"); moved = [r for r in sh[1:] if r[2] == "PUDLO01"]
    T.check("przeniesienie pudła zmienia lokalizację wszystkich części w arkuszu", len(moved) == 2 and all(r[3] == "PAL02" for r in moved))
    T.check("przeniesienie zapisane w LOG", any("PRZENIESIENIE PUDŁA" in (r[3] if len(r) > 3 else "") for r in _sheet(api, "LOG")))
    T.raises("przeniesienie na tę samą paletę", ValidationError, lambda: A.submit("MOVE_BOX", {"box_id": b1, "pallet_id": A.ds.pal_num["PAL02"]}))
    T.raises("MAGAZYNIER bez uprawnienia nie przenosi pudeł", PermissionDenied, lambda: M.submit("MOVE_BOX", {"box_id": b1, "new_pallet": {"id": new_id("L"), "number": "X"}}))
    A.submit("CREATE_BOX", {"id": new_id("B"), "number": "pusty"})
    A.submit("DELETE_BOX", {"box_id": A.ds.box_num["PUSTY"]})
    T.check("usunięcie pustego pudła", "PUSTY" not in A.ds.box_num)
    A.submit("CREATE_BOX", {"id": new_id("B"), "number": "pusty"})
    T.check("ponowne użycie numeru zamkniętego pudła dozwolone", "PUSTY" in A.ds.box_num)
    T.raises("usunięcie pudła z częściami zablokowane", ValidationError, lambda: A.submit("DELETE_BOX", {"box_id": b1}))
    A.submit("MOVE_BOX", {"box_id": b1, "pallet_id": ""}); T.check("brak palety (pudło bez palety)", A.ds.t["boxes"][b1]["pallet_id"] == "")
    A.submit("MOVE_BOX", {"box_id": b1, "pallet_id": A.ds.pal_num["PAL01"]})
    pm = A.submit("ADD_MISC", {"id": new_id("M"), "rep_serial": "demob1", "part_no": "x-77", "note": "z demobilu"})
    T.check("część z demobilu zapisana (CZĘŚCI)", _sheet(api, "CZĘŚCI")[1][:4][2] == "X-77")
    A.submit("EDIT", {"table": "misc", "id": pm["id"], "fields": {"note": "inna notatka"}})
    T.check("edycja części demobilu + LOG starej i nowej wartości", A.ds.t["misc"][pm["id"]]["note"] == "INNA NOTATKA" and any(len(r) > 7 and r[3] == "EDYCJA DANYCH" and "INNA NOTATKA" in str(r[7]) and "Z DEMOBILU" in str(r[6]) for r in _sheet(api, "LOG")[1:]))
    T.check("liczniki z rzeczywistych danych", counters(A.ds)["CZĘŚCI NA STANIE"] == 4 and counters(A.ds)["PUDŁA"] == 4)

    T.section("23.2 Testy jednostek")
    u1 = A.submit("ADD_REPAIR_UNIT", {"id": new_id("U"), "model": "mx-1", "serial": "sn001", "nu": "N"})["id"]
    A.submit("ADD_REPAIR_UNIT", {"id": new_id("U"), "model": "mx-1", "serial": "sn002", "nu": "U"})
    T.check("jednostka z naprawy: NA STANIE w kolumnie H", _sheet(api, "JEDNOSTKI Z NAPRAW")[1][7] == "NA STANIE")
    T.raises("duplikat numeru seryjnego zablokowany", ValidationError, lambda: A.submit("ADD_REPAIR_UNIT", {"id": new_id("U"), "model": "m", "serial": "SN001", "nu": "N"}))
    T.raises("N/U musi być wybrane", ValidationError, lambda: A.submit("ADD_REPAIR_UNIT", {"id": new_id("U"), "model": "m", "serial": "sn9", "nu": ""}))
    A.submit("EDIT", {"table": "repair_units", "id": u1, "fields": {"model": "mx-2", "nu": "U"}})
    T.check("edycja jednostki", A.ds.t["repair_units"][u1]["model"] == "MX-2" and A.ds.t["repair_units"][u1]["nu"] == "U")
    T.raises("edycja na zajęty numer seryjny", ValidationError, lambda: A.submit("EDIT", {"table": "repair_units", "id": u1, "fields": {"serial": "sn002"}}))
    T.check("zaznaczenie N/U do utylizacji nie archiwizuje jednostki", A.ds.t["repair_units"][u1]["status"] == ST_OK)
    nu1 = A.submit("ADD_NEW_UNIT", {"id": new_id("N"), "model": "new-a", "serial": "nn001", "company": "NASZE"})["id"]
    A.submit("ADD_NEW_UNIT", {"id": new_id("N"), "model": "new-a", "serial": "nn002", "company": "NASZE"})
    T.raises("numer seryjny unikalny także między jednostkami nowymi i z napraw", ValidationError, lambda: A.submit("ADD_NEW_UNIT", {"id": new_id("N"), "model": "z", "serial": "sn001", "company": "NASZE"}))
    r = _sheet(api, "JEDNOSTKI NOWE")[1]; T.check("data i approval puste przed wydaniem", r[3] == "" and r[4] == "")
    A.submit("ISSUE_UNIT", {"id": nu1, "date": "2026-11-05", "approval": "ap-123"})
    r = _sheet(api, "JEDNOSTKI NOWE")[1]
    T.check("wydanie: data (05-11-2026) i approval", serial_to_iso(r[3]) == "2026-11-05" and r[4] == "AP-123" and r[5] == nu1 and r[6] == ST_ISSUED)
    T.raises("ponowne wydanie tej samej jednostki", ValidationError, lambda: A.submit("ISSUE_UNIT", {"id": nu1, "approval": "x"}))
    T.raises("wydanie wymaga approval", ValidationError, lambda: A.submit("ISSUE_UNIT", {"id": A.ds.serials["NN002"][1], "approval": ""}))
    c = counters(A.ds); T.check("liczniki jednostek nowych/wydanych", (c["JEDNOSTKI NOWE"], c["JEDNOSTKI WYDANE"]) == (1, 1))

    T.section("23.3 Testy utylizacji")
    ids = {r["part_no"] + r["rep"]: r["id"] for r in A.ds.t["parts"].values()}
    K.refresh(); M.refresh()
    M.submit("PREP_ADD", {"items": [{"kind": "PART", "id": ids["123456REP004"]}]})
    T.check("przygotowanie: część zostaje w stanie jako DO UTYLIZACJI", A.refresh() and A.ds.t["parts"][ids["123456REP004"]]["status"] == ST_PREP)
    r = M.submit("PREP_ADD", {"items": [{"kind": "PART", "id": ids["123456REP004"]}]}); T.check("duplikat zaznaczenia pominięty", r["skipped"] == 1)
    T.raises("MAGAZYNIER nie zatwierdza utylizacji", PermissionDenied, lambda: M.submit("APPROVE_DISPOSAL", {}))
    A.refresh(); A.submit("PREP_ADD", {"items": [{"kind": "PALLET", "id": A.ds.pal_num["PAL01"]}, {"kind": "UNIT", "id": u1}]})
    prep = A.ds.t["prepared"]; n_parts = sum(1 for r in prep.values() if r["kind"] == "PART")
    T.check("paleta zaznaczona: automatycznie pudła i części", n_parts == 4 - 1 + 1 and ("BOX", b1) in A.ds.prep_ref and sum(1 for r in prep.values() if r["kind"] == "BOX") == 2)
    T.raises("pudło z zarezerwowanymi elementami nie może zostać przeniesione", ValidationError, lambda: A.submit("MOVE_BOX", {"box_id": b1, "pallet_id": ""}))
    T.raises("nie dodasz części do pudła przygotowanego do utylizacji", ValidationError, lambda: _addp(A, "REP9", "999", "PUDLO01"))
    A.submit("PREP_REMOVE", {"items": [{"kind": "PART", "id": ids["123456REP002"]}]})
    T.check("usunięcie dziecka zdejmuje zaznaczenie całego pudła", ("BOX", b1) not in A.ds.prep_ref and ("PALLET", A.ds.pal_num["PAL01"]) not in A.ds.prep_ref)
    A.submit("PREP_ADD", {"items": [{"kind": "BOX", "id": b1}]}); T.check("ponowne zaznaczenie pudła uzupełnia listę", ("BOX", b1) in A.ds.prep_ref)
    A.submit("PREP_REMOVE", {"items": [{"kind": "BOX", "id": b1}]})
    T.check("usunięcie pudła z listy usuwa jego części z listy", not any(r["kind"] == "PART" and A.ds.t["parts"][r["ref_id"]]["box_id"] == b1 for r in A.ds.t["prepared"].values()))
    A.submit("PREP_ADD", {"items": [{"kind": "BOX", "id": b1}]})
    # trwałość przygotowanej utylizacji po „restarcie” programu
    A.store.close(); A2 = Warehouse(Store(Path(tmp) / "admin@x.pl.db", durable=False), Remote(api, "admin@x.pl"), "admin@x.pl")
    T.check("przygotowana utylizacja przetrwała ponowne uruchomienie", len(A2.ds.t["prepared"]) == len(A.ds.t["prepared"]) > 0)
    A = A2; A.refresh(); K.refresh()
    exp = {"parts": sum(1 for r in A.ds.t["prepared"].values() if r["kind"] == "PART"), "units": 1}
    T.raises("nieaktualna lista (expect) blokuje zatwierdzenie", ConflictError, lambda: K.submit("APPROVE_DISPOSAL", {"expect": {"parts": 99, "units": 1}}))
    cnt_before = len(A.ds.t["parts"])
    op = K._mk("APPROVE_DISPOSAL", {"expect": exp}); res = K.sync(extra=op); no1 = res["disposal_no"]
    T.check("numer utylizacji w formacie DD-MM-YYYY-0001", no1 == f"{fmt_date(today_iso())}-0001", no1)
    A.refresh(); h = A.ds.t["disp_headers"][no1]
    T.check("nagłówek: liczby jednostek/części/pudeł/palet", (h["n_units"], h["n_parts"], h["n_boxes"], h["n_pallets"], h["status"]) == (1, exp["parts"], 3, 1, "ZATWIERDZONA"), str(h))
    T.check("części usunięte ze stanu, w archiwum i w historii", len(A.ds.t["parts"]) == cnt_before - exp["parts"] and len(A.ds.t["archive"]) == exp["parts"] and len(A.ds.t["disp_details"]) == exp["parts"] + 1)
    T.check("jednostka: status ARCHIWUM i numer utylizacji w kolumnie H", _sheet(api, "JEDNOSTKI Z NAPRAW")[1][7] == no1 and A.ds.t["repair_units"][u1]["status"] == ST_ARCH)
    T.check("zamknięte pudło po utylizacji całego pudła (numer do ponownego użycia)", "PUDLO01" not in A.ds.box_num and "PAL01" in A.ds.pal_num)
    T.check("arkusz ARCHIWUM zawiera numer utylizacji", all(r[6] == no1 for r in _sheet(api, "ARCHIWUM")[1:]))
    T.check("lista przygotowana wyczyszczona po zatwierdzeniu", len(A.ds.t["prepared"]) == 0)
    r2 = K.sync(extra=op); T.check("ponowne zatwierdzenie tej samej operacji jest ignorowane", r2.get("dup") and len(K.ds.t["disp_headers"]) == 1)
    T.raises("zatwierdzenie pustej listy", ValidationError, lambda: K.submit("APPROVE_DISPOSAL", {}))
    T.check("arkusz HISTORIE: nagłówek (A–I) i szczegóły (L–U) obok siebie", _sheet(api, "HISTORIE UTYLIZACJI", "A2:B2")[0][1] == no1 and _sheet(api, "HISTORIE UTYLIZACJI", "L2:M2")[0][1] == no1)
    # raporty
    for fmt in ("txt", "xlsx", "pdf"):
        pth = str(Path(tmp) / f"rap.{fmt}"); write_report(K.ds, no1, fmt, pth)
        T.check(f"raport {fmt.upper()} wygenerowany", Path(pth).exists() and Path(pth).stat().st_size > 200)
    txt = report_txt(report_data(K.ds, no1))
    T.check("raport: najpierw JEDNOSTKI, potem CZĘŚCI, podsumowanie i podpis", 0 < txt.index("JEDNOSTKI") < txt.index("CZĘŚCI") < txt.index("PODSUMOWANIE") < txt.index("Podpis"))
    T.check("raport PDF poprawny nagłówek", open(str(Path(tmp) / "rap.pdf"), "rb").read(4) == b"%PDF")
    from openpyxl import load_workbook
    T.check("raport XLSX odczytywalny", "RAPORT UTYLIZACJI" in str(load_workbook(str(Path(tmp) / "rap.xlsx")).active["A1"].value))

    T.section("23.4 Cofanie i przywracanie")
    # część + jednostka + pojedynczo: rozbudowa danych
    pa = [_addp(A, f"R{i}", f"PN{i}", "BOXR", "PALR") for i in range(1, 5)]
    uu = A.submit("ADD_REPAIR_UNIT", {"id": new_id("U"), "model": "mr", "serial": "snr1", "nu": "U"})["id"]
    K.refresh(); K.submit("PREP_ADD", {"items": [{"kind": "PART", "id": pa[0]}, {"kind": "PART", "id": pa[1]}, {"kind": "UNIT", "id": uu}]})
    no2 = K.submit("APPROVE_DISPOSAL", {})["disposal_no"]; T.check("kolejny numer utylizacji (…-0002), bez resetu", no2.endswith("-0002"))
    K.submit("UNDO", {}); K.refresh()
    T.check("cofnięcie utylizacji: elementy wracają na stan z pierwotną lokalizacją", {pa[0], pa[1]} <= set(K.ds.t["parts"]) and K.ds.t["parts"][pa[0]]["box_id"] == K.ds.box_num["BOXR"] and K.ds.t["repair_units"][uu]["status"] == ST_OK)
    T.check("po cofnięciu historia zachowana: status PRZYWRÓCONA, wpisy archiwum oznaczone", K.ds.t["disp_headers"][no2]["status"] == "PRZYWRÓCONA" and all(a["restored"] for a in K.ds.t["archive"].values() if a["disposal_no"] == no2))
    T.check("cofnięcie zapisane w LOG", any(r[3] == "COFNIĘCIE OPERACJI" for r in _sheet(api, "LOG")[1:] if len(r) > 3))
    K.submit("PREP_ADD", {"items": [{"kind": "PART", "id": pa[0]}]}); no3 = K.submit("APPROVE_DISPOSAL", {})["disposal_no"]
    T.check("numer z cofniętej operacji nie jest ponownie przydzielany (…-0003)", no3.endswith("-0003"))
    _TIME_OFFSET[0] = 11 * 60
    T.raises("cofnięcie po upływie limitu czasu", ConflictError, lambda: K.submit("UNDO", {})); _TIME_OFFSET[0] = 0
    K.submit("UNDO", {})
    pb = A.ds.box_num["BOXR"]; A.refresh()
    A.submit("MOVE_BOX", {"box_id": pb, "new_pallet": {"id": new_id("L"), "number": "palz"}}); K.refresh()
    K.submit("UNDO", {}); K.refresh()
    T.check("cofnięcie przeniesienia pudła przywraca paletę (i usuwa nową)", K.ds.t["boxes"][pb]["pallet_id"] == K.ds.pal_num["PALR"] and "PALZ" not in K.ds.pal_num)
    # przywracanie z historii
    K.submit("PREP_ADD", {"items": [{"kind": "PART", "id": pa[0]}, {"kind": "PART", "id": pa[1]}, {"kind": "UNIT", "id": uu}]})
    no4 = K.submit("APPROVE_DISPOSAL", {})["disposal_no"]; det = {d["part_no"] or d["serial"]: d["id"] for d in K.ds.t["disp_details"].values() if d["disposal_no"] == no4}
    K.submit("RESTORE", {"disposal_no": no4, "detail_ids": [det["PN1"]]}); K.refresh()
    T.check("przywrócenie jednej części do pierwotnego pudła", K.ds.t["parts"][pa[0]]["box_id"] == K.ds.box_num["BOXR"] and K.ds.t["parts"][pa[0]]["added"] == today_iso())
    T.check("status operacji: CZĘŚCIOWO PRZYWRÓCONA; wpis archiwalny zachowany", K.ds.t["disp_headers"][no4]["status"] == "CZĘŚCIOWO PRZYWRÓCONA" and K.ds.t["archive"][f"{pa[0]}@{no4}"]["restored"] == 1)
    T.raises("ten sam element nie może być przywrócony dwa razy", ValidationError, lambda: K.submit("RESTORE", {"disposal_no": no4, "detail_ids": [det["PN1"]]}))
    K.submit("RESTORE", {"disposal_no": no4, "detail_ids": [det["PN2"], det["SNR1"]]}); K.refresh()
    T.check("przywrócenie kilku elementów i jednostki → PRZYWRÓCONA", K.ds.t["disp_headers"][no4]["status"] == "PRZYWRÓCONA" and K.ds.t["repair_units"][uu]["status"] == ST_OK)
    # numer pudła użyty ponownie
    K.submit("PREP_ADD", {"items": [{"kind": "BOX", "id": K.ds.box_num["BOXR"]}]}); no5 = K.submit("APPROVE_DISPOSAL", {})["disposal_no"]; K.refresh()
    T.check("utylizacja całego pudła zamyka je", "BOXR" not in K.ds.box_num)
    K.submit("CREATE_BOX", {"id": new_id("B"), "number": "boxr"}); nb = K.ds.box_num["BOXR"]
    d5 = [d["id"] for d in K.ds.t["disp_details"].values() if d["disposal_no"] == no5 and d["part_no"] == "PN3"]
    e = None
    try: K.submit("RESTORE", {"disposal_no": no5, "detail_ids": d5})
    except NeedsLocation as ex: e = ex
    T.check("pudło użyte ponownie → program prosi o nową lokalizację", e is not None and e.ids == d5)
    K.submit("RESTORE", {"disposal_no": no5, "detail_ids": d5, "relocation": {"box_id": nb}}); K.refresh()
    T.check("przywrócenie do wskazanego nowego pudła", K.ds.t["parts"][pa[2]]["box_id"] == nb)
    T.check("historyczny wpis wskazuje pierwotne pudło mimo ponownego użycia numeru", K.ds.t["archive"][f"{pa[2]}@{no5}"]["box_id"] != nb)
    K.submit("CREATE_BOX", {"id": new_id("B"), "number": "boxq"}); bq = K.ds.box_num["BOXQ"]
    K.submit("MOVE_PARTS", {"part_ids": [pa[2]], "box_id": bq}); K.submit("UNDO", {}); K.refresh()
    T.check("cofnięcie masowego przeniesienia do pudła", K.ds.t["parts"][pa[2]]["box_id"] == nb)
    K.submit("EDIT", {"table": "parts", "id": pa[2], "fields": {"note": "y"}}); K.submit("PREP_ADD", {"items": [{"kind": "PART", "id": pa[2]}]})
    T.raises("cofnięcie niemożliwe po zmianach danych (odmowa zamiast niszczenia nowszych danych)", ConflictError, lambda: K.submit("UNDO", {}))
    K.submit("PREP_REMOVE", {"items": [{"kind": "PART", "id": pa[2]}]})

    T.section("23.5 Testy synchronizacji")
    S, sapi = _env(tmp, drive, book, "mag2@x.pl", tag="mag2-sync"); S.refresh()
    n0 = len(_sheet(api, "AKTUALNY STAN")) - 1
    _addp(S, "RS1", "SYNC1", "BOXS", "PALS"); T.check("dodanie części online trafia do arkusza", len(_sheet(api, "AKTUALNY STAN")) - 1 == n0 + 1 and S.pending_count() == 0)
    sapi.offline = True; ps = _addp(S, "RS2", "SYNC2", "BOXS")
    T.check("offline: część zapisana lokalnie, operacja w kolejce", S.pending_count() == 1 and not S.online and ps in S.ds.t["parts"])
    S.store.close(); S = Warehouse(Store(Path(tmp) / "mag2-sync.db", durable=False), Remote(sapi, "mag2@x.pl"), "mag2@x.pl")
    T.check("po restarcie offline: część i kolejka nadal istnieją", S.pending_count() == 1 and ps in S.ds.t["parts"])
    S.try_sync(); T.check("offline: synchronizacja nie psuje kolejki", S.pending_count() == 1)
    sapi.offline = False; T.check("po powrocie sieci synchronizacja przesyła operacje", S.try_sync() and S.pending_count() == 0 and any(r[5] == ps for r in _sheet(api, "AKTUALNY STAN")[1:]))
    sapi.fail = "after"; _addp(S, "RS3", "SYNC3", "BOXS"); T.check("przerwanie po zapisie (odpowiedź utracona): operacja nadal w kolejce", S.pending_count() == 1)
    S.try_sync(); T.check("ponowna synchronizacja nie tworzy duplikatu", S.pending_count() == 0 and sum(1 for r in _sheet(api, "AKTUALNY STAN")[1:] if r[1] == "SYNC3") == 1)
    sapi.fail = "before"; _addp(S, "RS4", "SYNC4", "BOXS", sync=False); S.try_sync(); T.check("przerwanie przed zapisem: brak częściowego zapisu", sum(1 for r in _sheet(api, "AKTUALNY STAN")[1:] if r[1] == "SYNC4") == 0 and S.pending_count() == 1)
    S.try_sync(); T.check("po ponowieniu dane zapisane raz", sum(1 for r in _sheet(api, "AKTUALNY STAN")[1:] if r[1] == "SYNC4") == 1)
    # konflikt: A offline dodaje do pudła, B przenosi pudło
    S.refresh(); bs = S.ds.box_num["BOXS"]; sapi.offline = True; pc = _addp(S, "RS5", "SYNC5", "BOXS")
    M2.refresh(); M2.submit("MOVE_BOX", {"box_id": bs, "new_pallet": {"id": new_id("L"), "number": "PALMOVED"}})
    sapi.offline = False; S.try_sync(); cf = S.conflicts()
    T.check("konflikt wykryty: operacja nie nadpisuje nowszych danych", len(cf) == 1 and cf[0]["status"] == OPS_CONFLICT and sum(1 for r in _sheet(api, "AKTUALNY STAN")[1:] if r[1] == "SYNC5") == 0)
    T.check("konflikt zapisany w LOG", any(r[3] == "KONFLIKT SYNCHRONIZACJI" for r in _sheet(api, "LOG")[1:] if len(r) > 3))
    T.check("obie wersje zachowane (operacja w kolejce lokalnej + stan w chmurze)", cf[0]["p"]["rep"] == "RS5" and S.ds.t["boxes"][bs]["pallet_id"] != "")
    S.retry(cf[0]["op_id"], {}); T.check("rozwiązanie konfliktu: ponowienie na nowych danych", sum(1 for r in _sheet(api, "AKTUALNY STAN")[1:] if r[1] == "SYNC5") == 1 and not S.conflicts())
    # konflikt: przygotowanie utylizacji vs przeniesienie
    K.refresh(); S.refresh(); bk = K.ds.box_num["BOXS"]; K.submit("PREP_ADD", {"items": [{"kind": "BOX", "id": bk}]})
    sapi.offline = True; S.submit("MOVE_BOX", {"box_id": bs, "pallet_id": ""}, sync=False); sapi.offline = False; S.try_sync()
    T.check("przeniesienie pudła zarezerwowanego do utylizacji → konflikt, pudło bez zmian", len(S.conflicts()) == 1 and S.ds.t["boxes"][bs]["pallet_id"] != "")
    S.discard(S.conflicts()[0]["op_id"]); T.check("odrzucenie konfliktu", not S.conflicts())
    K.submit("PREP_REMOVE", {"items": [{"kind": "BOX", "id": bk}]})
    # blokada zapisu
    rl = Remote(api, "x@x.pl"); api.append_values(LOCK_SHEET, ["INNY", "ktos@x.pl", int(time.time() * 1000) - 5, int(time.time()) + 60])
    def _try_lock():
        with rl.lock(timeout=1): pass
    T.raises("blokada: drugi użytkownik czeka, gdy ktoś inny zapisuje", LockTimeout, _try_lock)
    g = api.book[LOCK_SHEET]["grid"]
    for row in g[1:]:
        if row and row[0] == "INNY": row[3] = 1
    with rl.lock(timeout=2): pass
    T.check("wygasła blokada nie blokuje zapisu", True)

    T.section("23.6 Wydania, zwroty i nowe rejestry")
    D, dapi = _env(tmp, None, None, "admin@x.pl", tag="demobil")
    D.init_remote(); D.bootstrap_admin()
    pid = _addp(D, "REP1", "DEMO-1", "BUDEM", "PALDEM")
    mid = D.submit("ADD_MISC", {"id": new_id("M"), "rep_serial": "REP1", "part_no": "DEMO-M1", "note": ""})["id"]
    iss = D.submit("ISSUE_PART", {"table": "parts", "id": pid, "recipient": "Jan Serwisant", "rep": "REP9", "document": "WZ/1/2026", "date": "2026-12-20"})
    T.check("wydanie części: znika ze stanu i trafia do historii WYDANIA", pid not in D.ds.t["parts"] and D.ds.t["issues"][iss["id"]]["recipient"] == "JAN SERWISANT")
    T.check("wydanie części: dokument i data zapisane", D.ds.t["issues"][iss["id"]]["document"] == "WZ/1/2026" and D.ds.t["issues"][iss["id"]]["doc_date"] == "2026-12-20")
    iss2 = D.submit("ISSUE_PART", {"table": "misc", "id": mid, "recipient": "Anna Serwisant", "rep": "REP9"})
    T.check("wydanie demobilu: znika z CZĘŚCI, rodzaj DEMOBIL", mid not in D.ds.t["misc"] and D.ds.t["issues"][iss2["id"]]["kind"] == "DEMOBIL")
    D.submit("RETURN_PART", {"issue_id": iss2["id"], "condition": "OK", "to": "DEMOBIL"})
    T.check("zwrot OK do demobilu: wraca do CZĘŚCI", mid in D.ds.t["misc"] and D.ds.t["issues"][iss2["id"]]["returned"] == 1)
    T.raises("podwójny zwrot tej samej pozycji", ValidationError, lambda: D.submit("RETURN_PART", {"issue_id": iss2["id"], "condition": "OK"}))
    D.submit("RETURN_PART", {"issue_id": iss["id"], "condition": "OK", "to": "STOCK", "box_id": D.ds.box_num["BUDEM"]})
    T.check("zwrot OK do magazynu: wraca do AKTUALNY STAN", pid in D.ds.t["parts"] and D.ds.t["parts"][pid]["box_id"] == D.ds.box_num["BUDEM"])
    iss3 = D.submit("ISSUE_PART", {"table": "parts", "id": pid, "recipient": "Jan Serwisant", "rep": "REP9"})
    D.submit("RETURN_PART", {"issue_id": iss3["id"], "condition": "DAMAGED", "box_id": D.ds.box_num["BUDEM"]})
    T.check("zwrot uszkodzonej: częścią jest DO UTYLIZACJI i czeka w prepared", D.ds.t["parts"][pid]["status"] == ST_PREP and f"PART:{pid}" in D.ds.t["prepared"])
    D.submit("PREP_REMOVE", {"items": [{"kind": "PART", "id": pid}]})
    D.submit("RESERVE_ADD", {"table": "parts", "id": pid, "rep": "REP-A"})
    T.raises("rezerwacja blokuje wydanie dla innej naprawy", ValidationError, lambda: D.submit("ISSUE_PART", {"table": "parts", "id": pid, "recipient": "X", "rep": "REP-B"}))
    D.submit("ISSUE_PART", {"table": "parts", "id": pid, "recipient": "X", "rep": "REP-A"})
    T.check("wydanie dla zarezerwowanej naprawy usuwa rezerwację", not D.ds.t["reservations"])
    T.raises("nieprawidłowa data wydania odrzucana", ValidationError, lambda: D.submit("ISSUE_PART", {"table": "misc", "id": mid, "recipient": "X", "date": "31-02-2026"}))
    uid = D.submit("ADD_REPAIR_UNIT", {"id": new_id("U"), "model": "mx-9", "serial": "sn-9", "nu": "N"})["id"]
    ui = D.submit("ISSUE_REPAIR_UNIT", {"id": uid, "recipient": "Serwisant Zewn", "document": "WZ/9/2026", "rep": "REP9"})["id"]
    T.check("wydanie jednostki z naprawy: status WYDANA + dokument", D.ds.t["repair_units"][uid]["status"] == ST_ISSUED and D.ds.t["issues"][ui]["document"] == "WZ/9/2026")
    D.submit("RETURN_REPAIR_UNIT", {"issue_id": ui})
    T.check("zwrot jednostki z naprawy: wraca NA STANIE", D.ds.t["repair_units"][uid]["status"] == ST_OK and D.ds.t["issues"][ui]["returned"] == 1)
    q = D.submit("REQUEST_ADD", {"rep": "REP9", "requester": "Jan Serwisant", "items": [{"part_no": "DEMO-1"}]})["id"]
    D.submit("REQUEST_UPDATE", {"id": q, "status": "przygotowane"})
    T.check("zapotrzebowanie: status PRZYGOTOWANE", D.ds.t["requests"][q]["status"] == REQ_PREP)
    z = D.submit("ORDER_ADD", {"rep": "REP9", "part_no": "NOWA-1", "qty": 2, "expected": "2026-12-01"})["id"]
    D.submit("ORDER_RECEIVE", {"id": z, "box_id": D.ds.box_num["BUDEM"]})
    T.check("przyjęcie zamówienia: 2 części z REP trafiają do magazynu", D.ds.t["orders"][z]["status"] == ORD_RECEIVED and sum(1 for r in D.ds.t["parts"].values() if r["part_no"] == "NOWA-1" and r["rep"] == "REP9") == 2)
    k = D.submit("CLAIM_ADD", {"supplier": "Dostawca X", "part_no": "DEMO-1", "ship_date": "2026-12-15", "tracking_no": "PRZ-1"})["id"]
    D.submit("CLAIM_UPDATE", {"id": k, "status": "wysłana"})
    T.check("reklamacja: status WYSŁANA", D.ds.t["claims"][k]["status"] == CLAIM_SENT)
    D.submit("CATALOG_SET", {"part_no": "DEMO-1", "name": "Czujnik temperatury", "substitutes": "DEMO-1B"})
    T.check("katalog: nazwa i zamiennik zapisane", D.ds.t["catalog"]["DEMO-1"]["name"] == "CZUJNIK TEMPERATURY")
    im = render_misc_label(D.ds, mid)
    T.check("etykieta demobilu wygenerowana", im.width == LABEL_WIDTH_PX and im.height > 0)
    T.check("wyszukiwanie obejmuje katalog i wydania", any(r["table"] == "catalog" for r in search(D.ds, "DEMO-1")) and any(r["table"] == "issues" for r in search(D.ds, "DEMO-1")))
    dp = _addp(D, "REP1", "DO-USUNIECIA", "BUDEM")
    dm = D.submit("ADD_MISC", {"id": new_id("M"), "part_no": "DM-USUN"})["id"]
    D.submit("DELETE_PART", {"table": "parts", "id": dp, "reason": "bledny wpis"})
    T.check("usunięcie części z magazynu: znika ze stanu", dp not in D.ds.t["parts"])
    D.submit("DELETE_PART", {"table": "misc", "id": dm})
    T.check("usunięcie części demobilu: znika z CZĘŚCI", dm not in D.ds.t["misc"])
    dp2 = _addp(D, "REP1", "REZ-USUN", "BUDEM")
    D.submit("RESERVE_ADD", {"table": "parts", "id": dp2, "rep": "REP-X"})
    T.raises("usunięcie zarezerwowanej części zablokowane", ValidationError, lambda: D.submit("DELETE_PART", {"table": "parts", "id": dp2}))
    rv_id = [r["id"] for r in D.ds.t["reservations"].values() if r["ref_id"] == dp2][0]
    D.submit("RESERVE_REMOVE", {"id": rv_id})
    dp3 = _addp(D, "REP1", "PREP-USUN", "BUDEM")
    D.submit("PREP_ADD", {"items": [{"kind": "PART", "id": dp3}]})
    T.raises("usunięcie części do utylizacji zablokowane", ValidationError, lambda: D.submit("DELETE_PART", {"table": "parts", "id": dp3}))
    D.submit("PREP_REMOVE", {"items": [{"kind": "PART", "id": dp3}]})
    D.submit("DELETE_PART", {"table": "parts", "id": dp3})
    T.check("usunięcie po zdjęciu utylizacji działa", dp3 not in D.ds.t["parts"])

    T.section("23.7 Alerty, ekran Na dziś, widok REP i raporty")
    _TIME_OFFSET[0] = 200 * 86400
    T.check("alerty 90 dni: stare pozycje wykryte", len(stale_items(D.ds)) > 0)
    _TIME_OFFSET[0] = 0
    T.check("alerty 90 dni: świeże pozycje pomijane", len(stale_items(D.ds)) == 0)
    zo = D.submit("ORDER_ADD", {"rep": "REP9", "part_no": "SPÓŹNIONA", "expected": "2020-01-01"})["id"]
    T.check("oczekiwane: spóźnione zamówienie wykryte", any(o["id"] == zo for o in overdue_orders(D.ds)))
    T.check("niezwrócone: lista wydanych bez zwrotu", len(unreturned_issues(D.ds)) > 0)
    scr = today_screen(D.ds)
    T.check("ekran Na dziś: oczekiwane, spóźnione i niezwrócone", any(o["id"] == zo for o in scr["overdue"]) and len(scr["unreturned"]) > 0)
    T.check("widok REP: zawiera powiązane wydania", len(rep_view(D.ds, "REP9")["issues"]) > 0)
    pth = str(Path(tmp) / "zestawienie.xlsx")
    export_period_xlsx(D.ds, "2020-01-01", "2099-01-01", pth)
    from openpyxl import load_workbook
    T.check("eksport Excela: arkusze STAN/WYDANIA/PRZYJĘCIA", set(load_workbook(pth).sheetnames) == {"STAN", "WYDANIA", "PRZYJĘCIA"})
    T.raises("eksport: zły zakres dat odrzucany", ValidationError, lambda: export_period_xlsx(D.ds, "2026-12-31", "2026-01-01", pth))
    iids = [i["id"] for i in D.ds.t["issues"].values()][:3]
    ppdf = str(Path(tmp) / "protokol.pdf")
    issue_protocol_pdf(D.ds, iids, ppdf)
    T.check("protokół wydania PDF wygenerowany", Path(ppdf).exists() and open(ppdf, "rb").read(4) == b"%PDF")
    T.raises("protokół: puste pozycje odrzucane", ValidationError, lambda: issue_protocol_pdf(D.ds, [], ppdf))

    T.section("Kopie zapasowe, migracja, wyszukiwanie")
    A.refresh(); nb1 = A.backup_now("TEST")
    T.check("backup: nazwa BACKUP_MAGAZYN_DD-MM-YYYY_HHMMSS", re.fullmatch(r"BACKUP_MAGAZYN_\d\d-\d\d-\d{4}_\d{6}", nb1) is not None)
    fid = drive.files[-1]["id"]; T.check("backup zawiera arkusze podstawowe i techniczne", set(VISIBLE_SHEETS + TECH_SHEETS) <= set(drive.books[fid]))
    A.refresh(); T.check("kopia nie zastępuje poprzednich, brak zdublowania w ciągu doby", A.maybe_backup() is False)
    _addp(A, "RB", "AFTERBACKUP", "BOXB", "PALB"); A.refresh(); A.submit("PREP_ADD", {"items": [{"kind": "BOX", "id": A.ds.box_num["BOXB"]}]})
    nob = A.submit("APPROVE_DISPOSAL", {})["disposal_no"]
    A.restore_backup(drive.files[0]["id"]); A.refresh()
    T.check("odtworzenie kopii: dane sprzed kopii, użytkownicy zachowani", "AFTERBACKUP" not in _ids(A) and A.role() == "ADMIN" and nob not in A.ds.t["disp_headers"])
    _addp(A, "RB", "AGAIN", "BOXB2", "PALB2"); A.submit("PREP_ADD", {"items": [{"kind": "BOX", "id": A.ds.box_num["BOXB2"]}]})
    nob2 = A.submit("APPROVE_DISPOSAL", {})["disposal_no"]
    T.check("po odtworzeniu numeracja nie cofa się (numery nie są używane ponownie)", int(nob2[-4:]) > int(nob[-4:]), f"{nob} -> {nob2}")
    rs = search(A.ds, "pn3"); sts = {r["status"] for r in rs}; T.check("wyszukiwanie obejmuje stan i archiwum", ST_OK in sts and any(x.startswith("ARCHIWUM") for x in sts))
    T.check("wyszukiwanie po numerze seryjnym/utylizacji/approval", search(A.ds, "sn001") and search(A.ds, no1) and search(A.ds, "ap-123"))
    # migracja ręcznych wpisów
    mapi = FakeAPI(FakeDrive()); MW = Warehouse(Store(Path(tmp) / "mig.db", durable=False), Remote(mapi, "admin@x.pl"), "admin@x.pl"); MW.init_remote(); MW.bootstrap_admin()
    mapi.book["AKTUALNY STAN"]["grid"][1] = ["rep9", "999", "pudx", "paly", 46000]; mapi.book["AKTUALNY STAN"]["grid"][2] = ["rep8", "888", "pudx", "paly", 46001]
    mapi.book["JEDNOSTKI NOWE"]["grid"][1] = ["mod", "snm1", "", ""]
    mapi.book["JEDNOSTKI NOWE"]["grid"][2] = ["mod2", "snm2", "NASZE", "2026-03-15", "AP-9"]
    mapi.book["JEDNOSTKI Z NAPRAW"]["grid"][1] = ["mx", "snr9", "FIRMA X", "usterka", "MAG", "2026-02-01", "U", "NA STANIE"]
    rep = MW.migrate()
    r = _sheet(mapi, "AKTUALNY STAN")
    T.check("migracja: ID nadane w istniejących wierszach, bez przenoszenia i utraty danych", len(r) == 3 and r[1][5].startswith("P-") and r[1][:2] == ["REP9", "999"] and len(MW.ds.t["parts"]) == 2 and len(MW.ds.t["boxes"]) == 1)
    nu2 = next((u for u in MW.ds.t["new_units"].values() if u["serial"] == "SNM2"), None)
    T.check("migracja jednostek nowych: FIRMA/DATA/APPROVAL/status zachowane", nu2 and nu2["company"] == "NASZE" and nu2["issue_date"] == "2026-03-15" and nu2["approval"] == "AP-9" and nu2["status"] == ST_ISSUED)
    nu1 = next((u for u in MW.ds.t["new_units"].values() if u["serial"] == "SNM1"), None)
    T.check("migracja jednostki bez wydania: NA STANIE, puste data/approval", nu1 and nu1["status"] == ST_OK and nu1["issue_date"] == "" and nu1["approval"] == "")
    ru9 = next((u for u in MW.ds.t["repair_units"].values() if u["serial"] == "SNR9"), None)
    T.check("migracja jednostki z naprawy: FIRMA/USTERKA/LOKALIZACJA/data/N-U zachowane", ru9 and ru9["company"] == "FIRMA X" and ru9["fault"] == "USTERKA" and ru9["location"] == "MAG" and ru9["received"] == "2026-02-01" and ru9["nu"] == "U" and ru9["status"] == ST_OK)
    T.check("migracja: ponowne uruchomienie nic nie zmienia", "niepotrzebna" in MW.migrate()[0])

    T.section("Wydajność" + (" (100/1000/5000/10000)" if perf else " (100/1000; --perf dodaje 5000/10000)"))
    for n in ((100, 1000, 5000, 10000) if perf else (100, 1000)):
        d2 = FakeDrive(); W, wapi = _env(tmp, d2, None, "p@x.pl", tag=f"perf{n}"); W.init_remote(); W.bootstrap_admin(); W.try_sync()
        t = time.time()
        for i in range(n): _perf_add(W, i)
        t_save = (time.time() - t) / n * 1000
        t = time.time(); W.sync(); t_sync = time.time() - t
        t = time.time(); ds2 = Store(Path(tmp) / f"perf{n}.db", durable=False).load_dataset(); t_load = time.time() - t
        t = time.time(); res = search(ds2, "1000"); t_search = time.time() - t
        t = time.time(); sorted(ds2.t["parts"].values(), key=lambda r: (r["part_no"], r["rep"])); t_sort = time.time() - t
        t = time.time(); W.submit("PREP_ADD", {"items": [{"kind": "PALLET", "id": W.ds.pal_num["PP"]}]}, sync=False); W.try_sync(); t_prep = time.time() - t
        t = time.time(); W.submit("APPROVE_DISPOSAL", {}); t_disp = time.time() - t
        ok = len(W.ds.t["parts"]) == 0 and len(W.ds.t["archive"]) == n and len(_sheet(wapi, "ARCHIWUM")) - 1 == n and len(_sheet(wapi, "AKTUALNY STAN")) == 1
        T.check(f"{n:>5} rekordów: dane spójne po masowej utylizacji (arkusze zgodne)", ok)
        print(f"         zapis/op {t_save:.2f} ms | synchronizacja {t_sync:.1f} s | ładowanie {t_load:.2f} s | szukanie {t_search * 1000:.0f} ms | "
              f"sortowanie {t_sort * 1000:.0f} ms | przygot. utyl. {t_prep:.1f} s | zatwierdzenie utyl. {t_disp:.1f} s")
    shutil.rmtree(tmp, ignore_errors=True)
    print(f"\nWynik: {T.ok} testów zaliczonych, {len(T.fail)} błędów, czas {time.time() - t0:.0f} s")
    for f in T.fail: print("  ✗", f)
    return 1 if T.fail else 0


# =============================================================================
# UI – PySide6: elementy wspólne i formularze
# (interfejs wymaga PySide6; rdzeń i testy działają bez niego)
# =============================================================================
try:
    from PySide6 import QtCore, QtGui, QtWidgets
    from PySide6.QtCore import Qt
    HAVE_QT = True
except ImportError:                       # pozwala zaimportować plik bez PySide6 (testy, praca bez GUI)
    HAVE_QT = False

    class _D:
        def __getattr__(self, n): return type(n, (), {"__init__": lambda self, *a, **k: None})
    QtCore = QtGui = QtWidgets = Qt = _D()
W = QtWidgets

STYLE = """
* { 
    font-family: 'Segoe UI', 'DejaVu Sans', Arial; 
    font-size: 13px; 
    color: #0f172a; 
    selection-background-color: #2563eb; 
    selection-color: #ffffff; 
}

QMainWindow, QDialog, QWidget#page { 
    background-color: #f8fafc; 
    color: #0f172a; 
}

/* Sidebar */
QFrame#sidebar { 
    background-color: #1e293b; 
}
QFrame#sidebar QLabel { 
    color: #94a3b8; 
    font-size: 11px; 
    font-weight: bold; 
    padding: 10px 14px 2px 14px; 
}
QFrame#sidebar QPushButton { 
    color: #e2e8f0; 
    text-align: left; 
    padding: 8px 14px; 
    border: none; 
    background-color: transparent; 
}
QFrame#sidebar QPushButton:hover { 
    background-color: #334155; 
}
QFrame#sidebar QPushButton:checked { 
    background-color: #2563eb; 
    color: #ffffff; 
}

/* Przyciski */
QPushButton { 
    background-color: #ffffff; 
    color: #0f172a; 
    border: 1px solid #cbd5e1; 
    border-radius: 6px; 
    padding: 6px 12px; 
}
QPushButton:hover { 
    background-color: #eef2ff; 
    border-color: #93c5fd; 
}
QPushButton:disabled { 
    color: #94a3b8; 
    background-color: #f1f5f9; 
}
QPushButton#primary { 
    background-color: #2563eb; 
    color: #ffffff; 
    border: 1px solid #1d4ed8; 
    font-weight: bold; 
}
QPushButton#primary:hover { 
    background-color: #1d4ed8; 
}
QPushButton#danger { 
    background-color: #dc2626; 
    color: #ffffff; 
    border: 1px solid #b91c1c; 
    font-weight: bold; 
}
QPushButton#danger:hover { 
    background-color: #b91c1c; 
}

/* Pola edycji (wymuszona wysoka kontrastowość podpowiedzi i tekstu) */
QLineEdit, QComboBox, QDateEdit, QSpinBox, QPlainTextEdit { 
    background-color: #ffffff; 
    color: #0f172a; 
    border: 1px solid #cbd5e1; 
    border-radius: 5px; 
    padding: 5px; 
}
QLineEdit:focus, QComboBox:focus, QDateEdit:focus, QSpinBox:focus, QPlainTextEdit:focus {
    border: 1px solid #2563eb;
    background-color: #ffffff;
    color: #0f172a;
}
QComboBox QAbstractItemView {
    background-color: #ffffff;
    color: #0f172a;
    selection-background-color: #2563eb;
    selection-color: #ffffff;
    border: 1px solid #cbd5e1;
}

/* Tabele i drzewa */
QTableWidget, QTreeWidget, QListWidget { 
    background-color: #ffffff; 
    color: #0f172a; 
    border: 1px solid #e2e8f0; 
    gridline-color: #e2e8f0; 
    alternate-background-color: #f8fafc; 
}
QHeaderView::section { 
    background-color: #e2e8f0; 
    color: #0f172a; 
    padding: 5px; 
    border: none; 
    font-weight: bold; 
}

/* Etykiety i nagłówki */
QLabel { 
    color: #0f172a; 
}
QLabel#title { 
    font-size: 20px; 
    font-weight: bold; 
    color: #0f172a; 
}
QFrame#card { 
    background-color: #ffffff; 
    border: 1px solid #e2e8f0; 
    border-radius: 10px; 
}
QLabel#cardnum { 
    font-size: 28px; 
    font-weight: bold; 
    color: #2563eb; 
}
QLabel#cardtxt { 
    color: #475569; 
    font-size: 11px; 
}

/* Przewijany sidebar: zawartość musi mieć ciemne tło (inaczej biały viewport przykrywa sidebar i psuje kontrast) */
QScrollArea { 
    border: none; 
}
QWidget#sidebar_content { 
    background-color: #1e293b; 
}
QScrollBar:vertical { 
    background: #1e293b; 
    width: 10px; 
    margin: 0; 
}
QScrollBar::handle:vertical { 
    background: #475569; 
    border-radius: 4px; 
    min-height: 24px; 
}
QScrollBar::handle:vertical:hover { 
    background: #64748b; 
}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical { 
    height: 0px; 
}
QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical { 
    background: none; 
}
"""
STATUS_COLORS = {ST_OK: "#dcfce7", ST_PREP: "#fee2e2", ST_ARCH: "#e5e7eb", ST_ISSUED: "#dbeafe"}


def warn(parent, text): W.QMessageBox.warning(parent, APP_NAME, text)
def info(parent, text): W.QMessageBox.information(parent, APP_NAME, text)
def ask(parent, text): return W.QMessageBox.question(parent, APP_NAME, text) == W.QMessageBox.StandardButton.Yes


@contextmanager
def busy():
    W.QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
    try: yield
    finally: W.QApplication.restoreOverrideCursor()

def guarded(parent, fn, *a, **k):
    """Wykonuje operację; błędy biznesowe/sieciowe pokazuje użytkownikowi. Zwraca (ok, wynik)."""
    try:
        with busy(): return True, fn(*a, **k)
    except NeedsLocation: raise
    except (EngineError, Offline, RemoteError) as e:
        warn(parent, str(e)); return False, None

class UpperEdit(W.QLineEdit):
    """Pole tekstowe wymuszające wielkie litery (dodatkowo logika zapisu normalizuje dane w silniku)."""

    def __init__(self, *a):
        super().__init__(*a); self.textEdited.connect(self._up)

    def _up(self, t):
        u = t.upper()
        if u != t:
            pos = self.cursorPosition(); self.setText(u); self.setCursorPosition(pos)


class UpperCombo(W.QComboBox):
    """Edytowalna lista z podpowiedziami (wcześniej używane wartości) i wielkimi literami."""

    def __init__(self, items=()):
        super().__init__(); self.setEditable(True); self.addItems(list(items)); self.setCurrentIndex(-1)
        c = W.QCompleter(list(items)); c.setCaseSensitivity(Qt.CaseSensitivity.CaseInsensitive)
        c.setFilterMode(Qt.MatchFlag.MatchContains); self.setCompleter(c)
        self.lineEdit().textEdited.connect(self._up)

    def _up(self, t):
        u = t.upper()
        if u != t:
            le = self.lineEdit(); pos = le.cursorPosition(); le.setText(u); le.setCursorPosition(pos)

    def text(self): return up(self.currentText())
    def clear_text(self): self.setCurrentIndex(-1); self.lineEdit().clear()


def scan_camera(parent):
    """Opcjonalne skanowanie kamerą (opencv-python + pyzbar). Zwraca kod albo None."""
    try:
        import cv2
        from pyzbar import pyzbar
    except ImportError:
        warn(parent, "Skanowanie kamerą wymaga: pip install opencv-python pyzbar.\nCzytnik działający jak klawiatura działa bez dodatków."); return None
    cap = cv2.VideoCapture(0); code = None
    if not cap.isOpened(): warn(parent, "Nie można uruchomić kamery."); return None
    try:
        while True:
            ok, frame = cap.read()
            if not ok: break
            for b in pyzbar.decode(frame): code = b.data.decode("utf-8", "ignore"); break
            cv2.imshow("SKANUJ KOD (ESC = anuluj)", frame)
            if code or (cv2.waitKey(1) & 0xFF) == 27: break
    finally:
        cap.release(); cv2.destroyAllWindows()
    return up(code) if code else None


class FormDialog(W.QDialog):
    """Wspólny wygląd i zachowanie formularzy: etykiety, błędy przy polach, ochrona przed podwójnym kliknięciem."""

    def __init__(self, parent, title, on_save, again=False, width=500):
        super().__init__(parent); self.setWindowTitle(title); self.setMinimumWidth(width); self.on_save = on_save
        self._working = False
        
        # Upewniamy się, że okno ma standardowe flagi okna dialogowego z przyciskiem X
        self.setWindowFlags(Qt.WindowType.Dialog | Qt.WindowType.WindowTitleHint | Qt.WindowType.WindowCloseButtonHint)
        
        lay = W.QVBoxLayout(self); lay.setContentsMargins(20, 20, 20, 20); lay.setSpacing(14)
        
        self.form = W.QFormLayout(); self.form.setSpacing(10); self.form.setLabelAlignment(Qt.AlignmentFlag.AlignRight)
        lay.addLayout(self.form)
        
        self.err = W.QLabel(); self.err.setWordWrap(True)
        self.err.setStyleSheet("color:#dc2626;background:#fee2e2;border:1px solid #fecaca;border-radius:6px;padding:8px;font-weight:500;")
        self.err.hide() 
        lay.addWidget(self.err)
        
        row = W.QHBoxLayout(); row.addStretch(1); self.btns = []
        b = W.QPushButton("ZAPISZ"); b.setObjectName("primary"); b.setMinimumHeight(32); b.clicked.connect(lambda *_: self._do(False)); self.btns.append(b)
        if again:
            b2 = W.QPushButton("ZAPISZ I DODAJ KOLEJNĄ"); b2.setMinimumHeight(32); b2.clicked.connect(lambda *_: self._do(True)); self.btns.append(b2)
            
        b3 = W.QPushButton("ANULUJ")
        b3.setMinimumHeight(32)
        b3.clicked.connect(self.reject)  # Podpięcie pod reject
        self.btns.append(b3)
        
        for x in self.btns: x.setAutoDefault(False); x.setDefault(False); row.addWidget(x)
        lay.addLayout(row)

    def add(self, label, widget): self.form.addRow(label, widget); return widget
    def values(self): return {}
    def reset(self): pass

    def reject(self):
        """Jawne zamknięcie okna ze statusem Rejected (Anuluj / X)"""
        self.done(W.QDialog.DialogCode.Rejected)

    def accept(self):
        """Jawne zamknięcie okna ze statusem Accepted (Zapisz)"""
        self.done(W.QDialog.DialogCode.Accepted)

    def closeEvent(self, event):
        """Gwarancja, że kliknięcie krzyżyka X zawsze pozwoli zamknąć okno"""
        event.accept()

    def _do(self, again):
        if self._working: return
        self._working = True; self.err.setText(""); self.err.hide()
        for x in self.btns: x.setEnabled(False)
        try:
            with busy(): self.on_save(self.values())
        except (EngineError, Offline, RemoteError) as e:
            self.err.setText(str(e)); self.err.show(); ok = False
        else: ok = True
        for x in self.btns: x.setEnabled(True)
        QtCore.QTimer.singleShot(400, lambda: setattr(self, "_working", False))
        if ok:
            if again: self.reset()
            else: self.accept()


class PalletPicker(W.QWidget):
    def __init__(self, wh, allow_none=True):
        super().__init__(); lay = W.QHBoxLayout(self); lay.setContentsMargins(0, 0, 0, 0)
        self.cb = W.QComboBox(); self.new = UpperEdit(); self.new.setPlaceholderText("numer nowej palety")
        if allow_none: self.cb.addItem("(BEZ PALETY)", "")
        self.cb.addItem("(NOWA PALETA)", "NEW")
        for p in sorted((p for p in wh.ds.t["pallets"].values() if p["active"]), key=lambda p: p["number"]): self.cb.addItem(p["number"], p["id"])
        lay.addWidget(self.cb, 1); lay.addWidget(self.new, 1); self.cb.currentIndexChanged.connect(self._chg); self._chg()

    def _chg(self): self.new.setVisible(self.cb.currentData() == "NEW")

    def result(self):
        d = self.cb.currentData()
        if d == "NEW":
            n = up(self.new.text())
            if not n: raise ValidationError("Podaj numer nowej palety.")
            return {"new_pallet": {"id": new_id("L"), "number": n}}
        return {"pallet_id": d} if d else {}


class BoxPicker(W.QWidget):
    def __init__(self, wh, allow_new=True, exclude=None):
        super().__init__(); self.wh = wh; lay = W.QVBoxLayout(self); lay.setContentsMargins(0, 0, 0, 0)
        self.cb = W.QComboBox(); ds = wh.ds
        if allow_new: self.cb.addItem("(NOWE PUDŁO)", "NEW")
        for b in sorted((b for b in ds.t["boxes"].values() if b["active"] and b["id"] != exclude), key=lambda b: b["number"]):
            pal = ds.t["pallets"].get(b["pallet_id"]); self.cb.addItem(f"{b['number']}   [{pal['number'] if pal else 'bez palety'}]", b["id"])
        self.new = UpperEdit(); self.new.setPlaceholderText("numer nowego pudła"); self.pal = PalletPicker(wh); self.lbl = W.QLabel()
        for w in (self.cb, self.new, self.pal, self.lbl): lay.addWidget(w)
        self.cb.currentIndexChanged.connect(self._chg); self._chg()

    def _chg(self):
        new = self.cb.currentData() == "NEW"; self.new.setVisible(new); self.pal.setVisible(new); self.lbl.setVisible(not new)
        if not new and self.cb.currentData():
            n = len(self.wh.ds.parts_by_box.get(self.cb.currentData(), ())); self.lbl.setText(f"Części w pudle: {n}")

    def result(self):
        d = self.cb.currentData()
        if d == "NEW":
            n = up(self.new.text())
            if not n: raise ValidationError("Podaj numer nowego pudła.")
            return {"new_box": {"id": new_id("B"), "number": n, **self.pal.result()}}
        if not d: raise ValidationError("Wybierz pudło.")
        return {"box_id": d}


class AddPartDialog(FormDialog):
    def __init__(self, parent, wh, done):
        super().__init__(parent, "Dodaj część", self._save, again=True); self.wh, self.on_done = wh, done; ds = wh.ds
        self.rep = self.add("NAPRAWA (REP) *", UpperCombo(sorted({p["rep"] for p in ds.t["parts"].values()} | {a["rep"] for a in ds.t["archive"].values()} - {""})))
        self.pn = UpperCombo(sorted({p["part_no"] for p in ds.t["parts"].values()} | {a["part_no"] for a in ds.t["archive"].values()}))
        sc = W.QPushButton("SKANUJ"); sc.setAutoDefault(False); sc.clicked.connect(lambda *_: self._scan())
        row = W.QWidget(); h = W.QHBoxLayout(row); h.setContentsMargins(0, 0, 0, 0); h.addWidget(self.pn, 1); h.addWidget(sc)
        self.add("NUMER CZĘŚCI / KOD KRESKOWY *", row)
        self.pn.lineEdit().returnPressed.connect(lambda: self.box.setFocus())     # Enter z czytnika przechodzi dalej
        self.box = self.add("PUDŁO *", BoxPicker(wh)); self.note = self.add("NOTATKA", UpperEdit())
        self.chk_print = self.add("", W.QCheckBox("Drukuj etykietę po zapisie"))
        self.chk_print.setChecked(bool(load_config().get("auto_print_part", True)))
        self.chk_print.toggled.connect(lambda on: save_config({**load_config(), "auto_print_part": bool(on)}))

    def _scan(self):
        c = scan_camera(self)
        if c: self.pn.setEditText(c)

    def values(self): return {"id": new_id("P"), "rep": self.rep.text(), "part_no": self.pn.text(), "note": self.note.text()}

    def _save(self, v):
        if not v["rep"]: raise ValidationError("Podaj numer naprawy (REP).")
        if not v["part_no"]: raise ValidationError("Podaj numer części.")
        v.update(self.box.result()); self.wh.submit("ADD_PART", v); self.on_done()
        if self.chk_print.isChecked():
            auto_print_labels(self, [render_part_label(self.wh.ds, v["id"])])
        self.accept()

    def reset(self):   # zachowuje ostatnio wybrane pudło i paletę
        cur = up(self.box.new.text()) if self.box.cb.currentData() == "NEW" else ""
        self.rep.clear_text(); self.pn.clear_text(); self.note.clear(); self.rep.setFocus()
        if cur and cur in self.wh.ds.box_num:     # nowo utworzone pudło trafia na listę i zostaje wybrane
            old = self.box; nb = BoxPicker(self.wh); self.form.replaceWidget(old, nb); old.deleteLater(); self.box = nb
            nb.cb.setCurrentIndex(max(nb.cb.findData(self.wh.ds.box_num[cur]), 0))


class UnitDialog(FormDialog):
    """Dodawanie jednostki z naprawy (repair=True) lub nowej."""

    def __init__(self, parent, wh, done, repair):
        super().__init__(parent, "Dodaj jednostkę z naprawy" if repair else "Dodaj jednostkę nową", self._save, again=True)
        self.wh, self.on_done, self.repair = wh, done, repair; ds = wh.ds
        models = sorted({u["model"] for u in list(ds.t["repair_units"].values()) + list(ds.t["new_units"].values())})
        self.model = self.add("MODEL *", UpperCombo(models))
        self.serial = self.add("NUMER SERYJNY *", UpperEdit())

        if repair:
            companies = sorted({u.get("company", "") for u in ds.t["repair_units"].values()} - {""})
            locs = sorted({u.get("location", "") for u in ds.t["repair_units"].values()} - {""})
            self.company = self.add("FIRMA (pochodzenie)", UpperCombo(companies))
            self.fault = self.add("USTERKA", UpperEdit())
            self.location = self.add("LOKALIZACJA (gdzie jest)", UpperCombo(locs))
            self.rb = [W.QRadioButton("NAPRAWA"), W.QRadioButton("UTYLIZACJA")]
            row = W.QWidget(); h = W.QHBoxLayout(row); h.setContentsMargins(0, 0, 0, 0)
            for r in self.rb: h.addWidget(r)
            self.add("N/U *", row)
        else:
            self.company_cb = W.QComboBox()
            self.company_cb.addItems(["STOK PANASONIC", "NASZE"])
            self.add("FIRMA *", self.company_cb)

        self.chk_print = self.add("", W.QCheckBox("Drukuj etykietę po zapisie"))
        self.chk_print.setChecked(bool(load_config().get("auto_print_unit", True)))
        self.chk_print.toggled.connect(lambda on: save_config({**load_config(), "auto_print_unit": bool(on)}))

    def values(self):
        v = {"id": new_id("U" if self.repair else "N"), "model": self.model.text(), "serial": self.serial.text()}
        if self.repair:
            v["company"] = self.company.text()
            v["fault"] = self.fault.text()
            v["location"] = self.location.text()
            v["nu"] = "N" if self.rb[0].isChecked() else ("U" if self.rb[1].isChecked() else "")
        else:
            v["company"] = self.company_cb.currentText()
        return v

    def _save(self, v):
        self.wh.submit("ADD_REPAIR_UNIT" if self.repair else "ADD_NEW_UNIT", v); self.on_done()
        if self.chk_print.isChecked():
            tb = "repair_units" if self.repair else "new_units"
            auto_print_labels(self, [render_unit_label(self.wh.ds, v["id"], tb)])

    def reset(self):
        self.model.clear_text(); self.serial.clear(); self.model.setFocus()
        if self.repair:
            self.company.clear_text(); self.fault.clear(); self.location.clear_text()
            for r in self.rb: r.setAutoExclusive(False); r.setChecked(False); r.setAutoExclusive(True)


class MiscDialog(FormDialog):
    def __init__(self, parent, wh, done):
        super().__init__(parent, "Dodaj część (demobil / błędne zamówienie)", self._save, again=True); self.wh, self.on_done = wh, done
        self.rs = self.add("NUMER REP / NUMER SERYJNY", UpperEdit())
        self.pn = self.add("CZĘŚĆ (numer) *", UpperCombo(sorted({m["part_no"] for m in wh.ds.t["misc"].values()})))
        self.note = self.add("NOTATKA (pochodzenie części)", UpperEdit())

    def values(self): return {"id": new_id("M"), "rep_serial": self.rs.text(), "part_no": self.pn.text(), "note": self.note.text()}
    def _save(self, v): self.wh.submit("ADD_MISC", v); self.on_done()
    def reset(self): self.rs.clear(); self.pn.clear_text(); self.note.clear(); self.rs.setFocus()


class IssueDialog(FormDialog):
    def __init__(self, parent, wh, unit, done):
        super().__init__(parent, f"Wydaj jednostkę {unit['serial']}", self._save); self.wh, self.unit, self.on_done = wh, unit, done
        self.date = self.add("DATA WYDANIA *", W.QDateEdit(QtCore.QDate.currentDate())); self.date.setDisplayFormat("dd-MM-yyyy"); self.date.setCalendarPopup(True)
        self.ap = self.add("APPROVAL *", UpperEdit())

    def values(self): return {"id": self.unit["id"], "date": self.date.date().toString("yyyy-MM-dd"), "approval": self.ap.text()}
    def _save(self, v): self.wh.submit("ISSUE_UNIT", v); self.on_done()


class MoveBoxDialog(FormDialog):
    def __init__(self, parent, wh, box_id, done):
        super().__init__(parent, "Przenieś pudło", self._save); self.wh, self.on_done = wh, done
        ds = wh.ds; self.box = self.add("PUDŁO *", BoxPicker(wh, allow_new=False))
        if box_id: self.box.cb.setCurrentIndex(max(self.box.cb.findData(box_id), 0))
        self.pal = self.add("NOWA PALETA *", PalletPicker(wh)); self.sum = W.QLabel(); self.form.addRow("", self.sum)
        self.chk_print = self.add("", W.QCheckBox("Drukuj etykietę po zapisie"))
        self.chk_print.setChecked(bool(load_config().get("auto_print_box", False)))
        self.chk_print.toggled.connect(lambda on: save_config({**load_config(), "auto_print_box": bool(on)}))
        self.box.cb.currentIndexChanged.connect(self._info); self._info()

    def _info(self):
        ds = self.wh.ds; b = ds.t["boxes"].get(self.box.cb.currentData())
        if not b: return
        cur = ds.t["pallets"].get(b["pallet_id"]); parts = [ds.t["parts"][i] for i in ds.parts_by_box.get(b["id"], ())]
        kinds = {}
        for p in parts: kinds[p["part_no"]] = kinds.get(p["part_no"], 0) + 1
        self.sum.setText(f"Aktualna paleta: {cur['number'] if cur else '(brak)'}\nZawartość: {len(parts)} części ({len(kinds)} numerów) – wszystkie zmienią lokalizację razem z pudłem.")

    def values(self): return {"box_id": self.box.cb.currentData(), **self.pal.result()}
    def _save(self, v):
        self.wh.submit("MOVE_BOX", v); self.on_done()
        if self.chk_print.isChecked() and v.get("box_id"):
            auto_print_labels(self, [render_box_or_pallet_label(self.wh.ds, "BOX", v["box_id"])])


class MoveToBoxDialog(FormDialog):
    def __init__(self, parent, wh, part_ids, done):
        super().__init__(parent, f"Przenieś do pudła ({len(part_ids)} części)", self._save); self.wh, self.ids, self.on_done = wh, part_ids, done
        self.box = self.add("PUDŁO DOCELOWE *", BoxPicker(wh))

    def values(self): return {"part_ids": self.ids, **self.box.result()}
    def _save(self, v): self.wh.submit("MOVE_PARTS", v); self.on_done()


class RelocationDialog(FormDialog):
    """Przywracanie: pierwotne pudło jest niedostępne – użytkownik wskazuje nowe pudło i paletę."""

    def __init__(self, parent, wh, on_save, n, text=None):
        super().__init__(parent, "Wskaż nową lokalizację", on_save)
        self.add("", W.QLabel(text or f"Pierwotne pudło ({n} elementów) zostało ponownie użyte lub nie istnieje.\nWybierz pudło i paletę dla przywracanych części."))
        self.box = self.add("PUDŁO *", BoxPicker(wh))

    def values(self): return self.box.result()


class EditDialog(FormDialog):
    """Edycja rekordu (części, jednostki, części z demobilu): zmiany trafiają do LOG ze starą i nową wartością."""
    FIELDS = {"parts": [("rep", "NAPRAWA (REP)"), ("part_no", "NUMER CZĘŚCI"), ("note", "NOTATKA")],
              "repair_units": [("model", "MODEL"), ("serial", "NUMER SERYJNY"),
                               ("company", "FIRMA"), ("fault", "USTERKA"), ("location", "LOKALIZACJA")],
              "new_units": [("model", "MODEL"), ("serial", "NUMER SERYJNY")],
              "misc": [("rep_serial", "NUMER REP / NR SERYJNY"), ("part_no", "CZĘŚĆ"), ("note", "NOTATKA")]}

    def __init__(self, parent, wh, table, row, done):
        super().__init__(parent, "Edycja rekordu", self._save); self.wh, self.table, self.row, self.on_done = wh, table, row, done; self.w = {}
        for f, lab in self.FIELDS[table]: self.w[f] = self.add(lab, UpperEdit(row.get(f, "")))
        self.nu = None
        if table == "repair_units":
            self.nu = [W.QRadioButton("NAPRAWA"), W.QRadioButton("UTYLIZACJA")]; self.nu[1 if row["nu"] == "U" else 0].setChecked(True)
            box = W.QWidget(); h = W.QHBoxLayout(box); h.setContentsMargins(0, 0, 0, 0)
            for r in self.nu: h.addWidget(r)
            self.add("N/U", box)
        if wh.role() == "ADMIN" and table == "new_units" and row["status"] == ST_ISSUED:
            self.w["approval"] = self.add("APPROVAL (ADMIN)", UpperEdit(row.get("approval", "")))

    def values(self):
        v = {f: w.text() for f, w in self.w.items()}
        if self.nu: v["nu"] = "U" if self.nu[1].isChecked() else "N"
        return v

    def _save(self, v):
        ch = {f: x for f, x in v.items() if up(x) != up(self.row.get(f, ""))}
        if not ch: raise ValidationError("Brak zmian do zapisania.")
        self.wh.submit("EDIT", {"table": self.table, "id": self.row["id"], "fields": ch})
        self.accept()
        self.on_done()


class UserDialog(FormDialog):
    def __init__(self, parent, wh, user, done):
        super().__init__(parent, "Użytkownik", self._save); self.wh, self.on_done = wh, done
        self.email = self.add("E-MAIL (konto Google) *", W.QLineEdit(user["id"] if user else "")); self.email.setReadOnly(bool(user))
        self.role = self.add("ROLA", W.QComboBox()); self.role.addItems(list(ROLE_RANK))
        self.mv = self.add("MOŻE PRZENOSIĆ PUDŁA (magazynier)", W.QCheckBox()); self.act = self.add("AKTYWNY", W.QCheckBox()); self.act.setChecked(True)
        if user: self.role.setCurrentText(user["role"]); self.mv.setChecked(bool(user["can_move"])); self.act.setChecked(bool(user["active"]))

    def values(self): return {"email": self.email.text().strip().lower(), "role": self.role.currentText(), "can_move": int(self.mv.isChecked()), "active": int(self.act.isChecked())}
    def _save(self, v): self.wh.submit("SET_USER", v); self.on_done()


class ReportDialog(FormDialog):
    def __init__(self, parent, wh, no=None):
        super().__init__(parent, "Generuj raport utylizacji", self._save); self.wh = wh
        self.cb = self.add("UTYLIZACJA *", W.QComboBox())
        for h in sorted(wh.ds.t["disp_headers"].values(), key=lambda h: -h["lp"]): self.cb.addItem(f"{h['number']}  ({h['status']})", h["number"])
        if no: self.cb.setCurrentIndex(max(self.cb.findData(no), 0))
        self.fmt = self.add("FORMAT", W.QComboBox()); self.fmt.addItem("PDF", "pdf"); self.fmt.addItem("Excel (XLSX)", "xlsx"); self.fmt.addItem("TXT", "txt")

    def values(self): return {"no": self.cb.currentData(), "fmt": self.fmt.currentData()}

    def _save(self, v):
        if not v["no"]: raise ValidationError("Brak zatwierdzonych utylizacji.")
        path, _ = W.QFileDialog.getSaveFileName(self, "Zapisz raport", f"RAPORT_UTYLIZACJI_{v['no']}.{v['fmt']}", f"*.{v['fmt']}")
        if not path: raise ValidationError("Anulowano zapis raportu.")
        write_report(self.wh.ds, v["no"], v["fmt"], path); info(self, f"Zapisano raport:\n{path}")


# ---------- dialogi: wydania, zwroty, serwis, demobil ----------
class PartPickForm(FormDialog):
    """Formularz ze wspólnym wyborem źródła (magazyn / demobil) i części."""
    def __init__(self, parent, wh, title, on_save):
        super().__init__(parent, title, on_save); self.wh = wh
        self.src = W.QComboBox(); self.src.addItem("AKTUALNY STAN", "parts"); self.src.addItem("DEMOBIL / INNE", "misc")
        self.add("ŹRÓDŁO", self.src)
        self.item = W.QComboBox(); self.add("CZĘŚĆ *", self.item)
        self.src.currentIndexChanged.connect(self._fill); self._fill()

    def _fill(self):
        self.item.clear(); tb = self.src.currentData()
        for r in sorted(self.wh.ds.t[tb].values(), key=lambda r: r.get("part_no", "")):
            if tb == "parts" and r["status"] != ST_OK: continue
            self.item.addItem(f"{r['part_no']}  (REP {r.get('rep') or r.get('rep_serial', '')})", r["id"])

    def part_values(self): return {"table": self.src.currentData(), "id": self.item.currentData()}


class IssuePartDialog(PartPickForm):
    """Wydanie części: komu, do której naprawy, kiedy i na jaki dokument. Część znika ze stanu, zostaje w historii."""
    def __init__(self, parent, wh, done, table=None, row=None):
        super().__init__(parent, wh, "Wydaj część", self._save); self.on_done = done
        self.recipient = self.add("ODBIORCA *", UpperEdit())
        self.rep = self.add("NAPRAWA (REP)", UpperEdit())
        self.document = self.add("NUMER DOKUMENTU (WZ)", UpperEdit())
        self.date = self.add("DATA WYDANIA", W.QDateEdit(QtCore.QDate.currentDate()))
        self.date.setDisplayFormat("dd-MM-yyyy"); self.date.setCalendarPopup(True)
        self.note = self.add("NOTATKA", UpperEdit())
        if table and row:
            self.src.setCurrentIndex(0 if table == "parts" else 1); self._fill()
            idx = self.item.findData(row["id"])
            if idx >= 0: self.item.setCurrentIndex(idx)
            if table == "parts": self.rep.setText(row.get("rep", ""))

    def values(self):
        return {**self.part_values(), "recipient": self.recipient.text(), "rep": self.rep.text(),
                "document": self.document.text(), "date": self.date.date().toString("yyyy-MM-dd"), "note": self.note.text()}

    def _save(self, v):
        if not v["id"]: raise ValidationError("Wybierz część.")
        self.wh.submit("ISSUE_PART", v); self.on_done()


class ReturnPartDialog(FormDialog):
    """Zwrot od serwisanta: niewykorzystana wraca do magazynu lub demobilu, uszkodzona idzie do utylizacji."""
    def __init__(self, parent, wh, issue, done):
        super().__init__(parent, f"Zwrot: {issue['part_no']} od {issue['recipient']}", self._save)
        self.wh, self.issue, self.on_done = wh, issue, done
        self.cond = [W.QRadioButton("OK – niewykorzystana"), W.QRadioButton("USZKODZONA – do utylizacji")]; self.cond[0].setChecked(True)
        row = W.QWidget(); h = W.QHBoxLayout(row); h.setContentsMargins(0, 0, 0, 0)
        for r in self.cond: h.addWidget(r)
        self.add("STAN PRZY ZWROCIE", row)
        self.to = W.QComboBox(); self.to.addItem("DO MAGAZYNU (STOCK)", "STOCK"); self.to.addItem("DO DEMOBILU (CZĘŚCI)", "DEMOBIL")
        if issue["src_table"] == "misc": self.to.setCurrentIndex(1)
        self.add("MIEJSCE ZWROTU", self.to)
        self.box = self.add("PUDŁO (wymagane dla STOCK / uszkodzonej)", BoxPicker(wh))
        self.note = self.add("NOTATKA", UpperEdit())

    def values(self):
        damaged = self.cond[1].isChecked(); v = {"issue_id": self.issue["id"], "condition": "DAMAGED" if damaged else "OK",
             "to": self.to.currentData(), "note": self.note.text()}
        if self.to.currentData() == "STOCK" or damaged: v.update(self.box.result())
        return v

    def _save(self, v): self.wh.submit("RETURN_PART", v); self.on_done()


class IssueRepairUnitDialog(FormDialog):
    """Wydanie jednostki z naprawy z datą, odbiorcą i numerem dokumentu (zakończenie inne niż utylizacja)."""
    def __init__(self, parent, wh, unit, done):
        super().__init__(parent, f"Wydaj jednostkę {unit['serial']}", self._save); self.wh, self.unit, self.on_done = wh, unit, done
        self.recipient = self.add("ODBIORCA *", UpperEdit())
        self.document = self.add("NUMER DOKUMENTU *", UpperEdit())
        self.rep = self.add("NAPRAWA (REP)", UpperEdit(unit.get("rep", "")))
        self.date = self.add("DATA WYDANIA", W.QDateEdit(QtCore.QDate.currentDate()))
        self.date.setDisplayFormat("dd-MM-yyyy"); self.date.setCalendarPopup(True)
        self.note = self.add("NOTATKA", UpperEdit())

    def values(self):
        return {"id": self.unit["id"], "recipient": self.recipient.text(), "document": self.document.text(),
                "rep": self.rep.text(), "date": self.date.date().toString("yyyy-MM-dd"), "note": self.note.text()}

    def _save(self, v): self.wh.submit("ISSUE_REPAIR_UNIT", v); self.on_done()


class RequestDialog(FormDialog):
    def __init__(self, parent, wh, done):
        super().__init__(parent, "Zapotrzebowanie serwisanta („potrzebuję do REP…”)", self._save); self.wh, self.on_done = wh, done
        self.rep = self.add("NAPRAWA (REP) *", UpperEdit())
        self.requester = self.add("SERWISANT *", UpperEdit(wh.user))
        self.items = self.add("POZYCJE (numery części, rozdzielone przecinkami)", UpperEdit())
        self.note = self.add("NOTATKA", UpperEdit())

    def values(self):
        items = [{"part_no": up(x)} for x in re.split(r"[,;\n]", self.items.text()) if up(x)]
        return {"rep": self.rep.text(), "requester": self.requester.text(), "items": items, "note": self.note.text()}

    def _save(self, v): self.wh.submit("REQUEST_ADD", v); self.on_done()


class ReserveDialog(PartPickForm):
    """Rezerwacja części pod naprawę – blokuje wydanie jej komuś innemu."""
    def __init__(self, parent, wh, done):
        super().__init__(parent, wh, "Rezerwuj część pod naprawę", self._save); self.on_done = done
        self.rep = self.add("NAPRAWA (REP) *", UpperEdit())

    def values(self): return {**self.part_values(), "rep": self.rep.text()}

    def _save(self, v):
        if not v["id"]: raise ValidationError("Wybierz część.")
        self.wh.submit("RESERVE_ADD", v); self.on_done()


class OrderDialog(FormDialog):
    def __init__(self, parent, wh, done):
        super().__init__(parent, "Zamów część (oczekiwana dostawa)", self._save); self.wh, self.on_done = wh, done
        ds = wh.ds
        self.rep = self.add("NAPRAWA (REP) *", UpperEdit())
        self.part_no = self.add("NUMER CZĘŚCI *", UpperCombo(sorted({p["part_no"] for p in ds.t["parts"].values()} | set(ds.t["catalog"].keys()))))
        self.qty = self.add("ILOŚĆ", W.QSpinBox()); self.qty.setRange(1, 9999); self.qty.setValue(1)
        self.expected = self.add("OCZEKIWANA DATA *", W.QDateEdit(QtCore.QDate.currentDate()))
        self.expected.setDisplayFormat("dd-MM-yyyy"); self.expected.setCalendarPopup(True)
        self.note = self.add("NOTATKA", UpperEdit())

    def values(self):
        return {"rep": self.rep.text(), "part_no": self.part_no.text(), "qty": self.qty.value(),
                "expected": self.expected.date().toString("yyyy-MM-dd"), "note": self.note.text()}

    def _save(self, v): self.wh.submit("ORDER_ADD", v); self.on_done()


class OrderReceiveDialog(FormDialog):
    """Przyjęcie zamówionej części – od razu pokazuje, dla której naprawy jest część."""
    def __init__(self, parent, wh, order, done):
        super().__init__(parent, f"Przyjęcie: {order['part_no']}", self._save); self.wh, self.order, self.on_done = wh, order, done
        self.add("", W.QLabel(f"Dla naprawy: {order['rep']}   |   Ilość: {order['qty']} szt.   |   Oczekiwana: {fmt_date(order['expected'])}"))
        self.box = self.add("PUDŁO *", BoxPicker(wh))

    def values(self): return {"id": self.order["id"], **self.box.result()}

    def _save(self, v): self.wh.submit("ORDER_RECEIVE", v); self.on_done()


class ClaimDialog(FormDialog):
    def __init__(self, parent, wh, claim, done):
        super().__init__(parent, "Reklamacja / odesłanie do dostawcy", self._save); self.wh, self.claim, self.on_done = wh, claim, done
        c = claim or {}
        self.supplier = self.add("DOSTAWCA *", UpperEdit(c.get("supplier", "")))
        self.part_no = self.add("NUMER CZĘŚCI *", UpperEdit(c.get("part_no", "")))
        self.status = W.QComboBox(); self.status.addItems([CLAIM_NEW, CLAIM_SENT, CLAIM_DONE]); self.status.setCurrentText(c.get("status", CLAIM_NEW))
        self.add("STATUS", self.status)
        self.ship = self.add("DATA WYSYŁKI", W.QDateEdit(QtCore.QDate.currentDate()))
        self.ship.setDisplayFormat("dd-MM-yyyy"); self.ship.setCalendarPopup(True)
        if c.get("ship_date"): self.ship.setDate(QtCore.QDate.fromString(c["ship_date"], "yyyy-MM-dd"))
        self.tracking = self.add("NR PRZESYŁKI", UpperEdit(c.get("tracking_no", "")))
        self.note = self.add("NOTATKA", UpperEdit(c.get("note", "")))

    def values(self):
        return {"supplier": self.supplier.text(), "part_no": self.part_no.text(), "status": self.status.currentText(),
                "ship_date": self.ship.date().toString("yyyy-MM-dd"), "tracking_no": self.tracking.text(), "note": self.note.text()}

    def _save(self, v):
        if self.claim: self.wh.submit("CLAIM_UPDATE", {"id": self.claim["id"], **v})
        else: self.wh.submit("CLAIM_ADD", v)
        self.on_done()


class CatalogDialog(FormDialog):
    def __init__(self, parent, wh, row, done):
        super().__init__(parent, "Katalog części", self._save); self.wh, self.row, self.on_done = wh, row, done
        c = row or {}
        self.part_no = self.add("NUMER CZĘŚCI *", UpperEdit(c.get("id", "")))
        if row: self.part_no.setReadOnly(True)
        self.name = self.add("NAZWA", UpperEdit(c.get("name", "")))
        self.subs = self.add("ZAMIENNIKI", UpperEdit(c.get("substitutes", "")))
        self.photo = self.add("ZDJĘCIE (ścieżka lokalna / URL)", UpperEdit(c.get("photo", "")))
        self.note = self.add("NOTATKA", UpperEdit(c.get("note", "")))

    def values(self):
        return {"part_no": self.part_no.text(), "name": self.name.text(), "substitutes": self.subs.text(),
                "photo": self.photo.text(), "note": self.note.text()}

    def _save(self, v):
        if not v["part_no"]: raise ValidationError("Podaj numer części.")
        self.wh.submit("CATALOG_SET", v); self.on_done()


# =============================================================================
# UI – strony, tabele, okno główne (sidebar)
# =============================================================================
def prepared_summary(ds: Dataset) -> dict:
    parts = [r for r in ds.t["prepared"].values() if r["kind"] == "PART"]; units = [r for r in ds.t["prepared"].values() if r["kind"] == "UNIT"]
    boxes = {ds.t["parts"][r["ref_id"]]["box_id"] for r in parts if r["ref_id"] in ds.t["parts"]} | {r["ref_id"] for r in ds.t["prepared"].values() if r["kind"] == "BOX"}
    pals = {ds.t["boxes"][b]["pallet_id"] for b in boxes if b in ds.t["boxes"] and ds.t["boxes"][b]["pallet_id"]} | {r["ref_id"] for r in ds.t["prepared"].values() if r["kind"] == "PALLET"}
    return {"parts": len(parts), "units": len(units), "boxes": len(boxes), "pallets": len(pals), "total": len(parts) + len(units)}


def undo_candidate(ds: Dataset):
    c = sorted((j for j in ds.t["ops_journal"].values() if j["status"] == OPS_DONE and j["undo"]), key=lambda j: -j["seq"])
    return c[0] if c else None


def col(h, getter, key=None): return (h, getter, key)


class Bus(QtCore.QObject):
    changed = QtCore.Signal()


class TablePage(W.QWidget):
    """Uniwersalna lista: filtr, status, sortowanie po każdej kolumnie, paginacja, zaznaczanie (także zbiorcze)."""

    def __init__(self, title, columns, rows_fn, checkable=False, statuses=None, status_fn=None, on_open=None, on_select=None, color_fn=None, show_title=True):
        super().__init__(); self.setObjectName("page"); self.columns, self.rows_fn, self.checkable = columns, rows_fn, checkable
        self.status_fn, self.on_open, self.on_select, self.color_fn = status_fn, on_open, on_select, color_fn
        self.sort = (None, True); self.page = 0; self.checked = set(); self.shown = []; self.filtered = []
        lay = W.QVBoxLayout(self); head = W.QHBoxLayout()
        if show_title:
            t = W.QLabel(title); t.setObjectName("title"); head.addWidget(t)
        head.addStretch(1); self.filter = W.QLineEdit(); self.filter.setPlaceholderText("Filtruj tę tabelę…"); self.filter.setMinimumWidth(240)
        self.filter.textChanged.connect(lambda *_: self._first()); head.addWidget(self.filter); self.status = None
        if statuses:
            self.status = W.QComboBox(); self.status.addItem("WSZYSTKIE STATUSY", "")
            for s in statuses: self.status.addItem(s, s)
            self.status.currentIndexChanged.connect(lambda *_: self._first()); head.addWidget(self.status)
        lay.addLayout(head); self.bar = W.QHBoxLayout(); self.bar.addStretch(1); lay.addLayout(self.bar)
        if checkable:
            self.add_button("ZAZNACZ WSZYSTKIE", lambda _: self._all(True), sel=False); self.add_button("ODZNACZ WSZYSTKIE", lambda _: self._all(False), sel=False)
        self.table = W.QTableWidget(); t = self.table; t.setAlternatingRowColors(True); t.verticalHeader().setVisible(False)
        t.setEditTriggers(W.QAbstractItemView.EditTrigger.NoEditTriggers); t.setSelectionBehavior(W.QAbstractItemView.SelectionBehavior.SelectRows)
        t.horizontalHeader().setStretchLastSection(True); t.horizontalHeader().setSectionsClickable(True); t.horizontalHeader().sectionClicked.connect(self._hdr)
        t.cellDoubleClicked.connect(lambda r, c: self.on_open and self.on_open(self.shown[r])); t.itemChanged.connect(self._chg)
        t.itemSelectionChanged.connect(self._sel); lay.addWidget(t, 1)
        pg = W.QHBoxLayout(); self.info = W.QLabel(); self.prev = W.QPushButton("‹"); self.next = W.QPushButton("›")
        self.prev.clicked.connect(lambda *_: self._go(-1)); self.next.clicked.connect(lambda *_: self._go(1))
        pg.addWidget(self.info); pg.addStretch(1); pg.addWidget(self.prev); pg.addWidget(self.next); lay.addLayout(pg)

    def add_button(self, text, fn, primary=False, danger=False, sel=True):
        b = W.QPushButton(text)
        if primary: b.setObjectName("primary")
        if danger: b.setObjectName("danger")
        b.clicked.connect(lambda *_: fn(self.selected() if sel else None)); self.bar.insertWidget(self.bar.count() - 1, b); return b

    def _first(self): self.page = 0; self.refresh()
    def _go(self, d): self.page += d; self.refresh()

    def _all(self, on):
        self.checked = {r["id"] for r in self.filtered} if on else set(); self.refresh()

    def _hdr(self, i):
        c = i - (1 if self.checkable else 0)
        if c < 0: return
        self.sort = (c, (not self.sort[1]) if self.sort[0] == c else True); self.refresh()

    def _chg(self, it):
        if self.checkable and it.column() == 0 and it.row() < len(self.shown):
            rid = self.shown[it.row()]["id"]
            (self.checked.add if it.checkState() == Qt.CheckState.Checked else self.checked.discard)(rid); self._info()

    def _sel(self):
        if self.on_select:
            rows = [self.shown[i.row()] for i in self.table.selectionModel().selectedRows() if i.row() < len(self.shown)]
            self.on_select(rows[0] if rows else None)

    def selected(self):
        rows = [r for r in self.filtered if r["id"] in self.checked]
        return rows or [self.shown[i.row()] for i in self.table.selectionModel().selectedRows() if i.row() < len(self.shown)]

    def _info(self):
        pages = max(1, (len(self.filtered) + PAGE_SIZE - 1) // PAGE_SIZE)
        self.info.setText(f"Rekordów: {len(self.filtered)}   Strona {self.page + 1}/{pages}" + (f"   Zaznaczono: {len(self.checked)}" if self.checkable else ""))
        self.prev.setEnabled(self.page > 0); self.next.setEnabled(self.page + 1 < pages)

    def refresh(self):
        rows = list(self.rows_fn()); f = up(self.filter.text())
        if f: rows = [r for r in rows if f in up(" ".join(str(c[1](r)) for c in self.columns))]
        if self.status and self.status.currentData(): rows = [r for r in rows if self.status_fn(r) == self.status.currentData()]
        c, asc = self.sort
        if c is not None:
            key = self.columns[c][2] or (lambda r, g=self.columns[c][1]: up(str(g(r)))); rows.sort(key=key, reverse=not asc)
        self.filtered = rows; pages = max(1, (len(rows) + PAGE_SIZE - 1) // PAGE_SIZE); self.page = min(self.page, pages - 1)
        self.shown = rows[self.page * PAGE_SIZE:(self.page + 1) * PAGE_SIZE]; t = self.table; off = 1 if self.checkable else 0
        
        # --- OPTYMALIZACJA WYDAJNOŚCI ---
        t.setUpdatesEnabled(False)
        t.blockSignals(True)
        
        t.setRowCount(len(self.shown)); t.setColumnCount(len(self.columns) + off)
        t.setHorizontalHeaderLabels(([""] if off else []) + [x[0] for x in self.columns])
        for i, r in enumerate(self.shown):
            if off:
                it = W.QTableWidgetItem(); it.setFlags(Qt.ItemFlag.ItemIsUserCheckable | Qt.ItemFlag.ItemIsEnabled)
                it.setCheckState(Qt.CheckState.Checked if r["id"] in self.checked else Qt.CheckState.Unchecked); t.setItem(i, 0, it)
            bg = self.color_fn(r) if self.color_fn else None
            for j, x in enumerate(self.columns):
                it = W.QTableWidgetItem(str(x[1](r)))
                if bg: it.setBackground(QtGui.QBrush(QtGui.QColor(bg)))
                t.setItem(i, j + off, it)
        if c is not None: t.horizontalHeader().setSortIndicator(c + off, Qt.SortOrder.AscendingOrder if asc else Qt.SortOrder.DescendingOrder)
        
        t.blockSignals(False)
        t.setUpdatesEnabled(True)
        # --------------------------------
        
        t.resizeColumnsToContents(); self._info()


class StockPage(W.QWidget):
    """AKTUALNY STAN: lista rozwijana PALETA → PUDŁO → CZĘŚĆ z zaznaczaniem (także całych pudeł i palet)."""

    def __init__(self, win):
        super().__init__(); self.setObjectName("page"); self.win, self.wh = win, win.wh; self.expanded = set(); lay = W.QVBoxLayout(self)
        head = W.QHBoxLayout(); t = W.QLabel("Aktualny stan"); t.setObjectName("title"); head.addWidget(t); head.addStretch(1)
        self.filter = W.QLineEdit(); self.filter.setPlaceholderText("Filtruj: REP, numer części, pudło, paleta…"); self.filter.setMinimumWidth(300)
        self.filter.textChanged.connect(lambda *_: self.refresh()); head.addWidget(self.filter); lay.addLayout(head)
        bar = W.QHBoxLayout(); lay.addLayout(bar)

        def btn(text, fn, name=None):
            b = W.QPushButton(text)
            if name: b.setObjectName(name)
            b.clicked.connect(lambda *_: fn()); bar.addWidget(b)
        btn("ZAZNACZ WSZYSTKIE", lambda: self._setall(Qt.CheckState.Checked)); btn("ODZNACZ WSZYSTKIE", lambda: self._setall(Qt.CheckState.Unchecked))
        btn("ROZWIŃ", lambda: self.tree.expandAll()); btn("ZWIŃ", lambda: self.tree.collapseAll()); bar.addStretch(1)
        btn("UTYLIZUJ ZAZNACZONE", lambda: win.prepare(self.selection()), "danger"); btn("PRZENIEŚ DO PUDŁA", self._move_parts)
        btn("PRZENIEŚ PUDŁO", self._move_box); btn("🖨 DRUKUJ ETYKIETY", self._print_selected); btn("NOWE PUDŁO", win.new_box); btn("NOWA PALETA", win.new_pallet); btn("USUŃ PUSTE", self._delete_empty)
        btn("USUŃ CZĘŚĆ", self._delete_part_selected)
        self.tree = W.QTreeWidget(); self.tree.setHeaderLabels(["ELEMENT", "NAPRAWA", "NUMER CZĘŚCI", "DATA DODANIA", "STATUS"]); self.tree.setColumnWidth(0, 300)
        self.tree.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.tree.customContextMenuRequested.connect(self._ctx_menu)
        self.tree.itemExpanded.connect(lambda it: self.expanded.add(it.data(0, Qt.ItemDataRole.UserRole))); self.tree.itemCollapsed.connect(lambda it: self.expanded.discard(it.data(0, Qt.ItemDataRole.UserRole)))
        self.tree.itemDoubleClicked.connect(self._open); lay.addWidget(self.tree, 1); self.info = W.QLabel(); lay.addWidget(self.info)

    def _setall(self, st):
        for i in range(self.tree.topLevelItemCount()): self.tree.topLevelItem(i).setCheckState(0, st)
    
    def _images_for_selection(self, sel):
        ds = self.wh.ds; imgs = []
        for s in sel:
            k, oid = s["kind"], s["id"]
            if k == "PART": imgs.append(render_part_label(ds, oid))
            elif k in ("BOX", "PALLET"): imgs.append(render_box_or_pallet_label(ds, k, oid))
        return imgs

    def _print_selected(self):
        sel = self.selection()
        if not sel: warn(self, "Zaznacz części, pudło lub paletę do wydruku."); return
        ok, n = guarded(self, lambda: print_label_images(self._images_for_selection(sel), parent=self))
        if ok: info(self, f"Wysłano do druku etykiet: {n}")

    def _ctx_menu(self, pos):
        it = self.tree.itemAt(pos)
        if not it: return
        d = it.data(0, Qt.ItemDataRole.UserRole)
        if not d or d[0] not in ("BOX", "PALLET", "PART"): return
        m = W.QMenu(self)
        act_p = m.addAction("🖨 Drukuj etykietę")
        act_p.triggered.connect(lambda *_: guarded(self, lambda: print_label_images(self._images_for_selection([{"kind": d[0], "id": d[1]}]), parent=self)))
        if d[0] == "BOX":
            act_m = m.addAction("⇄ Przenieś pudło")
            act_m.triggered.connect(lambda *_: MoveBoxDialog(self, self.wh, d[1], self.win.refresh_all).exec())
        m.exec(self.tree.viewport().mapToGlobal(pos))
    
    def _checked_keys(self):
        keys = set()

        def visit(it):
            if it.checkState(0) == Qt.CheckState.Checked and it.data(0, Qt.ItemDataRole.UserRole): keys.add(it.data(0, Qt.ItemDataRole.UserRole))
            for i in range(it.childCount()): visit(it.child(i))
        for i in range(self.tree.topLevelItemCount()): visit(self.tree.topLevelItem(i))
        return keys

    def selection(self):
        out = []

        def visit(it):
            d = it.data(0, Qt.ItemDataRole.UserRole)
            if d and it.checkState(0) == Qt.CheckState.Checked: out.append({"kind": d[0], "id": d[1]}); return
            for i in range(it.childCount()): visit(it.child(i))
        for i in range(self.tree.topLevelItemCount()): visit(self.tree.topLevelItem(i))
        return out

    def part_ids(self, sel):
        ds = self.wh.ds; ids = []
        for s in sel:
            if s["kind"] == "PART": ids.append(s["id"])
            elif s["kind"] == "BOX": ids += sorted(ds.parts_by_box.get(s["id"], ()))
            else:
                for b in ds.boxes_by_pal.get(s["id"], ()): ids += sorted(ds.parts_by_box.get(b, ()))
        return list(dict.fromkeys(ids))

    def _move_parts(self):
        ids = self.part_ids(self.selection())
        if not ids: warn(self, "Zaznacz części (lub pudła) do przeniesienia."); return
        MoveToBoxDialog(self, self.wh, ids, self.win.refresh_all).exec()

    def _move_box(self):
        bx = [s for s in self.selection() if s["kind"] == "BOX"]
        if len(bx) > 1: warn(self, "Zaznacz jedno pudło."); return
        MoveBoxDialog(self, self.wh, bx[0]["id"] if bx else None, self.win.refresh_all).exec()

    def _delete_part_selected(self):
        sel = [s for s in self.selection() if s["kind"] == "PART"]
        if len(sel) != 1: warn(self, "Zaznacz jedną część do usunięcia."); return
        self.win.delete_part("parts", self.wh.ds.t["parts"][sel[0]["id"]])

    def _delete_empty(self):
        sel = self.selection()
        if not sel: warn(self, "Zaznacz puste pudło lub paletę."); return
        for s in sel:
            if s["kind"] == "BOX": guarded(self, self.wh.submit, "DELETE_BOX", {"box_id": s["id"]})
            elif s["kind"] == "PALLET": guarded(self, self.wh.submit, "DELETE_PALLET", {"pallet_id": s["id"]})
        self.win.refresh_all()

    def _open(self, it, c):
        d = it.data(0, Qt.ItemDataRole.UserRole)
        if d and d[0] == "PART" and d[1] in self.wh.ds.t["parts"]: self.win.edit("parts", self.wh.ds.t["parts"][d[1]])

    def refresh(self):
        ds = self.wh.ds; f = up(self.filter.text()); keep = self._checked_keys(); T = self.tree
        T.setUpdatesEnabled(False); T.blockSignals(True); T.clear(); npart = 0
        cflag = Qt.ItemFlag.ItemIsUserCheckable | Qt.ItemFlag.ItemIsAutoTristate

        def mk(parent, texts, key, status=None):
            it = W.QTreeWidgetItem(parent if parent is not None else T, texts); it.setData(0, Qt.ItemDataRole.UserRole, key)
            it.setFlags(it.flags() | cflag); it.setCheckState(0, Qt.CheckState.Checked if key in keep else Qt.CheckState.Unchecked)
            if status in STATUS_COLORS:
                for c in range(5): it.setBackground(c, QtGui.QBrush(QtGui.QColor(STATUS_COLORS[status])))
            return it
        pallets = sorted((p for p in ds.t["pallets"].values() if p["active"]), key=lambda p: p["number"])
        for pal in pallets + [None]:
            pid = pal["id"] if pal else ""; pno = pal["number"] if pal else "(BEZ PALETY)"
            boxes = sorted((ds.t["boxes"][b] for b in ds.boxes_by_pal.get(pid, ())), key=lambda b: b["number"])
            if pal is None and not boxes: continue
            pitem = None
            for b in boxes:
                parts = [ds.t["parts"][i] for i in ds.parts_by_box.get(b["id"], ())]
                if f and not (f in pno or f in b["number"]): parts = [p for p in parts if f in up(f"{p['rep']} {p['part_no']} {p['note']}")]
                if f and not parts and not (f in pno or f in b["number"]): continue
                if pitem is None:
                    pitem = mk(None, [f"PALETA {pno}" if pal else pno], ("PALLET", pid) if pal else None)
                bitem = mk(pitem, [f"PUDŁO {b['number']}  ({len(parts)} szt.)"], ("BOX", b["id"]))
                for p in sorted(parts, key=lambda p: (p["part_no"], p["rep"])):
                    mk(bitem, ["", p["rep"], p["part_no"], fmt_date(p["added"]), p["status"]], ("PART", p["id"]), p["status"]); npart += 1
            if pal and pitem is None and not f:
                mk(None, [f"PALETA {pno}  (pusta)"], ("PALLET", pid))
        if f: T.expandAll()
        else:
            def restore(it):
                if it.data(0, Qt.ItemDataRole.UserRole) in self.expanded: it.setExpanded(True)
                for i in range(it.childCount()): restore(it.child(i))
            for i in range(T.topLevelItemCount()): restore(T.topLevelItem(i))
        T.blockSignals(False); T.setUpdatesEnabled(True); self.info.setText(f"Części: {npart}   Pudła: {counters(ds)['PUDŁA']}   Palety: {counters(ds)['PALETY']}")


class DashboardPage(W.QWidget):
    def __init__(self, win):
        super().__init__(); self.setObjectName("page"); self.win, self.wh = win, win.wh; lay = W.QVBoxLayout(self)
        t = W.QLabel("Panel główny"); t.setObjectName("title"); lay.addWidget(t); self.grid = W.QGridLayout(); lay.addLayout(self.grid); self.cards = {}
        keys = ["CZĘŚCI NA STANIE", "JEDNOSTKI Z NAPRAW", "JEDNOSTKI NOWE", "JEDNOSTKI WYDANE", "PUDŁA", "PALETY", "DO UTYLIZACJI", "OCZEKUJE NA SYNCHRONIZACJĘ"]
        for i, k in enumerate(keys):
            card = W.QFrame(); card.setObjectName("card"); v = W.QVBoxLayout(card); n = W.QLabel("0"); n.setObjectName("cardnum"); l = W.QLabel(k); l.setObjectName("cardtxt")
            v.addWidget(n); v.addWidget(l); self.grid.addWidget(card, i // 4, i % 4); self.cards[k] = n
        row = W.QHBoxLayout(); self.sync = W.QLabel(); b = W.QPushButton("SYNCHRONIZUJ TERAZ"); b.setObjectName("primary"); b.clicked.connect(lambda *_: win.sync_now())
        row.addWidget(self.sync, 1); row.addWidget(b); lay.addLayout(row); lay.addWidget(W.QLabel("OSTATNIE OPERACJE")); self.recent = W.QListWidget(); lay.addWidget(self.recent, 1)

    def refresh(self):
        c = counters(self.wh.ds); c["OCZEKUJE NA SYNCHRONIZACJĘ"] = self.wh.pending_count()
        for k, lab in self.cards.items(): lab.setText(str(c[k]))
        self.sync.setText(("● ONLINE – dane zsynchronizowane" if self.wh.online and not c["OCZEKUJE NA SYNCHRONIZACJĘ"] else
                           "● ONLINE – trwa przesyłanie zmian" if self.wh.online else "● OFFLINE – zmiany czekają na synchronizację") + (f"   ({self.wh.last_error[:90]})" if self.wh.last_error else ""))
        self.recent.clear()
        for o in self.wh.store.pending()[::-1][:6]: self.recent.addItem(f"{fmt_date(o['ts'][:10])} {o['ts'][11:16]}  {o['user']}  {o['type']}  (oczekuje na synchronizację)")
        for j in sorted(self.wh.ds.t["ops_journal"].values(), key=lambda j: -j["seq"])[:14]:
            self.recent.addItem(f"{fmt_date(j['ts'][:10])} {j['ts'][11:16]}  {j['user']}  {j['desc']}" + ("  [COFNIĘTA]" if j["status"] == OPS_UNDONE else ""))


class MainWindow(W.QMainWindow):
    def __init__(self, wh, msg=""):
        super().__init__(); self.wh = wh; self.msg = msg; self._bg_running = False; self.setWindowTitle(f"{APP_NAME} – system magazynowy"); self.resize(1360, 840)
        self.bus = Bus(); self.bus.changed.connect(self.refresh_all); wh.on_change(lambda: self.bus.changed.emit())
        ds = lambda: self.wh.ds
        central = W.QWidget(); self.setCentralWidget(central); root = W.QHBoxLayout(central); root.setContentsMargins(0, 0, 0, 0); root.setSpacing(0)
        self.side = W.QFrame(); self.side.setObjectName("sidebar"); self.side.setFixedWidth(250)
        side_lay = W.QVBoxLayout(self.side); side_lay.setContentsMargins(0, 0, 0, 0); side_lay.setSpacing(0)
        scroll = W.QScrollArea(); scroll.setWidgetResizable(True); scroll.setFrameShape(W.QFrame.Shape.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        side_content = W.QWidget(); side_content.setObjectName("sidebar_content"); sl = W.QVBoxLayout(side_content); sl.setContentsMargins(0, 8, 0, 8); sl.setSpacing(0)
        scroll.setWidget(side_content); side_lay.addWidget(scroll)
        self.stack = W.QStackedWidget(); root.addWidget(self.side); root.addWidget(self.stack, 1)
        self.pages = {}; self.navs = {}; self.group = W.QButtonGroup(self); self.group.setExclusive(True)
        # ----- strony -----
        self.add_page("panel", DashboardPage(self)); self.add_page("stan", StockPage(self))
        d = lambda iso: fmt_date(iso)
        self.add_page("archiwum", TablePage("Archiwum (zutylizowane części)", [
            col("NAPRAWA", lambda r: r["rep"]), col("NUMER CZĘŚCI", lambda r: r["part_no"]), col("PUDŁO", lambda r: r["box_no"]), col("PALETA", lambda r: r["pal_no"]),
            col("DATA DODANIA", lambda r: d(r["added"]), lambda r: r["added"]), col("DATA UTYLIZACJI", lambda r: d(r["disposed"]), lambda r: r["disposed"]),
            col("NUMER UTYLIZACJI", lambda r: r["disposal_no"]), col("PRZYWRÓCONA", lambda r: "TAK" if r["restored"] else "")],
            lambda: ds().t["archive"].values(), color_fn=lambda r: STATUS_COLORS[ST_ARCH]))
        ru = TablePage("Jednostki z napraw", [
            col("MODEL", lambda r: r["model"]), col("NUMER SERYJNY", lambda r: r["serial"]),
            col("FIRMA", lambda r: r.get("company", "")), col("USTERKA", lambda r: r.get("fault", "")),
            col("LOKALIZACJA", lambda r: r.get("location", "")),
            col("PRZYJĘCIE", lambda r: d(r["received"]), lambda r: r["received"]),
            col("N/U", lambda r: "NAPRAWA" if r["nu"] == "N" else "UTYLIZACJA"),
            col("NUMER UTYLIZACJI", lambda r: r["disposal_no"] if r["status"] == ST_ARCH else ST_OK),
            col("STATUS", lambda r: r["status"])], lambda: ds().t["repair_units"].values(), checkable=True, statuses=[ST_OK, ST_PREP, ST_ARCH], status_fn=lambda r: r["status"],
            on_open=lambda r: self.edit("repair_units", r), color_fn=lambda r: STATUS_COLORS.get(r["status"]))
        ru.add_button("DODAJ JEDNOSTKĘ", lambda _: self.add_unit(True), primary=True, sel=False)
        ru.add_button("EDYTUJ", lambda rows: rows and self.edit("repair_units", rows[0])); ru.add_button("ZMIEŃ N/U ZAZNACZONYM", self.bulk_nu)
        ru.add_button("🖨 DRUKUJ ETYKIETY", lambda rows: self._print_units(rows), sel=True)
        ru.add_button("UTYLIZUJ ZAZNACZONE", lambda rows: self.prepare([{"kind": "UNIT", "id": r["id"]} for r in rows]), danger=True)
        ru.add_button("WYDAJ Z NAPRAWY", lambda rows: rows and IssueRepairUnitDialog(self, self.wh, rows[0], self.refresh_all).exec())
        self.add_page("naprawy", ru)
        nu = TablePage("Jednostki nowe", [
            col("MODEL", lambda r: r["model"]), col("NUMER SERYJNY", lambda r: r["serial"]),
            col("FIRMA", lambda r: r.get("company", "")),
            col("DATA (WYDANIA)", lambda r: d(r["issue_date"]), lambda r: r["issue_date"]),
            col("APPROVAL", lambda r: r["approval"]), col("STATUS", lambda r: r["status"])], lambda: ds().t["new_units"].values(),
            statuses=[ST_OK, ST_ISSUED], status_fn=lambda r: r["status"], on_open=lambda r: self.edit("new_units", r), color_fn=lambda r: STATUS_COLORS.get(r["status"]))
        nu.add_button("DODAJ", lambda _: self.add_unit(False), primary=True, sel=False); nu.add_button("WYDAJ", lambda rows: self.issue(rows)); nu.add_button("EDYTUJ", lambda rows: rows and self.edit("new_units", rows[0]))
        self.add_page("nowe", nu)
        ms = TablePage("Części (demobil / błędne zamówienia)", [
            col("NUMER REP / NR SERYJNY", lambda r: r["rep_serial"]), col("DATA DODANIA", lambda r: d(r["added"]), lambda r: r["added"]), col("CZĘŚĆ", lambda r: r["part_no"]),
            col("NOTATKA", lambda r: r["note"])], lambda: ds().t["misc"].values(), on_open=lambda r: self.edit("misc", r))
        ms.add_button("DODAJ CZĘŚĆ", lambda _: self.add_misc(), primary=True, sel=False); ms.add_button("EDYTUJ", lambda rows: rows and self.edit("misc", rows[0]))
        ms.add_button("USUŃ ZAZNACZONĄ", lambda rows: rows and self.delete_part("misc", rows[0]), danger=True)
        ms.add_button("DRUKUJ ETYKIETĘ", lambda rows: rows and self._print_misc_label(rows[0]))
        self.add_page("czesci", ms)
        self.add_page("historia", self._history_page()); self.add_page("utylizacja", self._prepared_page())
        self.add_page("szukaj", self._search_page()); self.add_page("konflikty", self._conflicts_page()); self.add_page("admin", self._admin_page())
        self.add_page("wydania", self._issues_page()); self.add_page("zapotrzebowania", self._requests_page())
        self.add_page("rezerwacje", self._reservations_page()); self.add_page("zamowienia", self._orders_page())
        self.add_page("reklamacje", self._claims_page()); self.add_page("katalog", self._catalog_page())
        self.add_page("nadto", self._today_page()); self.add_page("rep", self._rep_page())
        # ----- sidebar -----
        def section(t): l = W.QLabel(t); sl.addWidget(l)

        def nav(text, key):
            b = W.QPushButton(text); b.setCheckable(True); self.group.addButton(b); b.clicked.connect(lambda *_: self.go(key)); sl.addWidget(b); self.navs[key] = b; return b

        def act(text, fn, role=None):
            b = W.QPushButton(text); b.clicked.connect(lambda *_: fn()); sl.addWidget(b); b.role = role; self.acts.append(b); return b
        self.acts = []; title = W.QLabel("MAGAZYN"); title.setStyleSheet("color:white;font-size:20px;font-weight:bold;padding:10px 14px"); sl.addWidget(title)
        section("MAGAZYN"); act("＋ Dodaj część", self.add_part); act("＋ Dodaj jednostkę z naprawy", lambda: self.add_unit(True)); act("＋ Dodaj jednostkę nową", lambda: self.add_unit(False))
        act("＋ Dodaj część (demobil / inne)", self.add_misc); act("🗑 Utylizuj zaznaczone", self.dispose_selected); act("⇄ Przenieś pudło", self.move_box)
        act("＋ Wydaj część", self.issue_part); act("＋ Rezerwuj część pod REP", self.reserve_part)
        act("🔎 Wyszukaj", lambda: self.go("szukaj")); act("🖨 Generuj raport utylizacji", self.report, "KIEROWNIK"); act("↶ Cofnij ostatnią operację", self.undo, "KIEROWNIK")
        section("PRZEGLĄDAJ"); nav("Panel główny", "panel"); nav("Aktualny stan", "stan"); nav("Archiwum", "archiwum"); nav("Jednostki z napraw", "naprawy"); nav("Jednostki nowe", "nowe")
        nav("Części (demobil / inne)", "czesci"); nav("Historie utylizacji", "historia"); nav("Do zatwierdzenia", "utylizacja"); self.conf_btn = nav("Konflikty synchronizacji", "konflikty")
        section("SERWIS / DEMOBIL"); nav("Na dziś", "nadto"); nav("Wydania", "wydania"); nav("Zapotrzebowania", "zapotrzebowania")
        nav("Rezerwacje", "rezerwacje"); nav("Zamówienia", "zamowienia"); nav("Reklamacje", "reklamacje")
        nav("Katalog części", "katalog"); nav("Widok REP", "rep")
        sl.addStretch(1); self.admin_btn = nav("⚙ Ustawienia / Administracja", "admin")
        for b in self.acts:
            if b.role and not wh.has(b.role): b.setVisible(False)
        self.admin_btn.setVisible(wh.has("ADMIN")); self.status = W.QLabel(); self.statusBar().addPermanentWidget(self.status)
        sc = QtGui.QShortcut(QtGui.QKeySequence("Ctrl+Z"), self); sc.activated.connect(self._ctrl_z)
        self.t1 = QtCore.QTimer(self); self.t1.timeout.connect(lambda: self._bg(self.wh.refresh)); self.t1.start(30000)
        self.t2 = QtCore.QTimer(self); self.t2.timeout.connect(lambda: self._bg(self.wh.maybe_backup)); self.t2.start(15 * 60000)
        self.go("panel")
        if msg: self.statusBar().showMessage(msg, 15000)

    # ---------- infrastruktura ----------
    def add_page(self, key, w): self.pages[key] = w; self.stack.addWidget(w)

    def go(self, key):
        self.stack.setCurrentWidget(self.pages[key])
        if key in self.navs: self.navs[key].setChecked(True)
        self.refresh_page(key)

    def current_key(self): return next(k for k, w in self.pages.items() if w is self.stack.currentWidget())
    def refresh_page(self, key):
        w = self.pages[key]
        if hasattr(w, "refresh") and key != "admin": w.refresh()

    def refresh_all(self, *args):
        self.refresh_page(self.current_key()); nc = len(self.wh.conflicts()); self.conf_btn.setText(f"Konflikty synchronizacji ({nc})" if nc else "Konflikty synchronizacji")
        self.status.setText(f"{self.wh.user}  [{self.wh.role() or '—'}]   |   {'ONLINE' if self.wh.online else 'OFFLINE'}   |   oczekuje: {self.wh.pending_count()}   ")

    def _bg(self, fn):
        if self._bg_running: return
        self._bg_running = True

        def run():
            try: fn()
            except Exception as e: self.wh.last_error = str(e)
            finally: self._bg_running = False; self.bus.changed.emit()
        threading.Thread(target=run, daemon=True).start()

    def sync_now(self): self._bg(self.wh.try_sync)

    def startup_ok(self) -> bool:
        wh = self.wh
        if wh.remote: guarded(self, wh.refresh)
        if not wh.ds.t["users"]:
            if not wh.remote: warn(self, "Pierwsze uruchomienie wymaga połączenia z Google Sheets (internet i plik credentials.json)."); return False
            if ask(self, f"Lista użytkowników jest pusta.\nUstawić konto {wh.user} jako ADMIN i przygotować arkusze (nagłówki, ukryte arkusze techniczne)?"):
                ok, _ = guarded(self, wh.init_remote)
                if ok and guarded(self, wh.bootstrap_admin)[0]: info(self, "Konto ADMIN utworzone, arkusze przygotowane.\nUruchom program ponownie."); return False
                return False
            else: return False
        if not wh.role(): warn(self, f"Konto {wh.user} nie ma dostępu do programu.\nPoproś administratora o dodanie adresu e-mail."); return False
        self.admin_btn.setVisible(wh.has("ADMIN"))
        for b in self.acts: b.setVisible(not b.role or wh.has(b.role))
        self.refresh_all(); return True

    # ---------- akcje ----------
    def add_part(self): AddPartDialog(self, self.wh, self.refresh_all).exec(); self.refresh_all()
    def add_unit(self, repair): UnitDialog(self, self.wh, self.refresh_all, repair).exec(); self.refresh_all()
    def add_misc(self): MiscDialog(self, self.wh, self.refresh_all).exec(); self.refresh_all()
    def move_box(self): MoveBoxDialog(self, self.wh, None, self.refresh_all).exec(); self.refresh_all()
    def report(self, no=None): ReportDialog(self, self.wh, no).exec()

    def edit(self, table, row): EditDialog(self, self.wh, table, row, self.refresh_all).exec(); self.refresh_all()

    def issue(self, rows):
        if not rows: warn(self, "Zaznacz jednostkę do wydania."); return
        u = rows[0]
        if u["status"] != ST_OK: warn(self, "Ta jednostka została już wydana."); return
        IssueDialog(self, self.wh, u, self.refresh_all).exec(); self.refresh_all()

    def bulk_nu(self, rows):
        """Edycja zbiorcza dozwolona tylko tam, gdzie jest bezpieczna: wspólna wartość N/U dla zaznaczonych jednostek."""
        if not rows: warn(self, "Zaznacz jednostki."); return

        def save(v):
            for r in rows:
                if r["nu"] != v["nu"] and r["status"] != ST_ARCH: self.wh.submit("EDIT", {"table": "repair_units", "id": r["id"], "fields": {"nu": v["nu"]}})
        d = FormDialog(self, f"Zmień N/U ({len(rows)} jednostek)", save); cb = d.add("N/U", W.QComboBox()); cb.addItem("NAPRAWA", "N"); cb.addItem("UTYLIZACJA", "U")
        d.values = lambda: {"nu": cb.currentData()}; d.exec(); self.refresh_all()

    def _print_units(self, rows):
            if not rows: warn(self, "Zaznacz jednostki do wydruku."); return
            ok, n = guarded(self, lambda: print_label_images([render_unit_label(self.wh.ds, r["id"], "repair_units") for r in rows], parent=self))
            if ok: info(self, f"Wysłano do druku etykiet: {n}")

    def new_box(self):
        d = FormDialog(self, "Nowe pudło", lambda v: (
            self.wh.submit("CREATE_BOX", v),
            auto_print_labels(self, [render_box_or_pallet_label(self.wh.ds, "BOX", v["id"])]) if chk.isChecked() else None,
        ))
        n = d.add("NUMER PUDŁA *", UpperEdit()); p = d.add("PALETA", PalletPicker(self.wh))
        chk = d.add("", W.QCheckBox("Drukuj etykietę po zapisie"))
        chk.setChecked(bool(load_config().get("auto_print_box", False)))
        chk.toggled.connect(lambda on: save_config({**load_config(), "auto_print_box": bool(on)}))
        d.values = lambda: {"id": new_id("B"), "number": n.text(), **p.result()}; d.exec(); self.refresh_all()

    def new_pallet(self):
        d = FormDialog(self, "Nowa paleta", lambda v: self.wh.submit("CREATE_PALLET", v)); n = d.add("NUMER PALETY *", UpperEdit())
        d.values = lambda: {"id": new_id("L"), "number": n.text()}; d.exec(); self.refresh_all()

    def prepare(self, items):
        if not items: warn(self, "Nie zaznaczono żadnych elementów."); return
        ok, res = guarded(self, self.wh.submit, "PREP_ADD", {"items": items})
        if ok: info(self, res["msg"] + "\nElementy czekają na zatwierdzenie na liście „Do zatwierdzenia”."); self.go("utylizacja")

    def dispose_selected(self):
        k = self.current_key(); p = self.pages[k]
        if k == "stan": self.prepare(p.selection())
        elif k == "naprawy": self.prepare([{"kind": "UNIT", "id": r["id"]} for r in p.selected()])
        else: info(self, "Przejdź do „Aktualny stan” lub „Jednostki z napraw”, zaznacz elementy i wybierz „Utylizuj zaznaczone”.")

    def undo(self):
        c = undo_candidate(self.wh.ds)
        if not c: warn(self, "Brak operacji możliwej do cofnięcia."); return
        if not ask(self, f"Cofnąć ostatnią operację?\n\n{c['desc']}\n({c['user']}, {fmt_date(c['ts'][:10])} {c['ts'][11:16]})"): return
        ok, res = guarded(self, self.wh.submit, "UNDO", {})
        if ok: info(self, res["msg"])
        self.refresh_all()

    def _ctrl_z(self):
        f = W.QApplication.focusWidget()
        if isinstance(f, (W.QLineEdit, W.QPlainTextEdit)): f.undo() if hasattr(f, "undo") else None; return   # edycja tekstu ma pierwszeństwo
        self.undo()

    def approve(self):
        s = prepared_summary(self.wh.ds)
        if not s["total"]: warn(self, "Lista do zatwierdzenia jest pusta."); return
        if not ask(self, f"ZATWIERDZIĆ UTYLIZACJĘ?\n\nCzęści: {s['parts']}\nJednostki: {s['units']}\nPudła: {s['boxes']}\nPalety: {s['pallets']}\nRazem elementów: {s['total']}\n\n"
                         "Numer utylizacji zostanie nadany po zatwierdzeniu. Elementy trafią do archiwum (można je później przywrócić)."): return
        ok, res = guarded(self, self.wh.submit, "APPROVE_DISPOSAL", {"expect": {"parts": s["parts"], "units": s["units"]}})
        self.refresh_all()
        if ok and ask(self, f"Zatwierdzono utylizację {res['disposal_no']}.\nWygenerować raport?"): self.report(res["disposal_no"])

    def restore(self, no, ids):
        if not ids: warn(self, "Zaznacz elementy do przywrócenia."); return
        try: guarded(self, self.wh.submit, "RESTORE", {"disposal_no": no, "detail_ids": ids})
        except NeedsLocation as e:
            RelocationDialog(self, self.wh, lambda v: self.wh.submit("RESTORE", {"disposal_no": no, "detail_ids": ids, "relocation": v}), len(e.ids)).exec()
        self.refresh_all()

    # ---------- strony złożone ----------
    def _history_page(self):
        ds = lambda: self.wh.ds; w = W.QWidget(); w.setObjectName("page"); lay = W.QVBoxLayout(w); t = W.QLabel("Historie utylizacji"); t.setObjectName("title"); lay.addWidget(t)
        self.cur_no = None

        def on_sel(r): self.cur_no = r["number"] if r else None; self.det.checked = set(); self.det.refresh()
        self.hdr = TablePage("", [col("LP", lambda r: r["lp"], lambda r: r["lp"]), col("UTYLIZACJA", lambda r: r["number"]), col("DATA", lambda r: fmt_date(r["date"]), lambda r: r["date"]),
                                  col("UŻYTKOWNIK", lambda r: r["user"]), col("JEDNOSTKI", lambda r: r["n_units"], lambda r: r["n_units"]), col("CZĘŚCI", lambda r: r["n_parts"], lambda r: r["n_parts"]),
                                  col("PUDŁA", lambda r: r["n_boxes"], lambda r: r["n_boxes"]), col("PALETY", lambda r: r["n_pallets"], lambda r: r["n_pallets"]), col("STATUS", lambda r: r["status"])],
                             lambda: ds().t["disp_headers"].values(), on_select=on_sel, show_title=False)
        self.hdr.sort = (0, False)
        for f, lab in (("pdf", "RAPORT PDF"), ("xlsx", "RAPORT EXCEL"), ("txt", "RAPORT TXT")):
            self.hdr.add_button(lab, lambda rows, f=f: self._quick_report(rows, f))
        self.det = TablePage("", [col("TYP", lambda r: r["type"]), col("REP", lambda r: r["rep"]), col("NUMER CZĘŚCI", lambda r: r["part_no"]), col("NUMER SERYJNY", lambda r: r["serial"]),
                                  col("MODEL", lambda r: r["model"]), col("PUDŁO", lambda r: r["box_no"]), col("PALETA", lambda r: r["pal_no"]), col("PRZYWRÓCONY", lambda r: "TAK" if r["restored"] else "")],
                             lambda: [x for x in ds().t["disp_details"].values() if x["disposal_no"] == self.cur_no], checkable=True, show_title=False)
        if self.wh.has("KIEROWNIK"): self.det.add_button("PRZYWRÓĆ ZAZNACZONE ELEMENTY", lambda rows: self.restore(self.cur_no, [r["id"] for r in self.det.selected() if not r["restored"]]), primary=True)
        lay.addWidget(self.hdr, 1); lay.addWidget(W.QLabel("SZCZEGÓŁY WYBRANEJ UTYLIZACJI")); lay.addWidget(self.det, 2)
        w.refresh = lambda: (self.hdr.refresh(), self.det.refresh()); return w

    def _quick_report(self, rows, fmt):
        if not self.wh.has("KIEROWNIK"): warn(self, "Raporty może generować KIEROWNIK."); return
        if not rows: warn(self, "Zaznacz utylizację na liście."); return
        path, _ = W.QFileDialog.getSaveFileName(self, "Zapisz raport", f"RAPORT_UTYLIZACJI_{rows[0]['number']}.{fmt}", f"*.{fmt}")
        if path: guarded(self, write_report, self.wh.ds, rows[0]["number"], fmt, path); info(self, f"Zapisano: {path}")

    def _prepared_page(self):
        ds = lambda: self.wh.ds

        def rows():
            out = []
            for r in ds().t["prepared"].values():
                x = {"id": r["id"], "kind": r["kind"], "ref": r["ref_id"], "by": r["added_by"], "rep": "", "pn": "", "sn": "", "model": "", "box": "", "pal": ""}
                if r["kind"] == "PART" and r["ref_id"] in ds().t["parts"]:
                    p = ds().t["parts"][r["ref_id"]]; b = ds().t["boxes"].get(p["box_id"]); pal = ds().t["pallets"].get(b["pallet_id"]) if b else None
                    x.update(rep=p["rep"], pn=p["part_no"], box=b["number"] if b else "", pal=pal["number"] if pal else "")
                elif r["kind"] == "UNIT" and r["ref_id"] in ds().t["repair_units"]:
                    u = ds().t["repair_units"][r["ref_id"]]; x.update(sn=u["serial"], model=u["model"])
                elif r["kind"] == "BOX": b = ds().t["boxes"].get(r["ref_id"]); x.update(box=b["number"] if b else "")
                elif r["kind"] == "PALLET": p = ds().t["pallets"].get(r["ref_id"]); x.update(pal=p["number"] if p else "")
                out.append(x)
            return out
        names = {"PART": "CZĘŚĆ", "UNIT": "JEDNOSTKA", "BOX": "PUDŁO (całe)", "PALLET": "PALETA (cała)"}
        self.prep = TablePage("UTYLIZACJA – ELEMENTY DO ZATWIERDZENIA", [col("TYP", lambda r: names[r["kind"]]), col("REP", lambda r: r["rep"]), col("NUMER CZĘŚCI", lambda r: r["pn"]),
                              col("NUMER SERYJNY", lambda r: r["sn"]), col("MODEL", lambda r: r["model"]), col("PUDŁO", lambda r: r["box"]), col("PALETA", lambda r: r["pal"]), col("DODAŁ", lambda r: r["by"])],
                              rows, checkable=True)
        self.sumlbl = W.QLabel(); self.sumlbl.setStyleSheet("font-weight:bold;font-size:14px")
        self.prep.layout().insertWidget(2, self.sumlbl)
        self.prep.add_button("USUŃ ZAZNACZONE Z LISTY", lambda rows: self._unprep(rows)); 
        if self.wh.has("KIEROWNIK"): self.prep.add_button("ZATWIERDŹ UTYLIZACJĘ", lambda _: self.approve(), danger=True, sel=False)
        orig = self.prep.refresh

        def refresh():
            orig(); s = prepared_summary(ds()); self.sumlbl.setText(f"CZĘŚCI: {s['parts']}   JEDNOSTKI: {s['units']}   PUDŁA: {s['boxes']}   PALETY: {s['pallets']}   RAZEM ELEMENTÓW: {s['total']}")
        self.prep.refresh = refresh; return self.prep

    def _unprep(self, rows):
        if not rows: warn(self, "Zaznacz elementy do usunięcia z listy."); return
        ok, res = guarded(self, self.wh.submit, "PREP_REMOVE", {"items": [{"kind": r["kind"], "id": r["ref"]} for r in rows]})
        self.prep.checked = set(); self.refresh_all()

    def _search_page(self):
        w = W.QWidget(); w.setObjectName("page"); lay = W.QVBoxLayout(w); t = W.QLabel("Wyszukiwanie globalne"); t.setObjectName("title"); lay.addWidget(t)
        row = W.QHBoxLayout(); self.q = UpperEdit(); self.q.setPlaceholderText("REP, numer części, kod kreskowy, numer seryjny, model, pudło, paleta, numer utylizacji, approval, notatka…")
        b = W.QPushButton("SZUKAJ"); b.setObjectName("primary"); sc = W.QPushButton("SKANUJ KAMERĄ"); row.addWidget(self.q, 1); row.addWidget(b); row.addWidget(sc); lay.addLayout(row)
        self.results = []
        self.res = TablePage("", [col("ELEMENT", lambda r: r["element"]), col("WYNIK", lambda r: r["kind"]), col("LOKALIZACJA / STATUS", lambda r: f"{r['location']}   [{r['status']}]"), col("STATUS", lambda r: r["status"])],
                             lambda: self.results, on_open=self._open_result, show_title=False)
        self.res.sort = (1, True); lay.addWidget(self.res, 1)

        def run(*_): self.results = [{**r, "id": f"{r['table']}:{r['id']}", "rid": r["id"]} for r in search(self.wh.ds, self.q.text())]; self.res.refresh()
        b.clicked.connect(run); self.q.returnPressed.connect(run)
        sc.clicked.connect(lambda *_: (self.q.setText(scan_camera(self) or self.q.text()), run()))
        for text, fn in (("OTWÓRZ", self._open_result), ("GDZIE TO JEST", self._where_is), ("EDYTUJ", self._edit_result),
                         ("UTYLIZUJ", self._dispose_result), ("WYDAJ", self._issue_result), ("WYDAJ CZĘŚĆ", self._issue_part_result),
                         ("PRZEŚLIJ", self._move_result), ("DRUKUJ ETYKIETĘ", self._print_label_result), ("USUŃ", self._delete_result),
                         ("PRZYWRÓĆ", self._restore_result)):
            self.res.add_button(text, lambda rows, fn=fn: rows and fn(rows[0]))
        w.refresh = lambda: self.res.refresh(); return w

    PAGE_OF = {"parts": "stan", "archive": "archiwum", "repair_units": "naprawy", "new_units": "nowe", "misc": "czesci",
               "disp_headers": "historia", "disp_details": "historia", "issues": "wydania", "catalog": "katalog",
               "reservations": "rezerwacje", "orders": "zamowienia", "requests": "zapotrzebowania", "claims": "reklamacje"}

    def _where_is(self, r):
        """Karta „gdzie to jest”: lokalizacja, historia wydań/zwrotów i dane z katalogu."""
        ds = self.wh.ds; tb, id_ = r["table"], r["rid"]
        row = ds.t[tb].get(id_) if tb in ds.t else None
        L = [f"{r['kind']}: {r['element']}", f"Status: {r['status']}", f"Lokalizacja: {r['location']}", ""]
        hist = sorted((i for i in ds.t["issues"].values() if i["ref_id"] == id_), key=lambda i: i["ts"])
        if hist:
            L.append("HISTORIA WYDAŃ / ZWROTÓW:")
            L += [f"  {i['ts'][:10]} {i['kind']}: {i['recipient']} (REP {i['rep'] or '-'}, dok. {i['document'] or '-'})" + (" [ZWROCONA]" if i["returned"] else "") for i in hist]
        cat = ds.t["catalog"].get((row or {}).get("part_no") or r["element"])
        if cat and (cat["name"] or cat["substitutes"]): L += ["", f"KATALOG: {cat['name'] or '-'}", f"Zamienniki: {cat['substitutes'] or '-'}"]
        if not hist and not (cat and cat["name"]): L.append("Brak dodatkowej historii.")
        info(self, "\n".join(L))

    def _issue_part_result(self, r):
        if r["table"] in ("parts", "misc"):
            IssuePartDialog(self, self.wh, self.refresh_all, r["table"], self.wh.ds.t[r["table"]][r["rid"]]).exec()
        else: info(self, "Wydawać można części z magazynu lub demobilu.")

    def _move_result(self, r):
        if r["table"] == "parts": MoveToBoxDialog(self, self.wh, [r["rid"]], self.refresh_all).exec()
        else: info(self, "Przenosić można części z aktualnego stanu.")

    def _delete_result(self, r):
        if r["table"] in ("parts", "misc"): self.delete_part(r["table"], self.wh.ds.t[r["table"]][r["rid"]])
        else: info(self, "Usuwać można części z magazynu lub demobilu.")

    def _print_label_result(self, r):
        ds = self.wh.ds; tb, id_ = r["table"], r["rid"]
        try:
            if tb == "parts": im = render_part_label(ds, id_)
            elif tb == "misc": im = render_misc_label(ds, id_)
            elif tb in ("repair_units", "new_units"): im = render_unit_label(ds, id_, tb)
            else: raise ValidationError("Dla tego typu rekordu nie ma etykiety.")
            guarded(self, lambda: print_label_images([im], parent=self))
        except ValidationError as e: warn(self, str(e))

    def _open_result(self, r):
        key = self.PAGE_OF[r["table"]]; self.go(key); pg = self.pages[key]
        if hasattr(pg, "filter"): pg.filter.setText(r["element"])

    def _edit_result(self, r):
        t = r["table"]
        if t in ("parts", "repair_units", "new_units", "misc"): self.edit(t, self.wh.ds.t[t][r["rid"]])
        else: info(self, "Ten rodzaj rekordu nie podlega edycji.")

    def _dispose_result(self, r):
        if r["table"] == "parts": self.prepare([{"kind": "PART", "id": r["rid"]}])
        elif r["table"] == "repair_units": self.prepare([{"kind": "UNIT", "id": r["rid"]}])
        else: info(self, "Dla tego statusu utylizacja nie jest dostępna.")

    def _issue_result(self, r):
        if r["table"] == "new_units": self.issue([self.wh.ds.t["new_units"][r["rid"]]])
        else: info(self, "Wydanie dotyczy tylko jednostek nowych.")

    def _restore_result(self, r):
        if r["table"] == "disp_details":
            d = self.wh.ds.t["disp_details"][r["rid"]]; self.restore(d["disposal_no"], [d["id"]])
        else: info(self, "Przywracać można szczegóły zatwierdzonej utylizacji.")

    def _conflicts_page(self):
        def desc(o):
            p = o["p"]
            return {"ADD_PART": f"Dodanie części {p.get('part_no', '')} (REP {p.get('rep', '')})", "MOVE_BOX": "Przeniesienie pudła", "PREP_ADD": "Przygotowanie utylizacji"}.get(o["type"], o["type"])
        rows = lambda: [{**o, "id": o["op_id"]} for o in self.wh.conflicts()]
        pg = TablePage("Konflikty i odrzucone operacje", [col("DATA", lambda r: f"{fmt_date(r['ts'][:10])} {r['ts'][11:16]}", lambda r: r["ts"]), col("UŻYTKOWNIK", lambda r: r["user"]),
                       col("OPERACJA", lambda r: desc(r)), col("STATUS", lambda r: r["status"]), col("KOMUNIKAT", lambda r: r["error"])], rows, checkable=True)
        pg.add_button("ODRZUĆ", lambda rows: [self.wh.discard(r["op_id"]) for r in rows] and self.refresh_all())
        pg.add_button("PONÓW", lambda rows: self._retry(rows, None), primary=True); pg.add_button("PONÓW W INNYM PUDLE", lambda rows: self._retry(rows, "box"))
        return pg

    def _retry(self, rows, mode):
        if not rows: warn(self, "Zaznacz operację."); return
        for r in rows:
            try:
                patch = None
                if mode == "box":
                    if r["type"] != "ADD_PART": warn(self, "Ta opcja dotyczy dodania części."); return
                    box = {}
                    d = RelocationDialog(self, self.wh, lambda v: box.update(v), 1, "Wskaż pudło, do którego ma trafić część."); d.exec()
                    if not box: return
                    patch = {"box_id": box.get("box_id"), "new_box": box.get("new_box")}
                guarded(self, self.wh.retry, r["op_id"], patch)
            except EngineError as e: warn(self, str(e))
        self.refresh_all()

    # ---------- strony: wydania, serwis, demobil ----------
    def issue_part(self): IssuePartDialog(self, self.wh, self.refresh_all).exec()
    def reserve_part(self): ReserveDialog(self, self.wh, self.refresh_all).exec()

    def _print_misc_label(self, row):
        try: guarded(self, lambda: print_label_images([render_misc_label(self.wh.ds, row["id"])], parent=self))
        except ValidationError as e: warn(self, str(e))

    def delete_part(self, table, row):
        reason, ok = W.QInputDialog.getText(self, "Usuń część", f"Powód usunięcia {row['part_no']} (trafi do LOG):")
        if not ok: return
        guarded(self, self.wh.submit, "DELETE_PART", {"table": table, "id": row["id"], "reason": reason})
        self.refresh_all()

    def return_issue(self, row):
        if row["src_table"] == "repair_units":
            guarded(self, self.wh.submit, "RETURN_REPAIR_UNIT", {"issue_id": row["id"]}); self.refresh_all()
        else: ReturnPartDialog(self, self.wh, row, self.refresh_all).exec()

    def _issue_protocol(self, ids):
        path, _ = W.QFileDialog.getSaveFileName(self, "Zapisz protokół wydania", "PROTOKOL_WYDANIA.pdf", "*.pdf")
        if path: guarded(self, issue_protocol_pdf, self.wh.ds, ids, path)

    def _export_period(self):
        def save(v):
            path, _ = W.QFileDialog.getSaveFileName(self, "Zapisz zestawienie", "ZESTAWIENIE.xlsx", "*.xlsx")
            if path: guarded(self, export_period_xlsx, self.wh.ds, v["from"], v["to"], path)
        d = FormDialog(self, "Eksport zestawienia do Excela", save)
        f0 = d.add("OD DATY", W.QDateEdit(QtCore.QDate.currentDate().addMonths(-1))); f0.setDisplayFormat("dd-MM-yyyy"); f0.setCalendarPopup(True)
        f1 = d.add("DO DATY", W.QDateEdit(QtCore.QDate.currentDate())); f1.setDisplayFormat("dd-MM-yyyy"); f1.setCalendarPopup(True)
        d.values = lambda: {"from": f0.date().toString("yyyy-MM-dd"), "to": f1.date().toString("yyyy-MM-dd")}
        d.exec()

    def _issues_page(self):
        ds = lambda: self.wh.ds
        pg = TablePage("WYDANIA – historia wydań i zwrotów", [
            col("DATA", lambda r: r["ts"]), col("RODZAJ", lambda r: r["kind"]), col("CZĘŚĆ / S/N", lambda r: r["part_no"]),
            col("REP", lambda r: r["rep"]), col("ODBIORCA", lambda r: r["recipient"]), col("DOKUMENT", lambda r: r["document"]),
            col("ZWRÓCONA", lambda r: "TAK" if r["returned"] else "")], lambda: ds().t["issues"].values())
        pg.add_button("WYDAJ CZĘŚĆ", lambda _: self.issue_part(), primary=True, sel=False)
        pg.add_button("PRZYJMIJ ZWROT", lambda rows: rows and self.return_issue(rows[0]))
        pg.add_button("PROTOKÓŁ PDF", lambda rows: rows and self._issue_protocol([r["id"] for r in rows]))
        pg.add_button("EKSPORT XLSX", lambda _: self._export_period(), sel=False)
        return pg

    def _requests_page(self):
        ds = lambda: self.wh.ds
        pg = TablePage("ZAPOTRZEBOWANIA SERWISANTÓW", [
            col("DATA", lambda r: r["created"]), col("SERWISANT", lambda r: r["requester"]), col("REP", lambda r: r["rep"]),
            col("POZYCJE", lambda r: r["items"]), col("STATUS", lambda r: r["status"]), col("NOTATKA", lambda r: r["note"])],
            lambda: ds().t["requests"].values())
        pg.add_button("DODAJ ZAPOTRZEBOWANIE", lambda _: RequestDialog(self, self.wh, self.refresh_all).exec(), primary=True, sel=False)
        pg.add_button("PRZYGOTOWANE", lambda rows: rows and guarded(self, self.wh.submit, "REQUEST_UPDATE", {"id": rows[0]["id"], "status": REQ_PREP}))
        pg.add_button("WYDANE", lambda rows: rows and guarded(self, self.wh.submit, "REQUEST_UPDATE", {"id": rows[0]["id"], "status": REQ_ISSUED}))
        return pg

    def _reservations_page(self):
        ds = lambda: self.wh.ds
        pg = TablePage("REZERWACJE POD NAPRAWY", [
            col("REP", lambda r: r["rep"]), col("CZĘŚĆ", lambda r: r["part_no"]), col("ŹRÓDŁO", lambda r: r["src_table"]),
            col("ZAREZERWOWAŁ", lambda r: r["reserved_by"]), col("KDY", lambda r: r["created"])],
            lambda: ds().t["reservations"].values())
        pg.add_button("REZERWUJ CZĘŚĆ", lambda _: self.reserve_part(), primary=True, sel=False)
        pg.add_button("ZDJĘCIE REZERWACJI", lambda rows: rows and guarded(self, self.wh.submit, "RESERVE_REMOVE", {"id": rows[0]["id"]}))
        return pg

    def _orders_page(self):
        ds = lambda: self.wh.ds
        pg = TablePage("ZAMÓWIENIA I OCZEKIWANE DOSTAWY", [
            col("REP", lambda r: r["rep"]), col("CZĘŚĆ", lambda r: r["part_no"]), col("ILOŚĆ", lambda r: r["qty"]),
            col("OCZEKIWANA", lambda r: fmt_date(r["expected"]), lambda r: r["expected"]), col("STATUS", lambda r: r["status"]),
            col("PRZYJĘTO", lambda r: fmt_date(r.get("received", "")), lambda r: r.get("received", ""))],
            lambda: ds().t["orders"].values())
        pg.add_button("ZAMÓW CZĘŚĆ", lambda _: OrderDialog(self, self.wh, self.refresh_all).exec(), primary=True, sel=False)
        pg.add_button("PRZYJMIJ DOSTAWĘ", lambda rows: rows and OrderReceiveDialog(self, self.wh, rows[0], self.refresh_all).exec())
        return pg

    def _claims_page(self):
        ds = lambda: self.wh.ds
        pg = TablePage("REKLAMACJE I ODESŁANIA DO DOSTAWCY", [
            col("DOSTAWCA", lambda r: r["supplier"]), col("CZĘŚĆ", lambda r: r["part_no"]), col("STATUS", lambda r: r["status"]),
            col("WYSYŁKA", lambda r: fmt_date(r["ship_date"]), lambda r: r["ship_date"]), col("PRZESYŁKA", lambda r: r["tracking_no"]),
            col("NOTATKA", lambda r: r["note"])], lambda: ds().t["claims"].values(),
            on_open=lambda r: ClaimDialog(self, self.wh, r, self.refresh_all).exec())
        pg.add_button("DODAJ REKLAMACJĘ", lambda _: ClaimDialog(self, self.wh, None, self.refresh_all).exec(), primary=True, sel=False)
        pg.add_button("EDYTUJ", lambda rows: rows and ClaimDialog(self, self.wh, rows[0], self.refresh_all).exec())
        return pg

    def _catalog_page(self):
        ds = lambda: self.wh.ds
        pg = TablePage("KATALOG CZĘŚCI", [
            col("NUMER", lambda r: r["id"]), col("NAZWA", lambda r: r["name"]), col("ZAMIENNIKI", lambda r: r["substitutes"]),
            col("ZDJĘCIE", lambda r: r["photo"]), col("NOTATKA", lambda r: r["note"])], lambda: ds().t["catalog"].values(),
            on_open=lambda r: CatalogDialog(self, self.wh, r, self.refresh_all).exec())
        pg.add_button("DODAJ / EDYTUJ", lambda _: CatalogDialog(self, self.wh, None, self.refresh_all).exec(), primary=True, sel=False)
        return pg

    def _today_page(self):
        w = W.QWidget(); lay = W.QVBoxLayout(w); t = W.QLabel("Na dziś"); t.setObjectName("title"); lay.addWidget(t)
        self.today_out = W.QPlainTextEdit(); self.today_out.setReadOnly(True); lay.addWidget(self.today_out)
        def refresh():
            s = today_screen(self.wh.ds); L = [f"NA DZIŚ – {now_ts()}", ""]
            L += ["CZĘŚCI DO PRZYGOTOWANIA (utylizacja):"]
            L += [f"  {r['kind']}: {r['ref_id']}" for r in s["to_prepare"]] or ["  (brak)"]
            L += ["", "OCZEKIWANE DOSTAWY:"]
            L += [f"  {o['part_no']} ×{o['qty']} dla REP {o['rep']} – {fmt_date(o['expected'])} ({o['status']})" for o in s["expected"]] or ["  (brak)"]
            L += ["", "PRZECROCZONE TERMINY:"]
            L += [f"  {o['part_no']} dla REP {o['rep']} – oczekiwana {fmt_date(o['expected'])}" for o in s["overdue"]] or ["  (brak)"]
            L += ["", "NIEZWRÓCONE WYDANIA:"]
            L += [f"  {i['part_no']} dla {i['recipient']} (REP {i['rep']}, {i['ts'][:10]})" for i in s["unreturned"]] or ["  (brak)"]
            L += ["", "ZALEGAJĄCE POZYCJE (90+ dni):"]
            L += [f"  {x['label']} – {x['days']} dni" for x in s["stale"]] or ["  (brak)"]
            self.today_out.setPlainText("\n".join(L))
        w.refresh = refresh; return w

    def _rep_page(self):
        w = W.QWidget(); lay = W.QVBoxLayout(w); t = W.QLabel("Widok naprawy (REP)"); t.setObjectName("title"); lay.addWidget(t)
        row = W.QHBoxLayout(); self.rep_q = UpperEdit(); self.rep_q.setPlaceholderText("numer REP…")
        b = W.QPushButton("POKAŻ"); b.setObjectName("primary"); row.addWidget(self.rep_q, 1); row.addWidget(b); lay.addLayout(row)
        self.rep_out = W.QPlainTextEdit(); self.rep_out.setReadOnly(True); lay.addWidget(self.rep_out)
        def run(*_):
            rv = rep_view(self.wh.ds, self.rep_q.text()); ds = self.wh.ds; L = [f"NAPRAWA {rv['rep']}", ""]
            L += ["NA STANIE (części):"] + [f"  {p['part_no']} – {ENGINE.loc(ds, p)}" for p in rv["parts"]] or ["  (brak)"]
            L += ["", "DEMOBIL / INNE:"] + [f"  {m['part_no']} ({m['rep_serial']})" for m in rv["misc"]] or ["  (brak)"]
            L += ["", "JEDNOSTKI:"] + [f"  {u['model']} / {u['serial']} [{u['status']}]" for u in rv["units"]] or ["  (brak)"]
            L += ["", "WYDANIA I ZWROTY:"]
            L += [f"  {i['ts'][:10]} {i['part_no']} → {i['recipient']}" + (" [ZWRÓCONA]" if i["returned"] else "") for i in rv["issues"]] or ["  (brak)"]
            L += ["", "ARCHIWUM (utylizacje):"] + [f"  {a['part_no']} – {a['disposal_no']}" for a in rv["archive"]] or ["  (brak)"]
            self.rep_out.setPlainText("\n".join(L))
        b.clicked.connect(run); self.rep_q.returnPressed.connect(run)
        w.refresh = lambda: None; return w

    def _admin_page(self):
        tabs = W.QTabWidget(); tabs.setObjectName("page"); wh = self.wh
        users = TablePage("", [col("E-MAIL", lambda r: r["id"]), col("ROLA", lambda r: r["role"]), col("PRZENOSI PUDŁA", lambda r: "TAK" if r["can_move"] else ""), col("AKTYWNY", lambda r: "TAK" if r["active"] else "NIE")],
                          lambda: wh.ds.t["users"].values(), show_title=False, on_open=lambda r: UserDialog(self, wh, r, self.refresh_all).exec())
        users.add_button("DODAJ UŻYTKOWNIKA", lambda _: UserDialog(self, wh, None, self.refresh_all).exec(), primary=True, sel=False)
        users.add_button("EDYTUJ", lambda rows: rows and UserDialog(self, wh, rows[0], self.refresh_all).exec()); tabs.addTab(users, "Użytkownicy i role")
        st = W.QWidget(); f = W.QFormLayout(st); self.undo_min = W.QSpinBox(); self.undo_min.setRange(1, 1440); self.bk_folder = W.QLineEdit()
        self.undo_min.setValue(to_int((wh.ds.peek("settings", "undo_minutes") or {}).get("value")) or UNDO_DEFAULT_MIN); self.bk_folder.setText((wh.ds.peek("settings", "backup_folder_id") or {}).get("value", ""))
        f.addRow("Czas na cofnięcie operacji (minuty)", self.undo_min); f.addRow("ID folderu kopii zapasowych (Google Drive)", self.bk_folder)

        def save():
            for k, v in (("undo_minutes", self.undo_min.value()), ("backup_folder_id", self.bk_folder.text().strip())):
                if str((wh.ds.peek("settings", k) or {}).get("value", "")) != str(v): guarded(self, wh.submit, "SET_SETTING", {"key": k, "value": v})
            info(self, "Zapisano ustawienia.")
        b = W.QPushButton("ZAPISZ USTAWIENIA"); b.setObjectName("primary"); b.clicked.connect(lambda *_: save()); f.addRow("", b); tabs.addTab(st, "Ustawienia")
        bk = W.QWidget(); bl = W.QVBoxLayout(bk); self.bk_list = W.QListWidget(); bl.addWidget(self.bk_list)

        def reload():
            self.bk_list.clear(); ok, res = guarded(self, wh.list_backups)
            for x in (res or []):
                it = W.QListWidgetItem(f"{x['name']}    {x['created'][:19]}"); it.setData(Qt.ItemDataRole.UserRole, x["id"]); self.bk_list.addItem(it)

        def now(): guarded(self, wh.backup_now, "RĘCZNA") and reload()

        def restore():
            it = self.bk_list.currentItem()
            if it and ask(self, f"ODTWORZYĆ DANE z kopii\n{it.text()}?\n\nBieżące dane zostaną zastąpione (przed tym powstanie dodatkowa kopia)."):
                ok, _ = guarded(self, wh.restore_backup, it.data(Qt.ItemDataRole.UserRole))
                if ok: info(self, "Dane odtworzone."); self.refresh_all()
        row = W.QHBoxLayout()
        for text, fn, nm in (("WYKONAJ KOPIĘ TERAZ", now, "primary"), ("ODŚWIEŻ LISTĘ", reload, None), ("ODTWÓRZ Z ZAZNACZONEJ", restore, "danger")):
            x = W.QPushButton(text)
            if nm: x.setObjectName(nm)
            x.clicked.connect(lambda *_, fn=fn: fn()); row.addWidget(x)
        bl.addLayout(row); tabs.addTab(bk, "Kopie zapasowe")
        self.log_rows = []
        lg = TablePage("", [col("DATA I GODZINA", lambda r: r["ts"], lambda r: r["ts"]), col("UŻYTKOWNIK", lambda r: r["user"]), col("TYP OPERACJI", lambda r: r["op_type"]), col("OBIEKT", lambda r: f"{r['obj_type']} {r['obj_id']}"),
                           col("POPRZEDNIA", lambda r: r["old"]), col("NOWA", lambda r: r["new"]), col("OPIS", lambda r: r["desc"]), col("WYNIK", lambda r: r["result"]), col("NR UTYL.", lambda r: r["disposal_no"])],
                          lambda: self.log_rows, show_title=False)
        lg.add_button("POBIERZ OSTATNIE WPISY LOG", lambda _: (setattr(self, "log_rows", (guarded(self, wh.read_log, 1000)[1] or [])), lg.refresh()), sel=False); tabs.addTab(lg, "LOG (dziennik operacji)")
        sh = W.QWidget(); sv = W.QVBoxLayout(sh); self.sh_out = W.QPlainTextEdit(); self.sh_out.setReadOnly(True)

        def do(fn, title):
            ok, res = guarded(self, fn)
            self.sh_out.setPlainText(f"{title}\n" + ("\n".join(map(str, res)) if isinstance(res, (list, tuple)) else str(res or "OK"))) if ok else None
        for text, fn, title in (("PRZYGOTUJ / SPRAWDŹ STRUKTURĘ ARKUSZY", wh.init_remote, "Struktura arkuszy sprawdzona."), ("SPRAWDŹ WIERSZE BEZ ID", lambda: wh.orphan_report(), "Wiersze bez ID (nazwa arkusza → liczba) i duplikaty ID:"),
                                ("MIGRUJ RĘCZNE WPISY (nadaj ID w miejscu)", wh.migrate, "Migracja:")):
            x = W.QPushButton(text); x.clicked.connect(lambda *_, fn=fn, title=title: do(fn, title)); sv.addWidget(x)
        sv.addWidget(self.sh_out); tabs.addTab(sh, "Arkusz Google")
        pr = W.QWidget(); pf = W.QFormLayout(pr)
        cfg = load_config()
        self.pr_cb = W.QComboBox(); self.pr_cb.addItem("(brak / domyślna Brother QL-600)", "")
        for pname in available_printers(): self.pr_cb.addItem(pname, pname)
        cur_pr = cfg.get("label_printer", "")
        idx_pr = self.pr_cb.findData(cur_pr)
        if idx_pr < 0 and cur_pr:
            self.pr_cb.addItem(f"{cur_pr} (niedostępna)", cur_pr)
            idx_pr = self.pr_cb.count() - 1
        self.pr_cb.setCurrentIndex(max(idx_pr, 0))

        self.roll_cb = W.QComboBox()
        self.roll_cb.addItem("Ciągła 62 mm (automatyczne cięcie)", "continuous_62")
        self.roll_cb.addItem("Wykrawana 62×100 mm", "diecut_62x100")
        idx_rl = self.roll_cb.findData(cfg.get("label_roll", "continuous_62"))
        self.roll_cb.setCurrentIndex(max(idx_rl, 0))

        pf.addRow("Drukarka etykiet (stanowisko)", self.pr_cb)
        pf.addRow("Rodzaj taśmy / etykiet 62 mm", self.roll_cb)

        def save_printer():
            c = load_config()
            c["label_printer"] = self.pr_cb.currentData() or ""
            c["label_roll"] = self.roll_cb.currentData() or "continuous_62"
            save_config(c)
            info(self, "Zapisano ustawienia drukarki dla tego stanowiska.")

        def test_label():
            save_printer()
            from PIL import Image, ImageDraw
            im = Image.new("RGB", (LABEL_WIDTH_PX, 260), "white"); dr = ImageDraw.Draw(im)
            dr.rectangle([16, 16, LABEL_WIDTH_PX - 16, 244], outline="black", width=3)
            dr.text((36, 36), "TEST ETYKIETY 62 mm (300 DPI)", fill="black", font=_load_label_font(32, bold=True))
            dr.text((36, 92), f"DRUKARKA: {self.pr_cb.currentData() or 'AUTO'}", fill="black", font=_load_label_font(22, bold=False))
            dr.text((36, 132), f"ROLKA: {self.roll_cb.currentData()}", fill="black", font=_load_label_font(22, bold=False))
            dr.text((36, 176), f"UŻYTKOWNIK: {wh.user}  |  {now_ts()}", fill="black", font=_load_label_font(20, bold=False))
            _paste_code128(im, "TEST-QL600", (LABEL_WIDTH_PX - 310, 48, LABEL_WIDTH_PX - 26, 210), show_caption=True, caption_size=16)
            ok, n = guarded(self, lambda: print_label_images([im], parent=self))
            if ok: info(self, f"Wysłano etykietę testową ({n}).")

        prow = W.QHBoxLayout()
        bsave_p = W.QPushButton("ZAPISZ USTAWIENIA DRUKARKI"); bsave_p.setObjectName("primary"); bsave_p.clicked.connect(lambda *_: save_printer())
        btest_p = W.QPushButton("DRUKUJ ETYKIETĘ TESTOWĄ"); btest_p.clicked.connect(lambda *_: test_label())
        prow.addWidget(bsave_p); prow.addWidget(btest_p)
        pf.addRow("", prow)
        tabs.addTab(pr, "Drukarka etykiet")

        tabs.refresh = lambda: users.refresh(); return tabs


def run_gui(wh: Warehouse, msg: str = "") -> int:
    if not HAVE_QT:
        print("Brak biblioteki PySide6. Zainstaluj:  pip install PySide6 google-api-python-client google-auth-oauthlib google-auth-httplib2 reportlab openpyxl"); return 2
    import socket
    socket.setdefaulttimeout(20)        # krótki limit czasu, aby brak sieci nie blokował interfejsu
    app = W.QApplication(sys.argv); app.setStyleSheet(STYLE); win = MainWindow(wh, msg)
    if not win.startup_ok(): return 1
    win.show(); return app.exec()


# =============================================================================
# Punkt wejścia
# =============================================================================
def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="MAGAZYN – system magazynowy (Google Sheets + SQLite, praca online/offline)")
    ap.add_argument("--selftest", action="store_true", help="testy automatyczne rdzenia na symulowanym Google Sheets")
    ap.add_argument("--perf", action="store_true", help="z --selftest: dodatkowo 5000 i 10000 rekordów")
    ap.add_argument("--sheet", help="ID arkusza Google (zapamiętywane w config.json)")
    ap.add_argument("--setup-sheet", action="store_true", help="przygotuj strukturę arkuszy; gdy brak użytkowników – ustaw bieżące konto jako ADMIN")
    ap.add_argument("--sync", action="store_true", help="jednorazowa synchronizacja bez interfejsu")
    ap.add_argument("--backup", action="store_true", help="wykonaj kopię zapasową na Google Drive i zakończ")
    ap.add_argument("--migrate", action="store_true", help="nadaj ID ręcznie wpisanym wierszom (tylko ADMIN)")
    a = ap.parse_args(argv)
    if a.selftest: return selftest(a.perf)
    import socket
    socket.setdefaulttimeout(20)
    try:
        wh, msg = open_warehouse(a.sheet)
        if a.sheet: cfg = load_config(); cfg["spreadsheet_id"] = a.sheet; save_config(cfg)
        if a.setup_sheet or a.sync or a.backup or a.migrate:
            wh.refresh()
            if a.setup_sheet:
                if not wh.ds.t["users"]: wh.init_remote(); wh.bootstrap_admin(); print(f"Arkusze przygotowane, {wh.user} ustawiony jako ADMIN.")
                else: wh.init_remote(); print("Struktura arkuszy sprawdzona.")
            if a.sync: print("Synchronizacja:", "OK" if wh.try_sync() else f"niepowodzenie – {wh.last_error}"); print("Oczekujące operacje:", wh.pending_count())
            if a.backup: print("Kopia zapasowa:", wh.backup_now("RĘCZNA (CLI)"))
            if a.migrate: print("\n".join(wh.migrate()))
            return 0
        return run_gui(wh, msg)
    except (EngineError, Offline, RemoteError) as e:
        print("BŁĄD:", e); return 1


if __name__ == "__main__":
    sys.exit(main())
