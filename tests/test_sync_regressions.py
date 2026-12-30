# -*- coding: utf-8 -*-
import ast
import copy
import json
import threading
import time
import random
import urllib.request
import urllib.error
from datetime import datetime
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
SRC = (ROOT / "magazyn_v10.py").read_text(encoding="utf-8")
TREE = ast.parse(SRC)
APP_CLASS = "ZintegrowanySystemMagazynowyApp"
DB_LOCK = threading.RLock()
SAVE_EVENTS = []


def save_stub(data, force=False):
    SAVE_EVENTS.append(force)


def extract(class_name, names, extra_globals=None):
    nodes = []
    for node in TREE.body:
        if isinstance(node, ast.ClassDef) and node.name in names:
            nodes.append(node)
        elif class_name and isinstance(node, ast.ClassDef) and node.name == class_name:
            for sub in node.body:
                if isinstance(sub, ast.FunctionDef) and sub.name in names:
                    nodes.append(sub)
        elif isinstance(node, ast.FunctionDef) and node.name in names:
            nodes.append(node)
    ns = dict(extra_globals or {})
    exec(compile(ast.Module(body=nodes, type_ignores=[]), "extracted", "exec"), ns)
    return ns


def app_methods(names, extra_globals=None):
    helper_globals = extract(None, {"is_unwritten_warehouse", "default_receipt_warehouse"}, {})
    helper_globals.update(extra_globals or {})
    ns = extract(APP_CLASS, set(names), helper_globals)
    cls = type("Dummy", (), {})
    for name in names:
        setattr(cls, name, ns[name])
    return cls


class FakeWS:
    def __init__(self, title):
        self.title = title


class CloudConflict(Exception):
    pass


class AppsScriptRejected(Exception):
    def __init__(self, code, details=None):
        super().__init__(code)
        self.code = code
        self.details = details or {}


def wait_for(condition, timeout=4.0):
    end = time.time() + timeout
    while time.time() < end:
        if condition():
            return True
        time.sleep(0.02)
    return condition()


def test_fifo_single_sender_and_retry():
    names = [
        "_queue_op_id", "_queue_offline", "_dequeue_op", "_run_cloud_op",
        "sync_offline_data", "_ensure_cloud_sender", "_cloud_sender_loop",
        "_sync_offline_data_locked", "_is_permanent_operation_error", "_store_conflict",
    ]
    cls = app_methods(names, {
        "_DB_LOCK": DB_LOCK,
        "save_local_db": save_stub,
        "CloudConflict": CloudConflict,
        "datetime": datetime,
        "random": random,
        "threading": threading,
    })
    d = cls()
    d.db = {"offline_queue": []}
    d.closing = False
    d.is_online = False
    d._sync_lock = threading.Lock()
    d._cloud_wakeup = threading.Event()
    d._cloud_sender_lock = threading.Lock()
    d._cloud_sender_thread = None
    d._cloud_callbacks = {}
    d.gsheets_lock = threading.RLock()
    d.ws_log_data = None
    d.ws_historia = None
    d.ws_rezerwacje = None
    d.gw = SimpleNamespace(flush_batches=lambda: [])
    d._handle_unsent_buffers = lambda rows: None
    d._update_offline_queue_label = lambda: None
    d._post_sync_consistency_check = lambda: None
    d._ui_after = lambda delay, fn: fn()
    d.log_error = lambda message: None
    d.show_toast = lambda *args, **kwargs: None
    d._as_enabled = lambda: False

    calls = []
    fail_first = [True]
    first = {"type": "TEST_FIRST", "op_id": "OP-1"}
    second = {"type": "TEST_SECOND", "op_id": "OP-2"}
    third = {"type": "TEST_THIRD", "op_id": "OP-3"}

    def apply_first(op):
        calls.append("first")
        if fail_first[0]:
            fail_first[0] = False
            raise RuntimeError("symulowana awaria")
        d._queue_offline(third)
        return True

    d._cloud_callbacks["OP-1"] = {"apply_fn": apply_first}
    d._cloud_callbacks["OP-2"] = {"apply_fn": lambda op: calls.append("second") or True}
    d._cloud_callbacks["OP-3"] = {"apply_fn": lambda op: calls.append("third") or True}
    d.is_online = False
    d._run_cloud_op(first, apply_first)
    d._queue_offline(second)
    assert [op["op_id"] for op in d.db["offline_queue"]] == ["OP-1", "OP-2"]

    d.is_online = True
    d.sync_offline_data()
    assert wait_for(lambda: bool(first.get("error"))), "pierwsza operacja powinna dostać błąd"
    assert calls == ["first"], calls
    assert [op["op_id"] for op in d.db["offline_queue"]] == ["OP-1", "OP-2"]

    d._cloud_wakeup.set()
    assert wait_for(lambda: not d.db["offline_queue"] and len(calls) == 4), (calls, d.db["offline_queue"])
    assert calls == ["first", "first", "second", "third"], calls
    assert d._cloud_sender_thread.name == "magazyn-cloud-fifo"
    d.closing = True
    d._cloud_wakeup.set()
    d._cloud_sender_thread.join(timeout=1)


def make_gateway():
    ns = extract(None, {"SheetsGateway"}, {
        "threading": threading,
        "datetime": datetime,
        "random": random,
        "time": time,
        "_app_log_error": lambda message: None,
        "save_local_db": save_stub,
    })
    return ns["SheetsGateway"]


def install_append(gw, sent, fail):
    def append_rows(ws, rows):
        if fail[0]:
            raise RuntimeError("symulowana awaria sieci")
        sent.setdefault(ws.title, []).extend(copy.deepcopy(rows))
    gw.append_rows = append_rows


def test_persistent_buffers_return_to_sheet_and_survive_restart():
    Gateway = make_gateway()
    ws_part = FakeWS("Arkusz1")
    ws_log = FakeWS("log_data")
    sent = {}
    fail = [True]
    gw = Gateway()
    gw.db = {}
    install_append(gw, sent, fail)
    gw.queue_row(ws_part, ["czesc-1"])
    gw.queue_row(ws_log, ["log-1"])
    unsent = gw.flush_batches()
    assert {b["sheet"] for b in unsent} == {"Arkusz1", "log_data"}
    assert len(gw.db["offline_buffers"]) == 2
    saved = copy.deepcopy(gw.db["offline_buffers"])

    restarted = Gateway()
    restarted.db = {}
    restarted.load_persistent(saved)
    restarted.ws_resolver = lambda title: {ws_part.title: ws_part, ws_log.title: ws_log}[title]
    sent_restarted = {}
    install_append(restarted, sent_restarted, [False])
    assert restarted.flush_batches() == []
    assert sent_restarted == {"Arkusz1": [["czesc-1"]], "log_data": [["log-1"]]}
    assert restarted.db["offline_buffers"] == []

    fail[0] = True
    gw2 = Gateway()
    gw2.db = {"offline_logs": []}
    install_append(gw2, {}, fail)
    gw2.queue_row(ws_part, ["czesc-2"])
    gw2.queue_row(ws_log, ["log-2"])
    unsent2 = gw2.flush_batches()
    handler_cls = app_methods(["_handle_unsent_buffers"], {
        "_DB_LOCK": DB_LOCK,
        "save_local_db": save_stub,
    })
    handler = handler_cls()
    handler.gw = gw2
    handler.db = gw2.db
    handler.ws_log_data = ws_log
    handler._handle_unsent_buffers(unsent2)
    assert handler.db["offline_logs"] == [["log-2"]]
    assert [b["sheet"] for b in handler.db["offline_buffers"]] == ["Arkusz1"]


def test_online_undo_removes_queued_operation_without_cloud_thread():
    cls = app_methods(["undo_last_operation"], {
        "_DB_LOCK": DB_LOCK,
        "save_local_db": save_stub,
        "messagebox": SimpleNamespace(askyesno=lambda *args, **kwargs: True),
        "threading": SimpleNamespace(Thread=lambda *args, **kwargs: (_ for _ in ()).throw(AssertionError("nie wolno uruchamiać wątku chmury"))),
    })
    d = cls()
    op = {"type": "PRZYJECIE", "op_id": "OP-UNDO", "issue_data": ["DOC-1"], "doc_id": "DOC-1"}
    d.undo_stack = [{"type": "PRZYJECIE", "op": op, "code": "X", "local": {"ILOŚĆ_STOK": 5}}]
    d.db = {"offline_queue": [op]}
    d.products_db = {"X": {"stocks": {"ILOŚĆ_STOK": 9}}}
    d.is_online = True
    d._require_perm = lambda *args: True
    d.show_toast = lambda *args, **kwargs: None
    d.refresh_stan_magazynowy = lambda: None
    d.undo_last_operation()
    assert d.db["offline_queue"] == []
    assert d.products_db["X"]["stocks"] == {"ILOŚĆ_STOK": 5}


def test_transfer_one_batch_and_durable_op_id():
    names = [
        "_apply_cloud_transfer", "_queue_op_id", "_cloud_op_marker",
        "_sheet_has_cloud_op", "_mark_cloud_op",
    ]
    cls = app_methods(names, {
        "_DB_LOCK": DB_LOCK,
        "save_local_db": save_stub,
        "datetime": datetime,
        "random": random,
        "norm_code": lambda value: str(value or "").strip().upper().replace(" ", ""),
        "CloudConflict": CloudConflict,
    })

    class FakeGW:
        def __init__(self):
            self.values = {(2, 3): 6, (2, 4): 4}
            self.settings = [["KLUCZ", "WARTOŚĆ", "OPIS"]]
            self.batch_calls = []

        def cell(self, ws, row, col):
            return SimpleNamespace(value=self.values[(row, col)])

        def update_ranges(self, ws, batch_data, value_input_option="USER_ENTERED"):
            self.batch_calls.append(copy.deepcopy(batch_data))
            for item in batch_data:
                row_col = item["range"].split(":")[0]
                row = int(row_col.split("C")[0][1:])
                col = int(row_col.split("C")[1])
                self.values[(row, col)] = item["values"][0][0]

        def get_all_values(self, ws):
            return copy.deepcopy(self.settings)

        def append_row(self, ws, row):
            self.settings.append(copy.deepcopy(row))

    d = cls()
    d.gsheets_lock = threading.RLock()
    d.ws_arkusz1 = FakeWS("Arkusz1")
    d.ws_ustawienia = FakeWS("USTAWIENIA")
    d.gw = FakeGW()
    d._find_row_by_code = lambda code, strict=False: 2
    d.get_safe_int = lambda value: int(value or 0)
    d.gspread_a1 = lambda col, row: f"R{row}C{col}"
    d._save_cloud_progress = lambda op: None
    d.record_historia_operacji = lambda *args: None
    d._record_conflict = lambda *args: (_ for _ in ()).throw(CloudConflict(args))
    op = {
        "type": "PRZESUNIECIE", "code": "X", "op_id": "OP-T", "doc_id": "DOC-T",
        "col_from": 3, "col_to": 4, "qty": 2, "expected": 10,
        "from_wh": "ILOŚĆ_STOK", "to_wh": "ILOŚĆ_MAGAZYN",
    }
    assert d._apply_cloud_transfer(op) is True
    assert len(d.gw.batch_calls) == 1
    assert len(d.gw.batch_calls[0]) == 2
    assert d.gw.values[(2, 3)] == 4 and d.gw.values[(2, 4)] == 6
    assert any(row[0] == "OP_ID_OP-T" and row[1] == "DONE" for row in d.gw.settings)

    retry = dict(op)
    retry.pop("_cloud", None)
    assert d._apply_cloud_transfer(retry) is True
    assert len(d.gw.batch_calls) == 1


def test_apps_script_errors_and_single_korekta_history():
    ns = extract(None, {"AppsScriptClient", "AppsScriptRejected"}, {
        "json": json,
        "urllib": urllib,
    })
    Client = ns["AppsScriptClient"]
    Rejected = ns["AppsScriptRejected"]
    client = Client("http://example/exec", "KEY")

    class Response:
        def __init__(self, payload):
            self.payload = payload

        def read(self):
            return json.dumps(self.payload).encode("utf-8")

        def __enter__(self):
            return self

        def __exit__(self, *args):
            return False

    with mock.patch("urllib.request.urlopen", return_value=Response({"ok": False, "error": "NIEPRAWIDLOWY_KLUCZ"})):
        try:
            client.call("apply")
            raise AssertionError("błędny klucz nie może być konfliktem")
        except RuntimeError as exc:
            assert not isinstance(exc, Rejected)
    with mock.patch("urllib.request.urlopen", return_value=Response({"ok": False, "error": "BRAK_CZESCI"})):
        try:
            client.call("apply")
            raise AssertionError("brak części powinien być odrzuceniem")
        except Rejected:
            pass

    cls = app_methods(["_apply_cloud_korekta"], {
        "_DB_LOCK": DB_LOCK,
        "save_local_db": save_stub,
        "datetime": datetime,
        "norm_code": lambda value: str(value or "").strip().upper().replace(" ", ""),
        "WAREHOUSES": {"ILOŚĆ_STOK": {"sheet_col": 3}},
        "sqlite_insert_history": lambda row: None,
        "CloudConflict": CloudConflict,
    })
    d = cls()
    d.gsheets_lock = threading.RLock()
    d.ws_arkusz1 = FakeWS("Arkusz1")
    d.ws_historia = FakeWS("HISTORIA_OPERACJI")
    d.ws_ustawienia = None
    d._find_row_by_code = lambda code, strict=False: 2
    d.get_safe_int = lambda value: int(value or 0)
    d._save_cloud_progress = lambda op: None
    d._record_conflict = lambda *args: (_ for _ in ()).throw(CloudConflict(args))
    appended = []
    d.gw = SimpleNamespace(
        cell=lambda ws, row, col: SimpleNamespace(value=5),
        update_cell=lambda *args: None,
        append_row=lambda ws, row: appended.append(row),
    )
    d.record_historia_operacji = lambda *args: (_ for _ in ()).throw(AssertionError("drugi wpis historii"))
    op = {
        "type": "KOREKTA", "code": "X", "mag_name": "ILOŚĆ_STOK", "qty": -2,
        "historia_row": ["ts", "KOREKTA: powód", "KOR-1"], "doc_id": "KOR-1",
    }
    assert d._apply_cloud_korekta(op) is True
    assert appended == [["ts", "KOREKTA: powód", "KOR-1"]]


def test_remanent_retry_does_not_apply_delta_twice():
    cls = app_methods(["_apply_cloud_remanent"], {
        "_DB_LOCK": DB_LOCK,
        "save_local_db": save_stub,
        "datetime": datetime,
        "norm_code": lambda value: str(value or "").strip().upper().replace(" ", ""),
        "WAREHOUSES": {"ILOŚĆ_STOK": {"sheet_col": 3}},
        "sqlite_insert_history": lambda row: None,
        "CloudConflict": CloudConflict,
    })

    class RemGW:
        def __init__(self):
            self.rows = [["KOD", "NAZWA", "STOK"], ["X", "Część", "5"]]
            self.batch_calls = []
            self.history = []
            self.fail_after_write = [True]

        def get_all_values(self, ws):
            return copy.deepcopy(self.rows)

        def update_ranges(self, ws, batch_data, value_input_option="USER_ENTERED"):
            self.batch_calls.append(copy.deepcopy(batch_data))
            for item in batch_data:
                ref = item["range"].split(":")[0]
                row = int(ref.split("C")[0][1:]) - 1
                col = int(ref.split("C")[1]) - 1
                self.rows[row][col] = str(item["values"][0][0])
            if self.fail_after_write[0]:
                self.fail_after_write[0] = False
                raise RuntimeError("awaria po zapisie, przed potwierdzeniem")

        def append_rows(self, ws, rows):
            return None

        def append_row(self, ws, row):
            self.history.append((ws.title, row))

    d = cls()
    d.gsheets_lock = threading.RLock()
    d.ws_arkusz1 = FakeWS("Arkusz1")
    d.ws_log_data = FakeWS("log_data")
    d.ws_historia = FakeWS("HISTORIA_OPERACJI")
    d.ws_hist_rem = FakeWS("HISTORIA_REMANENTÓW")
    d.gw = RemGW()
    d.get_safe_int = lambda value: int(value or 0)
    d.gspread_a1 = lambda col, row: f"R{row}C{col}"
    d._save_cloud_progress = lambda op: None
    d.get_operator_signature = lambda: "test"
    d._record_conflict = lambda *args: (_ for _ in ()).throw(CloudConflict(args))
    op = {
        "type": "REMANENT", "session_id": "REM-1", "warehouses": ["ILOŚĆ_STOK"],
        "mode": "full", "scans": {"ILOŚĆ_STOK": {"X": 7}},
        "baseline": {"X": {"ILOŚĆ_STOK": 5}},
    }
    try:
        d._apply_cloud_remanent(op)
        raise AssertionError("pierwsza próba powinna przerwać się po zapisie")
    except RuntimeError:
        pass
    assert d._apply_cloud_remanent(op) is True
    assert len(d.gw.batch_calls) == 1, d.gw.batch_calls
    assert d.gw.rows[1][2] == "7"
    assert any(title == "HISTORIA_OPERACJI" for title, row in d.gw.history)
    assert any(title == "HISTORIA_REMANENTÓW" for title, row in d.gw.history)


def test_batch_read_uses_one_spreadsheet_call():
    Gateway = make_gateway()
    gw = Gateway()
    sheets = [FakeWS("Arkusz1"), FakeWS("STOK_WYMAGANE")]

    class Spreadsheet:
        def __init__(self):
            self.calls = 0

        def values_batch_get(self, ranges):
            self.calls += 1
            return [{"values": [["a"]]}, {"values": [["b"]]}]

    spreadsheet = Spreadsheet()
    result = gw.get_all_values_batch(spreadsheet, sheets)
    assert spreadsheet.calls == 1
    assert result == {"Arkusz1": [["a"]], "STOK_WYMAGANE": [["b"]]}


def test_background_refresh_skips_unchanged_ui():
    class FakeTime:
        def time(self):
            return 1000.0

    cls = app_methods(["refresh_data_thread"], {
        "time": FakeTime(),
        "datetime": datetime,
        "norm_code": lambda value: str(value or "").strip().upper().replace(" ", ""),
        "WAREHOUSES": {
            "ILOŚĆ_STOK": {"col_idx": 2, "sheet_col": 3},
            "ILOŚĆ_MAGAZYN": {"col_idx": 3, "sheet_col": 4},
        },
        "sqlite_upsert_part": lambda *args, **kwargs: None,
        "sqlite_insert_price_history": lambda *args, **kwargs: None,
        "save_local_db": lambda *args, **kwargs: None,
    })
    d = cls()
    d.is_online = True
    d.spreadsheet = object()
    d.products_db = {}
    d.parts_list = []
    d.stock_limits = {}
    d.db = {"part_costs": {}, "offline_queue": [], "stock_limits": {}}
    d.ws_arkusz1 = FakeWS("Arkusz1")
    d.ws_stok_wym = FakeWS("STOK_WYMAGANE")
    d.ws_historia = FakeWS("HISTORIA_OPERACJI")
    d.ws_log_data = FakeWS("log_data")
    d.ws_wydania = FakeWS("WYDANIA")
    d.ws_przyjecia = FakeWS("PRZYJĘCIA")
    row = ["X", "Name", "5", "0", "0", "0", "", "", "", "", "", "", "", ""]
    data = {
        "Arkusz1": [["KOD", "NAZWA", "STOK", "MAG"], row],
        "STOK_WYMAGANE": [["KOD", "NAZWA", "MIN"]],
        "HISTORIA_OPERACJI": [[]], "log_data": [[]], "WYDANIA": [[]], "PRZYJĘCIA": [[]],
    }

    class RefreshGW:
        def __init__(self):
            self.calls = 0
            self.batch_sizes = []

        def get_all_values_batch(self, spreadsheet, sheets):
            self.calls += 1
            self.batch_sizes.append(len(sheets))
            return data

    d.gw = RefreshGW()
    d._parse_locations = lambda value: {}
    d.get_safe_int = lambda value: int(value or 0)
    d.get_safe_float = lambda value: float(value or 0)
    d._load_demobil_stock = lambda: {"X": 1}
    d.refresh_demobil_returns = lambda: None
    d._rebuild_alt_map = lambda: None
    d._compute_consistency_warnings = lambda: {"negatives": [], "duplicates": []}
    d._reapply_pending_ops = lambda: None
    d._fetch_recent_activity_feed_gspread = lambda rows: []
    d._ui_after = lambda delay, fn: fn()
    d._update_offline_queue_label = lambda: None
    d.finished = []
    d._finish_refresh_ui = lambda changed: d.finished.append(changed)
    d.log_error = lambda message: (_ for _ in ()).throw(AssertionError(message))

    d.refresh_data_thread(background=True)
    d.refresh_data_thread(background=True)
    assert d.gw.calls == 2
    assert d.gw.batch_sizes == [6, 2], d.gw.batch_sizes
    assert d.finished == [True, False], d.finished


def make_queue_dummy():
    cls = app_methods([
        "_sync_offline_data_locked", "_queue_op_id", "_dequeue_op",
        "_is_permanent_operation_error", "_store_conflict",
    ], {
        "_DB_LOCK": DB_LOCK,
        "save_local_db": save_stub,
        "CloudConflict": CloudConflict,
        "datetime": datetime,
        "random": random,
    })
    d = cls()
    d.db = {"offline_queue": [], "conflicts": []}
    d.closing = False
    d._cloud_callbacks = {}
    d.gsheets_lock = threading.RLock()
    d.ws_log_data = None
    d.ws_historia = None
    d.ws_rezerwacje = None
    d.gw = SimpleNamespace(flush_batches=lambda: [])
    d._handle_unsent_buffers = lambda rows: None
    d._update_offline_queue_label = lambda: None
    d._post_sync_consistency_check = lambda: None
    d._ui_after = lambda delay, fn: fn()
    d.log_error = lambda message: None
    d.show_toast = lambda *args, **kwargs: None
    d._as_enabled = lambda: False
    return d


def test_permanent_error_does_not_block_but_network_error_does():
    d = make_queue_dummy()
    calls = []
    bad = {"type": "TEST_BAD", "op_id": "BAD"}
    good = {"type": "TEST_GOOD", "op_id": "GOOD"}
    d.db["offline_queue"] = [bad, good]
    d._cloud_callbacks["BAD"] = {"apply_fn": lambda op: (_ for _ in ()).throw(RuntimeError("Nie znaleziono części 'X'"))}
    d._cloud_callbacks["GOOD"] = {"apply_fn": lambda op: calls.append("good") or True}
    d._sync_offline_data_locked()
    assert calls == ["good"]
    assert d.db["offline_queue"] == []
    assert len(d.db["conflicts"]) == 1

    d = make_queue_dummy()
    calls = []
    bad = {"type": "TEST_BAD", "op_id": "BAD"}
    good = {"type": "TEST_GOOD", "op_id": "GOOD"}
    d.db["offline_queue"] = [bad, good]
    d._cloud_callbacks["BAD"] = {"apply_fn": lambda op: (_ for _ in ()).throw(RuntimeError("network unreachable"))}
    d._cloud_callbacks["GOOD"] = {"apply_fn": lambda op: calls.append("good") or True}
    d._sync_offline_data_locked()
    assert calls == []
    assert [op["op_id"] for op in d.db["offline_queue"]] == ["BAD", "GOOD"]
    assert d.db["conflicts"] == []


def test_remanent_uses_stock_at_item_scan():
    cls = app_methods(["_capture_remanent_item_baseline", "_apply_cloud_remanent"], {
        "_DB_LOCK": DB_LOCK,
        "save_local_db": save_stub,
        "datetime": datetime,
        "norm_code": lambda value: str(value or "").strip().upper().replace(" ", ""),
        "WAREHOUSES": {"ILOŚĆ_STOK": {"sheet_col": 3}},
        "sqlite_insert_history": lambda row: None,
        "CloudConflict": CloudConflict,
    })

    class GW:
        def __init__(self):
            self.rows = [["KOD", "NAZWA", "STOK"], ["X", "Część", "8"]]
            self.batch_calls = []

        def get_all_values(self, ws):
            return copy.deepcopy(self.rows)

        def update_ranges(self, ws, batch_data, value_input_option="USER_ENTERED"):
            self.batch_calls.append(batch_data)

        def append_rows(self, ws, rows):
            return None

        def append_row(self, ws, row):
            return None

    d = cls()
    d.gsheets_lock = threading.RLock()
    d.ws_arkusz1 = FakeWS("Arkusz1")
    d.ws_log_data = FakeWS("log_data")
    d.ws_historia = FakeWS("HISTORIA_OPERACJI")
    d.ws_hist_rem = FakeWS("HISTORIA_REMANENTÓW")
    d.gw = GW()
    d.products_db = {"X": {"stocks": {"ILOŚĆ_STOK": 8}}}
    d.remanent_baseline = {}
    d.get_safe_int = lambda value: int(value or 0)
    d.gspread_a1 = lambda col, row: f"R{row}C{col}"
    d._save_cloud_progress = lambda op: None
    d.get_operator_signature = lambda: "test"
    d._record_conflict = lambda *args: (_ for _ in ()).throw(CloudConflict(args))

    d._capture_remanent_item_baseline("X", "ILOŚĆ_STOK")
    assert d.remanent_baseline["X"]["ILOŚĆ_STOK"] == 8
    op = {
        "type": "REMANENT", "session_id": "REM-TEXT", "warehouses": ["ILOŚĆ_STOK"],
        "mode": "full", "scans": {"ILOŚĆ_STOK": {"X": 8}},
        "baseline": d.remanent_baseline,
        "session_baseline": {"X": {"ILOŚĆ_STOK": 10}},
    }
    assert d._apply_cloud_remanent(op) is True
    assert d.gw.rows[1][2] == "8"
    assert d.gw.batch_calls == []


def test_undo_waits_for_in_flight_operation():
    cls = app_methods(["undo_last_operation"], {
        "_DB_LOCK": DB_LOCK,
        "save_local_db": save_stub,
        "messagebox": SimpleNamespace(askyesno=lambda *args, **kwargs: True),
        "threading": SimpleNamespace(Thread=lambda *args, **kwargs: (_ for _ in ()).throw(AssertionError("nie wolno uruchamiać wątku")),),
    })
    d = cls()
    op = {"type": "PRZYJECIE", "op_id": "OP-FLIGHT", "issue_data": ["DOC-1"], "_cloud": {"sending": True}}
    other = {"type": "TEST", "op_id": "OTHER"}
    d.undo_stack = [{"type": "PRZYJECIE", "op": op, "code": "X", "local": {"ILOŚĆ_STOK": 5}}]
    d.db = {"offline_queue": [op, other]}
    d.products_db = {"X": {"stocks": {"ILOŚĆ_STOK": 9}}}
    d.is_online = True
    d._require_perm = lambda *args: True
    d._queue_op_id = lambda value: value.setdefault("op_id", "OP-UNDO-NEW")
    d.sync_offline_data = lambda: None
    d.show_toast = lambda *args, **kwargs: None
    d.refresh_stan_magazynowy = lambda: None
    d.undo_last_operation()
    assert d.db["offline_queue"][0] is op
    assert not op.get("_cancelled")
    assert d.db["offline_queue"][1]["cloud"] is True
    assert d.db["offline_queue"][1]["type"] == "UNDO"


def test_cloud_undo_runs_after_operation_result():
    cls = app_methods(["_apply_offline_undo", "_revert_cloud_operation", "_undo_progress", "_save_undo_progress"], {
        "_DB_LOCK": DB_LOCK,
        "save_local_db": save_stub,
        "datetime": datetime,
    })
    d = cls()
    d.db = {}
    d._queue_op_id = lambda op: op["op_id"]
    d.gsheets_lock = threading.RLock()
    d.ws_przyjecia = FakeWS("PRZYJĘCIA")
    d.ws_arkusz1 = FakeWS("Arkusz1")
    d.products_db = {"X": {"stocks": {"ILOŚĆ_STOK": 9}}}
    d._sheet_has_doc = lambda ws, doc_id: True
    d._delete_row_by_first_cell = lambda ws, doc_id: None
    d.record_historia_operacji = lambda *args: None
    d._ui_after = lambda delay, fn: fn()
    d.start_refresh_data = lambda: None
    d.refresh_stan_magazynowy = lambda: None
    d.show_toast = lambda *args, **kwargs: None
    d.log_error = lambda message: None
    d.get_safe_int = lambda value: int(value or 0)
    updates = []
    d.gw = SimpleNamespace(
        cell=lambda ws, row, col: SimpleNamespace(value=7),
        update_cell=lambda ws, row, col, value: updates.append((row, col, value)),
    )
    entry = {
        "type": "PRZYJECIE", "code": "X", "local": {"ILOŚĆ_STOK": 5},
        "op": {
            "type": "PRZYJECIE", "op_id": "OP-1", "issue_data": ["DOC-1"],
            "row_idx": 2, "col_idx": 3, "qty": 2, "_cloud": {"stock": True, "done": True},
        },
    }
    d._apply_offline_undo({"type": "UNDO", "cloud": True, "entry": entry})
    assert updates == [(2, 3, 5)]
    assert d.products_db["X"]["stocks"] == {"ILOŚĆ_STOK": 5}


def test_undo_delete_failure_retries_without_second_stock_change():
    cls = app_methods(["_revert_cloud_operation", "_undo_progress", "_save_undo_progress"], {
        "_DB_LOCK": DB_LOCK,
        "save_local_db": save_stub,
        "datetime": datetime,
    })
    d = cls()
    d.db = {}
    d._queue_op_id = lambda op: op["op_id"]
    d.gsheets_lock = threading.RLock()
    d.ws_wydania = FakeWS("WYDANIA")
    d.ws_arkusz1 = FakeWS("Arkusz1")
    d.get_safe_int = lambda value: int(value or 0)
    d._sheet_has_doc = lambda ws, doc_id: True
    d.record_historia_operacji = lambda *args: None
    d._ui_after = lambda delay, fn: fn()
    d.start_refresh_data = lambda: None
    d.show_toast = lambda *args, **kwargs: None
    d.log_error = lambda message: None
    stock = [5]
    updates = []
    d.gw = SimpleNamespace(
        cell=lambda ws, row, col: SimpleNamespace(value=stock[0]),
        update_cell=lambda ws, row, col, value: (updates.append((row, col, value)), stock.__setitem__(0, value)),
    )
    fail_delete = [True]
    deleted = []
    def delete_doc(ws, doc_id):
        if fail_delete[0]:
            fail_delete[0] = False
            raise RuntimeError("symulowana awaria usuwania dokumentu")
        deleted.append(doc_id)
    d._delete_row_by_first_cell = delete_doc
    queued = []
    d._queue_offline = lambda op: queued.append(op)
    entry = {
        "type": "WYDANIE", "code": "X",
        "op": {
            "type": "WYDANIE", "op_id": "OP-DELETE-RETRY", "issue_data": ["DOC-1"],
            "row_idx": 2, "col_idx": 3, "qty": 2, "mag_name": "STOK",
            "_cloud": {"stock": True, "done": True},
        },
    }
    d._revert_cloud_operation(entry)
    assert updates == [(2, 3, 7)]
    assert len(queued) == 1 and queued[0]["cloud"] is True
    assert d.db["undo_cloud_progress"]["OP-DELETE-RETRY"]["stock"] is True
    d._revert_cloud_operation(queued[0]["entry"], raise_errors=True)
    assert updates == [(2, 3, 7)]
    assert deleted == ["DOC-1"]
    assert d.db["undo_cloud_progress"]["OP-DELETE-RETRY"]["doc_deleted"] is True


def test_tree_rows_keep_stable_iid_and_selection():
    cls = app_methods(["_sync_tree_rows"], {"tk": SimpleNamespace(END="end")})

    class Tree:
        def __init__(self):
            self.rows = {}
            self.selected = ("X",)
            self.insert_count = 0

        def get_children(self):
            return list(self.rows)

        def insert(self, parent, index, iid, values, tags):
            self.insert_count += 1
            self.rows[iid] = {"values": values, "tags": tags}

        def item(self, iid, values, tags):
            self.rows[iid] = {"values": values, "tags": tags}

        def delete(self, iid):
            self.rows.pop(iid, None)
            self.selected = tuple(x for x in self.selected if x != iid)

        def move(self, iid, parent, index):
            row = self.rows[iid]
            items = [(key, value) for key, value in self.rows.items() if key != iid]
            items.insert(index, (iid, row))
            self.rows = dict(items)

        def selection(self):
            return self.selected

    d = cls()
    tree = Tree()
    d._sync_tree_rows(tree, [("X", ("X", 1), ("ok",)), ("Y", ("Y", 1), ())])
    d._sync_tree_rows(tree, [("X", ("X", 2), ("ok",)), ("Y", ("Y", 1), ())])
    assert tree.insert_count == 2
    assert tree.selection() == ("X",)
    assert tree.rows["X"]["values"] == ("X", 2)
    assert list(tree.rows) == ["X", "Y"]


def test_tree_rows_keep_filter_order_and_current_sort():
    cls = app_methods(["_sync_tree_rows"], {"tk": SimpleNamespace(END="end")})

    class Tree:
        def __init__(self):
            self.rows = {}

        def get_children(self):
            return list(self.rows)

        def insert(self, parent, index, iid, values, tags):
            self.rows[iid] = {"values": values, "tags": tags}

        def item(self, iid, values, tags):
            self.rows[iid] = {"values": values, "tags": tags}

        def delete(self, iid):
            self.rows.pop(iid, None)

        def move(self, iid, parent, index):
            row = self.rows[iid]
            items = [(key, value) for key, value in self.rows.items() if key != iid]
            items.insert(index, (iid, row))
            self.rows = dict(items)

        def set(self, iid, col):
            return self.rows[iid]["values"][col]

    d = cls()
    tree = Tree()
    d.tree_stan = tree
    d.stan_sort_column = None
    d.stan_sort_reverse = False
    d._sync_tree_rows(tree, [("A", ("A", 20), ()), ("B", ("B", 10), ()), ("C", ("C", 30), ())])
    d._sync_tree_rows(tree, [("B", ("B", 10), ()), ("C", ("C", 30), ())])
    assert list(tree.rows) == ["B", "C"]
    d._sync_tree_rows(tree, [("A", ("A", 20), ()), ("B", ("B", 10), ()), ("C", ("C", 30), ())])
    assert list(tree.rows) == ["A", "B", "C"]
    d.stan_sort_column = 1
    d.stan_sort_reverse = False
    d._sync_tree_rows(tree, [("C", ("C", 30), ()), ("A", ("A", 20), ()), ("B", ("B", 10), ())])
    assert list(tree.rows) == ["B", "A", "C"]


def test_delete_document_error_is_not_silently_ignored():
    cls = app_methods(["_delete_row_by_first_cell"])
    d = cls()
    d.gw = SimpleNamespace(
        get_all_values=lambda ws: [["DOC-1"]],
        retry=lambda fn, *args: fn(*args),
    )
    ws = SimpleNamespace(delete_rows=lambda idx: (_ for _ in ()).throw(RuntimeError("awaria usuwania")))
    try:
        d._delete_row_by_first_cell(ws, "DOC-1")
        raise AssertionError("błąd usuwania dokumentu został pominięty")
    except RuntimeError as exc:
        assert "awaria usuwania" in str(exc)


def test_unwritten_undo_does_not_restore_old_local_stock():
    cls = app_methods(["_apply_offline_undo"])
    d = cls()
    d.products_db = {"X": {"stocks": {"ILOŚĆ_STOK": 9}}}
    d._revert_cloud_operation = lambda entry, raise_errors=True: True
    d._ui_after = lambda delay, fn: fn()
    d.refresh_stan_magazynowy = lambda: None
    entry = {"type": "WYDANIE", "code": "X", "local": {"ILOŚĆ_STOK": 5},
             "op": {"type": "WYDANIE", "mag_name": "niewpisana", "niewpisane": True}}
    d._apply_offline_undo({"type": "UNDO", "cloud": True, "entry": entry})
    assert d.products_db["X"]["stocks"] == {"ILOŚĆ_STOK": 9}


def test_receipt_label_count_and_pending_unwritten_refresh():
    cls = app_methods(["_print_receipt_labels"], {
        "Image": object(),
        "WAREHOUSES": {"ILOŚĆ_STOK": {"short": "STOK"}},
        "_default_label_templates": lambda: [{}],
        "messagebox": SimpleNamespace(showerror=lambda *args, **kwargs: None),
    })
    d = cls()
    d.get_label_templates = lambda: [{}]
    d._format_locations_display = lambda locations: ""
    d._render_label_image = lambda *args, **kwargs: object()
    printed = []
    d.print_label_images_direct = lambda images: printed.append(len(images))
    d.show_toast = lambda *args, **kwargs: None
    d.log_error = lambda message: None
    d._print_receipt_labels("X", {"name": "Część", "locations": {}}, "ILOŚĆ_STOK", 3)
    assert printed == [3]

    cls2 = app_methods(["_reapply_pending_ops"], {
        "norm_code": lambda value: str(value or "").strip().upper().replace(" ", ""),
        "WAREHOUSES": {"ILOŚĆ_STOK": {"sheet_col": 3}},
    })
    d2 = cls2()
    d2.get_safe_int = lambda value: int(value or 0)
    d2.products_db = {"X": {"stocks": {"ILOŚĆ_STOK": 10}}}
    d2.db = {"offline_queue": [
        {"type": "WYDANIE", "code": "X", "mag_name": "ILOŚĆ_STOK", "qty": 2},
        {"type": "WYDANIE", "code": "X", "mag_name": "niewpisana", "niewpisane": True, "qty": 4},
        {"type": "ZWROT", "code": "X", "mag_name": "ILOŚĆ_STOK", "niewpisane": True, "qty": 4},
    ]}
    d2._reapply_pending_ops()
    assert d2.products_db["X"]["stocks"]["ILOŚĆ_STOK"] == 8


def test_stage3_receipt_warehouse_and_issue_limits():
    ns = extract(None, {"default_receipt_warehouse", "is_unwritten_warehouse"}, {})
    default_wh = ns["default_receipt_warehouse"]
    assert default_wh({"stocks": {"ILOŚĆ_STOK": 1, "ILOŚĆ_S2I3": 4}}) == "ILOŚĆ_STOK"
    assert default_wh({"stocks": {"ILOŚĆ_STOK": 0, "ILOŚĆ_S2I3": 4}}) == "ILOŚĆ_S2I3"
    assert default_wh({"stocks": {"ILOŚĆ_STOK": 0, "ILOŚĆ_S2I3": 0}}) == "ILOŚĆ_MAGAZYN"
    assert ns["is_unwritten_warehouse"]("NIEWPISANE")
    cls = app_methods(["_validate_issue_stock"], {
        "messagebox": SimpleNamespace(showwarning=lambda *args, **kwargs: None),
        "WAREHOUSES": {"ILOŚĆ_STOK": {}, "ILOŚĆ_MAGAZYN": {}, "ILOŚĆ_S2I3": {}, "ILOŚĆ_SPR": {}},
    })
    d = cls()
    d.get_safe_int = lambda value: int(value or 0)
    info = {"stocks": {"ILOŚĆ_STOK": 5}}
    assert d._validate_issue_stock(info, "ILOŚĆ_STOK", 5)
    assert not d._validate_issue_stock(info, "ILOŚĆ_STOK", 6)
    assert not d._validate_issue_stock({"stocks": {"ILOŚĆ_STOK": 0}}, "ILOŚĆ_STOK", 1)
    assert d._validate_issue_stock(None, "niewpisana", 99)
    assert not d._validate_issue_stock(None, "niewpisana", 0)


def test_cloud_issue_rejects_excess_and_unwritten_skips_part_lookup():
    cls = app_methods(["_apply_cloud_issue"], {
        "datetime": datetime,
        "CloudConflict": CloudConflict,
    })
    d = cls()
    d.gsheets_lock = threading.RLock()
    d.ws_wydania = FakeWS("WYDANIA")
    d.ws_arkusz1 = FakeWS("Arkusz1")
    d._sheet_has_doc = lambda ws, doc_id: False
    d._save_cloud_progress = lambda op: None
    d.record_historia_operacji = lambda *args: None
    d.get_safe_int = lambda value: int(value or 0)
    updates = []
    appended = []
    d.gw = SimpleNamespace(
        cell=lambda ws, row, col: SimpleNamespace(value=5),
        update_cell=lambda ws, row, col, value: updates.append((row, col, value)),
        append_row=lambda ws, row: appended.append(row),
    )
    d._find_row_by_code = lambda code, strict=True: 2
    d._record_conflict = lambda *args: (_ for _ in ()).throw(CloudConflict(args))
    normal = {"type": "WYDANIE", "code": "X", "mag_name": "ILOŚĆ_STOK", "qty": 6,
              "row_idx": 2, "col_idx": 3, "expected": 5, "issue_data": ["D-1", "date", "X", "Część"]}
    try:
        d._apply_cloud_issue(normal)
        raise AssertionError("za duże wydanie nie zostało odrzucone")
    except CloudConflict:
        pass
    assert updates == [] and appended == []
    d._find_row_by_code = lambda *args, **kwargs: (_ for _ in ()).throw(AssertionError("NIEWPISANE nie może czytać części"))
    unwritten = {"type": "WYDANIE", "code": "UNKNOWN", "mag_name": "niewpisana", "niewpisane": True,
                 "qty": 2, "row_idx": -1, "col_idx": -1, "expected": None,
                 "issue_data": ["D-2", "date", "UNKNOWN", "Poza bazą", "", "", 2, "niewpisana"]}
    assert d._apply_cloud_issue(unwritten) is True
    assert updates == [] and len(appended) == 1


def test_apps_script_unwritten_payload_has_no_stock_delta():
    cls = app_methods(["_apply_cloud_via_apps_script"], {
        "datetime": datetime,
        "norm_code": lambda value: str(value or "").strip().upper().replace(" ", ""),
        "WAREHOUSES": {"ILOŚĆ_STOK": {"sheet_col": 3}},
        "AppsScriptRejected": AppsScriptRejected,
    })
    d = cls()
    calls = []
    d._as_client = lambda: SimpleNamespace(call=lambda action, **payload: calls.append((action, payload)) or {"ok": True})
    d._queue_op_id = lambda op: op["op_id"]
    d.get_safe_int = lambda value: int(value or 0)
    d.get_operator_signature = lambda: "test"
    d._save_cloud_progress = lambda op: None
    d._record_conflict = lambda *args: None
    d.ws_wydania = FakeWS("WYDANIA")
    op = {"type": "WYDANIE", "op_id": "OP-NIEW-PY", "code": "UNKNOWN", "mag_name": "niewpisana",
          "niewpisane": True, "qty": 2, "col_idx": -1, "issue_data": ["D-N","date","UNKNOWN","Poza bazą","","",2,"niewpisana"]}
    assert d._apply_cloud_via_apps_script(op) is True
    action, payload = calls[0]
    assert action == "apply"
    assert payload["changes"] == []
    assert payload["niewpisane"] is True
    assert payload["history_col"] is None


def run():
    tests = [
        test_fifo_single_sender_and_retry,
        test_persistent_buffers_return_to_sheet_and_survive_restart,
        test_online_undo_removes_queued_operation_without_cloud_thread,
        test_transfer_one_batch_and_durable_op_id,
        test_apps_script_errors_and_single_korekta_history,
        test_remanent_retry_does_not_apply_delta_twice,
        test_batch_read_uses_one_spreadsheet_call,
        test_background_refresh_skips_unchanged_ui,
        test_permanent_error_does_not_block_but_network_error_does,
        test_remanent_uses_stock_at_item_scan,
        test_undo_waits_for_in_flight_operation,
        test_cloud_undo_runs_after_operation_result,
        test_undo_delete_failure_retries_without_second_stock_change,
        test_tree_rows_keep_stable_iid_and_selection,
        test_tree_rows_keep_filter_order_and_current_sort,
        test_delete_document_error_is_not_silently_ignored,
        test_unwritten_undo_does_not_restore_old_local_stock,
        test_receipt_label_count_and_pending_unwritten_refresh,
        test_stage3_receipt_warehouse_and_issue_limits,
        test_cloud_issue_rejects_excess_and_unwritten_skips_part_lookup,
        test_apps_script_unwritten_payload_has_no_stock_delta,
    ]
    for test in tests:
        test()
        print(f"OK {test.__name__}")
    print("WSZYSTKIE TESTY REGRESJI PRZESZŁY")


if __name__ == "__main__":
    run()
