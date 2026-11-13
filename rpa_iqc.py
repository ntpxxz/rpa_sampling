"""
IQC RPA — EHLLAPI (no OCR)
Polls iqc_queue from MSSQL, drives DEQ05161 → DEQ05162 → DEQ05171 → DEQ05172

⚠  Needs Python 32-bit — ehlapi32.dll is 32-bit only
   Run: C:/path/to/python32/python.exe rpa_iqc.py

Flow per record:
  1. DEQ05161  — type INVOICE_NO at INVOICE NO field → Enter
  2. DEQ05162  — find row with ITEM_NO → type X → Enter  (SELECT TO ENTRY list)
  3. DEQ05171  — verify, Enter
  4. DEQ05172  — type VISUAL_RESULT, DIM_RESULT → Enter (CHECK)
"""
import os, sys, struct, ctypes, time, logging, json, pyodbc, urllib.request, base64
from ctypes import c_int, byref, create_string_buffer
from dotenv import load_dotenv

_base = os.path.dirname(sys.executable if getattr(sys, "frozen", False) else os.path.abspath(__file__))
load_dotenv(os.path.join(_base, ".env"))

logging.basicConfig(level=logging.DEBUG, format="%(asctime)s %(levelname)s %(message)s")
log = logging.getLogger("rpa-iqc")

# ── Config ────────────────────────────────────────────────────────────────────
DB_SERVER      = os.getenv("DB_SERVER",     "localhost")
DB_NAME        = os.getenv("DB_NAME",       "IQC_DB")
DB_USER        = os.getenv("DB_USER",       "")
DB_PASSWORD    = os.getenv("DB_PASSWORD",   "")
WH_DB_NAME     = os.getenv("WH_DB_NAME",    "Warehouse_F5")
POLL_INTERVAL  = int(os.getenv("POLL_INTERVAL", "5"))
EHLLAPI_SESSION = os.getenv("EHLLAPI_SESSION", "A")
DLL_DIR        = os.getenv("DLL_DIR", r"C:\Program Files (x86)\IBM\Client Access\Emulator")

AS400_USER     = os.getenv("AS400_USER",    "")
AS400_PASS     = os.getenv("AS400_PASS",    "")
PBASMT_USER    = os.getenv("PBASMT_USER",   "")
PBASMT_PASS    = os.getenv("PBASMT_PASS",   "")
AS400_MENU_OPTION = os.getenv("AS400_MENU_OPTION", "")   # e.g. "16-MP-14"
PBASMT_CHECK_PASS   = os.getenv("PBASMT_CHECK_PASS",   "")
PBASMT_SECTION_CODE = os.getenv("PBASMT_SECTION_CODE", "")
SKIP_LOGIN     = os.getenv("SKIP_LOGIN", "false").lower() == "true"

CONFIRM_MODE        = os.getenv("CONFIRM_MODE", "false").lower() == "true"
CONFIRM_HOST        = os.getenv("CONFIRM_HOST", "")          # e.g. "192.168.1.10:3070"
CONFIRM_TIMEOUT_SEC = int(os.getenv("CONFIRM_TIMEOUT_SEC", "120"))

# ponytail: calibrate all _ROW/_COL constants against the real terminal by calling
# read_screen() and counting chars before first production run. Positions are 1-based.

# DEQ05161 — observed from cursor "08/041" after typing "JPD2609-033" (11 chars):
#   INVOICE NO field starts at row 8, col 30  (41 - 11 = 30)
#   P/O NO field is at row 6, col 30 (cursor "06/030" on blank screen)
INV_FIELD_ROW = int(os.getenv("INV_FIELD_ROW", "8"))
INV_FIELD_COL = int(os.getenv("INV_FIELD_COL", "30"))

# List screen — OPT input column; ponytail: verify with read_screen() dump
LIST_OPT_COL  = int(os.getenv("LIST_OPT_COL",  "1"))

# DEQ05172 field positions — cursor lands at (11,12)=IQC NO on entry
# ponytail: calibrate _COL values via field_stops() log on first run
LOT_IQC_ROW,    LOT_IQC_COL    = int(os.getenv("LOT_IQC_ROW",   "11")), int(os.getenv("LOT_IQC_COL",   "12"))
MODEL_ROW,      MODEL_COL      = int(os.getenv("MODEL_ROW",     "12")), int(os.getenv("MODEL_COL",     "9"))
CUST_REV_ROW,   CUST_REV_COL   = int(os.getenv("CUST_REV_ROW",  "12")), int(os.getenv("CUST_REV_COL",  "32"))
VIS_QTY_ROW,    VIS_QTY_COL    = int(os.getenv("VIS_QTY_ROW",   "13")), int(os.getenv("VIS_QTY_COL",   "15"))
VIS_GOOD_ROW,   VIS_GOOD_COL   = int(os.getenv("VIS_GOOD_ROW",  "13")), int(os.getenv("VIS_GOOD_COL",  "39"))
VIS_NG_ROW,     VIS_NG_COL     = int(os.getenv("VIS_NG_ROW",    "13")), int(os.getenv("VIS_NG_COL",    "58"))
VISUAL_ROW,     VISUAL_COL     = int(os.getenv("VISUAL_ROW",    "14")), int(os.getenv("VISUAL_COL",    "31"))
DIM_QTY_ROW,    DIM_QTY_COL    = int(os.getenv("DIM_QTY_ROW",   "15")), int(os.getenv("DIM_QTY_COL",   "15"))
DIM_GOOD_ROW,   DIM_GOOD_COL   = int(os.getenv("DIM_GOOD_ROW",  "15")), int(os.getenv("DIM_GOOD_COL",  "39"))
DIM_NG_ROW,     DIM_NG_COL     = int(os.getenv("DIM_NG_ROW",    "15")), int(os.getenv("DIM_NG_COL",    "58"))
DIM_RESULT_ROW, DIM_RESULT_COL = int(os.getenv("DIM_RESULT_ROW","16")), int(os.getenv("DIM_RESULT_COL","31"))
SKIP_LOT_ROW,   SKIP_LOT_COL   = int(os.getenv("SKIP_LOT_ROW",  "17")), int(os.getenv("SKIP_LOT_COL",  "45"))
INSP_TIME_ROW,  INSP_TIME_COL  = int(os.getenv("INSP_TIME_ROW", "18")), int(os.getenv("INSP_TIME_COL", "23"))
INSP_OPR_ROW,   INSP_OPR_COL   = int(os.getenv("INSP_OPR_ROW",  "18")), int(os.getenv("INSP_OPR_COL",  "44"))
AQL_ROW,        AQL_COL        = int(os.getenv("AQL_ROW",       "18")), int(os.getenv("AQL_COL",       "68"))
OSA_NO_ROW,     OSA_NO_COL     = int(os.getenv("OSA_NO_ROW",    "19")), int(os.getenv("OSA_NO_COL",    "17"))
OSA_QTY_ROW,    OSA_QTY_COL    = int(os.getenv("OSA_QTY_ROW",   "19")), int(os.getenv("OSA_QTY_COL",   "47"))
REMARK_ROW,     REMARK_COL     = int(os.getenv("REMARK_ROW",    "20")), int(os.getenv("REMARK_COL",    "8"))

# ── EHLLAPI constants ────────────────────────────────────────────────────────
CONNECT_PS, DISCONNECT_PS, SEND_KEY = 1, 2, 3
COPY_PS              = 5
WAIT_PS              = 4
QUERY_CURSOR         = 7   # returns 1-based PS position in the length param
QUERY_SESSION_STATUS = 22
# ponytail: SET_CURSOR (func 40) returns rc=7 on this ehlapi32.dll — never use it.
# Navigation via Home+Tab (field_stops/goto_field) is the only working approach.

ENTER_KEY = "@E"   # AID key mnemonics for SEND_KEY
F1_KEY    = "@1"   # CMD1 — BACK / END
F3_KEY    = "@3"
F7_KEY    = "@7"   # CMD.7 — REFER IQC NO.
HOME_KEY  = "@0"   # move cursor to first input field
ERASE_EOF = "@F"   # erase from cursor to end of field
RESET_KEY = "@R"   # reset / clear input-inhibit

# ── EHLLAPI session ──────────────────────────────────────────────────────────
_call_fn      = None
_session_id   = None
_screen_dims  = (24, 80)   # default; queried on connect
_stops_cache: list | None = None   # field_stops() cache; cleared on every Enter


def _load_hllapi():
    if 8 * struct.calcsize("P") != 32:
        sys.exit("ERROR: needs Python 32-bit — ehlapi32.dll is 32-bit. "
                 "Run: <python32>\\python.exe rpa_iqc.py")
    if hasattr(os, "add_dll_directory") and os.path.isdir(DLL_DIR):
        os.add_dll_directory(DLL_DIR)
    for name in ("ehlapi32", "pcshll32"):
        for path in (os.path.join(DLL_DIR, name), name):
            try:
                dll = ctypes.WinDLL(path)
                if hasattr(dll, "hllapi"):
                    log.info("EHLLAPI loaded: %s", path)
                    return dll.hllapi
            except OSError:
                pass
    sys.exit("ERROR: cannot load ehlapi32/pcshll32 — is IBM PCOMM installed?")


def _make_call(hllapi_fn):
    def _call(func, data=b"", length=None):
        if length is None:
            length = len(data)
        buf = create_string_buffer(data if data else b"\x00", max(length, 1))
        f, ln, rc = c_int(func), c_int(length), c_int(0)
        hllapi_fn(byref(f), buf, byref(ln), byref(rc))
        return buf.raw[:ln.value], ln.value, rc.value
    return _call


def init_ehllapi():
    global _call_fn, _session_id, _screen_dims
    if _call_fn is None:
        _call_fn = _make_call(_load_hllapi())
    for s in ([EHLLAPI_SESSION] + [c for c in "ABCDEFGH" if c != EHLLAPI_SESSION]):
        _, _, rc = _call_fn(CONNECT_PS, s.encode(), 1)
        if rc == 0:
            _session_id = s
            data = s.encode() + b" " * 19
            raw, _, rc2 = _call_fn(QUERY_SESSION_STATUS, data, len(data))
            if rc2 == 0 and len(raw) >= 15:
                rows = struct.unpack_from("<H", raw, 11)[0]
                cols = struct.unpack_from("<H", raw, 13)[0]
                if 20 <= rows <= 27 and 80 <= cols <= 132:
                    _screen_dims = (rows, cols)
            log.info("EHLLAPI session=%s dims=%s", s, _screen_dims)
            return
        _call_fn(DISCONNECT_PS, s.encode(), 1)
    raise RuntimeError("cannot connect to any EHLLAPI session — open IBM PCOMM first")


def _c(func, data=b"", length=None):
    """Low-level call with lazy init."""
    if _call_fn is None:
        init_ehllapi()
    return _call_fn(func, data, length)


def read_screen() -> str:
    rows, cols = _screen_dims
    size = rows * cols
    raw, _, rc = _c(COPY_PS, b"\x00" * size, size)
    if rc not in (0, 1):
        log.warning("COPY_PS rc=%d", rc)
    return raw.decode("latin-1", "replace")


def send_key(text: str, _retries: int = 3) -> int:
    """Send text + AID mnemonics. Auto-recovers from rc=4/5 (busy/input-inhibit)."""
    enc = text.encode("latin-1", "replace")
    _, _, rc = _c(SEND_KEY, enc, len(enc))
    if rc == 0:
        return 0
    if rc in (4, 5) and _retries > 0:
        _c(SEND_KEY, RESET_KEY.encode(), len(RESET_KEY))   # clear inhibit
        time.sleep(0.3)
        _c(WAIT_PS, b"", 0)
        time.sleep(0.3)
        return send_key(text, _retries - 1)
    log.warning("SEND_KEY %r rc=%d", text, rc)
    return rc


def query_cursor() -> tuple[int, int]:
    """Return (row, col) 1-based of current host cursor via func 7 (works on this DLL)."""
    _, pos, _ = _c(QUERY_CURSOR, b"", 0)
    _, cols = _screen_dims
    p = pos or 1
    return (p - 1) // cols + 1, (p - 1) % cols + 1


def field_stops(max_fields: int = 120) -> list[tuple[int, int]]:
    """[(row,col)] of every input field on the current screen via Home+Tab enumeration.
    Cached per screen — cleared on press_enter() when screen transitions."""
    global _stops_cache
    if _stops_cache is not None:
        return _stops_cache
    send_key(HOME_KEY)
    first = query_cursor()
    stops = [first]
    for _ in range(max_fields):
        send_key("@T")
        cur = query_cursor()
        if cur == first:
            break
        stops.append(cur)
    _stops_cache = stops
    log.debug("field_stops: %d fields — %s", len(stops), stops)
    return stops


def goto_field(row: int, col: int) -> tuple[int, int]:
    """Navigate to the input field nearest (row, col) using Home+Tab.
    Returns actual (row, col) landed — may differ if no field exists at exact target."""
    stops = field_stops()
    same_row = [s for s in stops if s[0] == row] or stops
    target = min(same_row, key=lambda s: (abs(s[0] - row), abs(s[1] - col)))
    idx = stops.index(target)
    send_key(HOME_KEY)
    for _ in range(idx):
        send_key("@T")
    return query_cursor()


def type_at(row: int, col: int, value: str):
    """Navigate to field at (row, col) via Home+Tab, erase existing value, type new value."""
    landed = goto_field(row, col)
    log.debug("[TYPE_AT] target=(%d,%d) landed=(%d,%d) value=%r", row, col, *landed, value)
    send_key(ERASE_EOF)
    time.sleep(0.05)
    send_key(str(value))
    time.sleep(0.1)


def press_enter(wait: float = 1.0):
    global _stops_cache
    _stops_cache = None   # screen changes after Enter — next type_at re-enumerates fields
    send_key(ENTER_KEY)
    time.sleep(wait)


def find_row_with(ps: str, keyword: str):
    """Return 1-based row containing keyword, or None."""
    _, cols = _screen_dims
    pos = ps.upper().find(keyword.upper())
    return (pos // cols + 1) if pos >= 0 else None


def wait_screen(keyword: str, timeout: int = 15, label: str = "") -> str:
    """Poll until keyword appears in PS. Returns PS text."""
    for _ in range(timeout * 2):
        ps = read_screen()
        if keyword.upper() in ps.upper():
            return ps
        time.sleep(0.5)
    ps = read_screen()
    raise TimeoutError(f"timeout waiting for {label or keyword!r}")


# ── DB ────────────────────────────────────────────────────────────────────────
_CONN_STR = (
    "DRIVER={ODBC Driver 17 for SQL Server};"
    f"SERVER={DB_SERVER};DATABASE={DB_NAME};"
    f"UID={DB_USER};PWD={DB_PASSWORD}"
)


def _db():
    return pyodbc.connect(_CONN_STR, autocommit=False)


_WH_CONN_STR = (
    "DRIVER={ODBC Driver 17 for SQL Server};"
    f"SERVER={DB_SERVER};DATABASE={WH_DB_NAME};"
    f"UID={DB_USER};PWD={DB_PASSWORD}"
)


def _wh_db():
    return pyodbc.connect(_WH_CONN_STR, autocommit=False)


def update_warehouse_inbound(invoice_no: str, item_no: str):
    """Best-effort: mark exact inbound_task row IQC_COMPLETE. Logs on failure, never raises."""
    try:
        with _wh_db() as conn:
            rows = conn.execute(
                "UPDATE inbound_task SET status='IQC_COMPLETE' "
                "WHERE invoice=? AND part=?",
                invoice_no, item_no
            ).rowcount
            conn.commit()
        log.info("[WH] inbound_task updated %d row(s) for %s / %s", rows, invoice_no, item_no)
    except Exception as e:
        log.warning("[WH] warehouse update failed for %s / %s — %s", invoice_no, item_no, e)


def ensure_table():
    with _db() as conn:
        conn.execute("""
            IF NOT EXISTS (SELECT * FROM sysobjects WHERE name='iqc_result' AND xtype='U')
            CREATE TABLE iqc_result (
                id                  INT IDENTITY PRIMARY KEY,
                task_id             NVARCHAR(50)  NOT NULL,
                invoiceNo           NVARCHAR(50)  NOT NULL,
                partNo              NVARCHAR(50)  NULL,
                partName            NVARCHAR(100) NULL,
                item_spec           NVARCHAR(100) NULL,
                item_draw           NVARCHAR(100) NULL,
                rev                 NVARCHAR(20)  NULL,
                lotNo               NVARCHAR(50)  NULL,
                lotIqc              NVARCHAR(50)  NULL,
                visualQty           INT           NULL,
                visualGoodQty       INT           NULL,
                visualNgQty         INT           NULL,
                visualResult        NVARCHAR(1)   NULL,
                dimQty              INT           NULL,
                dimGoodQty          INT           NULL,
                dimNgQty            INT           NULL,
                dimResult           NVARCHAR(1)   NULL,
                samplingType        NVARCHAR(20)  NULL,
                skipLotNo           NVARCHAR(50)  NULL,
                inspectionTime      NVARCHAR(20)  NULL,
                inspectionOperator  NVARCHAR(100) NULL,
                aql                 NVARCHAR(20)  NULL,
                osaNo               NVARCHAR(50)  NULL,
                osaQty              INT           NULL,
                remark              NVARCHAR(MAX) NULL,
                error               NVARCHAR(MAX) NULL,
                status              NVARCHAR(20)  NOT NULL DEFAULT 'WAITING_RPA',
                judgment            NVARCHAR(10)  NULL,
                completedAt         DATETIME2     NULL
            )
        """)
        # Migrate existing table — add columns if absent
        for col, defn in [
            ("status",         "NVARCHAR(20) NOT NULL DEFAULT 'WAITING_RPA'"),
            ("judgment",       "NVARCHAR(10) NULL"),
            ("osaQty",         "INT NULL"),
            ("osaNo",          "NVARCHAR(50) NULL"),
            ("inspectionTime", "NVARCHAR(20) NULL"),
        ]:
            conn.execute(
                f"IF NOT EXISTS (SELECT 1 FROM sys.columns "
                f"WHERE object_id=OBJECT_ID('iqc_result') AND name='{col}') "
                f"ALTER TABLE iqc_result ADD {col} {defn}"
            )
        # Task.status — written by RPA after completion (PASS/REJECT/FAILED)
        conn.execute(
            "IF NOT EXISTS (SELECT 1 FROM sys.columns "
            "WHERE object_id=OBJECT_ID('task') AND name='status') "
            "ALTER TABLE task ADD status NVARCHAR(10) NULL"
        )
        conn.commit()
    log.info("DB tables ready (IQC_DB)")


def reset_schema():
    """Drop and recreate iqc_result. Use once after schema changes."""
    with _db() as conn:
        conn.execute("IF OBJECT_ID('iqc_result','U') IS NOT NULL DROP TABLE iqc_result")
        conn.commit()
    ensure_table()
    log.info("schema reset complete")


def fetch_pending():
    with _db() as conn:
        rows = conn.execute(
            "SELECT t.id, t.invoice, t.part, t.item_spec, t.item_draw, t.rev, t.lotNo, "
            "       r.lotIqc, r.visualQty, r.visualGoodQty, r.visualNgQty, r.visualResult, "
            "       r.dimQty, r.dimGoodQty, r.dimNgQty, r.dimResult, "
            "       r.skipLotNo, r.inspectionTime, r.inspectionOperator, r.aql, r.osaNo, r.osaQty, r.remark, "
            "       r.judgment "
            "FROM task t "
            "JOIN iqc_result r ON r.invoiceNo = t.invoice AND r.partNo = t.part AND r.status = 'WAITING_RPA' "
            "ORDER BY t.createdAt"
        ).fetchall()
    return [{
        "id":                 r[0],
        "INVOICE_NO":         r[1] or "",
        "ITEM_NO":            r[2] or "",
        "ITEM_SPEC":          r[3] or "",
        "ITEM_DRAW":          r[4] or "",
        "REV":                r[5] or "",
        "MATLOT":             r[6] or "",
        "LOT_IQC":            r[7] or "",
        "VISUAL_QTY":         r[8],
        "VISUAL_GOOD_QTY":    r[9],
        "VISUAL_NG_QTY":      r[10],
        "VISUAL_RESULT":      r[11] or "A",
        "DIM_QTY":            r[12],
        "DIM_GOOD_QTY":       r[13],
        "DIM_NG_QTY":         r[14],
        "DIM_RESULT":         r[15] or "A",
        "SKIP_LOT_NO":        r[16] or "",
        "INSPECTION_TIME":    r[17],
        "INSPECTION_OPERATOR":r[18] or "",
        "AQL_LEVEL":          r[19] or "",
        "OSA_NO":             r[20] or "",
        "OSA_QTY":            r[21],
        "REMARK":             r[22] or "",
        "JUDGMENT":           r[23] or "",
    } for r in rows]


def mark_processing(row_id: str):
    with _db() as conn:
        conn.execute(
            "UPDATE task SET iqcStatus='IQC_PROCESSING', updatedAt=GETUTCDATE() WHERE id=?",
            row_id
        )
        conn.commit()


def complete_iqc_result(invoice_no: str, item_no: str, error: str = None, judgment: str = None):
    """Mark iqc_result as completed and propagate judgment → Task.status. Matched by invoice+part."""
    final_status = "FAILED" if error else (judgment if judgment in ("PASS", "REJECT") else "COMPLETE")
    with _db() as conn:
        conn.execute(
            "UPDATE iqc_result SET completedAt=GETUTCDATE(), error=?, status=? "
            "WHERE invoiceNo=? AND partNo=? AND status='WAITING_RPA'",
            error, final_status, invoice_no, item_no
        )
        conn.execute(
            "UPDATE task SET status=?, updatedAt=GETUTCDATE() WHERE invoice=? AND part=?",
            final_status, invoice_no, item_no
        )
        conn.commit()


def mark_done(row_id: str, status: str, invoice_no: str = None):
    with _db() as conn:
        conn.execute(
            "UPDATE task SET iqcStatus=?, updatedAt=GETUTCDATE() WHERE id=?",
            status, row_id
        )
        if status == "IQC_COMPLETE" and invoice_no:
            conn.execute(
                "UPDATE task SET iqcStatus='IQC_COMPLETE', updatedAt=GETUTCDATE() "
                "WHERE invoice=? AND iqcStatus='IQC_WAITING'",
                invoice_no
            )
        conn.commit()


def mark_awaiting_confirm(row_id: int, screen_text: str):
    with _db() as conn:
        conn.execute(
            "UPDATE task SET iqcStatus='AWAITING_CONFIRM', updatedAt=GETUTCDATE() WHERE id=?",
            row_id
        )
        conn.commit()
    log.info("AWAITING_CONFIRM id=%d", row_id)


def get_queue_status(row_id: int) -> str:
    with _db() as conn:
        row = conn.execute("SELECT iqcStatus FROM task WHERE id=?", row_id).fetchone()
    return row[0] if row else "FAILED"


def capture_screen_image() -> str:
    """Grab a screenshot and return as base64 PNG string. Returns '' if PIL unavailable."""
    try:
        from PIL import ImageGrab
        from io import BytesIO
        img = ImageGrab.grab()
        img.thumbnail((1280, 800))
        buf = BytesIO()
        img.save(buf, format='PNG', optimize=True)
        return base64.b64encode(buf.getvalue()).decode()
    except Exception as e:
        log.debug("screenshot skipped: %s", e)
        return ''


def send_confirm_request(record: dict, screen_text: str):
    """POST record + screen text to the IQC web site for operator confirmation modal."""
    if not CONFIRM_HOST:
        log.warning("CONFIRM_HOST not set — web notification skipped")
        return
    url = f"http://{CONFIRM_HOST}/api/iqc/confirm-request"
    body = json.dumps({
        "id":             record["id"],
        "invoice_no":     record["INVOICE_NO"],
        "item_no":        record["ITEM_NO"],
        "visual_result":  record["VISUAL_RESULT"],
        "dim_result":     record["DIM_RESULT"],
        "screen_text":    screen_text,
        "screen_capture": capture_screen_image(),
    }).encode()
    req = urllib.request.Request(url, data=body, headers={"Content-Type": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=10) as resp:
            log.info("confirm request sent → HTTP %d", resp.status)
    except Exception as e:
        log.warning("confirm request failed: %s — continuing with DB poll", e)


# ── Login screens (same PBASMT flow as original) ────────────────────────────

def ensure_signed_in():
    if SKIP_LOGIN:
        log.info("SKIP_LOGIN=true — assuming already at DEQ05161")
        return
    ps = read_screen()
    if "Sign On" in ps or "SIGN ON" in ps.upper():
        _do_signon()
    ps = read_screen()
    if "USER ID" in ps.upper():
        _do_pbasmt_login()
    if AS400_MENU_OPTION:
        _navigate_menu()
    ps = read_screen()
    if "PASSWORD CHECK" in ps.upper():
        _do_password_check()


def _do_signon():
    if not AS400_USER or not AS400_PASS:
        log.warning("AS400_USER/PASS not set — skipping signon")
        return
    log.info("[SIGNON] logging in as %s", AS400_USER)
    send_key(AS400_USER + "@T" + AS400_PASS + ENTER_KEY)
    time.sleep(1.5)
    press_enter(0.5)


def _do_pbasmt_login():
    if not PBASMT_USER or not PBASMT_PASS:
        log.warning("PBASMT_USER/PASS not set — skipping app login")
        return
    log.info("[PBASMT] app login as %s", PBASMT_USER)
    send_key(PBASMT_USER + "@T" + PBASMT_PASS + ENTER_KEY)
    time.sleep(1.5)
    press_enter(0.5)


def _navigate_menu():
    for step in AS400_MENU_OPTION.split("-"):
        log.info("[MENU] %s", step)
        send_key(step + ENTER_KEY)
        time.sleep(0.5)
    time.sleep(1.0)


def _do_password_check():
    if not PBASMT_CHECK_PASS:
        log.warning("PBASMT_CHECK_PASS not set — skipping password check screen")
        return
    log.info("[PWCHECK] entering password")
    val = PBASMT_CHECK_PASS
    if PBASMT_SECTION_CODE:
        val += "@T" + PBASMT_SECTION_CODE
    send_key(val + ENTER_KEY)
    time.sleep(1.5)


# ── IQC Screen handlers ──────────────────────────────────────────────────────

def screen_deq05161_input_invoice(invoice_no: str):
    """DEQ05161 — type INVOICE_NO at the INVOICE NO. field → Enter."""
    wait_screen("MATERIAL FOR IQC", label="DEQ05161")
    log.info("[DEQ05161] invoice=%s", invoice_no)
    type_at(INV_FIELD_ROW, INV_FIELD_COL, invoice_no)
    press_enter(1.0)

    # Dismiss "TIME STARTING AT" timestamp popup if it appears
    ps = read_screen()
    if "TIME STARTING AT" in ps.upper():
        log.info("[DEQ05161] dismissing TIME STARTING AT popup")
        press_enter(1.0)


def screen_deq05162_select_item(item_no: str, invoice_no: str):
    """DEQ05162 (SELECT TO ENTRY list) — find row with both ITEM_NO and INVOICE_NO, type X → Enter.
    Same ITEM_NO can appear on multiple rows (different invoices) so both must match.
    """
    ps = wait_screen("SELECT TO ENTRY", label="DEQ05162")
    _, cols = _screen_dims
    rows_text = [ps[i * cols:(i + 1) * cols] for i in range(_screen_dims[0])]

    # Find rows containing item_no, then pick the one that also has invoice_no
    inv_suffix = invoice_no.upper().split("-")[-1]  # match trailing part e.g. "0397" from "NMB-0397"
    matches = [
        i + 1 for i, row in enumerate(rows_text)
        if item_no.upper() in row.upper() and inv_suffix in row.upper()
    ]
    if not matches:
        # Fallback: item_no only (warn — may pick wrong row if duplicates)
        matches = [i + 1 for i, row in enumerate(rows_text) if item_no.upper() in row.upper()]
        if not matches:
            log.error("[DEQ05162] screen dump:\n%s", "\n".join(rows_text))
            raise ValueError(f"ITEM_NO {item_no!r} / INVOICE_NO {invoice_no!r} not found on list screen")
        log.warning("[DEQ05162] invoice suffix %r not found on same row — using item_no match only (row %d)", inv_suffix, matches[0])
    if len(matches) > 1:
        log.warning("[DEQ05162] %d rows match item+invoice — picking first (row %d)", len(matches), matches[0])

    row_num = matches[0]
    log.info("[DEQ05162] item %s invoice %s at row %d — selecting X", item_no, invoice_no, row_num)
    type_at(row_num, LIST_OPT_COL, "X")
    press_enter(1.5)


def screen_deq05171_verify(record: dict):
    """DEQ05171 — verify screen, press Enter to proceed to DEQ05172."""
    ps = wait_screen("INSP.DATE", label="DEQ05171")
    item = record["ITEM_NO"]
    if item and item.upper() not in ps.upper():
        log.warning("[DEQ05171] ITEM_NO %s not visible — proceeding anyway", item)
    log.info("[DEQ05171] verified — Enter")
    press_enter(1.0)


def screen_deq05172_enter_result(record: dict):
    """DEQ05172 — fill all inspection result fields from iqc_result payload.
    CONFIRM_MODE: send modal to web site, poll DB for operator decision, then Enter.
    """
    wait_screen("VISUAL RESULT", label="DEQ05172")
    log.info("[DEQ05172] invoice=%s item=%s visual=%s dim=%s",
             record["INVOICE_NO"], record["ITEM_NO"], record["VISUAL_RESULT"], record["DIM_RESULT"])

    if record["LOT_IQC"]:
        type_at(LOT_IQC_ROW,   LOT_IQC_COL,   record["LOT_IQC"])
    if record["ITEM_DRAW"]:
        type_at(MODEL_ROW,     MODEL_COL,      record["ITEM_DRAW"])
    if record["REV"]:
        type_at(CUST_REV_ROW,  CUST_REV_COL,  record["REV"])
    if record["VISUAL_QTY"] is not None:
        type_at(VIS_QTY_ROW,   VIS_QTY_COL,   record["VISUAL_QTY"])
    if record["VISUAL_GOOD_QTY"] is not None:
        type_at(VIS_GOOD_ROW,  VIS_GOOD_COL,  record["VISUAL_GOOD_QTY"])
    if record["VISUAL_NG_QTY"] is not None:
        type_at(VIS_NG_ROW,    VIS_NG_COL,    record["VISUAL_NG_QTY"])
    type_at(VISUAL_ROW,        VISUAL_COL,    record["VISUAL_RESULT"])
    if record["DIM_QTY"] is not None:
        type_at(DIM_QTY_ROW,   DIM_QTY_COL,   record["DIM_QTY"])
    if record["DIM_GOOD_QTY"] is not None:
        type_at(DIM_GOOD_ROW,  DIM_GOOD_COL,  record["DIM_GOOD_QTY"])
    if record["DIM_NG_QTY"] is not None:
        type_at(DIM_NG_ROW,    DIM_NG_COL,    record["DIM_NG_QTY"])
    type_at(DIM_RESULT_ROW,    DIM_RESULT_COL, record["DIM_RESULT"])
    if record["SKIP_LOT_NO"]:
        type_at(SKIP_LOT_ROW,  SKIP_LOT_COL,  record["SKIP_LOT_NO"])
    if record["INSPECTION_TIME"]:
        type_at(INSP_TIME_ROW, INSP_TIME_COL, record["INSPECTION_TIME"])
    if record["INSPECTION_OPERATOR"]:
        type_at(INSP_OPR_ROW,  INSP_OPR_COL,  record["INSPECTION_OPERATOR"])
    if record["AQL_LEVEL"]:
        type_at(AQL_ROW,       AQL_COL,       record["AQL_LEVEL"])
    if record["OSA_NO"]:
        type_at(OSA_NO_ROW,    OSA_NO_COL,    record["OSA_NO"])
    if record["OSA_QTY"] is not None:
        type_at(OSA_QTY_ROW,   OSA_QTY_COL,   record["OSA_QTY"])
    if record["REMARK"]:
        type_at(REMARK_ROW,    REMARK_COL,    record["REMARK"])

    if not CONFIRM_MODE:
        press_enter(1.5)
        return

    # Read filled screen, notify web site, wait for operator
    screen_text = read_screen()
    mark_awaiting_confirm(record["id"], screen_text)   # DB first — web polls after
    send_confirm_request(record, screen_text)

    deadline = time.time() + CONFIRM_TIMEOUT_SEC
    log.info("[DEQ05172] CONFIRM_MODE — waiting for operator (timeout %ds)", CONFIRM_TIMEOUT_SEC)
    while time.time() < deadline:
        status = get_queue_status(record["id"])
        if status == "CONFIRMED":
            press_enter(1.5)
            log.info("[DEQ05172] operator confirmed → Enter (CHECK)")
            return
        if status == "REJECTED":
            send_key(F1_KEY)   # CMD1 - BACK
            time.sleep(1.0)
            raise ValueError("operator rejected — record stays FAILED")
        time.sleep(3)

    send_key(F1_KEY)
    time.sleep(1.0)
    raise TimeoutError(f"confirm timeout after {CONFIRM_TIMEOUT_SEC}s — no operator response")


def input_to_as400(record: dict):
    """Full 4-screen flow for one IQC record."""
    if not record["INVOICE_NO"]:
        raise ValueError("record missing INVOICE_NO")
    if not record["ITEM_NO"]:
        raise ValueError("record missing ITEM_NO")
    screen_deq05161_input_invoice(record["INVOICE_NO"])
    screen_deq05162_select_item(record["ITEM_NO"], record["INVOICE_NO"])
    screen_deq05171_verify(record)
    screen_deq05172_enter_result(record)
    log.info("done: invoice=%s item=%s", record["INVOICE_NO"], record["ITEM_NO"])


# ── Main loop ────────────────────────────────────────────────────────────────

def process_record(record: dict):
    mark_processing(record["id"])
    try:
        input_to_as400(record)
        complete_iqc_result(record["INVOICE_NO"], record["ITEM_NO"], judgment=record["JUDGMENT"])
        mark_done(record["id"], "IQC_COMPLETE", invoice_no=record["INVOICE_NO"])
        update_warehouse_inbound(record["INVOICE_NO"], record["ITEM_NO"])
        log.info("IQC_COMPLETE: %s / %s", record["INVOICE_NO"], record["ITEM_NO"])
    except Exception as e:
        log.error("ERROR: %s / %s — %s", record["INVOICE_NO"], record["ITEM_NO"], e)
        complete_iqc_result(record["INVOICE_NO"], record["ITEM_NO"], error=str(e))
        mark_done(record["id"], "FAILED")
        ctypes.windll.user32.MessageBoxW(
            0,
            f"INVOICE: {record['INVOICE_NO']}  ITEM: {record['ITEM_NO']}\n\n{e}\n\nRecord marked FAILED.",
            "IQC RPA — Error",
            0x10,
        )


def poll():
    pending = fetch_pending()
    if not pending:
        with _db() as conn:
            n_task   = conn.execute("SELECT COUNT(*) FROM task WHERE iqcStatus='IQC_WAITING'").fetchone()[0]
            n_result = conn.execute("SELECT COUNT(*) FROM iqc_result WHERE status='WAITING_RPA'").fetchone()[0]
        log.debug("no pending records — IQC_WAITING tasks=%d  WAITING_RPA iqc_result=%d", n_task, n_result)
        return
    log.info("%d pending", len(pending))
    for record in pending:
        process_record(record)


def purge_iqc_data():
    """Delete all iqc_result rows; leaves task table intact."""
    with _db() as conn:
        conn.execute("DELETE FROM iqc_result")
        conn.commit()
    log.info("purge complete — iqc_result cleared")


def main():
    if "--reset-schema" in sys.argv:
        reset_schema()
        return
    if "--purge" in sys.argv:
        purge_iqc_data()
        return
    init_ehllapi()
    ensure_table()
    ensure_signed_in()
    log.info("polling every %ds — Ctrl+C to stop", POLL_INTERVAL)
    while True:
        try:
            poll()
        except KeyboardInterrupt:
            log.info("stopped")
            break
        except Exception as e:
            log.error("poll error: %s", e)
        time.sleep(POLL_INTERVAL)


if __name__ == "__main__":
    main()
