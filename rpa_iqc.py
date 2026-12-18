"""
IQC RPA — EHLLAPI (no OCR)
Polls iqc_queue from MSSQL, drives DEQ05161 → DEQ05162 → DEQ05171 → DEQ05172

⚠  Needs Python 32-bit — ehlapi32.dll is 32-bit only
   Run: C:/path/to/python32/python.exe rpa_iqc.py

Flow per record:
  1. DEQ05161  — type INVOICE_NO at INVOICE NO field → Enter
  2. DEQ05162  — find row with ITEM_NO → type X → Enter  (SELECT TO ENTRY list)
  3. DEQ05171  — verify, Enter
  4. DEQ05172  — fill every result field, flip task.iqcStatus → AWAITING_CONFIRM
                  with the AS400 screen text saved to task.screenText, then poll the
                  DB until the web app writes CONFIRMED (Enter) or REJECTED (F1 back).

Confirmation is DB-only — RPA and the IQC web app live on different networks, so they
never HTTP each other. This mirrors ../AS400-newgen/rpa-receive's DTN07122 handshake.

AS400 open/access layer mirrors ../AS400-newgen/rpa-receive:
  - uses ehllapi.Session (connect_any over A–H)
  - launch_terminal() opens PC5250 from PCOMM_EXE (.lnk or .exe) if session not ready
  - main loop retries connect_session() each poll cycle; Windows popup on session loss
"""
import os, sys, struct, ctypes, time, logging, threading, subprocess, pyodbc
from dotenv import load_dotenv

# Fail fast if Python is not 32-bit — ehlapi32.dll is 32-bit and will never load otherwise.
# Pop a message box so run.bat shows a visible reason, then exit; retrying can't help.
if 8 * struct.calcsize("P") != 32:
    _msg = (f"IQC RPA ต้องรันด้วย Python 32-bit (ehlapi32.dll เป็น 32-bit)\n"
            f"ตอนนี้เป็น {8 * struct.calcsize('P')}-bit — {sys.executable}\n\n"
            "แก้: ใช้ run.bat (pin ไว้ที่ C:\\Python311-32\\python.exe) "
            "หรือเรียก C:\\Python311-32\\python.exe rpa_iqc.py โดยตรง")
    try:
        ctypes.windll.user32.MessageBoxW(0, _msg, "IQC RPA — Wrong Python", 0x10)
    except Exception:
        pass
    sys.stderr.write(_msg + "\n")
    sys.exit(1)

import ehllapi

_base = os.path.dirname(sys.executable if getattr(sys, "frozen", False) else os.path.abspath(__file__))
load_dotenv(os.path.join(_base, ".env"), override=True)


def _read_version() -> str:
    # Bundled VERSION file sits next to the EXE (frozen) or the .py (dev)
    for root in (_base, os.path.dirname(os.path.abspath(__file__))):
        p = os.path.join(root, "VERSION")
        if os.path.isfile(p):
            try:
                return open(p, encoding="utf-8").read().strip() or "0.0.0"
            except Exception:
                pass
    return "0.0.0"


__version__ = _read_version()

LOG_PATH = os.path.join(_base, "run.log")
_root = logging.getLogger()
_root.setLevel(logging.DEBUG)
_fmt = logging.Formatter("%(asctime)s %(levelname)s %(message)s")
# stream to console (dev) + file (background / tray mode)
_sh = logging.StreamHandler()
_sh.setFormatter(_fmt)
_root.addHandler(_sh)
try:
    _fh = logging.FileHandler(LOG_PATH, mode="a", encoding="utf-8")
    _fh.setFormatter(_fmt)
    _root.addHandler(_fh)
except Exception:
    pass
log = logging.getLogger("rpa-iqc")

# Friendly status pump — fed by status() below; wired to TrayApp.push in main()
_STATUS_SINK = None   # type: ignore[assignment]
_NOTIFY_SINK = None   # type: ignore[assignment]


def status(msg: str, level: int = logging.INFO):
    """Log a friendly, human-readable line and mirror it to the tray status window."""
    log.log(level, msg)
    if _STATUS_SINK is not None:
        try:
            _STATUS_SINK(msg)
        except Exception:
            pass


def notify(msg: str, title: str | None = None):
    """Pop a Windows tray-balloon notification (non-blocking). No-op in --no-tray mode."""
    if _NOTIFY_SINK is not None:
        try:
            _NOTIFY_SINK(msg, title)
        except Exception:
            pass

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

# PC5250 terminal launch — same pattern as rpa-receive
PCOMM_EXE        = os.getenv("PCOMM_EXE", r"C:\Program Files (x86)\IBM\Client Access\Emulator\pcsws.exe")
PCOMM_WS         = os.getenv("PCOMM_WS", "")   # .ws profile path (เว้นว่าง = ไม่ส่ง arg)
PCOMM_ARGS       = os.getenv("PCOMM_ARGS", "").split()
PCOMM_START_WAIT = int(os.getenv("PCOMM_START_WAIT", "15"))
WAIT_TIMEOUT     = float(os.getenv("WAIT_TIMEOUT", "15"))

# Operator must confirm every DEQ05172 submit via DB (mirrors rpa-receive's DTN07122 flow).
# RPA and web app live on different networks, so they never HTTP each other — the web app
# polls task.iqcStatus='AWAITING_CONFIRM' and writes CONFIRMED/REJECTED back.
CONFIRM_TIMEOUT_SEC = int(os.getenv("CONFIRM_TIMEOUT_SEC", "120"))

# ponytail: calibrate all _ROW/_COL constants against the real terminal by calling
# SS.read() and counting chars before first production run. Positions are 1-based.

# DEQ05161 — observed from cursor "08/041" after typing "JPD2609-033" (11 chars):
#   INVOICE NO field starts at row 8, col 30  (41 - 11 = 30)
#   P/O NO field is at row 6, col 30 (cursor "06/030" on blank screen)
INV_FIELD_ROW = int(os.getenv("INV_FIELD_ROW", "8"))
INV_FIELD_COL = int(os.getenv("INV_FIELD_COL", "30"))

# List screen — OPT input column; ponytail: verify with SS.read() dump
LIST_OPT_COL  = int(os.getenv("LIST_OPT_COL",  "1"))

# DEQ05172 field positions — cursor lands at (11,12)=IQC NO on entry
# ponytail: calibrate _COL values via SS.field_stops() log on first run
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

# ── AID key mnemonics (for SS.send) ──────────────────────────────────────────
ENTER_KEY = "@E"
F1_KEY    = "@1"   # CMD1 — BACK / END
F3_KEY    = "@3"
F7_KEY    = "@7"   # CMD.7 — REFER IQC NO.
HOME_KEY  = "@0"
ERASE_EOF = "@F"
RESET_KEY = "@R"

# ── EHLLAPI session (global — mirrors rpa-receive) ───────────────────────────
SS: ehllapi.Session | None = None
_last_sid: str | None = None
_session_lost = False
_SESSION_ALERT_TITLE = "IQC RPA — Session Lost"

# Tray wiring — set by main(). stop_event ends the polling loop; pause_event
# makes the loop skip work without exiting (menu → Pause/Resume).
STOP_EVENT = threading.Event()
PAUSE_EVENT = threading.Event()


def _session_alert_worker(msg: str):
    ctypes.windll.user32.MessageBoxW(0, msg, _SESSION_ALERT_TITLE, 0x40010)  # MB_OK|MB_ICONERROR|MB_TOPMOST


def _notify_session_lost(reason: str = ""):
    global _session_lost
    if _session_lost:
        return
    _session_lost = True
    status("⚠ AS400 session lost — waiting for reconnect…", level=logging.WARNING)
    msg = (f"AS400 session disconnected หรือยังไม่ได้เปิด\n{reason}\n\n"
           "โปรแกรมกำลังรอ reconnect อัตโนมัติ...")
    threading.Thread(target=_session_alert_worker, args=(msg,), daemon=True).start()


def _notify_session_ok():
    global _session_lost
    if not _session_lost:
        return
    _session_lost = False
    status("✓ AS400 session reconnected")
    hwnd = ctypes.windll.user32.FindWindowW(None, _SESSION_ALERT_TITLE)
    if hwnd:
        ctypes.windll.user32.PostMessageW(hwnd, 0x10, 0, 0)  # WM_CLOSE
    try:
        ctypes.windll.user32.MessageBoxTimeoutW(
            0, "AS400 session reconnected — กำลัง continue...",
            "IQC RPA — Reconnected", 0x40040, 0, 3000)
    except Exception:
        pass


_connect_fail_logged = False   # throttle: log the rc dump once per down-streak


def connect_session() -> bool:
    """Return True if EHLLAPI short session can be reached. Logs once per state change."""
    global SS, _last_sid, _connect_fail_logged
    if SS is None:
        try:
            SS = ehllapi.Session(dll_dir=DLL_DIR)
            log.info("EHLLAPI dll: %s", SS.dll_path)
        except ehllapi.EHLLAPIError as e:
            log.error("EHLLAPI init failed: %s", e)
            return False
    try:
        sid = SS.connect_any(prefer=EHLLAPI_SESSION)
        if sid != _last_sid:
            log.info("EHLLAPI session '%s' connected (%dx%d)", sid, SS.rows, SS.cols)
            _last_sid = sid
            _connect_fail_logged = False
        return True
    except ehllapi.EHLLAPIError as e:
        if _last_sid is not None:
            log.warning("EHLLAPI session lost: %s", e)
            _last_sid = None
            _connect_fail_logged = False
        if not _connect_fail_logged:
            log.warning("EHLLAPI connect failed — %s", e)
            log.warning("ตรวจ: (1) pcsws.exe รันอยู่จริง  (2) .ws ตั้ง Short Name = A/B/.../H  "
                        "(3) ไม่มีโปรเซสอื่นถือ session อยู่")
            _connect_fail_logged = True
        return False


def launch_terminal():
    """Open PC5250 if no EHLLAPI session is reachable yet — no-op when already connected."""
    if connect_session():
        return
    if not os.path.exists(PCOMM_EXE):
        log.error("ไม่พบ PCOMM_EXE=%s — เปิด PC5250 เองก่อนรัน", PCOMM_EXE)
        return
    # .exe → Popen (รองรับ PCOMM_WS ตามหลังเพื่อหลีกเลี่ยง file-assoc ที่อาจเสีย)
    # .lnk/.ws/.hod → os.startfile ให้ Windows จัดการ
    if PCOMM_EXE.lower().endswith(".exe"):
        cmd = [PCOMM_EXE]
        if PCOMM_WS:
            cmd.append(PCOMM_WS)   # ส่งเป็น element แยก — path มีช่องว่างได้
        cmd += PCOMM_ARGS
        log.info("เปิด PC5250: %s", cmd)
        subprocess.Popen(cmd)
    else:
        log.info("เปิด PC5250: %s", PCOMM_EXE)
        os.startfile(PCOMM_EXE)
    for _ in range(PCOMM_START_WAIT * 2):
        time.sleep(0.5)
        if connect_session():
            log.info("PC5250 พร้อม — session '%s'", SS.psid)
            return
    log.warning("รอ PC5250 %ds แต่ EHLLAPI session ยังไม่พร้อม", PCOMM_START_WAIT)


# ── Thin wrappers over SS for the IQC screen handlers ────────────────────────

def read_screen() -> str:
    return SS.read()


def send_key(text: str) -> int:
    try:
        SS.send(text)
        return 0
    except ehllapi.EHLLAPIError as e:
        log.warning("SEND_KEY %r failed: %s", text, e)
        return 5


def type_at(row: int, col: int, value: str):
    """Navigate to field at (row, col) via Home+Tab (Session.goto), erase EOF, type value."""
    landed = SS.goto(row, col)
    log.debug("[TYPE_AT] target=(%d,%d) landed=(%d,%d) value=%r", row, col, *landed, value)
    SS.send(ERASE_EOF)
    time.sleep(0.05)
    SS.send(str(value))
    time.sleep(0.1)


def press_enter(wait: float = 1.0):
    SS.enter()
    time.sleep(wait)


def wait_screen(keyword: str, timeout: int = 15, label: str = "") -> str:
    if not SS.wait_for(keyword, timeout=timeout):
        raise TimeoutError(f"timeout waiting for {label or keyword!r}")
    return SS.read()


# ── DB ────────────────────────────────────────────────────────────────────────
def _pick_sql_driver() -> str:
    """Pick an installed MSSQL ODBC driver. Prefer newer; fall back to legacy SQL Server."""
    preferred = (
        "ODBC Driver 17 for SQL Server",
        "ODBC Driver 18 for SQL Server",
        "ODBC Driver 13.1 for SQL Server",
        "ODBC Driver 13 for SQL Server",
        "ODBC Driver 11 for SQL Server",
        "SQL Server Native Client 11.0",
        "SQL Server",
    )
    installed = {d.strip() for d in pyodbc.drivers()}
    override = os.environ.get("MSSQL_ODBC_DRIVER", "").strip()
    if override and override in installed:
        return override
    for d in preferred:
        if d in installed:
            return d
    raise RuntimeError(
        "No MSSQL ODBC driver found on this PC. Installed drivers: "
        + ", ".join(sorted(installed))
    )


_SQL_DRIVER = _pick_sql_driver()
log.info("MSSQL ODBC driver: %s", _SQL_DRIVER)

# Driver 18 defaults Encrypt=yes and rejects self-signed certs — allow opt-out.
_EXTRA = ";Encrypt=no;TrustServerCertificate=yes" if "18" in _SQL_DRIVER else ""

_CONN_STR = (
    f"DRIVER={{{_SQL_DRIVER}}};"
    f"SERVER={DB_SERVER};DATABASE={DB_NAME};"
    f"UID={DB_USER};PWD={DB_PASSWORD}{_EXTRA}"
)


def _db():
    return pyodbc.connect(_CONN_STR, autocommit=False)


_WH_CONN_STR = (
    f"DRIVER={{{_SQL_DRIVER}}};"
    f"SERVER={DB_SERVER};DATABASE={WH_DB_NAME};"
    f"UID={DB_USER};PWD={DB_PASSWORD}{_EXTRA}"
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
        # Task.screenText — AS400 screen snapshot saved when status flips to AWAITING_CONFIRM,
        # so the web app can show the operator exactly what will be submitted.
        conn.execute(
            "IF NOT EXISTS (SELECT 1 FROM sys.columns "
            "WHERE object_id=OBJECT_ID('task') AND name='screenText') "
            "ALTER TABLE task ADD screenText NVARCHAR(MAX) NULL"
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
    """Flip queue to AWAITING_CONFIRM and stash the AS400 screen text — the web app
    polls task.iqcStatus and renders screenText so the operator can confirm before submit."""
    with _db() as conn:
        conn.execute(
            "UPDATE task SET iqcStatus='AWAITING_CONFIRM', screenText=?, updatedAt=GETUTCDATE() WHERE id=?",
            screen_text, row_id
        )
        conn.commit()
    log.info("AWAITING_CONFIRM id=%d", row_id)


def get_queue_status(row_id: int) -> str:
    with _db() as conn:
        row = conn.execute("SELECT iqcStatus FROM task WHERE id=?", row_id).fetchone()
    return row[0] if row else "FAILED"


# ── Login screens (screen-ID based, ported from rpa-receive) ────────────────

def ensure_signed_in():
    if SKIP_LOGIN:
        log.info("SKIP_LOGIN=true — assuming already at DEQ05161")
        return
    screen_signon()
    _dismiss_program_messages()
    screen_pbasmt_login()
    navigate_menu()
    screen_password_check()


def _dismiss_program_messages():
    if SS.wait_for("Display Program Messages", timeout=2.0):
        SS.enter()
        log.info("→ dismissed 'Display Program Messages'")
        SS.wait()


def screen_signon():
    if not SS.wait_for("Sign On", timeout=WAIT_TIMEOUT):
        log.info("→ Sign On: ไม่พบหน้า Sign On — ข้าม")
        return
    if not (AS400_USER and AS400_PASS):
        log.warning("→ Sign On: ไม่มี AS400_USER/PASS ใน .env — ข้าม")
        return
    log.info("→ Sign On: %s", AS400_USER)
    SS.send(AS400_USER); SS.tab(); SS.send(AS400_PASS); SS.enter()
    SS.wait()


def screen_pbasmt_login():
    if not SS.contains("XDP05301"):
        return
    if not (PBASMT_USER and PBASMT_PASS):
        log.warning("→ PBASMT: ไม่มี PBASMT_USER/PASS ใน .env — ข้าม")
        return
    for _ in range(20):          # รอ transition-inhibit ให้ host ปลดเอง
        if SS.wait() == 0:
            break
        time.sleep(0.5)
    log.info("→ PBASMT: %s", PBASMT_USER)
    SS.send(f"{PBASMT_USER}@T{PBASMT_PASS}@E")
    SS.wait()
    SS.enter()
    if not SS.wait_for("TPBAS00W1", timeout=WAIT_TIMEOUT):
        log.warning("→ PBASMT: หน้า TPBAS00W1 ไม่ปรากฏใน %.0fs", WAIT_TIMEOUT)


def navigate_menu():
    if not AS400_MENU_OPTION:
        return
    if not SS.contains("TPBAS00W1"):
        log.warning("→ Menu: ไม่พบ TPBAS00W1 บนหน้าจอ — ข้าม")
        return
    for step in filter(None, AS400_MENU_OPTION.split("-")):
        prev = SS.read()
        log.info("→ Menu: %s", step)
        SS.send(step); SS.enter()
        deadline = time.time() + WAIT_TIMEOUT
        while time.time() < deadline:
            SS.wait()
            scr = SS.read()
            if "DISPLAY PROGRAM MESSAGES" in scr.upper():
                log.info("→ Menu: dismiss system message")
                SS.enter()
                prev = ""
                continue
            if scr != prev:
                break
            time.sleep(0.2)


def screen_password_check():
    if not SS.contains("XDP05001"):
        return
    if not PBASMT_CHECK_PASS:
        log.warning("→ PASSWORD CHECK: ไม่มี PBASMT_CHECK_PASS — ข้าม")
        return
    log.info("→ PASSWORD CHECK: section=%s", PBASMT_SECTION_CODE)
    SS.send(PBASMT_CHECK_PASS); SS.tab()
    if PBASMT_SECTION_CODE:
        SS.send(ERASE_EOF)
        SS.send(PBASMT_SECTION_CODE)
    SS.enter()
    SS.wait()


# ── IQC Screen handlers ──────────────────────────────────────────────────────

def screen_deq05161_input_invoice(invoice_no: str):
    """DEQ05161 — type INVOICE_NO at the INVOICE NO. field → Enter."""
    wait_screen("MATERIAL FOR IQC", timeout=int(WAIT_TIMEOUT), label="DEQ05161")
    log.info("[DEQ05161] invoice=%s", invoice_no)
    type_at(INV_FIELD_ROW, INV_FIELD_COL, invoice_no)
    press_enter(1.0)

    # Dismiss "TIME STARTING AT" timestamp popup if it appears
    ps = SS.read()
    if "TIME STARTING AT" in ps.upper():
        log.info("[DEQ05161] dismissing TIME STARTING AT popup")
        press_enter(1.0)


def screen_deq05162_select_item(item_no: str, invoice_no: str):
    """DEQ05162 (SELECT TO ENTRY list) — find row with both ITEM_NO and INVOICE_NO, type X → Enter.
    Same ITEM_NO can appear on multiple rows (different invoices) so both must match.
    """
    ps = wait_screen("SELECT TO ENTRY", timeout=int(WAIT_TIMEOUT), label="DEQ05162")
    cols = SS.cols
    rows_text = [ps[i * cols:(i + 1) * cols] for i in range(SS.rows)]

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
    ps = wait_screen("INSP.DATE", timeout=int(WAIT_TIMEOUT), label="DEQ05171")
    item = record["ITEM_NO"]
    if item and item.upper() not in ps.upper():
        log.warning("[DEQ05171] ITEM_NO %s not visible — proceeding anyway", item)
    log.info("[DEQ05171] verified — Enter")
    press_enter(1.0)


def screen_deq05172_enter_result(record: dict):
    """DEQ05172 — fill all inspection result fields from iqc_result payload, then wait
    for operator confirmation via DB (task.iqcStatus) before submitting.
    """
    wait_screen("VISUAL RESULT", timeout=int(WAIT_TIMEOUT), label="DEQ05172")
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

    # All fields are filled — stash the AS400 screen state and wait for the operator.
    # The web app polls iqcStatus='AWAITING_CONFIRM', shows screenText + data, then
    # writes CONFIRMED / REJECTED back; RPA never HTTPs the web app.
    screen_text = SS.read()
    mark_awaiting_confirm(record["id"], screen_text)

    deadline = time.time() + CONFIRM_TIMEOUT_SEC
    log.info("[DEQ05172] waiting for operator confirmation via DB (timeout %ds)", CONFIRM_TIMEOUT_SEC)
    while time.time() < deadline:
        status = get_queue_status(record["id"])
        if status == "CONFIRMED":
            press_enter(1.5)
            log.info("[DEQ05172] operator confirmed → Enter (CHECK)")
            return
        if status == "REJECTED":
            SS.send(F1_KEY)   # CMD1 - BACK
            time.sleep(1.0)
            raise ValueError("operator rejected — record stays FAILED")
        time.sleep(3)

    SS.send(F1_KEY)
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
    inv, item = record["INVOICE_NO"], record["ITEM_NO"]
    status(f"→ Processing {inv} / {item}")
    try:
        input_to_as400(record)
        complete_iqc_result(inv, item, judgment=record["JUDGMENT"])
        mark_done(record["id"], "IQC_COMPLETE", invoice_no=inv)
        update_warehouse_inbound(inv, item)
        status(f"✓ Complete: {inv} / {item}")
    except Exception as e:
        log.error("ERROR: %s / %s — %s", inv, item, e)
        complete_iqc_result(inv, item, error=str(e))
        mark_done(record["id"], "FAILED")
        status(f"✗ Failed: {inv} / {item} — {e}", level=logging.ERROR)
        ctypes.windll.user32.MessageBoxW(
            0,
            f"INVOICE: {inv}  ITEM: {item}\n\n{e}\n\nRecord marked FAILED.",
            "IQC RPA — Error",
            0x10,
        )


# Throttle "no pending" chatter — only announce it once per idle streak.
_was_idle = False


def poll():
    global _was_idle
    pending = fetch_pending()
    if not pending:
        with _db() as conn:
            n_task   = conn.execute("SELECT COUNT(*) FROM task WHERE iqcStatus='IQC_WAITING'").fetchone()[0]
            n_result = conn.execute("SELECT COUNT(*) FROM iqc_result WHERE status='WAITING_RPA'").fetchone()[0]
        if not _was_idle:
            msg = f"No pending task  (waiting={n_task}, queued={n_result})"
            status(f"… {msg}")
            notify(msg, "IQC RPA — No Task")
            _was_idle = True
        else:
            log.debug("no pending records — IQC_WAITING tasks=%d  WAITING_RPA iqc_result=%d", n_task, n_result)
        return
    _was_idle = False
    status(f"{len(pending)} pending")
    for record in pending:
        if STOP_EVENT.is_set():
            break
        process_record(record)


def purge_iqc_data():
    """Delete all iqc_result rows; leaves task table intact."""
    with _db() as conn:
        conn.execute("DELETE FROM iqc_result")
        conn.commit()
    log.info("purge complete — iqc_result cleared")


def run_polling():
    """Background polling loop — ends when STOP_EVENT is set."""
    launch_terminal()
    signed_in = False
    while not STOP_EVENT.is_set():
        try:
            if PAUSE_EVENT.is_set():
                time.sleep(1)
                continue
            if not connect_session():
                _notify_session_lost()
                signed_in = False
            else:
                _notify_session_ok()
                if not signed_in:
                    ensure_signed_in()
                    signed_in = True
                    status("✓ Signed in — ready at DEQ05161")
                poll()
        except Exception as e:
            log.error("poll error: %s", e, exc_info=True)
            status(f"✗ poll error: {e}", level=logging.ERROR)
            signed_in = False
        # sleep in short slices so Stop reacts quickly
        for _ in range(max(1, POLL_INTERVAL)):
            if STOP_EVENT.is_set():
                break
            time.sleep(1)
    status("polling stopped")


def main():
    global _STATUS_SINK, _NOTIFY_SINK

    if "--reset-schema" in sys.argv:
        reset_schema()
        return
    if "--purge" in sys.argv:
        purge_iqc_data()
        return

    ensure_table()
    log.info("=" * 56)
    log.info("IQC RPA (EHLLAPI) starting  v%s", __version__)
    log.info("  DB      : %s / %s  user=%s", DB_SERVER, DB_NAME, DB_USER)
    log.info("  Session : %s   Poll: %ds   SKIP_LOGIN: %s",
             EHLLAPI_SESSION, POLL_INTERVAL, SKIP_LOGIN)
    log.info("  Confirm : DB queue (web polls AWAITING_CONFIRM) timeout=%ds", CONFIRM_TIMEOUT_SEC)
    log.info("=" * 56)

    # --no-tray or TRAY=0 → old-style blocking foreground loop (Ctrl-C to stop)
    no_tray = "--no-tray" in sys.argv or os.getenv("TRAY", "1") == "0"
    if no_tray:
        try:
            run_polling()
        except KeyboardInterrupt:
            STOP_EVENT.set()
            log.info("stopped")
        return

    # Tray mode: polling runs in a background thread, the tray owns main thread.
    try:
        from tray import TrayApp
    except Exception as e:
        log.warning("tray unavailable (%s) — falling back to --no-tray mode", e)
        try:
            run_polling()
        except KeyboardInterrupt:
            STOP_EVENT.set()
        return

    icon_path = os.path.join(_base, "iqc.ico")
    tray = TrayApp(
        title=f"IQC RPA v{__version__}",
        icon_path=icon_path,
        log_path=LOG_PATH,
        stop_event=STOP_EVENT,
        pause_event=PAUSE_EVENT,
    )
    _STATUS_SINK = tray.push   # route status() lines into the window
    _NOTIFY_SINK = tray.notify  # route notify() calls into balloon tooltips
    status(f"IQC RPA v{__version__} started — poll={POLL_INTERVAL}s")

    worker = threading.Thread(target=run_polling, name="rpa-poll", daemon=True)
    worker.start()

    try:
        tray.run()  # blocks until menu → Stop
    finally:
        STOP_EVENT.set()
        worker.join(timeout=5)
        log.info("exit")


if __name__ == "__main__":
    main()
