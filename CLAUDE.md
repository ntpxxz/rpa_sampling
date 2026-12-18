# CLAUDE.md

Guidance for Claude Code (claude.ai/code) when working in this repository.

## Commands

```bat
:: ต้องรันด้วย 32-bit Python — ehlapi32.dll เป็น 32-bit
run.bat                                       :: dev run (console), logs → run.log
run_bg.bat                                    :: background via pythonw.exe — tray icon only
C:\Python311-32\python.exe rpa_iqc.py         :: raw invocation
C:\Python311-32\python.exe rpa_iqc.py --no-tray  :: old behaviour: blocking foreground loop

:: one-off maintenance
C:\Python311-32\python.exe rpa_iqc.py --reset-schema   :: drop + recreate iqc_result
C:\Python311-32\python.exe rpa_iqc.py --purge          :: delete all iqc_result rows

:: build versioned EXE (reads VERSION file)
C:\Python311-32\python.exe -m PyInstaller --noconfirm --clean ^
    --upx-dir=.tools/upx-4.2.4-win32 rpa_iqc.spec
::  → dist\rpa_iqc_<VERSION>.exe  (windowed, no console; tray icon)
::  Drop --upx-dir if UPX is not installed — the build still works, just larger.
```

`run.bat` pins the interpreter to `C:\Python311-32\python.exe`. Requires a matching
32-bit `pyodbc` and an MSSQL ODBC driver (17 preferred; code auto-picks from any
installed, override with `MSSQL_ODBC_DRIVER`).

## Architecture

`rpa_iqc.py` polls `iqc_result` (filtered by status `'WAITING_RPA'`) in MSSQL and drives
the IBM i (AS400) IQC entry screens via EHLLAPI. No OCR; read/write the 5250
presentation-space buffer directly.

```
[upstream] INSERT into iqc_result (status='WAITING_RPA')
                    ↑ poll every N seconds
        rpa_iqc.py → EHLLAPI (ehlapi32.dll) → AS400 5250 → status transitions
                    ↕ task.iqcStatus (confirm handshake)
[web app] polls AWAITING_CONFIRM, writes CONFIRMED/REJECTED
```

**Module:** `ehllapi.py` — `Session` class: `connect_any`, `read`, `goto`, `send`,
`enter`, `tab`, `wait_for`, `contains`. Mirrors the one in
`../AS400-newgen/rpa-receive`.

**Main loop** (`main()`): launches PC5250 if no session is reachable; then each cycle:
```
while True:
    connect_session()  → fail → popup "Session Lost", retry next tick
                       → ok   → ensure_signed_in() (once) → poll()
```

**4-screen flow per record** (`input_to_as400`):
1. `screen_deq05161_input_invoice` — type `INVOICE_NO` at (INV_FIELD_ROW, INV_FIELD_COL) → Enter; dismiss "TIME STARTING AT" popup if present
2. `screen_deq05162_select_item` — on the SELECT TO ENTRY list, find a row containing both `ITEM_NO` and the invoice suffix (last `-`-segment) → type `X` at `LIST_OPT_COL` → Enter
3. `screen_deq05171_verify` — wait for "INSP.DATE", sanity-check `ITEM_NO` visible → Enter
4. `screen_deq05172_enter_result` — fill every field (LOT_IQC, model/rev, visual qty/good/NG/result, dim qty/good/NG/result, skip lot, insp time/operator, AQL, OSA, remark), then **operator confirm via DB** (see below)

## DB-queue confirm handshake (DEQ05172)

RPA and the IQC web app live on different networks, so they never HTTP each other.
The confirmation protocol is pure DB, mirroring `rpa-receive`'s DTN07122:

1. RPA fills DEQ05172 completely, reads the screen buffer, then
   `mark_awaiting_confirm(task.id, screen_text)` → `UPDATE task SET iqcStatus='AWAITING_CONFIRM', screenText=?`
2. Web app polls `task.iqcStatus='AWAITING_CONFIRM'`, joins to `iqc_result` on
   `invoiceNo`+`partNo` to show the full payload plus the AS400 `screenText`.
3. Operator decides on web → web writes `task.iqcStatus='CONFIRMED'` or `'REJECTED'`.
4. RPA's inner loop (`get_queue_status`, 3-second poll) reacts:
   - `CONFIRMED` → `Enter` (submit CHECK) → `iqc_result.status` becomes `PASS`/`REJECT`/`COMPLETE` depending on `judgment`
   - `REJECTED`  → `F1` (CMD1 BACK), raise → record marked `FAILED`
   - Timeout (`CONFIRM_TIMEOUT_SEC`, default 120s) → `F1`, raise → `FAILED`

Confirmation is **unconditional** — there is no `CONFIRM_MODE` flag any more. Every
DEQ05172 submit waits for operator approval.

## Status vocabulary

`task.iqcStatus` — queue state:
- `IQC_WAITING`       — upstream insert, not yet claimed
- `IQC_PROCESSING`    — RPA is driving the screens
- `AWAITING_CONFIRM`  — all fields filled, waiting for operator on web
- `CONFIRMED` / `REJECTED` — operator's decision (written by web)
- `IQC_COMPLETE`      — submitted to AS400 successfully
- `FAILED`            — any error, or operator rejected, or confirm timeout

`task.status` — judgment propagated from `iqc_result.judgment`:
- `PASS` / `REJECT` / `COMPLETE` (fallback) / `FAILED`

`iqc_result.status`:
- `WAITING_RPA`       — payload ready, RPA will pick up on next poll
- `PASS` / `REJECT` / `COMPLETE` / `FAILED` — terminal

## Configuration (ENV, `.env` next to the EXE/script)

| Variable              | Default                                                       | Notes |
|---                    |---                                                            |---|
| `DB_SERVER`           | `localhost`                                                   | MSSQL host |
| `DB_NAME`             | `IQC_DB`                                                      | Main DB |
| `DB_USER` / `DB_PASSWORD` | `""`                                                      | SQL login |
| `WH_DB_NAME`          | `Warehouse_F5`                                                | Warehouse DB for `inbound_task` best-effort update |
| `MSSQL_ODBC_DRIVER`   | auto-pick                                                     | Override; else newest "ODBC Driver N for SQL Server" wins |
| `POLL_INTERVAL`       | `5`                                                           | seconds between polls |
| `EHLLAPI_SESSION`     | `A`                                                           | preferred short name; scans A–H |
| `DLL_DIR`             | `C:\Program Files (x86)\IBM\Client Access\Emulator`           | folder with `ehlapi32.dll` |
| `PCOMM_EXE`           | `...\Emulator\pcsws.exe`                                      | PC5250 launcher (.exe/.lnk/.ws) |
| `PCOMM_WS`            | `""`                                                          | `.ws` profile path |
| `PCOMM_ARGS`          | `""`                                                          | extra args, space-separated |
| `PCOMM_START_WAIT`    | `15`                                                          | seconds to wait after launching PC5250 |
| `WAIT_TIMEOUT`        | `15`                                                          | seconds to wait for a screen transition |
| `SKIP_LOGIN`          | `false`                                                       | `true` = skip Sign On / PBASMT / menu / password-check |
| `AS400_USER` / `AS400_PASS`          | `""`                                           | Sign On |
| `PBASMT_USER` / `PBASMT_PASS`        | `""`                                           | XDP05301 login |
| `AS400_MENU_OPTION`                  | `""`                                           | e.g. `"16-MP-14"` from TPBAS00W1 |
| `PBASMT_CHECK_PASS` / `PBASMT_SECTION_CODE` | `""`                                    | XDP05001 password-check |
| `CONFIRM_TIMEOUT_SEC` | `120`                                                         | operator confirm window |
| `INV_FIELD_ROW/COL`, `LIST_OPT_COL`, `LOT_IQC_ROW/COL`, `MODEL_*`, `CUST_REV_*`, `VIS_*`, `VISUAL_*`, `DIM_*`, `DIM_RESULT_*`, `SKIP_LOT_*`, `INSP_TIME_*`, `INSP_OPR_*`, `AQL_*`, `OSA_NO_*`, `OSA_QTY_*`, `REMARK_*` | see top of `rpa_iqc.py` | 1-based (row, col) of every input on DEQ05161/05172 — calibrate with `SS.read()` dump |

## DB schema

`ensure_table()` creates/migrates on startup. Idempotent — safe to re-run.

```sql
CREATE TABLE iqc_result (
    id              INT IDENTITY PRIMARY KEY,
    task_id         NVARCHAR(50)  NOT NULL,
    invoiceNo       NVARCHAR(50)  NOT NULL,     -- join key to task.invoice
    partNo          NVARCHAR(50)  NULL,          -- join key to task.part
    partName        NVARCHAR(100) NULL,
    item_spec       NVARCHAR(100) NULL,
    item_draw       NVARCHAR(100) NULL,
    rev             NVARCHAR(20)  NULL,
    lotNo           NVARCHAR(50)  NULL,
    lotIqc          NVARCHAR(50)  NULL,
    visualQty       INT NULL, visualGoodQty INT NULL, visualNgQty INT NULL,
    visualResult    NVARCHAR(1)   NULL,           -- 'A' accept, else reject code
    dimQty          INT NULL, dimGoodQty INT NULL, dimNgQty INT NULL,
    dimResult       NVARCHAR(1)   NULL,
    samplingType    NVARCHAR(20)  NULL,
    skipLotNo       NVARCHAR(50)  NULL,
    inspectionTime  NVARCHAR(20)  NULL,
    inspectionOperator NVARCHAR(100) NULL,
    aql             NVARCHAR(20)  NULL,
    osaNo           NVARCHAR(50)  NULL,
    osaQty          INT           NULL,
    remark          NVARCHAR(MAX) NULL,
    error           NVARCHAR(MAX) NULL,
    status          NVARCHAR(20)  NOT NULL DEFAULT 'WAITING_RPA',
    judgment        NVARCHAR(10)  NULL,           -- PASS | REJECT (optional)
    completedAt     DATETIME2     NULL
);

-- task table is managed upstream; RPA only reads/writes these columns:
-- task.id, task.invoice, task.part, task.item_spec, task.item_draw, task.rev,
-- task.lotNo, task.createdAt, task.updatedAt
-- RPA-added:
--   task.iqcStatus   NVARCHAR(?)    -- queue state (see Status vocabulary)
--   task.status      NVARCHAR(10)   -- judgment propagated from iqc_result
--   task.screenText  NVARCHAR(MAX)  -- AS400 screen snapshot at AWAITING_CONFIRM

-- Best-effort secondary update on IQC_COMPLETE (never raises):
--   Warehouse_F5.dbo.inbound_task SET status='IQC_COMPLETE' WHERE invoice=? AND part=?
```

## EHLLAPI DLL quirks

Same `ehlapi32.dll` from IBM i Access as `rpa-receive` — same quirks apply:
- `goto(row, col)` in `ehllapi.py` uses Home + Tab enumeration (Set Cursor func 40 is broken)
- Arrow mnemonics (`@u/@v/@d/@l`) don't work — use `@T` (Tab) / `@B` (Backtab) / `@0` (Home)
- `type_at` clears each field with `@F` (ERASE_EOF) before typing

## Calibration

All field `_ROW` / `_COL` constants are env-overridable. First run on a new PC
should dump the presentation space (temporarily `log.info(SS.read())`) and verify
each value — AS400 panels can shift ±1 column between emulator fonts/sizes.

## Operator login dialog

On startup (unless `SKIP_LOGIN=true` or `--no-login`), `prompt_login()` pops a
tkinter dialog with **User + Password** (one field) and writes the password into
BOTH `PBASMT_PASS` (XDP05301 login) and `PBASMT_CHECK_PASS` (XDP05001 password-
check) — same credential in practice. Values go to module globals *and*
`os.environ`. Rationale: multiple operators share one PC and each run may be a
different person, so we **never persist these back to `.env`** — a clean restart
reprompts.

`AS400_USER` / `AS400_PASS` / `PBASMT_SECTION_CODE` stay in `.env` (shared PC
credentials, section is a per-PC/per-line setting). The dialog runs on the main
thread *before* `launch_terminal()`; cancel exits with no sign-in attempt.

## Tray icon + status window

On startup (unless `--no-tray` / `TRAY=0`), `rpa_iqc.py`:
- Starts the RPA polling loop on a background thread.
- Shows a hidden-area (system tray) icon from `iqc.ico`.
- Pops a dark `scrolledtext` status window (withdrawn by default) that shows
  the friendly `status()` stream — "No pending task", "→ Processing INV/PART",
  "✓ Complete: INV/PART", "⚠ AS400 session lost", etc.

Tray right-click menu (defined in `tray.py` → `TrayApp._menu`):
- **Open Status Window** (default on double-click) — raises the status window.
- **Open Log File** — `os.startfile(run.log)`, falls back to `notepad.exe`.
- **Pause / Resume** — flips `PAUSE_EVENT`; the poll loop sleeps while set,
  still honors `STOP_EVENT`.
- **Stop** — sets `STOP_EVENT`, destroys the window, stops the icon.

Status messages come from `status(msg)` in `rpa_iqc.py` — it both logs via
`logging` (to stdout + `run.log` via the file handler added in `__main__`) and
pushes to `TrayApp.push` via the `_STATUS_SINK` hook wired in `main()`.

Idle-chatter rule: "No pending task" is announced once per idle streak via a
module-level `_was_idle` flag in `poll()` — subsequent idle ticks stay at DEBUG.

## Session loss UX

On each failed `connect_session()` call, a modal `MessageBoxW` pops with
`MB_ICONERROR | MB_TOPMOST`. On reconnect it's auto-closed and a transient
"Reconnected" toast fires (via `MessageBoxTimeoutW`). Polling continues in the
background throughout.

## Version

`VERSION` file is read at runtime and baked into the EXE by `rpa_iqc.spec`
(FileVersion, ProductVersion, OriginalFilename). Bump this file when behavior
changes — no code edits needed to re-stamp.
