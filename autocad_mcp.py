# autocad_mcp.py - AutoCAD-MCP v1.6 (7 Dec 2026)
# Created by Mohd Yusuf. MIT License.
#
# WHAT THIS IS: a human-approval gate, NOT a sandbox.
# This program runs with your Windows permissions and reaches AutoCAD through
# COM (ActiveX). The only thing that limits what Claude can do is the code in
# this file. So:
#   - every command does one named job (no "run any command" / "run any LISP"),
#   - Claude must first connect to ONE drawing; every call checks it is still
#     that drawing (path + the drawing's FINGERGUID) and refuses otherwise,
#   - nothing changes a drawing except apply_plan, which needs your Yes in a
#     box on your screen and saves a backup copy of the drawing first,
#   - every call is written to autocad_mcp_log.txt beside this file.
#   - Claude can connect only to a drawing YOU allowed from the MCP tab
#     in AutoCAD (MCPALLOW, valid 10 minutes), and the MCP tab's Pause button
#     (MCPPAUSE) blocks every command except status. Claude has no command to
#     allow a drawing or to un-pause.
#   - v1.5: opc_review goes sheet by sheet: summary box (issues + fixes incl. wrong / missing drawing numbers),
#     issue OPCs circled red, partners circled green (temporary markers), accept per sheet; flow-order
#     suggestion for the sheet sequence; one plan -> one Keep / Undo.
#   - v1.4: opc_review (on-screen walk-through of Low pairs with suggestions: line number traced along the
#     pipe, equipment at the pipe end, partner by position; Yes/No/Cancel), opc_show(handle) zoom + highlight,
#     current_only scanning (default), reports for ACC / cloud drawings kept in a local folder.
#   - v1.3: OPC per spec - left half = referenced drawing, right half = connector number (only the right
#     half is written; never TO/FROM, never descriptions). Matching by reciprocal reference, line number,
#     existing number, description, pipe; confidence High/Medium/Low; Low, one-sided, duplicate and
#     conflicting connectors are reported, not changed. opc_verify: ERROR/WARNING/INFORMATION + PASS/FAIL.
#     Ledger of used numbers (no reuse of retired numbers). Scans all open drawings.
#   - v1.2: OPC line trace - arrow toward the drawing = IN, away = OUT; IN pairs with OUT; blank or
#     wrong left-cell sheet numbers worked out when only one sheet fits; missing lines flagged.
#   - v1.7: opc_connect is a one-shot pass that numbers EVERY OPC (matched pairs incl. doubtful ones, plus a
#     provisional number for the rest), green = OK / red = doubtful, pop-up with OK / flagged counts and the change
#     since the previous run (iterate: edit the reds, run again). Runs as a background job (opc_connect_result)
#     so large drawings do not hit the client's tool timeout. The per-sheet circling review tool was removed.
#     Drawing numbers (left half): sheet numbers come from the title block, else from the text written in model
#     space just below each drawing (sheet_number_regex / model_sheet_band); blank left halves are filled from
#     them - best-scoring drawing when several fit (planned, red until confirmed).
#   - v1.6: opc_connect runs one whole-set status pass: connector-number attributes are colored green/red,
#     one modeless summary stays beside AutoCAD, and reruns report new/resolved issues. Sheet order is suggestion only.
#   - v1.1.1: P&ID off-page connector (OPC) numbering on ALL layouts of one drawing:
#     opc_connect (read + dry run, asks you on screen to pick the sheet number if not found),
#     opc_finish (own QC + Excel log via a Save As window). set_attribute step.
#   - Drafting jobs: Claude studies the markup + drawing, writes a strategy and
#     assumptions, dry-runs a list of fixed step types (draw, insert block, text, dim,
#     move, copy, rotate, scale, erase, change layer/text), then preview_and_approve
#     DRAWS the preview in AutoCAD and asks Keep / Undo. No = everything reverted.
#     Also: 30-minute idle shut-off, disconnect when another drawing becomes active,
#     privacy mode (MCPPRIVATE) that blocks screenshots and hides text content.
#
# Tested setup: Python 3.12/3.13, mcp==1.30.0, pywin32, pillow, AutoCAD 2021 (v24).
# Install add-ons:  uv pip install "mcp==1.30.0" pywin32 pillow
# (mcp version 2 renamed FastMCP, so this file needs the 1.30.0 pin.)

import ctypes, datetime, functools, json, math, ntpath, os, shutil, tempfile, threading, time, uuid
import pythoncom, win32com.client, win32gui, win32ui
from win32com.client import VARIANT
from mcp.server.fastmcp import FastMCP, Image
from PIL import Image as PILImage

INSTRUCTIONS = """AutoCAD-MCP. RULE: while working on AutoCAD drawings, use ONLY these AutoCAD-MCP tools.
Never use Desktop Commander, a shell, PowerShell, Python/LISP scripts, SendCommand or any other COM
access to read or change a drawing - that bypasses the user's MCP Allow, dry run, Keep/Undo and
privacy gates. If no AutoCAD-MCP tool can do a step, tell the user what is missing and stop; do not
work around it.
P&ID off-page connectors: opc_connect performs one whole-set scan and numbers EVERY OPC in one dry-run (none left blank),
colors the CONNECTOR_ID number attributes green (OK) / red (doubtful) through the approval plan, and shows how many are OK and
flagged in a pop-up and a modeless status window. It runs in the background: if it returns status running, call
opc_connect_result(). The user reviews and edits the red OPCs, then rerun opc_connect - each run is an iteration and reports
what was resolved. opc_review is kept as an alias for this pass. opc_show(handle)
points to any OPC when you mention one. For any request to verify, check, validate, audit or inspect OPCs, RUN opc_verify
(do not only describe the checks) and report
every issue with its severity and the PASS / PASS WITH WARNINGS / FAIL result.
Work in this order for ANY drafting job (markup or direct command):
1. Study the markup (if given): list every requested change.
2. Study the drawing: drawing_info, then query_window / dump_entities around the area,
   capture_png to see it. Use real geometry from the drawing, never guess coordinates.
3. Strategy + assumptions: say what you will draw/change, where, on which layer, which
   blocks, sizes. If a dimension or intent is unclear, ASK the user instead of guessing.
4. dry_run_steps(strategy, assumptions, steps) - validates, changes nothing.
5. preview_and_approve(plan_id) - draws the preview; the user clicks Keep or Undo.
6. verify_job(plan_id), plus check_layout / capture_png, then report: done, what changed,
   anything left open. Only say the job is finished after verify_job passes.
A direct command (e.g. 'draw a rectangle 10x5 at 0,0') uses the same steps 4-6."""

mcp = FastMCP("autocad-mcp", instructions=INSTRUCTIONS)

# ---------------- settings ----------------
MAX_ENTITIES = 500          # a dry run refuses to plan more than this
PLAN_TTL_SECONDS = 300      # a plan expires 5 minutes after its dry run
SESSION_HOURS = 8           # the drawing connection ends after 8 hours
PREVIEW_LINES = 8           # before -> after lines shown in the approval box
ALLOW_MINUTES = 10          # an MCPALLOW click is valid this long
HERE = os.path.dirname(os.path.abspath(__file__))
LOG_FILE = os.path.join(HERE, "autocad_mcp_log.txt")
ALLOW_FILE = os.path.join(HERE, "autocad_mcp_allow.txt")    # written by MCPALLOW in AutoCAD
PAUSE_FILE = os.path.join(HERE, "MCP_PAUSED")               # created / removed by MCPPAUSE
STATUS_FILE = os.path.join(HERE, "autocad_mcp_status.txt")  # read by MCPSTATUS in AutoCAD
PRIVATE_FILE = os.path.join(HERE, "MCP_PRIVATE")             # created / removed by MCPPRIVATE
ALWAYS_ALLOWED = {"status", "disconnect_drawing"}           # these still work while paused
IDLE_MINUTES = 30           # no call for this long = connection shuts off
DISCONNECT_ON_SWITCH = True # another drawing becomes active = connection shuts off
MAX_STEPS = 200             # steps in one drafting plan
OPC_STATUS_GREEN = 3         # AutoCAD ACI green
OPC_STATUS_RED = 1           # AutoCAD ACI red
OPC_STATUS_VIEW = {"thread": None, "hwnd": None, "edit": None, "body": ""}
OPC_STATUS_VIEW_PROC = None
OPC_STATUS_VIEW_LOCK = threading.RLock()

MB_YESNO, MB_ICONWARNING, MB_DEFBUTTON2, IDYES = 0x4, 0x30, 0x100, 6
MB_TOPMOST, MB_SYSTEMMODAL, MB_SETFOREGROUND = 0x40000, 0x1000, 0x10000

PLANS = {}
SESSION = {}   # filled by connect_drawing: path, guid, hwnd, started
USED_ALLOWS = set()   # Allow clicks already used: (file time, path, guid)
DONE_JOBS = {}        # plan id -> handles kept after Keep, for verify_job

TYPE_NAMES = {
    "TEXT": "AcDbText", "MTEXT": "AcDbMText", "INSERT": "AcDbBlockReference",
    "LINE": "AcDbLine", "LWPOLYLINE": "AcDbPolyline", "POLYLINE": "AcDb2dPolyline",
    "CIRCLE": "AcDbCircle", "ARC": "AcDbArc", "MLEADER": "AcDbMLeader",
    "LEADER": "AcDbLeader", "HATCH": "AcDbHatch", "TABLE": "AcDbTable",
}


# ---------------- logging: every tool call ----------------
def log(line):
    stamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(f"{stamp}  {line}\n")


def paused():
    return os.path.exists(PAUSE_FILE)


def private():
    return os.path.exists(PRIVATE_FILE)


REFUSAL_WORDS = ("Not connected", "Nothing planned", "Nothing changed", "Aborted", "No plan created", "refused")


def write_status(last):
    """Plain-text status for the MCPSTATUS button in AutoCAD."""
    lines = [f"Updated: {datetime.datetime.now():%Y-%m-%d %H:%M:%S}",
             f"Paused: {'YES - only status works' if paused() else 'no'}",
             f"Privacy mode: {'ON - no screenshots, text hidden' if private() else 'off'}",
             f"Connected drawing: {SESSION.get('path') or 'none'}"]
    if SESSION:
        left = SESSION_HOURS * 3600 - (time.time() - SESSION["started"])
        lines.append(f"Connection time left: {max(0, int(left // 60))} min")
    lines += [f"Open plans: {len(PLANS)}", f"Last call: {last}"]
    try:
        with open(STATUS_FILE, "w", encoding="utf-8") as f:
            f.write("\n".join(lines) + "\n")
    except OSError:
        pass


def logged(fn):
    @functools.wraps(fn)
    def wrapper(*args, **kwargs):
        log(f"CALL {fn.__name__} {json.dumps(kwargs, default=str)[:300]}")
        result = "error"
        try:
            if paused() and fn.__name__ not in ALWAYS_ALLOWED:
                raise RuntimeError("AutoCAD-MCP is PAUSED from the MCP tab in AutoCAD. "
                                   "Only the user can resume it (MCPPAUSE again). Nothing done.")
            out = fn(*args, **kwargs)
            word = "REFUSED" if isinstance(out, str) and any(w in out for w in REFUSAL_WORDS) else "OK"
            log(f"  {word} {fn.__name__}: {str(out)[:200]}")
            result = word.lower()
            return out
        except Exception as err:
            log(f"  ERROR {fn.__name__}: {err}")
            raise
        finally:
            write_status(f"{fn.__name__} ({result})")
    return wrapper


# ---------------- AutoCAD + the drawing lock ----------------
def app():
    pythoncom.CoInitialize()
    # 25 = AutoCAD 2025-2026, 24 = AutoCAD 2021-2024
    for progid in ("AutoCAD.Application.25", "AutoCAD.Application.24", "AutoCAD.Application"):
        try:
            return win32com.client.GetActiveObject(progid)
        except pythoncom.com_error:
            pass
    raise RuntimeError("AutoCAD not found. Open AutoCAD with a drawing first.")


def fingerprint(d):
    try:
        return str(d.GetVariable("FINGERGUID"))
    except Exception:
        return ""


def doc():
    """The connected drawing. Refuses if not connected, expired, or another drawing is active."""
    if not SESSION:
        raise RuntimeError("Not connected. Run connect_drawing first, with the drawing you mean active.")
    now = time.time()
    if now - SESSION["started"] > SESSION_HOURS * 3600:
        shut_off(f"Connection expired after {SESSION_HOURS} hours.")
    if now - SESSION.get("last", now) > IDLE_MINUTES * 60:
        shut_off(f"Connection shut off after {IDLE_MINUTES} minutes with no calls.")
    a = app()
    if int(a.HWND) != SESSION["hwnd"]:
        shut_off("A different AutoCAD window is running than the one connected.")
    d = a.ActiveDocument
    if d.FullName != SESSION["path"] or fingerprint(d) != SESSION["guid"]:
        if DISCONNECT_ON_SWITCH:
            shut_off(f"Active drawing is {d.Name}, not the connected {ntpath.basename(SESSION['path'])}.")
        raise RuntimeError(f"Active drawing is {d.Name}, not the connected {ntpath.basename(SESSION['path'])}. "
                           "Switch back. Nothing done.")
    SESSION["last"] = now
    return d


def shut_off(reason):
    SESSION.clear(); PLANS.clear()
    log(f"  SHUT OFF: {reason}")
    raise RuntimeError(f"{reason} AutoCAD-MCP disconnected. The user must click Allow again. Nothing done.")


def read_allow():
    """The drawing the user allowed with MCPALLOW, if the click is recent enough."""
    if not os.path.exists(ALLOW_FILE):
        return None, "No drawing allowed. In AutoCAD click MCP tab > Allow (MCPALLOW) on the drawing, then retry."
    age = time.time() - os.path.getmtime(ALLOW_FILE)
    if age > ALLOW_MINUTES * 60:
        return None, f"The Allow click is {int(age // 60)} min old (limit {ALLOW_MINUTES}). Click Allow again in AutoCAD."
    vals = {}
    with open(ALLOW_FILE, encoding="utf-8", errors="replace") as f:
        for line in f:
            if "=" in line:
                k, v = line.rstrip("\r\n").split("=", 1)
                vals[k.strip().lower()] = v.strip()
    return vals, ""


def same_path(a, b):
    return ntpath.normcase(ntpath.normpath(a or "")) == ntpath.normcase(ntpath.normpath(b or ""))


@mcp.tool()
@logged
def connect_drawing(expect_name: str = "") -> str:
    """Connect to the drawing that is active in AutoCAD right now. Works only if the user clicked
    Allow (MCPALLOW) on the MCP tab for this same drawing in the last 10 minutes. Every other
    command works only on this drawing and stops if a different one becomes active.
    expect_name: optional file name to confirm (e.g. 'MF602.dwg')."""
    a = app()
    d = a.ActiveDocument
    if not d.FullName:
        return "The active drawing has never been saved. Save it first, so it has a path. Not connected."
    if expect_name and os.path.basename(d.FullName).lower() != expect_name.lower():
        return f"Active drawing is {d.Name}, not {expect_name}. Not connected."
    allow, why = read_allow()
    if allow is None:
        return why + " Not connected."
    if not same_path(allow.get("path"), d.FullName) or allow.get("guid", "") != fingerprint(d):
        return (f"You allowed {ntpath.basename(allow.get('path', '?'))}, but the active drawing is {d.Name}. "
                "Click Allow on the drawing you mean. Not connected.")
    stamp = (os.path.getmtime(ALLOW_FILE), allow.get("path"), allow.get("guid"))
    if stamp in USED_ALLOWS:
        return "That Allow click was already used for a connection. Click Allow again in AutoCAD. Not connected."
    USED_ALLOWS.add(stamp)   # one Allow click = one connection, even if the file can't be deleted
    try:
        os.remove(ALLOW_FILE)
    except OSError:
        pass                 # Windows (indexer / antivirus) may hold the file; the stamp above still blocks reuse
    SESSION.clear()
    SESSION.update(path=d.FullName, guid=fingerprint(d), hwnd=int(a.HWND), started=time.time(), last=time.time())
    PLANS.clear()
    return (f"Connected to {d.FullName}. Shuts off after {IDLE_MINUTES} min idle, {SESSION_HOURS} hours, "
            "another drawing becoming active, or disconnect_drawing. Use ONLY AutoCAD-MCP tools on this "
            "drawing - no Desktop Commander, shell, scripts or other COM access.")


@mcp.tool()
@logged
def disconnect_drawing() -> str:
    """End the drawing connection and drop any unapplied plans."""
    SESSION.clear(); PLANS.clear()
    return "Disconnected. No drawing is connected."


@mcp.tool()
@logged
def status() -> str:
    """READ-ONLY. AutoCAD version, active drawing, connected drawing, open plans, log file."""
    out = {"connected_drawing": SESSION.get("path"), "open_plans": len(PLANS), "log_file": LOG_FILE,
           "app": "AutoCAD-MCP v1.6 - created by Mohd Yusuf", "paused": paused(), "privacy_mode": private(), "idle_shut_off_minutes": IDLE_MINUTES,
           "gate": "dry run -> Yes/No box -> backup -> apply", "session_hours": SESSION_HOURS}
    try:
        a = app()
        out.update(autocad_version=a.Version, active_drawing=a.ActiveDocument.FullName or a.ActiveDocument.Name,
                   active_matches_connected=bool(SESSION) and a.ActiveDocument.FullName == SESSION.get("path"))
    except Exception as err:
        out["autocad"] = str(err)
    if SESSION:
        left = SESSION_HOURS * 3600 - (time.time() - SESSION["started"])
        out["session_minutes_left"] = max(0, int(left // 60))
    out["plans"] = [{"plan_id": k, "minutes_left": max(0, int((PLAN_TTL_SECONDS - (time.time() - v["created"])) // 60)),
                     "what": str(v.get("strategy", v.get("summary", "")))[:160]} for k, v in PLANS.items()]
    if OPC_STATUS_VIEW.get("thread") and OPC_STATUS_VIEW["thread"].is_alive():
        out["opc_review"] = "status_window_open"
    return json.dumps(out)


# ---------------- shared helpers ----------------
def locked_layers(d):
    return {l.Name for l in d.Layers if l.Lock}


def _bbox(e):
    try:
        lo, hi = e.GetBoundingBox()
        return [round(lo[0], 4), round(lo[1], 4), round(hi[0], 4), round(hi[1], 4)]
    except Exception:
        return None


def _hits(b, win, inside):
    x1, y1, x2, y2 = win
    if inside:
        return b[0] >= x1 and b[1] >= y1 and b[2] <= x2 and b[3] <= y2
    return not (b[2] < x1 or b[0] > x2 or b[3] < y1 or b[1] > y2)


def _find(d, x1, y1, x2, y2, types, layer, inside, limit):
    """Search EVERY entity in model space (not just what is on screen), then filter by box."""
    win = (min(x1, x2), min(y1, y2), max(x1, x2), max(y1, y2))
    want = {TYPE_NAMES.get(t.strip().upper(), t.strip()) for t in types.split(",")} if types else None
    found = []
    for e in d.ModelSpace:
        name = e.ObjectName
        if want and name not in want and not (name.endswith("Dimension") and "DIMENSION" in types.upper()):
            continue
        if layer and e.Layer.lower() != layer.lower():
            continue
        b = _bbox(e)
        if b and _hits(b, win, inside):
            found.append((e, b))
            if len(found) >= limit:
                break
    return found


def _info(e, b):
    n = e.ObjectName
    r = {"handle": e.Handle, "type": n, "layer": e.Layer, "bbox": b}
    try:
        if n in ("AcDbText", "AcDbMText"):
            r["text"] = e.TextString
            r["height"] = round(e.Height, 4)
            r["rotation_deg"] = round(math.degrees(e.Rotation), 2)
        elif n == "AcDbMLeader":
            r["text"] = e.TextString
            r["height"] = round(e.TextHeight, 4)
        elif n == "AcDbBlockReference":
            r["block"] = e.EffectiveName
            r["rotation_deg"] = round(math.degrees(e.Rotation), 2)
            if e.HasAttributes:
                r["attributes"] = [{"tag": a.TagString, "text": a.TextString, "height": round(a.Height, 4)}
                                   for a in e.GetAttributes()]
    except Exception as err:
        r["error"] = str(err)[:80]
    if private():
        if "text" in r:
            r["text"] = "[hidden: privacy mode]"
        for a in r.get("attributes", []):
            a["text"] = "[hidden: privacy mode]"
    return r


# ---------------- READ TOOLS (change nothing) ----------------
@mcp.tool()
@logged
def list_layers() -> str:
    """READ-ONLY. Layer names in the connected drawing, one per line."""
    return "\n".join(l.Name for l in doc().Layers)


@mcp.tool()
@logged
def count_blocks(name: str) -> int:
    """READ-ONLY. Count block references with this name in model space."""
    return sum(1 for e in doc().ModelSpace
               if e.ObjectName == "AcDbBlockReference" and e.EffectiveName == name)


@mcp.tool()
@logged
def query_window(x1: float, y1: float, x2: float, y2: float, types: str = "", layer: str = "",
                 inside: bool = False, limit: int = 500) -> str:
    """READ-ONLY. Entities whose bounding box touches (inside=True: sits fully inside) the window,
    searching the whole drawing regardless of the current view. types: comma list such as
    "TEXT,MTEXT,INSERT,MLEADER,DIMENSION". Returns counts by type and handles."""
    d = doc()
    found = _find(d, x1, y1, x2, y2, types, layer, inside, limit)
    by_type = {}
    for e, _ in found:
        by_type[e.ObjectName] = by_type.get(e.ObjectName, 0) + 1
    return json.dumps({"drawing": d.Name, "count": len(found), "limit_hit": len(found) >= limit,
                       "by_type": by_type, "handles": [e.Handle for e, _ in found[:200]]})


@mcp.tool()
@logged
def dump_entities(x1: float, y1: float, x2: float, y2: float, types: str = "", layer: str = "",
                  limit: int = 300) -> str:
    """READ-ONLY. JSON for entities in the window: handle, type, layer, bbox, text, text height,
    rotation, block name and attributes (tag, text, height)."""
    d = doc()
    found = _find(d, x1, y1, x2, y2, types, layer, False, limit)
    return json.dumps({"drawing": d.Name, "count": len(found), "limit_hit": len(found) >= limit,
                       "entities": [_info(e, b) for e, b in found]})


@mcp.tool()
@logged
def check_layout(x1: float, y1: float, x2: float, y2: float, text_height: float = 0.125,
                 tol: float = 0.002) -> str:
    """READ-ONLY QC in the window: text (TEXT, MTEXT, MLEADER, attributes) whose height is not
    text_height +/- tol (drawing units as stored: in model space usually 0.125 x drawing scale),
    upside-down TEXT/MTEXT (rotation 90-270 deg), and text whose boxes overlap."""
    d = doc()
    items = [_info(e, b) for e, b in _find(d, x1, y1, x2, y2, "TEXT,MTEXT,MLEADER,INSERT", "", False, 2000)]
    wrong_h, upside, boxes = [], [], []
    for i in items:
        if "height" in i:
            boxes.append(i)
            if abs(i["height"] - text_height) > tol:
                wrong_h.append({"handle": i["handle"], "text": i.get("text", "")[:40], "height": i["height"]})
            rot = i.get("rotation_deg", 0) % 360
            if i["type"] in ("AcDbText", "AcDbMText") and 90 < rot < 270:
                upside.append({"handle": i["handle"], "text": i.get("text", "")[:40], "rotation_deg": rot})
        for a in i.get("attributes", []):
            if abs(a["height"] - text_height) > tol:
                wrong_h.append({"handle": i["handle"], "attribute": a["tag"], "height": a["height"]})
    overlaps = []
    for k in range(len(boxes)):
        for j in range(k + 1, len(boxes)):
            a, b = boxes[k]["bbox"], boxes[j]["bbox"]
            if a[0] < b[2] and b[0] < a[2] and a[1] < b[3] and b[1] < a[3]:
                overlaps.append([boxes[k]["handle"], boxes[j]["handle"]])
    return json.dumps({"drawing": d.Name, "checked": len(items),
                       "counts": {"wrong_height": len(wrong_h), "upside_down": len(upside), "overlapping_text": len(overlaps)},
                       "wrong_height": wrong_h[:50], "upside_down": upside[:50], "overlapping_text": overlaps[:50]})


@mcp.tool()
@logged
def capture_png(x1: float = 0, y1: float = 0, x2: float = 0, y2: float = 0):
    """Picture of the AutoCAD window only (not the desktop). If a window is given, zooms to it
    first. Changes only the view, never drawing data. Refused in privacy mode."""
    if private():
        return "Privacy mode is ON (MCP tab). Screenshots are refused. Use dump_entities / query_window."
    d = doc()
    a = d.Application
    if (x1, y1, x2, y2) != (0, 0, 0, 0):
        p1 = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, (float(x1), float(y1), 0.0))
        p2 = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, (float(x2), float(y2), 0.0))
        a.ZoomWindow(p1, p2)
    hwnd = int(a.HWND)
    left, top, right, bottom = win32gui.GetWindowRect(hwnd)
    w, h = right - left, bottom - top
    hdc = win32gui.GetWindowDC(hwnd)
    src = win32ui.CreateDCFromHandle(hdc)
    mem = src.CreateCompatibleDC()
    bmp = win32ui.CreateBitmap()
    bmp.CreateCompatibleBitmap(src, w, h)
    mem.SelectObject(bmp)
    ctypes.windll.user32.PrintWindow(hwnd, mem.GetSafeHdc(), 2)
    info = bmp.GetInfo()
    img = PILImage.frombuffer("RGB", (info["bmWidth"], info["bmHeight"]), bmp.GetBitmapBits(True), "raw", "BGRX", 0, 1)
    win32gui.DeleteObject(bmp.GetHandle()); mem.DeleteDC(); src.DeleteDC(); win32gui.ReleaseDC(hwnd, hdc)
    img.thumbnail((1600, 1600))
    path = os.path.join(tempfile.gettempdir(), "autocad_capture.png")
    img.save(path)
    return Image(path=path)


# ---------------- DRY RUNS (plan + highlight, change nothing) ----------------
def make_plan(d, summary, ents, check, preview, apply_one, skipped=0):
    """check(e): value that must be unchanged at apply time. preview(e): one 'before -> after'
    line for the box. apply_one(e): the change for one entity, run only after Yes."""
    if not ents:
        return "Nothing found. No plan created." + (f" ({skipped} skipped on locked layers.)" if skipped else "")
    if len(ents) > MAX_ENTITIES:
        return f"{len(ents)} entities found, more than the limit of {MAX_ENTITIES}. Narrow the request. No plan created."
    for e in ents:
        e.Highlight(True)
    pid = uuid.uuid4().hex[:8]
    PLANS[pid] = {"dwg": d.FullName, "created": time.time(), "summary": summary,
                  "items": [(e.Handle, check(e), preview(e)) for e in ents],
                  "check": check, "apply_one": apply_one}
    note = f" {skipped} skipped on locked layers." if skipped else ""
    return f"Plan {pid}: {summary}. {len(ents)} entities highlighted. NOT applied.{note} Expires in {PLAN_TTL_SECONDS // 60} minutes."


@mcp.tool()
@logged
def dry_run_layer_move(old: str, new: str) -> str:
    """DRY RUN. Plans moving entities from layer `old` to layer `new`. Changes nothing."""
    d = doc()
    names = [l.Name for l in d.Layers]
    if old not in names: return f"Layer '{old}' does not exist. Nothing planned."
    if new not in names: return f"Layer '{new}' does not exist. Nothing planned."
    locked = locked_layers(d)
    if new in locked or old in locked: return "One of the layers is locked. Nothing planned."
    ents = [e for e in d.ModelSpace if e.Layer == old]

    def apply_one(e): e.Layer = new
    return make_plan(d, f"Move entities {old} -> {new}", ents,
                     check=lambda e: e.Layer,
                     preview=lambda e: f"{e.ObjectName} {e.Handle}: {old} -> {new}",
                     apply_one=apply_one)


@mcp.tool()
@logged
def dry_run_replace_text(find: str, replace: str) -> str:
    """DRY RUN. Plans replacing text in TEXT/MTEXT in model space (skips locked layers).
    Changes nothing."""
    if not find: return "Nothing to find. Nothing planned."
    d = doc()
    locked = locked_layers(d)
    found = [e for e in d.ModelSpace
             if e.ObjectName in ("AcDbText", "AcDbMText") and find in e.TextString]
    ents = [e for e in found if e.Layer not in locked]

    def apply_one(e): e.TextString = e.TextString.replace(find, replace)
    return make_plan(d, f"Replace text '{find}' -> '{replace}'", ents,
                     check=lambda e: e.TextString,
                     preview=lambda e: f"{e.TextString[:40]} -> {e.TextString.replace(find, replace)[:40]}",
                     apply_one=apply_one, skipped=len(found) - len(ents))


def backup(d):
    """Copy the saved DWG to a _mcp_backups folder beside it."""
    src = d.FullName
    folder = os.path.join(os.path.dirname(src), "_mcp_backups")
    os.makedirs(folder, exist_ok=True)
    name, ext = os.path.splitext(os.path.basename(src))
    dst = os.path.join(folder, f"{name}_{datetime.datetime.now():%Y%m%d_%H%M%S}{ext}")
    shutil.copy2(src, dst)
    return dst


# ---------------- THE ONLY WRITE PATH ----------------
@mcp.tool()
@logged
def apply_plan(plan_id: str) -> str:
    """Applies a dry-run plan ONLY if the user clicks Yes in the approval box on screen.
    Re-checks every entity first and saves a backup copy of the drawing before changing it."""
    p = PLANS.pop(plan_id, None)
    if not p: return "Unknown plan. Run a dry run first."
    if time.time() - p["created"] > PLAN_TTL_SECONDS:
        return "Plan expired. Run the dry run again."
    d = doc()
    if d.FullName != p["dwg"]: return "Active drawing changed since the dry run. Aborted."

    ents = []
    for handle, before, _ in p["items"]:
        try:
            e = d.HandleToObject(handle)
        except pythoncom.com_error:
            return f"Entity {handle} no longer exists. Run the dry run again. Aborted."
        if p["check"](e) != before:
            return f"Entity {handle} changed since the dry run. Run the dry run again. Aborted."
        ents.append(e)

    lines = [prev for _, _, prev in p["items"][:PREVIEW_LINES]]
    more = len(p["items"]) - len(lines)
    unsaved = "" if d.Saved else "\nWARNING: unsaved edits are NOT in the backup. Save first if you need them.\n"
    msg = (f"{os.path.basename(d.FullName)}\n{p['summary']}\n{len(ents)} entities\n\n" + "\n".join(lines)
           + (f"\n... and {more} more" if more > 0 else "")
           + f"\n\nA backup copy of the saved drawing is made before applying.{unsaved}\nPlan {plan_id}")
    ans = ctypes.windll.user32.MessageBoxW(0, msg, "AutoCAD-MCP - approve change",
            MB_YESNO | MB_ICONWARNING | MB_DEFBUTTON2 | MB_TOPMOST | MB_SYSTEMMODAL | MB_SETFOREGROUND)
    for e in ents:
        e.Highlight(False)
    if ans != IDYES:
        log(f"  REJECTED by user: plan {plan_id}")
        return "Rejected in AutoCAD. Nothing changed."
    if paused():
        log(f"  BLOCKED by pause after Yes: plan {plan_id}")
        return "AutoCAD-MCP was paused while the box was open. Nothing changed."

    try:
        bak = backup(d)
    except OSError as err:
        return f"Backup failed ({err}). Nothing changed."

    done, failed = 0, []
    d.StartUndoMark()
    try:
        for e in ents:
            try:
                p["apply_one"](e); done += 1
            except pythoncom.com_error as err:
                failed.append(f"{e.Handle}: {err}")
    finally:
        d.EndUndoMark()
    log(f"  APPLIED plan {plan_id}: {done} done, {len(failed)} failed, backup {bak}")
    report = f"Applied to {done} of {len(ents)} entities. Backup: {bak}"
    if failed:
        report += "\nFailed: " + "; ".join(failed[:10])
    return report


# =====================================================================
# DRAFTING JOBS: drawing_info -> dry_run_steps -> preview_and_approve -> verify_job
# =====================================================================
def P(x, y):
    return VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, (float(x), float(y), 0.0))


def P2D(points):
    flat = []
    for x, y in points:
        flat += [float(x), float(y)]
    return VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, tuple(flat))


@mcp.tool()
@logged
def drawing_info() -> str:
    """READ-ONLY. What Claude needs before drafting: units, scales, extents, current layer,
    layers (color, locked, frozen, off), text styles, dimension styles, block definitions."""
    d = doc()
    g = d.GetVariable
    def var(n):
        try:
            v = g(n)
            return [round(c, 4) for c in v][:2] if isinstance(v, (tuple, list)) else v
        except Exception:
            return None
    layers = [{"name": l.Name, "color": l.color, "locked": bool(l.Lock), "frozen": bool(l.Freeze),
               "on": bool(l.LayerOn)} for l in d.Layers]
    blocks = []
    for b in d.Blocks:
        n = b.Name
        if n.startswith("*") or getattr(b, "IsXRef", False) or getattr(b, "IsLayout", False):
            continue
        blocks.append(n)
    return json.dumps({
        "drawing": d.Name, "insunits": var("INSUNITS"), "lunits": var("LUNITS"),
        "dimscale": var("DIMSCALE"), "ltscale": var("LTSCALE"), "textsize": var("TEXTSIZE"),
        "current_layer": var("CLAYER"), "current_textstyle": var("TEXTSTYLE"), "current_dimstyle": var("DIMSTYLE"),
        "extmin": var("EXTMIN"), "extmax": var("EXTMAX"),
        "text_styles": [t.Name for t in d.TextStyles], "dim_styles": [t.Name for t in d.DimStyles],
        "layers": layers[:400], "blocks": blocks[:400]})


NEW_TYPES = {"line", "pline", "rect", "circle", "arc", "text", "mtext", "insert_block", "dim_aligned", "create_layer"}
EDIT_TYPES = {"move", "copy", "rotate", "scale", "erase", "set_layer", "set_text", "set_text_height", "offset",
              "set_attribute", "set_attribute_color"}


def _num(s, k, default=None, positive=False):
    v = s.get(k, default)
    if v is None:
        raise ValueError(f"'{k}' is missing")
    try:
        v = float(v)
    except (TypeError, ValueError):
        raise ValueError(f"'{k}' must be a number")
    if not math.isfinite(v) or abs(v) > 1e9:
        raise ValueError(f"'{k}' is out of range")
    if positive and v <= 0:
        raise ValueError(f"'{k}' must be greater than 0")
    return v


def _validate(d, steps, layer_names, locked, block_names):
    """Checks every step without touching the drawing. Returns preview lines and the
    'before' fingerprint of every existing entity the plan will edit."""
    if not isinstance(steps, list) or not steps:
        raise ValueError("steps must be a non-empty list")
    if len(steps) > MAX_STEPS:
        raise ValueError(f"{len(steps)} steps, more than the limit of {MAX_STEPS}")
    planned_layers, lines, touched, new_count = set(), [], {}, 0
    makes = {}   # step number -> True if the step creates entities ($n references)
    clayer = d.GetVariable("CLAYER")
    for i, s in enumerate(steps, 1):
        if not isinstance(s, dict):
            raise ValueError(f"step {i}: must be an object")
        t = str(s.get("type", "")).lower()
        try:
            if t not in NEW_TYPES | EDIT_TYPES:
                raise ValueError(f"unknown type '{t}'. Allowed: {', '.join(sorted(NEW_TYPES | EDIT_TYPES))}")
            if t == "create_layer":
                name = str(s.get("name", "")).strip()
                if not name: raise ValueError("'name' is missing")
                if name in layer_names: raise ValueError(f"layer '{name}' already exists")
                planned_layers.add(name)
                lines.append(f"{i}. new layer {name}")
                continue
            if t in NEW_TYPES:
                lay = s.get("layer") or clayer
                if lay not in layer_names and lay not in planned_layers:
                    raise ValueError(f"layer '{lay}' does not exist (add a create_layer step first)")
                if lay in locked: raise ValueError(f"layer '{lay}' is locked")
                if t == "line":
                    desc = f"line ({_num(s,'x1'):g},{_num(s,'y1'):g}) to ({_num(s,'x2'):g},{_num(s,'y2'):g})"
                elif t == "rect":
                    x1, y1, x2, y2 = _num(s,'x1'), _num(s,'y1'), _num(s,'x2'), _num(s,'y2')
                    if x1 == x2 or y1 == y2: raise ValueError("rectangle has zero width or height")
                    desc = f"rectangle ({x1:g},{y1:g}) to ({x2:g},{y2:g}), {abs(x2-x1):g} x {abs(y2-y1):g}"
                elif t == "pline":
                    pts = s.get("points")
                    if not isinstance(pts, list) or len(pts) < 2: raise ValueError("'points' needs 2 or more [x,y]")
                    for pt in pts:
                        _num({"x": pt[0], "y": pt[1]}, "x"); _num({"x": pt[0], "y": pt[1]}, "y")
                    desc = f"polyline {len(pts)} points{' closed' if s.get('closed') else ''}"
                elif t == "circle":
                    desc = f"circle centre ({_num(s,'x'):g},{_num(s,'y'):g}) r {_num(s,'r',positive=True):g}"
                elif t == "arc":
                    desc = (f"arc centre ({_num(s,'x'):g},{_num(s,'y'):g}) r {_num(s,'r',positive=True):g} "
                            f"{_num(s,'start_deg'):g} to {_num(s,'end_deg'):g} deg")
                elif t in ("text", "mtext"):
                    txt = str(s.get("text", ""))
                    if not txt: raise ValueError("'text' is empty")
                    h = _num(s, "height", positive=True)
                    if t == "mtext": _num(s, "width", positive=True)
                    desc = f"{t} '{txt[:30]}' h {h:g} at ({_num(s,'x'):g},{_num(s,'y'):g})"
                elif t == "insert_block":
                    name = str(s.get("name", ""))
                    if name not in block_names: raise ValueError(f"block '{name}' is not defined in this drawing")
                    desc = (f"block {name} at ({_num(s,'x'):g},{_num(s,'y'):g}) scale {_num(s,'scale',1,True):g} "
                            f"rot {_num(s,'rotation_deg',0):g}")
                elif t == "dim_aligned":
                    desc = f"dimension ({_num(s,'x1'):g},{_num(s,'y1'):g}) to ({_num(s,'x2'):g},{_num(s,'y2'):g})"
                    _num(s, "tx"); _num(s, "ty")
                new_count += 1
                makes[i] = True
                lines.append(f"{i}. ADD {desc} on {lay}")
                continue
            # edit steps
            refs = s.get("handles")
            if isinstance(refs, str): refs = [refs]
            if not isinstance(refs, list) or not refs: raise ValueError("'handles' is missing")
            for r in refs:
                r = str(r)
                if r.startswith("$"):
                    n = int(r[1:]) if r[1:].isdigit() else 0
                    if not makes.get(n) or n >= i:
                        raise ValueError(f"'{r}' must point to an earlier step that creates entities")
                    continue
                try:
                    e = d.HandleToObject(r)
                except Exception:
                    raise ValueError(f"handle {r} does not exist")
                if e.Layer in locked: raise ValueError(f"handle {r} is on locked layer {e.Layer}")
                touched[r] = (e.ObjectName, e.Layer, _bbox(e))
            n = len(refs)
            if t == "move":
                desc = f"MOVE {n} by ({_num(s,'dx'):g},{_num(s,'dy'):g})"
            elif t == "copy":
                desc = f"COPY {n} by ({_num(s,'dx'):g},{_num(s,'dy'):g})"; makes[i] = True; new_count += n
            elif t == "rotate":
                desc = f"ROTATE {n} {_num(s,'deg'):g} deg about ({_num(s,'x'):g},{_num(s,'y'):g})"
            elif t == "scale":
                desc = f"SCALE {n} x{_num(s,'factor',positive=True):g} about ({_num(s,'x'):g},{_num(s,'y'):g})"
            elif t == "erase":
                desc = f"ERASE {n} (shown red in preview)"
            elif t == "set_layer":
                lay = str(s.get("layer", ""))
                if lay not in layer_names and lay not in planned_layers: raise ValueError(f"layer '{lay}' does not exist")
                if lay in locked: raise ValueError(f"layer '{lay}' is locked")
                desc = f"LAYER of {n} -> {lay}"
            elif t == "set_text":
                if "text" not in s: raise ValueError("'text' is missing")
                desc = f"TEXT of {n} -> '{str(s['text'])[:30]}'"
            elif t == "set_text_height":
                desc = f"TEXT HEIGHT of {n} -> {_num(s,'height',positive=True):g}"
            elif t == "set_attribute":
                tag = str(s.get("tag", "")).upper(); idx = int(s.get("index", 0))
                if not tag or "text" not in s: raise ValueError("'tag' and 'text' are required")
                for r in refs:
                    if str(r).startswith("$"): continue
                    e = d.HandleToObject(str(r))
                    if not getattr(e, "HasAttributes", False): raise ValueError(f"handle {r} has no attributes")
                    if len([a for a in e.GetAttributes() if a.TagString.upper() == tag]) <= idx:
                        raise ValueError(f"handle {r} has no attribute {tag} #{idx}")
                desc = f"ATTRIBUTE {tag}{'#' + str(idx) if idx else ''} of {n} -> '{str(s['text'])[:30]}'"
            elif t == "set_attribute_color":
                tag = str(s.get("tag", "")).upper(); idx = int(s.get("index", 0))
                try: color = int(s.get("color"))
                except (TypeError, ValueError): raise ValueError("'color' must be an AutoCAD color index")
                if color < 1 or color > 256: raise ValueError("'color' must be between 1 and 256")
                if not tag: raise ValueError("'tag' is missing")
                for r in refs:
                    if str(r).startswith("$"): continue
                    e = d.HandleToObject(str(r))
                    if not getattr(e, "HasAttributes", False): raise ValueError(f"handle {r} has no attributes")
                    if len([a for a in e.GetAttributes() if a.TagString.upper() == tag]) <= idx:
                        raise ValueError(f"handle {r} has no attribute {tag} #{idx}")
                desc = f"ATTRIBUTE COLOR {tag}{'#' + str(idx) if idx else ''} of {n} -> ACI {color}"
            elif t == "offset":
                desc = f"OFFSET {n} by {_num(s,'distance'):g}"; makes[i] = True; new_count += n
            lines.append(f"{i}. {desc}")
        except ValueError as err:
            raise ValueError(f"step {i} ({t or '?'}): {err}")
    if new_count + len(touched) > MAX_ENTITIES:
        raise ValueError(f"plan touches more than {MAX_ENTITIES} entities")
    return lines, touched


@mcp.tool()
@logged
def dry_run_steps(strategy: str, assumptions: str, steps: list[dict]) -> str:
    """DRY RUN for any drafting job. Changes nothing. strategy: what you will do and why.
    assumptions: every size/layer/position you assumed (the user sees these). steps: list of
    objects, coordinates in drawing units, angles in degrees, 'layer' optional (default current):
      {"type":"line","x1","y1","x2","y2"}   {"type":"rect","x1","y1","x2","y2"}
      {"type":"pline","points":[[x,y],...],"closed":true}   {"type":"circle","x","y","r"}
      {"type":"arc","x","y","r","start_deg","end_deg"}
      {"type":"text","x","y","text","height","rotation_deg"}  {"type":"mtext","x","y","width","text","height"}
      {"type":"insert_block","name","x","y","scale","rotation_deg","attributes":{"TAG":"value"}}
      {"type":"dim_aligned","x1","y1","x2","y2","tx","ty"}   {"type":"create_layer","name","color"}
      {"type":"move"|"copy","handles":[...],"dx","dy"}  {"type":"rotate","handles","x","y","deg"}
      {"type":"scale","handles","x","y","factor"}  {"type":"erase","handles"}
      {"type":"set_layer","handles","layer"}  {"type":"set_text","handles","text"}
      {"type":"set_text_height","handles","height"}  {"type":"offset","handles","distance"}
      {"type":"set_attribute","handles","tag","index"(0 = first attribute with that tag),"text"}
      {"type":"set_attribute_color","handles","tag","index","color"(AutoCAD color index)}
    handles may be existing handles or "$n" = everything created by earlier step n."""
    if not strategy.strip() or not assumptions.strip():
        return "Write the strategy and the assumptions first (the user reads them). No plan created."
    d = doc()
    layer_names = {l.Name for l in d.Layers}
    locked = locked_layers(d)
    block_names = {b.Name for b in d.Blocks if not b.Name.startswith("*")}
    try:
        lines, touched = _validate(d, steps, layer_names, locked, block_names)
    except ValueError as err:
        return f"Plan not valid: {err}. No plan created."
    for h in touched:
        try: d.HandleToObject(h).Highlight(True)
        except Exception: pass
    pid = uuid.uuid4().hex[:8]
    PLANS[pid] = {"kind": "steps", "dwg": d.FullName, "created": time.time(), "steps": steps,
                  "strategy": strategy, "assumptions": assumptions, "lines": lines, "touched": touched}
    log(f"  PLAN {pid} STRATEGY: {strategy[:300]} | ASSUMPTIONS: {assumptions[:300]}")
    return json.dumps({"plan_id": pid, "status": "NOT applied - dry run only", "steps": lines,
                       "existing_entities_touched": len(touched),
                       "next": "preview_and_approve(plan_id) draws the preview; the user clicks Keep or Undo",
                       "expires_minutes": PLAN_TTL_SECONDS // 60})


def _run_step(d, s, created_by, i, undo):
    """Runs one step. Every change is recorded in undo so it can be reverted exactly."""
    t = s["type"].lower()
    ms = d.ModelSpace
    lay = s.get("layer") or d.GetVariable("CLAYER")
    new = []
    if t == "create_layer":
        l = d.Layers.Add(s["name"])
        if s.get("color"): l.color = int(s["color"])
        undo.append(("layer", s["name"]))
        return []
    if t == "line":
        new = [ms.AddLine(P(s["x1"], s["y1"]), P(s["x2"], s["y2"]))]
    elif t == "rect":
        x1, y1, x2, y2 = (float(s[k]) for k in ("x1", "y1", "x2", "y2"))
        e = ms.AddLightWeightPolyline(P2D([(x1, y1), (x2, y1), (x2, y2), (x1, y2)])); e.Closed = True; new = [e]
    elif t == "pline":
        e = ms.AddLightWeightPolyline(P2D(s["points"]))
        if s.get("closed"): e.Closed = True
        new = [e]
    elif t == "circle":
        new = [ms.AddCircle(P(s["x"], s["y"]), float(s["r"]))]
    elif t == "arc":
        new = [ms.AddArc(P(s["x"], s["y"]), float(s["r"]), math.radians(float(s["start_deg"])),
                         math.radians(float(s["end_deg"])))]
    elif t == "text":
        e = ms.AddText(str(s["text"]), P(s["x"], s["y"]), float(s["height"]))
        e.Rotation = math.radians(float(s.get("rotation_deg", 0))); new = [e]
    elif t == "mtext":
        e = ms.AddMText(P(s["x"], s["y"]), float(s["width"]), str(s["text"]))
        e.Height = float(s["height"]); new = [e]
    elif t == "insert_block":
        sc = float(s.get("scale", 1))
        e = ms.InsertBlock(P(s["x"], s["y"]), s["name"], sc, sc, sc, math.radians(float(s.get("rotation_deg", 0))))
        vals = {str(k).upper(): str(v) for k, v in (s.get("attributes") or {}).items()}
        if vals and e.HasAttributes:
            for a in e.GetAttributes():
                if a.TagString.upper() in vals:
                    a.TextString = vals[a.TagString.upper()]
        new = [e]
    elif t == "dim_aligned":
        new = [ms.AddDimAligned(P(s["x1"], s["y1"]), P(s["x2"], s["y2"]), P(s["tx"], s["ty"]))]
    if new:
        for e in new:
            e.Layer = lay
            undo.append(("created", e.Handle))
        return new

    # edit steps
    refs = s["handles"] if isinstance(s["handles"], list) else [s["handles"]]
    ents = []
    for r in refs:
        r = str(r)
        ents += created_by.get(int(r[1:]), []) if r.startswith("$") else [d.HandleToObject(r)]
    out = []
    for e in ents:
        if t == "move":
            e.Move(P(0, 0), P(s["dx"], s["dy"])); undo.append(("move", e.Handle, float(s["dx"]), float(s["dy"])))
        elif t == "copy":
            c = e.Copy(); c.Move(P(0, 0), P(s["dx"], s["dy"])); undo.append(("created", c.Handle)); out.append(c)
        elif t == "rotate":
            rad = math.radians(float(s["deg"]))
            e.Rotate(P(s["x"], s["y"]), rad); undo.append(("rotate", e.Handle, float(s["x"]), float(s["y"]), rad))
        elif t == "scale":
            f = float(s["factor"])
            e.ScaleEntity(P(s["x"], s["y"]), f); undo.append(("scale", e.Handle, float(s["x"]), float(s["y"]), f))
        elif t == "erase":
            undo.append(("erase", e.Handle, e.color)); e.color = 1   # red until Keep
        elif t == "set_layer":
            undo.append(("prop", e.Handle, "Layer", e.Layer)); e.Layer = s["layer"]
        elif t == "set_text":
            undo.append(("prop", e.Handle, "TextString", e.TextString)); e.TextString = str(s["text"])
        elif t == "set_text_height":
            undo.append(("prop", e.Handle, "Height", e.Height)); e.Height = float(s["height"])
        elif t == "set_attribute":
            tag = str(s["tag"]).upper(); idx = int(s.get("index", 0))
            a = [x for x in e.GetAttributes() if x.TagString.upper() == tag][idx]
            undo.append(("attr", e.Handle, tag, idx, a.TextString)); a.TextString = str(s["text"])
        elif t == "set_attribute_color":
            tag = str(s["tag"]).upper(); idx = int(s.get("index", 0)); color = int(s["color"])
            a = [x for x in e.GetAttributes() if x.TagString.upper() == tag][idx]
            undo.append(("attr_color", e.Handle, tag, idx, int(a.Color))); a.Color = color
        elif t == "offset":
            for c in e.Offset(float(s["distance"])):
                undo.append(("created", c.Handle)); out.append(c)
    return out


def _revert(d, undo):
    """Undo everything the preview did, newest first. Returns the problems, if any."""
    problems = []
    for rec in reversed(undo):
        try:
            kind = rec[0]
            if kind == "layer":
                d.Layers.Item(rec[1]).Delete()
                continue
            e = d.HandleToObject(rec[1])
            if kind == "created": e.Delete()
            elif kind == "move": e.Move(P(rec[2], rec[3]), P(0, 0))
            elif kind == "rotate": e.Rotate(P(rec[2], rec[3]), -rec[4])
            elif kind == "scale": e.ScaleEntity(P(rec[2], rec[3]), 1.0 / rec[4])
            elif kind == "erase": e.color = rec[2]
            elif kind == "prop": setattr(e, rec[2], rec[3])
            elif kind == "attr":
                [x for x in e.GetAttributes() if x.TagString.upper() == rec[2]][rec[3]].TextString = rec[4]
            elif kind == "attr_color":
                [x for x in e.GetAttributes() if x.TagString.upper() == rec[2]][rec[3]].Color = rec[4]
        except Exception as err:
            problems.append(f"{rec[0]} {rec[1]}: {str(err)[:60]}")
    return problems


def _zoom_to(d, handles):
    boxes = []
    for h in handles:
        try:
            b = _bbox(d.HandleToObject(h))
            if b: boxes.append(b)
        except Exception:
            pass
    if not boxes:
        return
    x1, y1 = min(b[0] for b in boxes), min(b[1] for b in boxes)
    x2, y2 = max(b[2] for b in boxes), max(b[3] for b in boxes)
    pad = max(x2 - x1, y2 - y1, 1.0) * 0.25
    try:
        d.Application.ZoomWindow(P(x1 - pad, y1 - pad), P(x2 + pad, y2 + pad))
    except Exception:
        pass


@mcp.tool()
@logged
def preview_and_approve(plan_id: str) -> str:
    """Draws the plan in AutoCAD as a PREVIEW (a backup copy is saved first; erased items show red),
    zooms to it, and asks the user Keep or Undo in a box on screen. Undo reverts everything."""
    p = PLANS.get(plan_id)
    if not p or p.get("kind") != "steps":
        return "Unknown drafting plan. Run dry_run_steps first. Nothing changed."
    if time.time() - p["created"] > PLAN_TTL_SECONDS:
        PLANS.pop(plan_id, None)
        return "Plan expired. Run dry_run_steps again. Nothing changed."
    d = doc()
    if d.FullName != p["dwg"]:
        return "Active drawing changed since the dry run. Aborted. Nothing changed."
    for h, before in p["touched"].items():
        try:
            e = d.HandleToObject(h)
        except Exception:
            return f"Entity {h} no longer exists. Run dry_run_steps again. Aborted. Nothing changed."
        if (e.ObjectName, e.Layer, _bbox(e)) != tuple(before):
            return f"Entity {h} changed since the dry run. Run dry_run_steps again. Aborted. Nothing changed."
        e.Highlight(False)
    PLANS.pop(plan_id, None)
    try:
        bak = backup(d)
    except OSError as err:
        return f"Backup failed ({err}). Nothing changed."

    undo, created_by = [], {}
    d.StartUndoMark()
    try:
        for i, s in enumerate(p["steps"], 1):
            created_by[i] = _run_step(d, s, created_by, i, undo)
    except Exception as err:
        problems = _revert(d, undo)
        d.EndUndoMark()
        log(f"  PREVIEW FAILED plan {plan_id} at step {i}: {err}; revert problems: {problems}")
        return (f"Step {i} failed in AutoCAD ({str(err)[:120]}). Preview reverted"
                + (f" with problems: {problems}. Backup: {bak}" if problems else ". Nothing changed."))
    handles = [r[1] for r in undo if r[0] != "layer"]
    _zoom_to(d, handles)
    try: d.Regen(1)
    except Exception: pass

    lines = p["lines"][:PREVIEW_LINES]
    more = len(p["lines"]) - len(lines)
    unsaved = "" if d.Saved else "\nNote: edits made before this were unsaved; the backup has the last SAVED version.\n"
    msg = (f"{ntpath.basename(d.FullName)}\nPREVIEW IS DRAWN - look at the drawing now (you can zoom/pan; red = will be erased).\n\n"
           f"Strategy: {p['strategy'][:250]}\nAssumptions: {p['assumptions'][:250]}\n\n" + "\n".join(lines)
           + (f"\n... and {more} more steps" if more > 0 else "")
           + f"\n\nYES = keep these changes        NO = undo everything\n{unsaved}Backup: {ntpath.basename(bak)}\nPlan {plan_id}")
    ans = ctypes.windll.user32.MessageBoxW(0, msg, "AutoCAD-MCP - keep or undo?",
            MB_YESNO | MB_ICONWARNING | MB_DEFBUTTON2 | MB_TOPMOST | MB_SYSTEMMODAL | MB_SETFOREGROUND)

    if ans != IDYES or paused():
        problems = _revert(d, undo)
        d.EndUndoMark()
        why = "Undone by user" if ans != IDYES else "Paused while the box was open"
        log(f"  UNDONE plan {plan_id} ({why}); problems: {problems}")
        if problems:
            return f"{why}, but some items did not revert: {problems}. Backup: {bak}"
        return f"{why}. Preview reverted. Nothing changed."

    failed = []
    for rec in undo:
        if rec[0] == "erase":
            try: d.HandleToObject(rec[1]).Delete()
            except Exception as err: failed.append(f"erase {rec[1]}: {str(err)[:60]}")
    d.EndUndoMark()
    erased = {r[1] for r in undo if r[0] == "erase"}
    kept = [h for h in dict.fromkeys(r[1] for r in undo if r[0] in ("created", "move", "rotate", "scale", "prop", "attr", "attr_color"))
            if h not in erased]
    DONE_JOBS[plan_id] = {"kept": kept, "erased": [r[1] for r in undo if r[0] == "erase"],
                          "layers": [r[1] for r in undo if r[0] == "layer"], "steps": len(p["steps"])}
    log(f"  KEPT plan {plan_id}: {len(kept)} entities, {len(DONE_JOBS[plan_id]['erased'])} erased, backup {bak}")
    return json.dumps({"result": "KEPT by user", "plan_id": plan_id, "entities_added_or_changed": len(kept),
                       "erased": len(DONE_JOBS[plan_id]["erased"]), "erase_failures": failed, "backup": bak,
                       "next": "verify_job(plan_id), then check_layout / capture_png, then report to the user"})


@mcp.tool()
@logged
def verify_job(plan_id: str) -> str:
    """READ-ONLY. After Keep: confirms every added/changed entity exists (with its layer, bbox,
    text) and every erased one is gone. Say the job is finished only if ok is true."""
    j = DONE_JOBS.get(plan_id)
    if not j:
        return "No kept job with that id. Nothing to verify."
    d = doc()
    present, missing, still_there = [], [], []
    for h in dict.fromkeys(j["kept"]):
        try:
            e = d.HandleToObject(h); present.append(_info(e, _bbox(e)))
        except Exception:
            missing.append(h)
    for h in j["erased"]:
        try:
            d.HandleToObject(h); still_there.append(h)
        except Exception:
            pass
    ok = not missing and not still_there
    return json.dumps({"plan_id": plan_id, "ok": ok, "entities": present[:200], "missing": missing,
                       "erase_not_done": still_there, "layers_created": j["layers"]})


# =====================================================================
# P&ID OPC (off-page connector) NUMBERING
#   opc_connect - every layout of the CONNECTED drawing is a sheet (number from AEC_SHEET_INFO or a
#                 title-block attribute; if missing, you select it on screen once). Each model-space
#                 OPC belongs to the layout whose viewport shows it. Pairs, numbers per sheet pair,
#                 discrepancies + suggested fixes, dry-run plan. Then preview_and_approve.
#   opc_finish  - re-reads everything, runs the QC checks, Save As window for the Excel log.
# Settings: opc_config.json beside this file (created on first use; edit to match your blocks).
# =====================================================================
import difflib, re

OPC_CONFIG_FILE = os.path.join(HERE, "opc_config.json")
OPC_DEFAULTS = {
    "opc_blocks": ["opc", "BMCD_PAGECON_1"],          # block names (xref prefix ignored), case-insensitive
    "sheet_tag": "SHEET_NO",                         # left cell: the OTHER sheet's drawing number
    "connector_tag": "CONNECTOR_ID",                 # right cell: 01, 02 ...
    "description_tag": "DESCRIPTION",                # text above (may repeat for several lines)
    "title_block_tags": ["AEC_SHEET_ID", "DWG_NO", "DWGNO", "DWG_NUMBER", "DRAWING_NO", "DRAWING_NUMBER",
                         "DRAWINGNUMBER", "SHEET_NUMBER", "SHEETNO", "DOC_NO", "DOCUMENT_NUMBER"],
    "number_width": 2,                               # 1 -> "01"
    "opc_length": 1.6,                               # square end to arrow tip if the block cannot be read
    "line_tag": "LINE_NO",                           # optional OPC attribute with the line number
    "line_number_regex": "\\d+(?:-\\d+/\\d+)?\"?-[A-Z]{1,4}-[A-Z0-9]{2,6}-[A-Z0-9]{2,8}",
    "line_number_radius": 3.0,                       # look for a line-number text this close to the OPC
    "pair_scope": "sheet_pair",                      # or "project": numbers unique across all drawings
    "number_format": "02",                           # 01, 02 ...
    "preserve_existing": True,
    "reuse_retired_numbers": False,
    "apply_drawing_suggestions": True,               # plan the left half (approval needed); best guess when several drawings fit
    "sheet_number_regex": "[A-Z]{1,4}-?\\d{1,4}[A-Z]?(?:-[A-Z0-9]{1,3})?",   # a drawing number written in model space
    "model_sheet_band": 4.0,                         # look this far below a drawing (model units) for its number
    "equipment_regex": "\\b[A-Z]{1,4}-\\d{2,5}[A-Z]?\\b",     # tag at the far end of a pipe run, e.g. T-1050
    "trace_gap": 1.0,                                # jump gaps up to this (valves, flanges) when following a pipe
    "trace_tag_radius": 1.5,                         # a line-number text this close to the traced pipe counts
    "trace_max_segments": 120,
    "report_folder": "",                             # empty: beside the drawing (local folder for ACC / cloud paths)
    "cloud_path_markers": ["\\ACCDocs\\", "\\BIM 360\\", "\\Autodesk Docs\\"],
}
OPC_LAST = {}


def opc_config():
    cfg = dict(OPC_DEFAULTS)
    if os.path.exists(OPC_CONFIG_FILE):
        try:
            with open(OPC_CONFIG_FILE, encoding="utf-8") as f:
                cfg.update(json.load(f))
        except Exception:
            pass
    else:
        with open(OPC_CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(OPC_DEFAULTS, f, indent=2)
    return cfg


def _bname(e):
    try: n = e.EffectiveName
    except Exception: n = e.Name
    return n.split("|")[-1].upper()


def _attrs(e):
    out = []
    try:
        if e.HasAttributes:
            out = [(a.TagString.upper(), a.TextString) for a in e.GetAttributes()]
    except Exception:
        pass
    return out


def _sheet_number(d, cfg):
    """The drawing's own number, from a title block attribute in any layout (model space last)."""
    tags = [t.upper() for t in cfg["title_block_tags"]]
    opc = {b.upper() for b in cfg["opc_blocks"]}
    spaces = []
    try:
        for lay in d.Layouts:
            if lay.Name != "Model": spaces.append(lay.Block)
    except Exception:
        pass
    spaces.append(d.ModelSpace)
    for sp in spaces:
        for e in sp:
            if e.ObjectName != "AcDbBlockReference" or _bname(e) in opc: continue
            for tag, val in _attrs(e):
                if tag in tags and val.strip():
                    return val.strip(), f"{_bname(e)}.{tag}"
    return None, None


def _core(lines):
    t = " ".join(x.strip() for x in lines if x.strip()).upper()
    t = re.sub(r"\s+", " ", t)
    m = re.match(r"^(FROM|TO)\b\s*", t)
    return (m.group(1) if m else ""), (t[m.end():] if m else t)


def _opc_record(e, cfg):
    st, ct, dt = cfg["sheet_tag"].upper(), cfg["connector_tag"].upper(), cfg["description_tag"].upper()
    lt = (cfg.get("line_tag") or "").upper()
    at = _attrs(e)
    desc = [v for t, v in at if t == dt]
    direction, core = _core(desc)
    ip = e.InsertionPoint
    sgn = 1 if e.XScaleFactor >= 0 else -1          # mirrored block: arrow points the other way
    return {"handle": e.Handle, "block": _bname(e), "target": next((v.strip() for t, v in at if t == st), ""),
            "connector": next((v.strip() for t, v in at if t == ct), ""), "desc_lines": desc,
            "dir": direction, "core": core, "x": round(ip[0], 3), "y": round(ip[1], 3),
            "rot": round(math.degrees(e.Rotation)) % 360,
            "ax": sgn * math.cos(e.Rotation), "ay": sgn * math.sin(e.Rotation),
            "scale": abs(e.XScaleFactor) or 1.0, "io": "?", "line": None, "service": "", "line_no": "",
            "line_attr": next((v.strip() for t, v in at if lt and t == lt), ""), "sheet": "", "layout": "", "doc": ""}


def _opc_len(d, name, cache={}):
    """Square end to arrow tip, read from the drawing's own OPC block definition (longest line x)."""
    key = (d.FullName, name)
    if key not in cache:
        L = 0.0
        try:
            for e in d.Blocks.Item(name):
                if e.ObjectName == "AcDbLine":
                    L = max(L, abs(e.StartPoint[0]), abs(e.EndPoint[0]))
        except Exception:
            pass
        cache[key] = L or None
    return cache[key]


def _read_opcs(d, cfg):
    opc = {b.upper() for b in cfg["opc_blocks"]}
    out = []
    for e in d.ModelSpace:
        if e.ObjectName == "AcDbBlockReference" and _bname(e) in opc:
            o = _opc_record(e, cfg)
            try: nm = e.EffectiveName
            except Exception: nm = e.Name
            o["len"] = _opc_len(d, nm) or cfg.get("opc_length", 1.6)
            out.append(o)
    return out


VP_LISP = ('(defun mcp-vpinfo (out / f ss i ed c) (setq f (open out "w")) '
           '(if (setq ss (ssget "_X" (list (cons 0 "VIEWPORT")))) (progn (setq i 0) (repeat (sslength ss) '
           '(setq ed (entget (ssname ss i)) c (cdr (assoc 12 ed))) '
           '(write-line (strcat (cdr (assoc 5 ed)) "|" (rtos (car c) 2 6) "|" (rtos (cadr c) 2 6) "|" '
           '(rtos (cdr (assoc 45 ed)) 2 6) "|" (rtos (cdr (assoc 40 ed)) 2 6) "|" (rtos (cdr (assoc 41 ed)) 2 6) "|" '
           '(rtos (car (cdr (assoc 17 ed))) 2 6) "|" (rtos (cadr (cdr (assoc 17 ed))) 2 6) "|" '
           '(rtos (car (cdr (assoc 10 ed))) 2 6) "|" (rtos (cadr (cdr (assoc 10 ed))) 2 6) "|" (rtos (cdr (assoc 51 ed)) 2 6)) f) '
           '(setq i (1+ i))))) (close f) (princ))')


def _vp_views(d):
    """Model-space view of every viewport, by handle: (cx, cy, view_h, paper_w, paper_h).
    COM does not expose a viewport's view centre, so a read-only LISP writes it to a temp file.
    Works on the active drawing only."""
    try:
        if d.FullName != app().ActiveDocument.FullName: return None
    except Exception:
        return None
    out = os.path.join(tempfile.gettempdir(), f"mcp_vp_{os.getpid()}.txt").replace("\\", "/")
    try: os.remove(out)
    except OSError: pass
    d.SendCommand(VP_LISP + f' (mcp-vpinfo "{out}") ')
    for _ in range(40):
        if os.path.exists(out): break
        time.sleep(0.25)
    time.sleep(0.3)
    res = {}
    try:
        for ln in open(out, encoding="utf-8", errors="replace"):
            h, *v = ln.strip().split("|")
            if len(v) == 10: res[h.upper()] = tuple(float(x) for x in v)
    except OSError:
        return None
    return res


PICK_LISP = ('(defun mcp-pickno (out / r e ed f nm ins) (setq f (open out "w")) '
             '(setq r (nentsel "\nAutoCAD-MCP: select the SHEET NUMBER text on this sheet: ")) '
             '(if r (progn (setq e (car r) ed (entget e) nm "" ins nil) '
             '(if (= (length r) 4) (progn (setq ins (entget (last (cadddr r))) nm (cdr (assoc 2 ins))))) '
             '(write-line (strcat (cdr (assoc 0 ed)) "|" (if (= (cdr (assoc 0 ed)) "ATTRIB") (cdr (assoc 2 ed)) "") "|" '
             '(cdr (assoc 1 ed)) "|" (rtos (car (cdr (assoc 10 ed))) 2 6) "|" (rtos (cadr (cdr (assoc 10 ed))) 2 6) "|" '
             'nm "|" (if (and ins (= 4 (logand 4 (cdr (assoc 70 (tblsearch "BLOCK" nm)))))) "XREF" "")) f)) '
             '(write-line "NONE" f)) (close f) (princ))')


def _save_cfg(cfg):
    keep = {k: cfg[k] for k in cfg}
    with open(OPC_CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(keep, f, indent=2)


def _ask_sheet_pick(d, layout_name, cfg):
    """Sheet number not found on a layout: ask the user to select it on screen once.
    Saves the rule in opc_config.json so every other layout is read the same way.
    Returns (number, note)."""
    if ctypes.windll.user32.MessageBoxW(0, f"Sheet number not found on layout '{layout_name}'.\n\n"
                             "Click OK, then select the sheet number text on that sheet in AutoCAD.\n"
                             "Click Cancel to skip this layout.",
                          "AutoCAD-MCP - pick sheet number", 0x1 | 0x40 | 0x1000 | 0x40000) != 1:
        return None, f"{layout_name}: sheet number pick skipped by user"
    try:
        d.ActiveLayout = d.Layouts.Item(layout_name)
        d.ActiveSpace = 0
    except Exception:
        pass
    out = os.path.join(tempfile.gettempdir(), f"mcp_pick_{os.getpid()}.txt").replace("\\", "/")
    try: os.remove(out)
    except OSError: pass
    d.SendCommand(PICK_LISP + f' (mcp-pickno "{out}") ')
    for _ in range(480):                       # up to 2 minutes for the pick
        if os.path.exists(out): break
        time.sleep(0.25)
    time.sleep(0.3)
    try:
        ln = open(out, encoding="utf-8", errors="replace").read().strip()
    except OSError:
        return None, f"{layout_name}: no pick received within 2 minutes"
    if ln == "NONE" or "|" not in ln:
        return None, f"{layout_name}: nothing selected"
    kind, tag, val, x, y, blk, xref = (ln.split("|") + [""] * 7)[:7]
    if kind == "ATTRIB" and tag:
        cfg["title_block_tags"] = [tag.upper()] + [t for t in cfg["title_block_tags"] if t.upper() != tag.upper()]
        _save_cfg(cfg)
        return val.strip(), f"{layout_name}: sheet number rule saved - attribute {tag.upper()}"
    if xref or blk:
        return None, (f"{layout_name}: the picked text is inside {'xref' if xref else 'block'} {blk} - it is the same "
                      "on every sheet. Pick an attribute or a plain text on the sheet instead.")
    if kind in ("TEXT", "MTEXT"):
        cfg["sheet_text_point"] = [float(x), float(y)]
        _save_cfg(cfg)
        return val.strip(), f"{layout_name}: sheet number rule saved - text at paper point {float(x):.2f},{float(y):.2f}"
    return None, f"{layout_name}: picked a {kind}, not a text or attribute"


def _text_at(lay, pt, tol=0.6):
    """All texts at the saved sheet-number point on a layout -> list of strings."""
    out = []
    for e in lay.Block:
        if e.ObjectName not in ("AcDbText", "AcDbMText"): continue
        try:
            ip = e.InsertionPoint
            if math.hypot(ip[0] - pt[0], ip[1] - pt[1]) > tol: continue
            t = re.sub(r"\\[A-Za-z][^;]*;|[{}]", "", e.TextString).strip()
        except Exception:
            continue
        if t: out.append(t)
    return out


def _pick_text(lay, texts):
    """Several texts stacked at the sheet-number spot: prefer the one that matches the layout name."""
    if not texts: return None, None
    ln = lay.Name.strip().upper()
    exact = [t for t in texts if t.upper() == ln]
    if exact: no = exact[0]
    else:
        pre = sorted((t for t in texts if ln.startswith(t.upper()) or t.upper().startswith(ln)), key=len)
        no = pre[0] if pre else texts[0]
    others = [t for t in texts if t != no]
    return no, (f"{len(texts)} texts stacked at the sheet-number spot: {', '.join(texts)} - used {no}" if others else None)


def _model_text_below(ex, wins, cfg, prefixes=None):
    """Sheet number written in model space just below a drawing (the area a viewport shows).
    ex = the model-space geometry / text export; wins = the viewport windows (x1, y1, x2, y2).
    -> the nearest text under any window that looks like a drawing number, or None."""
    if not ex or not wins:
        return None
    rx = re.compile(cfg.get("sheet_number_regex") or r"$^", re.I)
    pre = re.compile(r"^(?:DWG|DRAWING|SHEET)\s*(?:NO\.?|NUMBER|#)?\s*[:.]?\s*", re.I)
    best = None
    for (x1, y1, x2, y2) in wins:
        band = max(float(cfg.get("model_sheet_band", 4.0)), 0.35 * (y2 - y1))
        for gx in range(int(x1 // 5) - 1, int(x2 // 5) + 2):
            for gy in range(int((y1 - band) // 5) - 1, int(y1 // 5) + 2):
                for tx, ty, t in ex["texts"].get((gx, gy), ()):
                    if not (x1 <= tx <= x2 and y1 - band <= ty <= y1 + 0.5): continue
                    s = pre.sub("", re.sub(r"\\[A-Za-z][^;]*;|[{}]", "", t).strip()).strip()
                    if not rx.fullmatch(s): continue
                    if prefixes and (re.match(r"[A-Za-z]+", s) or re.match(r"", s)).group().upper() not in prefixes: continue
                    dist = abs(ty - y1)
                    if best is None or dist < best[0]: best = (dist, s)
    return best[1] if best else None


def _layout_sheets(d, cfg, notes, ask=True, ex=None):
    """One entry per paper-space layout: sheet number, model-space windows its viewports show,
    and OPCs placed directly on the layout."""
    tags = [t.upper() for t in cfg["title_block_tags"]]
    opc = {b.upper() for b in cfg["opc_blocks"]}
    out, views = [], _vp_views(d)
    # letters of the layout names (PD, FD, MF ...): a model-space text must start with one of them to count as a sheet number
    prefixes = {m.group().upper() for L in d.Layouts if L.Name != "Model"
                for m in [re.match(r"[A-Za-z]+(?=-?\d)", L.Name.strip())] if m}
    if views is None:
        notes.append(f"{d.Name}: viewports could not be read (make it the active drawing)")
    for lay in sorted(d.Layouts, key=lambda L: L.TabOrder):
        if lay.Name == "Model": continue
        no, src, wins, paper_opcs, first_vp = None, None, [], [], True
        for e in lay.Block:
            on = e.ObjectName
            if on == "AcDbViewport":
                v = (views or {}).get(e.Handle.upper())
                if not v or v[3] <= 0 or v[4] <= 0: continue
                cx, cy, vh, pw, ph, tx, ty, px, py, tw = v
                mx, my = cx + tx, cy + ty         # model centre = view centre + view target
                # the layout's own paper-space viewport shows paper 1:1 at its own centre: not a sheet view
                if abs(mx - px) < 1e-3 and abs(my - py) < 1e-3 and abs(vh - ph) < 1e-3: continue
                if abs(tw) > 1e-6:
                    notes.append(f"{lay.Name}: viewport {e.Handle} is twisted - its area is approximate")
                hh, hw = vh / 2, vh * pw / ph / 2
                wins.append((mx - hw, my - hh, mx + hw, my + hh))
            elif on == "AcDbBlockReference":
                if _bname(e) in opc:
                    paper_opcs.append(_opc_record(e, cfg)); continue
                if not no:
                    for tag in tags:
                        val = next((v for t, v in _attrs(e) if t == tag and v.strip()), None)
                        if val:
                            no, src = val.strip(), f"{_bname(e)}.{tag}"; break
        aliases = {lay.Name.strip().upper()}
        if not no and cfg.get("sheet_text_point"):
            texts = _text_at(lay, cfg["sheet_text_point"])
            no, stack = _pick_text(lay, texts)
            if no: src = "text at saved point"
            if stack: notes.append(f"{lay.Name}: {stack}")
            ln = lay.Name.strip().upper()
            aliases |= {t.upper() for t in texts if t.upper().startswith(ln)}
        if not no and wins:             # no title-block number: the number written under the drawing in model space
            no = _model_text_below(ex, wins, cfg, prefixes)
            if no: src = "model-space text below the drawing"
        if not no and not wins and not paper_opcs:
            continue                    # empty / cover layout without a sheet: ignore
        if not no and ask:
            no, note = _ask_sheet_pick(d, lay.Name, cfg)
            notes.append(note)
            tags = [t.upper() for t in cfg["title_block_tags"]]
            if no: src = "picked by user"
        if no:
            out.append({"sheet": no, "layout": lay.Name, "source": src, "windows": wins, "paper_opcs": paper_opcs,
                        "aliases": aliases | {no.upper()}})
        else:
            notes.append(f"{lay.Name}: no sheet number - its OPCs are not checked")
    return out


ENDS_LISP = ('(defun mcp-lineends (out / f ss i ed p q pv ly) (setq f (open out "w")) '
             '(if (setq ss (ssget "_X" (list (cons -4 "<OR") (cons 0 "LINE") (cons 0 "LWPOLYLINE") (cons -4 "OR>") (cons 410 "Model")))) '
             '(progn (setq i 0) (repeat (sslength ss) (setq ed (entget (ssname ss i)) ly (cdr (assoc 8 ed))) '
             '(if (= (cdr (assoc 0 ed)) "LINE") (progn (setq p (cdr (assoc 10 ed)) q (cdr (assoc 11 ed))) '
             '(write-line (strcat "S|" (rtos (car p) 2 4) "|" (rtos (cadr p) 2 4) "|" (rtos (car q) 2 4) "|" (rtos (cadr q) 2 4) "|" ly) f)) '
             '(progn (setq pv nil) (foreach g ed (if (= (car g) 10) (progn '
             '(if pv (write-line (strcat "S|" (rtos (car pv) 2 4) "|" (rtos (cadr pv) 2 4) "|" (rtos (cadr g) 2 4) "|" (rtos (caddr g) 2 4) "|" ly) f)) '
             '(setq pv (cdr g))))))) '
             '(setq i (1+ i))))) '
             '(if (setq ss (ssget "_X" (list (cons -4 "<OR") (cons 0 "TEXT") (cons 0 "MTEXT") (cons -4 "OR>") (cons 410 "Model")))) '
             '(progn (setq i 0) (repeat (sslength ss) (setq ed (entget (ssname ss i)) p (cdr (assoc 10 ed))) '
             '(write-line (strcat "T|" (rtos (car p) 2 4) "|" (rtos (cadr p) 2 4) "|" (cdr (assoc 1 ed))) f) '
             '(setq i (1+ i))))) (close f) (princ))')


def _line_ends(d):
    """Read-only LISP export of model-space pipe geometry (LINE / LWPOLYLINE segments, with layer) and every
    TEXT / MTEXT. -> {"ends": grid of segment ends, "texts": grid, "segs": [(x1,y1,x2,y2,layer)]} or None."""
    out = os.path.join(tempfile.gettempdir(), f"mcp_ends_{os.getpid()}.txt").replace("\\", "/")
    try: os.remove(out)
    except OSError: pass
    try:
        d.SendCommand(ENDS_LISP + f' (mcp-lineends "{out}") ')
    except Exception:
        return None
    last = -1
    for _ in range(360):
        time.sleep(0.25)
        if os.path.exists(out):
            sz = os.path.getsize(out)
            if sz == last and sz > 0: break
            last = sz
    ends, texts, segs = {}, {}, []
    try:
        for ln in open(out, encoding="utf-8", errors="replace"):
            parts = ln.rstrip("\n").split("|")
            if parts[0] == "S" and len(parts) >= 6:
                try: x1, y1, x2, y2 = (float(v) for v in parts[1:5])
                except ValueError: continue
                lay = "|".join(parts[5:])
                k = len(segs); segs.append((x1, y1, x2, y2, lay))
                ends.setdefault((round(x1), round(y1)), []).append((x1, y1, lay, k))
                ends.setdefault((round(x2), round(y2)), []).append((x2, y2, lay, k))
            elif parts[0] == "T" and len(parts) >= 4:
                try: x, y = float(parts[1]), float(parts[2])
                except ValueError: continue
                texts.setdefault((round(x / 5), round(y / 5)), []).append((x, y, "|".join(parts[3:])))
    except OSError:
        return None
    return {"ends": ends, "texts": texts, "segs": segs}


def _touches(grid, x, y, tol):
    """Layer of a line end at (x, y), or None."""
    gx, gy = round(x), round(y)
    for i in (-1, 0, 1):
        for j in (-1, 0, 1):
            for px, py, lay, k in grid.get((gx + i, gy + j), ()):
                if abs(px - x) <= tol and abs(py - y) <= tol: return lay
    return None


def _ends_near(grid, x, y, tol):
    gx, gy = round(x), round(y)
    r = int(tol) + 1
    out = []
    for i in range(-r, r + 1):
        for j in range(-r, r + 1):
            for px, py, lay, k in grid.get((gx + i, gy + j), ()):
                dd = math.hypot(px - x, py - y)
                if dd <= tol: out.append((dd, k, px, py))
    return sorted(out)


def _seg_dist(px, py, x1, y1, x2, y2):
    dx, dy = x2 - x1, y2 - y1
    L2 = dx * dx + dy * dy
    t = 0.0 if L2 == 0 else max(0.0, min(1.0, ((px - x1) * dx + (py - y1) * dy) / L2))
    return math.hypot(px - (x1 + t * dx), py - (y1 + t * dy))


def _texts_along(texts, seg, radius):
    x1, y1, x2, y2 = seg[:4]
    out = []
    for gx in range(int(min(x1, x2) // 5) - 1, int(max(x1, x2) // 5) + 2):
        for gy in range(int(min(y1, y2) // 5) - 1, int(max(y1, y2) // 5) + 2):
            for tx, ty, t in texts.get((gx, gy), ()):
                if _seg_dist(tx, ty, x1, y1, x2, y2) <= radius: out.append((tx, ty, t))
    return out


def _trace(geo, start, stop_pts, cfg, scale, rx, erx):
    """Follow the pipe from an OPC end through connected segments (jumping small gaps such as valves)
    and return the nearest line-number tag on that run and an equipment tag at the far end."""
    tol, gap = 0.05 * scale, cfg.get("trace_gap", 1.0) * scale
    rad = cfg.get("trace_tag_radius", 1.5) * scale
    segs, ends, texts = geo["segs"], geo["ends"], geo["texts"]
    first = [k for dd, k, px, py in _ends_near(ends, start[0], start[1], tol)]
    seen, queue, line_no, equip, dead = set(first), [(k, start) for k in first], "", "", []
    clean = lambda t: re.sub(r"\\[A-Za-z][^;]*;|[{}]", "", t).upper()
    steps = 0
    while queue and steps < cfg.get("trace_max_segments", 120):
        k, came = queue.pop(0); steps += 1
        x1, y1, x2, y2, lay = segs[k]
        if not line_no:
            for tx, ty, t in sorted(_texts_along(texts, segs[k], rad), key=lambda q: math.hypot(q[0] - start[0], q[1] - start[1])):
                m = rx.search(clean(t))
                if m: line_no = m.group(0); break
        far = (x2, y2) if math.hypot(x1 - came[0], y1 - came[1]) <= math.hypot(x2 - came[0], y2 - came[1]) else (x1, y1)
        if any(math.hypot(far[0] - a, far[1] - b) <= 4 * tol for a, b in stop_pts): continue   # reached another OPC
        nxt = [(dd, kk) for dd, kk, px, py in _ends_near(ends, far[0], far[1], tol) if kk not in seen]
        if not nxt:
            nxt = [(dd, kk) for dd, kk, px, py in _ends_near(ends, far[0], far[1], gap) if kk not in seen][:1]
        if not nxt: dead.append(far)
        for dd, kk in nxt:
            seen.add(kk); queue.append((kk, far))
    for fx, fy in dead:
        best = None
        for gx in range(int(fx // 5) - 1, int(fx // 5) + 2):
            for gy in range(int(fy // 5) - 1, int(fy // 5) + 2):
                for tx, ty, t in texts.get((gx, gy), ()):
                    dd = math.hypot(tx - fx, ty - fy)
                    m = erx.search(clean(t))
                    if m and dd <= 4 * scale and (best is None or dd < best[0]): best = (dd, m.group(0))
        if best: equip = best[1]; break
    return _norm_line(line_no), equip


def _line_no_near(texts, x, y, radius, rx):
    best = None
    gx, gy = round(x / 5), round(y / 5)
    r5 = int(radius / 5) + 1
    for i in range(-r5, r5 + 1):
        for j in range(-r5, r5 + 1):
            for px, py, t in texts.get((gx + i, gy + j), ()):
                dist = math.hypot(px - x, py - y)
                if dist > radius: continue
                m = rx.search(re.sub(r"\\[A-Za-z][^;]*;|[{}]", "", t).upper())
                if m and (best is None or dist < best[0]): best = (dist, m.group(0))
    return best[1] if best else ""


def _norm_line(v):
    return re.sub(r"[\s_]+", "", (v or "").upper()).replace("''", '"')


def _scan_doc(d, cfg, ask, notes, is_active):
    """One open drawing -> list of sheet dicts; OPCs placed on their sheet with IN/OUT, pipe, line number."""
    out = []
    ex = None
    if is_active:
        ex = _line_ends(d)              # model-space pipes + texts: also used to read numbers written under each drawing
        if ex is None: notes.append(f"{d.Name}: pipe ends / line numbers could not be read")
        lays = _layout_sheets(d, cfg, notes, ask, ex)
    else:
        lays = []
        tags = [t.upper() for t in cfg["title_block_tags"]]
        for lay in d.Layouts:
            if lay.Name == "Model": continue
            for e in lay.Block:
                if e.ObjectName == "AcDbBlockReference":
                    no = next((v.strip() for t, v in _attrs(e) if t in tags and v.strip()), None)
                    if no:
                        lays.append({"sheet": no, "layout": lay.Name, "source": f"{_bname(e)} (title block)",
                                     "windows": [], "paper_opcs": [], "aliases": {no.upper(), lay.Name.upper()}}); break
        if len(lays) > 1:
            notes.append(f"{d.Name}: has {len(lays)} sheet layouts - make it the active drawing to check its OPCs")
            return [dict(L, doc=d.FullName, opcs=[], skipped=True) for L in lays]
    single = False
    if not lays:
        no, src = _sheet_number(d, cfg)
        if not no:
            notes.append(f"{d.Name}: no sheet number found - not checked"); return []
        lays = [{"sheet": no, "layout": "Model", "source": src, "windows": [], "paper_opcs": [], "aliases": {no.upper()}}]
        single = True
    elif not is_active:
        single = True                                   # one sheet layout: all model OPCs belong to it
    rx = re.compile(cfg.get("line_number_regex") or r"$^")
    sheets = [dict(L, doc=d.FullName, opcs=list(L["paper_opcs"])) for L in lays]
    off = []
    if single:
        try:
            mn, mx = d.GetVariable("EXTMIN"), d.GetVariable("EXTMAX")
            centre = ((mn[0] + mx[0]) / 2, (mn[1] + mx[1]) / 2)
        except Exception:
            centre = None
    for o in _read_opcs(d, cfg):
        if single:
            S, c = sheets[0], centre
        else:
            hit = [(S, w) for S in sheets for w in S["windows"] if w[0] <= o["x"] <= w[2] and w[1] <= o["y"] <= w[3]]
            if not hit:
                off.append(o); continue
            S, w = hit[0]
            c = ((w[0] + w[2]) / 2, (w[1] + w[3]) / 2)
        o["sheet"], o["layout"], o["doc"] = S["sheet"], S["layout"], d.FullName
        if c:   # arrow pointing toward the drawing = line comes IN; pointing outward = line goes OUT
            o["io"] = "IN" if o["ax"] * (c[0] - o["x"]) + o["ay"] * (c[1] - o["y"]) > 0 else "OUT"
        tl = o.get("len", cfg.get("opc_length", 1.6)) * o["scale"]
        tip = (o["x"] + o["ax"] * tl, o["y"] + o["ay"] * tl)
        o["line_no"] = _norm_line(o.get("line_attr")) or _norm_line(next((m.group(0) for m in [rx.search(" ".join(o["desc_lines"]).upper())] if m), ""))
        o["tip"] = tip
        if ex is not None:
            ends, texts = ex["ends"], ex["texts"]
            tol = 0.05 * o["scale"]
            l1, l2 = _touches(ends, o["x"], o["y"], tol), _touches(ends, tip[0], tip[1], tol)
            o["line"] = (l1 or l2) is not None
            o["service"] = l1 or l2 or ""
            o["pipe_end"] = (o["x"], o["y"]) if l1 else (tip if l2 else None)
            if not o["line_no"]:
                o["line_no"] = _norm_line(_line_no_near(texts, (o["x"] + tip[0]) / 2, (o["y"] + tip[1]) / 2,
                                                        cfg.get("line_number_radius", 3.0) * o["scale"], rx))
        S["opcs"].append(o)
    if ex is not None:                       # follow each pipe run for a line number / equipment at the far end
        erx = re.compile(cfg.get("equipment_regex") or r"$^")
        allo = [q for S_ in sheets for q in S_["opcs"]]
        stops = [p for q in allo for p in ((q["x"], q["y"]), q["tip"])]
        for q in allo:
            q["trace_line"], q["trace_equip"] = "", ""
            if q.get("pipe_end"):
                own = {(q["x"], q["y"]), q["tip"]}
                q["trace_line"], q["trace_equip"] = _trace(ex, q["pipe_end"], [p for p in stops if p not in own],
                                                           cfg, q["scale"], rx, erx)
    return sheets + ([{"sheet": None, "doc": d.FullName, "off": off}] if off else [])


def _scan_all(cfg, ask=True, current_only=True):
    """The connected drawing (each layout = one drawing); with current_only=False also the other open drawings."""
    a, d0 = app(), doc()
    notes, sheets, off, dup = [], {}, [], []
    docs = [d0] + ([] if current_only else [a.Documents.Item(i) for i in range(a.Documents.Count)
                                            if not same_path(a.Documents.Item(i).FullName, d0.FullName)])
    for d in docs:
        for S in _scan_doc(d, cfg, ask, notes, d is d0):
            if S.get("sheet") is None:
                off += S["off"]; continue
            if S["sheet"] in sheets:
                dup.append((S["sheet"], sheets[S["sheet"]], S)); continue
            sheets[S["sheet"]] = S
    return sheets, off, dup, notes


# ---------------- Level 2: reason and match ----------------
def _num_ok(v):
    return bool(re.fullmatch(r"\d{1,4}", (v or "").strip()))


def _ratio(a, b):
    return difflib.SequenceMatcher(None, a, b).ratio() if a and b else 0.0


def _evidence(x, y):
    """Score + reasons for 'x and y are the two ends of the same line'. None = cannot be the same line."""
    if x["line_no"] and y["line_no"] and x["line_no"] != y["line_no"]:
        return None
    score, why = 0.0, []
    if x["line_no"] and x["line_no"] == y["line_no"]: score += 4; why.append("same line number")
    if _num_ok(x["connector"]) and x["connector"].lstrip("0") == y["connector"].lstrip("0"):
        score += 3; why.append("same existing connector number")
    if not (x["line_no"] and y["line_no"]):
        lx, ly = x["line_no"] or x.get("trace_line"), y["line_no"] or y.get("trace_line")
        if lx and ly and lx == ly: score += 3; why.append("line number traced along the pipe")
    if x.get("trace_equip") and x.get("trace_equip") == y.get("trace_equip"):
        score += 1.5; why.append(f"same equipment at the pipe end ({x['trace_equip']})")
    if (x["handle"], y["handle"]) in FORCED or (y["handle"], x["handle"]) in FORCED:
        score += 10; why.append("accepted by you in the review")
    r = _ratio(x["core"], y["core"])
    if r >= 0.85: score += 2 * r; why.append(f"description match {r:.0%}")
    elif r >= 0.6: score += r; why.append(f"partial description match {r:.0%}")
    if x.get("service") and x.get("service") == y.get("service"): score += 0.3; why.append("same pipe layer")
    return score, why


FORCED = set()      # (handle, handle) pairs the user accepted in opc_review


def _match_stream(la, lb):
    """One direction between two drawings. -> pairs [(x, y, confidence, reasons)], unmatched la, unmatched lb."""
    cand = []
    for x in la:
        for y in lb:
            ev = _evidence(x, y)
            if ev: cand.append((ev[0], ev[1], x, y))
    cand.sort(key=lambda c: -c[0])
    used, pairs = set(), []
    for sc, why, x, y in cand:
        if id(x) in used or id(y) in used: continue
        rivals = [c for c in cand if c[0] >= sc - 0.25 and (c[2] is x) != (c[3] is y)
                  and id(c[2]) not in used and id(c[3]) not in used]
        strong = any(w.startswith(("same line number", "same existing", "description match", "accepted by you")) for w in why)
        partial = any(w.startswith(("partial description", "line number traced", "same equipment")) for w in why)
        unique = len(la) == 1 and len(lb) == 1
        if unique: why = why + ["only connection in this direction between the two drawings"]
        conf = "High" if (strong and not rivals) or unique else ("Medium" if partial and not rivals else "Low")
        if conf == "Low":
            why = why + [f"{len(rivals) + 1} equally likely candidates" if rivals else "no confirming data (position only)"]
        used |= {id(x), id(y)}
        pairs.append((x, y, conf, why or ["position only"]))
    ua = [x for x in la if id(x) not in used]
    ub = [y for y in lb if id(y) not in used]
    return pairs, ua, ub


def _iss(issues, sev, o, issue, expected, actual, action, sheet=None):
    issues.append({"severity": sev, "drawing": (o or {}).get("sheet") or sheet or "", "layout": (o or {}).get("layout", ""),
                   "handle": (o or {}).get("handle", ""), "x": (o or {}).get("x", ""), "y": (o or {}).get("y", ""),
                   "referenced": (o or {}).get("target_raw", ""), "connector": (o or {}).get("connector", ""),
                   "line_no": (o or {}).get("line_no", ""), "issue": issue, "expected": expected,
                   "actual": actual, "action": action})


def _report_dir(d):
    """_mcp_reports beside the drawing; for ACC / cloud-synced project folders a local folder instead."""
    cfg = opc_config()
    if cfg.get("report_folder"):
        return os.path.join(cfg["report_folder"], os.path.splitext(d.Name)[0])
    if any(m.lower() in d.FullName.lower() for m in cfg.get("cloud_path_markers", [])):
        return os.path.join(HERE, "_mcp_reports", os.path.splitext(d.Name)[0])
    return os.path.join(os.path.dirname(d.FullName), "_mcp_reports")


def _ledger_path(d):
    return os.path.join(_report_dir(d), "opc_numbers_ledger.json")


def _ledger(d):
    try:
        with open(_ledger_path(d), encoding="utf-8") as f: return json.load(f)
    except Exception:
        return {}


def _analyse(sheets, off, dup, cfg, ledger):
    """Levels 1-2: per-drawing counts, matching, issues, proposals. Changes nothing."""
    w = int(str(cfg.get("number_format", "02")).lstrip("0") or 2) if str(cfg.get("number_format", "02")).isdigit() else 2
    w = len(str(cfg.get("number_format", "02"))) if str(cfg.get("number_format", "02")).startswith("0") else w
    fmt = lambda n: str(n).zfill(w)
    scope = cfg.get("pair_scope", "sheet_pair")
    issues, props, pairs = [], [], []
    names = sorted(sheets)
    # aliases: "M-650" and "M-650-P" are the same drawing
    amap = {}
    for s, S in sheets.items():
        for al in S.get("aliases", {s.upper()}) | {s.upper()}: amap.setdefault(al, s)
    for s, S in sheets.items():
        for o in S["opcs"]:
            o.setdefault("target_raw", o["target"])
            o["target"] = amap.get(o["target_raw"].strip().upper(), o["target_raw"].strip())
            o["status"], o["conf"], o["partner"] = "Unchecked", "", ""
    for no, S1, S2 in dup:
        _iss(issues, "ERROR", None, f"drawing number {no} is used by two sheets", "unique drawing number",
             f"{S1['layout']} and {S2['layout']}", f"Correct the drawing number on layout {S2['layout']}. Not checked.", sheet=no)
    for o in off:
        o["sheet"] = ""
        o.setdefault("target_raw", o["target"]); o["status"], o["conf"], o["partner"] = "Not on a sheet", "", ""
        _iss(issues, "INFORMATION", o, "OPC in model space is not shown on any sheet", "on a sheet", "not on a sheet",
             "Ignored. Move it into a sheet viewport if it is needed.")
    # Level 1 field checks
    TOFROM = re.compile(r"\b(TO|FROM)\b", re.I)
    for s in names:
        if sheets[s].get("skipped"): continue
        for o in sheets[s]["opcs"]:
            t, c = o["target_raw"].strip(), o["connector"].strip()
            if TOFROM.search(t) or TOFROM.search(c):
                _iss(issues, "ERROR", o, "TO / FROM text in the OPC fields", "left: drawing number, right: connector number",
                     f"'{t}' | '{c}'", "Remove TO / FROM - the arrow already shows direction.")
            if _num_ok(t) and c and not _num_ok(c):
                _iss(issues, "ERROR", o, "fields swapped", "left: drawing number, right: connector number",
                     f"'{t}' | '{c}'", "Swap the two fields.")
            if not t:
                _iss(issues, "ERROR", o, "referenced drawing number missing (left half blank)", "other drawing's number",
                     "blank", "Enter the referenced drawing number.")
            elif o["target"] == s:
                _iss(issues, "ERROR", o, "OPC references its own drawing", "the OTHER drawing's number", t,
                     "Correct the referenced drawing number.")
            elif o["target"] not in sheets:
                _iss(issues, "WARNING", o, "referenced drawing is not among the scanned drawings", "an open drawing / sheet",
                     t, "Open that drawing to check this connection, or correct the number.")
            if c and _num_ok(c) and len(c) != w:
                _iss(issues, "WARNING", o, "connector number not in the project format", fmt(int(c)), c,
                     f"Write it as {fmt(int(c))}.")
            elif c and not _num_ok(c) and not _num_ok(t):
                _iss(issues, "ERROR", o, "connector number is not a number", "number", c, "Correct the connector number.")
            if o.get("line") is False:
                _iss(issues, "WARNING", o, "no pipe line ends at this OPC", "pipe line connected", "none",
                     "Connect the pipe line to the OPC, or delete the OPC.")
            if o["io"] == "?":
                _iss(issues, "INFORMATION", o, "direction (IN / OUT) could not be worked out", "IN or OUT", "unknown",
                     "Check the arrow.")
    side = {}
    for s in names:
        for o in sheets[s]["opcs"]:
            if _num_ok(o["connector"]) and o["target"] in sheets:
                side.setdefault((s, o["target"], int(o["connector"])), []).append(o)
    for (s, t, n), lst in side.items():
        if len(lst) > 1:
            for o in lst:
                _iss(issues, "ERROR", o, f"connector number {fmt(n)} used {len(lst)} times on {s} for {t}",
                     "one OPC per number per drawing pair", ", ".join(q["handle"] for q in lst),
                     "Renumber the extra OPC(s). Not changed automatically.")
    # Level 2 matching, per pair of drawings and per direction
    for i, a in enumerate(names):
        for b in names[i + 1:]:
            for io_a, io_b in (("OUT", "IN"), ("IN", "OUT")):
                la = [o for o in sheets[a]["opcs"] if o["target"] == b and o["io"] == io_a]
                lb = [o for o in sheets[b]["opcs"] if o["target"] == a and o["io"] == io_b]
                m, ua, ub = _match_stream(la, lb)
                for x, y, conf, why in m:
                    pairs.append({"a": a, "x": x, "b": b, "y": y, "conf": conf, "why": why, "num": None})
                    for o, p in ((x, y), (y, x)):
                        o["status"], o["conf"], o["partner"] = "Matched", conf, p["handle"]
                same_dir = [o for o in sheets[b]["opcs"] if o["target"] == a and o["io"] == io_a]
                for o in ua:
                    if same_dir:
                        o["status"] = "Direction conflict"
                        _iss(issues, "ERROR", o, f"both ends say {io_a}", f"{'IN' if io_a == 'OUT' else 'OUT'} on {b}",
                             f"{io_a} on {b} ({', '.join(q['handle'] for q in same_dir[:3])})",
                             "One end's arrow is the wrong way - flip it.")
                    else:
                        o["status"] = "Orphan"
                        _iss(issues, "ERROR", o, f"one-sided connector: no matching {io_b} OPC on {b}",
                             f"OPC on {b} referencing {a}", "none",
                             f"Add the OPC on {b} or correct this one. Not numbered.")
                for o in ub:
                    if o["status"] == "Unchecked":
                        o["status"] = "Orphan"
                        _iss(issues, "ERROR", o, f"one-sided connector: no matching {io_a} OPC on {a}",
                             f"OPC on {a} referencing {b}", "none", f"Add the OPC on {a} or correct this one. Not numbered.")
                if len(la) != len(lb):
                    _iss(issues, "ERROR", None, f"{a} has {len(la)} line(s) {'to' if io_a == 'OUT' else 'from'} {b}; "
                         f"{b} has {len(lb)} {'from' if io_a == 'OUT' else 'to'} {a}", f"{len(la)} = {len(lb)}",
                         f"{len(la)} / {len(lb)}", "See the one-sided connectors listed for these drawings.", sheet=a)
    # missing / wrong referenced drawing: suggest; with apply_drawing_suggestions, plan it when only one drawing fits
    apply_dwg = bool(cfg.get("apply_drawing_suggestions"))
    forms = {}
    for s in names:
        for o in sheets[s]["opcs"]:
            if o["target"] in sheets: forms.setdefault(o["target"], []).append(o["target_raw"].strip())
    form = lambda t: max(set(forms[t]), key=forms[t].count) if forms.get(t) else t
    sheet_props = []
    loose = {}
    for s in names:
        for o in sheets[s]["opcs"]:
            if o["status"] in ("Orphan",) and o["target"] in sheets:
                loose.setdefault((o["target"], s, o["io"]), []).append(o)
    def _plan_ref(o, s, t, y, conf, why):
        """Left half <- drawing t, paired with partner y (one plan line per OPC; the pair is numbered below)."""
        o["target_new"] = form(t)
        sheet_props.append({"sheet": s, "doc": o["doc"], "handle": o["handle"], "tag": cfg["sheet_tag"].upper(),
                            "index": 0, "what": "sheet", "old": o["target_raw"], "new": form(t),
                            "referenced": form(t), "line_no": o["line_no"], "conf": conf,
                            "reason": why[0], "display_old": f"{o['target_raw'] or '--'} | {o['connector'] or '--'}",
                            "display_new": f"{form(t)} | {o['connector'] or '--'}"})
        _iss(issues, "WARNING", o, "referenced drawing worked out from the trace - in the plan for your approval"
             if conf != "Low" else "referenced drawing is a best guess - check it", form(t), o["target_raw"] or "blank",
             "Check it in the preview; Keep or Undo." if conf != "Low" else "Several drawings fit; this one scored best. Check it.")
        o["target"] = t
        pa = {"a": s, "x": o, "b": t, "y": y} if s < t else {"a": t, "x": y, "b": s, "y": o}
        pa.update(conf=conf, why=why + ["only unmatched partner" if conf != "Low" else "best guess among several drawings"], num=None)
        pairs.append(pa)
        issues[:] = [i for i in issues if not (i["handle"] == y["handle"] and i["issue"].startswith("one-sided connector"))]
        for q, r in ((o, y), (y, o)):
            q["status"], q["conf"], q["partner"] = "Matched", conf, r["handle"]
    for s in names:
        for o in sheets[s]["opcs"]:
            if o["target"] in sheets and o["target"] != s: continue
            want = "IN" if o["io"] == "OUT" else "OUT"
            cands = sorted({t for (back, t, io), l in loose.items() if back == s and io == want and l})
            if len(cands) > 1 and o["io"] != "?" and apply_dwg:
                # several drawings have an unmatched line back to this one: take the best-scoring partner
                # (line number, description, equipment, pipe layer); a guess is planned but stays red
                best = None
                for t in cands:
                    for y in loose[(s, t, want)]:
                        ev = _evidence(o, y)
                        if ev is not None and (best is None or ev[0] > best[0]): best = (ev[0], ev[1], t, y)
                if best:
                    sc, ev_why, t, y = best
                    loose[(s, t, want)].remove(y)
                    _plan_ref(o, s, t, y, "Medium" if sc >= 3 else "Low",
                              [f"drawing no. chosen among {', '.join(cands)}: " + "; ".join(ev_why)])
                    continue
            if len(cands) == 1 and o["io"] != "?":
                t = cands[0]
                if not apply_dwg:
                    _iss(issues, "WARNING", o, "suggested referenced drawing (not applied)", form(t), o["target_raw"] or "blank",
                         f"Exactly one drawing ({t}) has an unmatched {want} line back to {s}. Check and enter it.")
                    continue
                lst = loose[(s, t, want)]
                o["target_new"] = form(t)
                why = [f"drawing no. from trace: only {t} has an unmatched {want} line back to {s}"]
                sheet_props.append({"sheet": s, "doc": o["doc"], "handle": o["handle"], "tag": cfg["sheet_tag"].upper(),
                                    "index": 0, "what": "sheet", "old": o["target_raw"], "new": form(t),
                                    "referenced": form(t), "line_no": o["line_no"], "conf": "High" if len(lst) == 1 else "Medium",
                                    "reason": why[0], "display_old": f"{o['target_raw'] or '--'} | {o['connector'] or '--'}",
                                    "display_new": f"{form(t)} | {o['connector'] or '--'}"})
                _iss(issues, "WARNING", o, "referenced drawing worked out from the trace - in the plan for your approval",
                     form(t), o["target_raw"] or "blank", "Check it in the preview; Keep or Undo.")
                if len(lst) == 1:              # a single partner: pair them so the connector number is planned too
                    y = lst.pop()
                    o2 = o
                    o2["target"] = t
                    pa = {"a": s, "x": o2, "b": t, "y": y} if s < t else {"a": t, "x": y, "b": s, "y": o2}
                    pa.update(conf="High", why=why + ["only unmatched partner"], num=None)
                    pairs.append(pa)
                    issues[:] = [i for i in issues if not (i["handle"] == y["handle"] and i["issue"].startswith("one-sided connector"))]
                    for q, r in ((o2, y), (y, o2)):
                        q["status"], q["conf"], q["partner"] = "Matched", "High", r["handle"]
                else:
                    _iss(issues, "WARNING", o, f"{len(lst)} possible partners on {t} - connector number not planned",
                         "one partner", ", ".join(q["handle"] for q in lst), "Number this one after the drawing number is set.")
            elif cands:
                _iss(issues, "INFORMATION", o, "possible referenced drawings", " or ".join(cands), o["target_raw"] or "blank",
                     "Check which drawing this line continues on.")
    for s in names:                          # drawing number exists but looks wrong: its drawing has no matching line
        for o in sheets[s]["opcs"]:
            if o["status"] != "Orphan" or o["target"] not in sheets or o["io"] == "?": continue
            want = "IN" if o["io"] == "OUT" else "OUT"
            cands = sorted({t for (back, t, io), l in loose.items() if back == s and io == want and l and t != o["target"]})
            if len(cands) == 1:
                t = cands[0]
                _iss(issues, "WARNING", o, f"drawing number looks wrong: {o['target_raw']} has no matching line, "
                                           f"{t} has an unmatched {want} line back to {s}", form(t), o["target_raw"],
                     f"Change the left half to {form(t)} (offered in opc_review).")
                sheet_props.append({"sheet": s, "doc": o["doc"], "handle": o["handle"], "tag": cfg["sheet_tag"].upper(),
                                    "index": 0, "what": "sheet", "old": o["target_raw"], "new": form(t), "referenced": form(t),
                                    "line_no": o["line_no"], "conf": "Medium", "review_only": True,
                                    "reason": f"{o['target_raw']} has no matching line; only {t} has an unmatched {want} line back to {s}",
                                    "display_old": f"{o['target_raw']} | {o['connector'] or '--'}",
                                    "display_new": f"{form(t)} | {o['connector'] or '--'}"})
    # Level 2 numbering checks on matched pairs
    for p in pairs:
        x, y = p["x"], p["y"]
        if x["line_no"] and y["line_no"] and x["line_no"] != y["line_no"]:
            _iss(issues, "ERROR", x, "line numbers differ between the two ends", y["line_no"], x["line_no"], "Correct the line number.")
        if p["conf"] == "Low":
            for o in (x, y):
                o["status"] = "Ambiguous"
            _iss(issues, "WARNING", x, f"ambiguous match with {p['b']} OPC {y['handle']}: {p['why'][-1]}",
                 "a line number, matching description or existing number that identifies one partner",
                 "; ".join(p["why"]), "Review this pair manually. Not numbered automatically.")
    key = (lambda p: (p["a"], p["b"])) if scope == "sheet_pair" else (lambda p: "ALL")
    groups = {}
    for p in pairs: groups.setdefault(key(p), []).append(p)
    retired_all = {k: set(v) for k, v in ledger.items()}
    scope_taken = {}
    for k, plist in groups.items():
        lk = "|".join(k) if isinstance(k, tuple) else k
        # existing numbers: valid = both ends equal (or one end blank) and not used twice in the scope
        cnt = {}
        for p in plist:
            nx, ny = p["x"]["connector"].lstrip("0"), p["y"]["connector"].lstrip("0")
            if _num_ok(p["x"]["connector"]) and _num_ok(p["y"]["connector"]) and nx != ny:
                p["state"] = "conflict"
                _iss(issues, "ERROR", p["x"], f"connector numbers differ at the two ends (with {p['b']} OPC {p['y']['handle']})",
                     "same number at both ends", f"{p['x']['connector']} / {p['y']['connector']}",
                     "Decide which number is right and correct the other end. Not changed automatically.")
                continue
            n = nx if _num_ok(p["x"]["connector"]) else (ny if _num_ok(p["y"]["connector"]) else "")
            p["existing"] = int(n) if n else None
            if p["existing"] is not None: cnt[p["existing"]] = cnt.get(p["existing"], 0) + 1
        present = set(cnt)
        for p in plist:
            if p.get("existing") is not None and cnt[p["existing"]] > 1:
                p["state"] = "duplicate"
                _iss(issues, "ERROR", p["x"], f"connector number {fmt(p['existing'])} used by {cnt[p['existing']]} connections in this scope",
                     "unique number", fmt(p["existing"]), "Renumber one of them. Not changed automatically.")
        # every number currently on a connector in the scope (also orphans) is taken
        taken = set(present)
        for s in ([k[0], k[1]] if isinstance(k, tuple) else names):
            for o in sheets[s]["opcs"]:
                if _num_ok(o["connector"]) and (scope != "sheet_pair" or o["target"] in k):
                    taken.add(int(o["connector"]))
        retired = set() if cfg.get("reuse_retired_numbers") else (retired_all.get(lk, set()) - taken)
        # v1.7: every matched pair is numbered, also the doubtful (Low) ones - those are colored red afterwards
        new = [p for p in plist if p.get("state") is None and p.get("existing") is None]
        new.sort(key=lambda p: (p["b"], p["x"]["line_no"] or "~", -p["x"]["y"], p["x"]["x"]))
        n = 1
        for p in new:
            while n in taken or n in retired: n += 1
            p["num"], p["state"] = n, "new"; taken.add(n)
        scope_taken[k] = taken
        for p in plist:
            if p.get("state") is None and p.get("existing") is not None:
                p["num"], p["state"] = p["existing"], "kept"
            if p.get("num") is None: continue
            for o, other in ((p["x"], p["b"]), (p["y"], p["a"])):
                o["planned_connector"] = fmt(p["num"])
                if o["connector"] != fmt(p["num"]):
                    props.append({"sheet": o["sheet"], "doc": o["doc"], "handle": o["handle"], "tag": cfg["connector_tag"].upper(),
                                  "index": 0, "what": "connector", "old": o["connector"], "new": fmt(p["num"]),
                                  "referenced": o["target_raw"], "line_no": o["line_no"], "conf": p["conf"],
                                  "reason": "; ".join(p["why"]) + ("; existing number kept" if p["state"] == "kept" else "; new number"),
                                  "display_old": f"{o['target_raw'] or '--'} | {o['connector'] or '--'}",
                                  "display_new": f"{o.get('target_new') or o['target_raw']} | {fmt(p['num'])}"})
            if p["state"] in ("new", "kept") and p["conf"] != "Low":
                for o in (p["x"], p["y"]):
                    if o["status"] == "Matched": o["status"] = "Valid" if o["connector"] == fmt(p["num"]) else "To number"
    # v1.7: no OPC stays blank. Anything still without a number (one-sided, ambiguous direction, unknown or
    # missing drawing) gets the next free provisional number in its scope; these stay red until you fix them.
    def _free_numbers(s, o):
        t = o["target"]
        if t in sheets and t != s:
            k = (min(s, t), max(s, t)) if scope == "sheet_pair" else "ALL"
            lk = "|".join(k) if isinstance(k, tuple) else k
            if k not in scope_taken:
                tk = set()
                for ss in ([k[0], k[1]] if isinstance(k, tuple) else names):
                    for q in sheets[ss]["opcs"]:
                        if _num_ok(q["connector"]) and (scope != "sheet_pair" or q["target"] in k):
                            tk.add(int(q["connector"]))
                scope_taken[k] = tk
            retired = set() if cfg.get("reuse_retired_numbers") else (retired_all.get(lk, set()) - scope_taken[k])
            return scope_taken[k], retired
        k = ("UNREF", s, (o["target_raw"] or "").strip().upper())
        if k not in scope_taken:
            scope_taken[k] = {int(q["connector"]) for q in sheets[s]["opcs"]
                              if _num_ok(q["connector"]) and (q["target_raw"] or "").strip().upper() == k[2]}
        return scope_taken[k], set()
    for s in names:
        if sheets[s].get("skipped"): continue
        for o in sorted(sheets[s]["opcs"], key=lambda q: (-q["y"], q["x"])):
            if o.get("planned_connector") or (o["connector"] or "").strip(): continue
            tk, retired = _free_numbers(s, o)
            n = 1
            while n in tk or n in retired: n += 1
            tk.add(n)
            o["planned_connector"] = fmt(n)
            props.append({"sheet": s, "doc": o["doc"], "handle": o["handle"], "tag": cfg["connector_tag"].upper(),
                          "index": 0, "what": "connector", "old": o["connector"], "new": fmt(n),
                          "referenced": o["target_raw"], "line_no": o["line_no"], "conf": "Low",
                          "reason": f"no confirmed partner ({o['status']}) - provisional number, please review",
                          "display_old": f"{o['target_raw'] or '--'} | {o['connector'] or '--'}",
                          "display_new": f"{o.get('target_new') or o['target_raw'] or '--'} | {fmt(n)}"})
    for q in sheet_props:                 # one plan line per OPC: drawing no. and connector no. together
        c = next((x for x in props if x["handle"] == q["handle"]), None)
        if c: q["display_new"] = c["display_new"]
    return pairs, issues, sheet_props + props


def _counts(sheets, issues):
    out = {}
    for s, S in sorted(sheets.items()):
        ops = S["opcs"]
        out[s] = {"layout": S.get("layout", ""), "drawing_file": ntpath.basename(S.get("doc", "")),
                  "leaving": len([o for o in ops if o["io"] == "OUT"]), "entering": len([o for o in ops if o["io"] == "IN"]),
                  "valid_opcs": len([o for o in ops if o["status"] == "Valid"]),
                  "missing_drawing_no": len([o for o in ops if not o["target_raw"].strip()]),
                  "missing_connector_no": len([o for o in ops if not o["connector"].strip()]),
                  "orphan": len([o for o in ops if o["status"] == "Orphan"]),
                  "duplicate_no": len([i for i in issues if i["drawing"] == s and "used by" in i["issue"]]),
                  "unmatched_or_ambiguous": len([o for o in ops if o["status"] in ("Ambiguous", "Direction conflict", "Unchecked")]),
                  "checked": not S.get("skipped")}
    return out


def _result(issues):
    if any(i["severity"] == "ERROR" for i in issues): return "FAIL"
    if any(i["severity"] == "WARNING" for i in issues): return "PASS WITH WARNINGS"
    return "PASS"


def _hide(t):
    return re.sub(r"'[^']*'", "'[hidden]'", t) if private() else t


def _issue_lines(issues, limit=400):
    order = {"ERROR": 0, "WARNING": 1, "INFORMATION": 2}
    out = []
    for q in sorted(issues, key=lambda q: (order[q["severity"]], q["drawing"], q["handle"]))[:limit]:
        out.append(f"{q['severity']} | {q['drawing'] or '-'} {q['handle'] or ''} @{q['x']},{q['y']} | ref {q['referenced'] or '-'} | "
                   f"no {q['connector'] or '-'} | line {q['line_no'] or '-'} | {_hide(q['issue'])} | expected: {_hide(str(q['expected']))} | "
                   f"actual: {_hide(str(q['actual']))} | action: {_hide(q['action'])}")
    return out


def _ask_save_path(d, default_name):
    """Save As window on screen. Returns the chosen path, or None if cancelled."""
    folder = _report_dir(d)
    os.makedirs(folder, exist_ok=True)
    try:
        hwnd = int(app().HWND)
    except Exception:
        hwnd = 0
    try:
        fname, _, _ = win32gui.GetSaveFileNameW(
            hwndOwner=hwnd, InitialDir=folder, File=default_name, DefExt="xlsx",
            Filter="Excel workbook (*.xlsx)\0*.xlsx\0", Title="AutoCAD-MCP - save the OPC report",
            Flags=0x2 | 0x800 | 0x4)   # OVERWRITEPROMPT | PATHMUSTEXIST | HIDEREADONLY
        return fname
    except win32gui.error:
        return None


def _write_report(path, title, sheets, off, pairs, issues, props, qc, result):
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    wb = openpyxl.Workbook()
    bold = Font(bold=True)
    fill = lambda c: PatternFill("solid", fgColor=c)
    SEV = {"ERROR": "F8CBAD", "WARNING": "FFE699", "INFORMATION": "DDEBF7", "PASS": "C6EFCE", "FAIL": "F8CBAD"}

    def tab(name, head, rows, widths, colour_col=None):
        ws = wb.create_sheet(name)
        ws.append(head)
        for c in ws[1]: c.font = bold; c.fill = fill("D9E1F2")
        for r in rows: ws.append(r)
        for i, wd in enumerate(widths):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = wd
        ws.freeze_panes = "A2"
        if rows: ws.auto_filter.ref = ws.dimensions
        for row in ws.iter_rows(min_row=2):
            for c in row: c.alignment = Alignment(wrap_text=True, vertical="top")
            if colour_col is not None and str(row[colour_col].value) in SEV:
                row[colour_col].fill = fill(SEV[str(row[colour_col].value)])
        return ws

    ws = wb.active; ws.title = "Summary"
    errs = [i for i in issues if i["severity"] == "ERROR"]
    warns = [i for i in issues if i["severity"] == "WARNING"]
    for r in [["AutoCAD-MCP - P&ID OPC report", ""], ["Drawing(s)", title],
              ["Date", f"{datetime.datetime.now():%Y-%m-%d %H:%M}"], ["RESULT", result], ["", ""],
              ["Drawings / sheets", len(sheets)], ["OPCs on sheets", sum(len(S["opcs"]) for S in sheets.values())],
              ["OPCs not on any sheet", len(off)], ["Connections matched", len(pairs)],
              ["Low-confidence (manual review)", len([p for p in pairs if p["conf"] == "Low"])],
              ["Planned connector changes", len(props)], ["Errors", len(errs)], ["Warnings", len(warns)],
              ["Information", len(issues) - len(errs) - len(warns)]]:
        ws.append(r)
    ws["A1"].font = Font(bold=True, size=14); ws["B4"].fill = fill(SEV.get(result.split()[0], "FFE699")); ws["B4"].font = bold
    ws.column_dimensions["A"].width = 34; ws.column_dimensions["B"].width = 60
    cnt = _counts(sheets, issues)
    tab("Drawings", ["Drawing", "Layout", "File", "Leaving", "Entering", "Valid OPCs", "Missing drawing no.",
                     "Missing connector no.", "Orphan", "Duplicate no.", "Unmatched / ambiguous", "Checked"],
        [[s, c["layout"], c["drawing_file"], c["leaving"], c["entering"], c["valid_opcs"], c["missing_drawing_no"],
          c["missing_connector_no"], c["orphan"], c["duplicate_no"], c["unmatched_or_ambiguous"], "yes" if c["checked"] else "NO"]
         for s, c in cnt.items()], (12, 12, 24, 9, 9, 10, 12, 12, 8, 10, 12, 8))
    tab("Connections", ["Drawing A", "OPC A", "Shows on A", "Drawing B", "OPC B", "Shows on B", "Connector no.",
                        "Line no.", "Confidence", "Match reasons", "State"],
        [[p["a"], p["x"]["handle"], f"{p['b']} | {str(p['num']).zfill(2) if p['num'] else p['x']['connector'] or '--'}",
          p["b"], p["y"]["handle"], f"{p['a']} | {str(p['num']).zfill(2) if p['num'] else p['y']['connector'] or '--'}",
          p["num"] or "", p["x"]["line_no"] or p["y"]["line_no"], p["conf"], "; ".join(p["why"]), p.get("state", "")]
         for p in sorted(pairs, key=lambda p: (p["a"], p["b"], p["num"] or 9999))], (11, 10, 16, 11, 10, 16, 10, 22, 10, 50, 10))
    tab("Issues", ["Severity", "Drawing", "Layout", "Handle", "X", "Y", "Referenced drawing", "Connector no.", "Line no.",
                   "Issue", "Expected", "Actual", "Recommended action"],
        [[q["severity"], q["drawing"], q["layout"], q["handle"], q["x"], q["y"], q["referenced"], q["connector"], q["line_no"],
          q["issue"], str(q["expected"]), str(q["actual"]), q["action"]]
         for q in sorted(issues, key=lambda q: ({"ERROR": 0, "WARNING": 1, "INFORMATION": 2}[q["severity"]], q["drawing"]))],
        (12, 11, 10, 10, 8, 8, 14, 10, 18, 50, 30, 30, 50), colour_col=0)
    tab("Changes", ["Drawing", "OPC handle", "Referenced drawing", "Line no.", "Before", "After", "Field", "Confidence", "Reason"],
        [[q["sheet"], q["handle"], q["referenced"], q["line_no"], q["display_old"], q["display_new"], q["tag"], q["conf"], q["reason"]]
         for q in props], (11, 10, 14, 18, 16, 16, 14, 10, 60))
    rows = []
    for s in sorted(sheets):
        for o in sheets[s]["opcs"]:
            rows.append([s, sheets[s].get("layout", ""), o["handle"], o["x"], o["y"], o["io"], o["target_raw"], o["connector"],
                         o["line_no"], o.get("service", ""), " / ".join(l for l in o["desc_lines"] if l.strip()),
                         o["status"], o["conf"], o["partner"],
                         "VERIFIED" if o["status"] == "Valid" and not any(i["handle"] == o["handle"] and i["severity"] != "INFORMATION" for i in issues) else "NOT VERIFIED"])
    for o in off:
        rows.append(["(not on a sheet)", "", o["handle"], o["x"], o["y"], "", o["target_raw"], o["connector"], "", "",
                     " / ".join(l for l in o["desc_lines"] if l.strip()), "Not on a sheet", "", "", ""])
    tab("All OPCs", ["Drawing", "Layout", "Handle", "X", "Y", "IN/OUT", "Left half (ref. drawing)", "Right half (connector)",
                     "Line no.", "Pipe layer", "Description", "Match status", "Confidence", "Partner", "Verified"],
        rows, (12, 10, 10, 8, 8, 8, 14, 12, 18, 18, 36, 14, 10, 10, 13))
    tab("QC", ["Check", "Result", "Detail"], [list(q) for q in qc], (60, 12, 70), colour_col=1)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    wb.save(path)
    return path


def _report_path(d, kind):
    return os.path.join(_report_dir(d), f"{os.path.splitext(d.Name)[0]}_OPC_{kind}_{datetime.datetime.now():%Y-%m-%d_%H%M%S}.xlsx")


def _verify(cfg, plan_props=None, before=None, current_only=True):
    """Level 5 checks on a fresh scan. -> (sheets, off, pairs, issues, props, qc, result)."""
    d = doc()
    sheets, off, dup, notes = _scan_all(cfg, ask=False, current_only=current_only)
    pairs, issues, props = _analyse(sheets, off, dup, cfg, _ledger(d))
    for n in notes:
        _iss(issues, "INFORMATION", None, n, "", "", "See note.")
    qc = []
    allops = {o["handle"]: o for S in sheets.values() for o in S["opcs"]}
    if plan_props:
        def val(q):
            o = allops.get(q["handle"], {})
            if q["what"] == "description":
                dl = o.get("desc_lines", [])
                return dl[q["index"]] if q["index"] < len(dl) else None
            return o.get("connector" if q["what"] == "connector" else "target_raw")
        miss = [f"{q['handle']}: {val(q)!r}, planned {q['new']!r}" for q in plan_props if (val(q) or "").strip() != q["new"]]
        for m in miss[:50]:
            _iss(issues, "ERROR", allops.get(m.split(":")[0]), "planned change is not in the drawing", m.split("planned ")[-1],
                 m.split(": ")[1].split(",")[0], "Run the plan again or check Undo.")
        qc.append(("Every approved change is in the drawing", "PASS" if not miss else "FAIL",
                   f"{len(plan_props)} checked" if not miss else "; ".join(miss[:10])))
    if before:
        planned_dwg = {q["handle"] for q in (plan_props or []) if q["what"] == "sheet"}
        planned_desc = {(q["handle"], q["index"]) for q in (plan_props or []) if q["what"] == "description"}
        def desc_changed(h, b):
            now_, old = allops[h]["desc_lines"], b["desc_lines"]
            return any((now_[i] if i < len(now_) else None) != (old[i] if i < len(old) else None)
                       for i in range(max(len(now_), len(old))) if (h, i) not in planned_desc)
        changed = [h for h, b in before.items() if h in allops and
                   (desc_changed(h, b) or (allops[h]["target_raw"] != b["target_raw"] and h not in planned_dwg))]
        for h in changed:
            _iss(issues, "ERROR", allops[h], "description or referenced drawing changed during the job", "unchanged",
                 "changed", "Check the OPC - only connector numbers may be written.")
        qc.append(("Nothing changed except the approved fields (no description / TO-FROM text)", "PASS" if not changed else "FAIL",
                   ", ".join(changed[:20]) or "none changed"))
        b4 = {}
        for b in before.values(): b4[b["sheet"]] = b4.get(b["sheet"], 0) + 1
        now = {s: len(S["opcs"]) for s, S in sheets.items()}
        qc.append(("OPC count per drawing unchanged", "PASS" if all(now.get(s) == n for s, n in b4.items()) else "FAIL",
                   ", ".join(f"{s} {n}->{now.get(s)}" for s, n in b4.items() if now.get(s) != n) or "same"))
    tofrom = [i for i in issues if i["issue"].startswith("TO / FROM")]
    qc.append(("No TO / FROM text in the OPC fields", "PASS" if not tofrom else "FAIL", f"{len(tofrom)} found"))
    diffn = [i for i in issues if i["issue"].startswith("connector numbers differ")]
    qc.append(("Both ends of every matched connection carry the same number", "PASS" if not diffn else "FAIL", f"{len(diffn)} pairs differ"))
    dupn = [i for i in issues if "used by" in i["issue"]]
    qc.append(("Connector numbers unique within the scope", "PASS" if not dupn else "FAIL", f"{len(dupn)} found"))
    cntm = [i for i in issues if " line(s) " in i["issue"]]
    qc.append(("Entering and leaving counts consistent between drawings", "PASS" if not cntm else "FAIL", f"{len(cntm)} mismatches"))
    lnd = [i for i in issues if i["issue"].startswith("line numbers differ")]
    qc.append(("Line numbers match at both ends (where available)", "PASS" if not lnd else "FAIL", f"{len(lnd)} conflicts"))
    qc.append(("Repeat scan proposes no further changes", "PASS" if not props else "WARNING",
               f"{len(props)} change(s) still proposed" if props else "stable"))
    qc.append(("Orphan / ambiguous / duplicate connectors left unchanged and reported", "INFO",
               f"{len([i for i in issues if i['severity'] != 'INFORMATION'])} errors + warnings listed"))
    return sheets, off, pairs, issues, props, qc, _result(issues)


def _summary(sheets, off, pairs, issues, props, result, extra=None):
    r = {"result": result, "privacy_mode": "ON - descriptions and quoted text hidden here; full detail only in the Excel report"
         if private() else "off",
         "drawings": _counts(sheets, issues),
         "opcs_not_on_any_sheet": len(off), "connections_matched": len(pairs),
         "confidence": {c: len([p for p in pairs if p["conf"] == c]) for c in ("High", "Medium", "Low")},
         "errors": len([i for i in issues if i["severity"] == "ERROR"]),
         "warnings": len([i for i in issues if i["severity"] == "WARNING"]),
         "information": len([i for i in issues if i["severity"] == "INFORMATION"]),
         "issues": _issue_lines(issues)}
    if extra: r.update(extra)
    return r


def _opc_status_history_path(d):
    return os.path.join(_report_dir(d), "opc_status_history.json")


def _opc_issue_key(i):
    return "|".join(str(i.get(k, "")) for k in
                    ("severity", "drawing", "layout", "handle", "issue", "expected", "actual"))


def _opc_issue_label(i):
    return (f"{i.get('severity', '')}  {i.get('drawing', '') or '(sheet)'}  "
            f"{i.get('handle', '') or '(sheet)'}: {_hide(i.get('issue', ''))}")


def _opc_issue_diff(d, issues):
    current = {_opc_issue_key(i): _opc_issue_label(i) for i in issues
               if i.get("severity") in ("ERROR", "WARNING")}
    previous, previous_labels = set(), {}
    try:
        with open(_opc_status_history_path(d), encoding="utf-8") as f:
            old = json.load(f)
        previous = set(old.get("keys", []))
        previous_labels = old.get("labels", {})
    except Exception:
        pass
    new_keys, resolved_keys = current.keys() - previous, previous - current.keys()
    diff = {
        "new_issue_count": len(new_keys),
        "resolved_issue_count": len(resolved_keys),
        "new_issues": [current[k] for k in sorted(new_keys)][:80],
        "resolved_issues": [previous_labels.get(k, k) for k in sorted(resolved_keys)][:80],
    }
    try:
        try:
            with open(_opc_status_history_path(d), encoding="utf-8") as f: runs = json.load(f).get("runs", [])
        except Exception:
            runs = []
        os.makedirs(os.path.dirname(_opc_status_history_path(d)), exist_ok=True)
        with open(_opc_status_history_path(d), "w", encoding="utf-8") as f:
            json.dump({"updated": datetime.datetime.now().isoformat(),
                       "keys": sorted(current), "labels": current, "runs": runs}, f, indent=1)
    except OSError:
        pass
    return diff


def _opc_status_color(o, bad_handles):
    """Green = OK: a confirmed pair (High / Medium) with a number and no error or warning on it.
    Red = doubtful: provisional number, ambiguous / one-sided / conflicting, or any issue listed on it.
    The number counts whether it is already in the drawing or planned in this same pass."""
    num = o.get("planned_connector") or o.get("connector", "")
    confirmed = o.get("status") == "Valid" or (o.get("status") == "To number" and o.get("conf") in ("High", "Medium"))
    return (OPC_STATUS_GREEN
            if confirmed and _num_ok(num) and o.get("handle") not in bad_handles else OPC_STATUS_RED)


def _opc_run_counts(d, ok, flagged, total):
    """Record this run's green / red counts (kept beside the issue history) and return the previous run's."""
    path = _opc_status_history_path(d)
    try:
        with open(path, encoding="utf-8") as f: hist = json.load(f)
    except Exception:
        hist = {}
    runs = hist.get("runs", [])
    prev = runs[-1] if runs else None
    run = {"run": (prev["run"] + 1) if prev else 1, "time": datetime.datetime.now().isoformat(timespec="seconds"),
           "ok": ok, "flagged": flagged, "total": total}
    runs.append(run)
    hist["runs"] = runs[-50:]
    try:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        with open(path, "w", encoding="utf-8") as f: json.dump(hist, f, indent=1)
    except OSError:
        pass
    return run, prev


def _opc_popup(text, title="AutoCAD-MCP - OPC pass"):
    """Non-blocking message box (own thread) so the tool can return while it is on screen."""
    threading.Thread(target=lambda: ctypes.windll.user32.MessageBoxW(0, text, title, 0x40 | 0x1000 | 0x40000),
                     daemon=True).start()


def _opc_status_ops(d, sheets, off, issues, cfg):
    connector_tag = cfg.get("connector_tag", "CONNECTOR_ID").upper()
    bad = {str(i.get("handle")) for i in issues
           if i.get("severity") in ("ERROR", "WARNING") and i.get("handle")}
    ops = []
    for S in sheets.values():
        for o in S.get("opcs", []):
            if not same_path(o.get("doc", ""), d.FullName):
                continue
            desired = _opc_status_color(o, bad)
            try:
                e = d.HandleToObject(o["handle"])
                attrs = [a for a in e.GetAttributes()
                         if a.TagString.upper() == connector_tag]
                if attrs and int(attrs[0].Color) != desired:
                    ops.append({"handle": o["handle"], "tag": connector_tag,
                                "index": 0, "color": desired})
            except Exception:
                pass
    for o in off:
        if not same_path(o.get("doc", ""), d.FullName):
            continue
        try:
            e = d.HandleToObject(o["handle"])
            attrs = [a for a in e.GetAttributes()
                     if a.TagString.upper() == connector_tag]
            if attrs and int(attrs[0].Color) != OPC_STATUS_RED:
                ops.append({"handle": o["handle"], "tag": connector_tag,
                            "index": 0, "color": OPC_STATUS_RED})
        except Exception:
            pass
    return ops


def _chat_summary(sheets, issues, mine, run, prev, diff, sug, n_ok, n_flag, bad, flow):
    """Plain-language summary of one opc_connect pass: what to tell the user in chat."""
    allo = sum(len(S.get("opcs", [])) for S in sheets.values())
    L = [f"OPC PASS - RUN {run['run']}", "",
         f"{allo} OPCs checked: {n_ok} OK (green), {n_flag} flagged (red).",
         "Green = confirmed pair on both ends, no issue. Red = doubtful: provisional number, best-guess drawing, "
         "one-sided, ambiguous, or an issue on it."]
    if prev:
        L.append(f"Previous run {prev['run']}: {prev['ok']} OK / {prev['flagged']} flagged -> now {n_ok} / {n_flag} "
                 f"({n_flag - prev['flagged']:+d} flagged). Issues resolved {diff['resolved_issue_count']}, new {diff['new_issue_count']}.")
    nconn = sum(1 for q in mine if q["what"] == "connector")
    sh_ok = [q for q in mine if q["what"] == "sheet" and q["conf"] in ("High", "Medium")]
    sh_guess = [q for q in mine if q["what"] == "sheet" and q["conf"] == "Low"]
    prov = sum(1 for q in mine if q["what"] == "connector" and "provisional" in q.get("reason", ""))
    L += ["", "WHAT THE PLAN WRITES (only after you click Keep):",
          f"- {nconn} connector numbers ({prov} of them provisional, for OPCs with no confirmed partner).",
          f"- {len(sh_ok)} drawing numbers worked out from the trace, {len(sh_guess)} best guesses (red until you confirm)."]
    for q in sh_guess[:12]:
        L.append(f"    guess: {q['sheet']} {q['handle']} -> {q['new']}  ({q['reason'][:70]})")
    blank = [o for S in sheets.values() for o in S.get("opcs", []) if not (o.get("target_raw") or "").strip() and not o.get("target_new")]
    if blank:
        by = {}
        for o in blank: by.setdefault(o["sheet"], []).append(o["handle"])
        L.append(f"- {len(blank)} OPCs still have NO drawing number (no other sheet points back to them): "
                 + "; ".join(f"{k}: {', '.join(v[:6])}{'...' if len(v) > 6 else ''}" for k, v in sorted(by.items())))
    cats = [("referenced drawing number missing", "left half (drawing number) blank"),
            ("one-sided connector", "one-sided: no matching OPC on the other drawing"),
            ("ambiguous match", "ambiguous: several equally likely partners"),
            ("best guess", "drawing number is a best guess"),
            ("both ends say", "arrow direction: both ends say IN (or OUT)"),
            ("connector numbers differ", "existing numbers differ at the two ends"),
            ("used", "same connector number used more than once"),
            ("line numbers differ", "line numbers differ between the two ends"),
            ("references its own drawing", "OPC points to its own drawing"),
            ("looks wrong", "drawing number looks wrong (suggested: change it)"),
            ("not among the scanned", "references a drawing that is not in this file")]
    cnt = {}
    for i in issues:
        if i.get("severity") not in ("ERROR", "WARNING"): continue
        for key, label in cats:
            if key in i.get("issue", ""):
                cnt.setdefault(label, set()).add(i.get("handle") or i.get("issue")); break
    if cnt:
        L += ["", "WHY OPCs ARE FLAGGED (OPCs per reason):"]
        L += [f"- {len(v)}  {k}" for k, v in sorted(cnt.items(), key=lambda kv: -len(kv[1]))]
    L += ["", "PER SHEET (OPCs / OK / flagged):"]
    for name, S in sorted(sheets.items()):
        ops = S.get("opcs", [])
        if not ops: continue
        g = sum(_opc_status_color(o, bad) == OPC_STATUS_GREEN for o in ops)
        L.append(f"- {name}: {len(ops)} / {g} / {len(ops) - g}")
    if sug:
        L += ["", f"EXISTING NUMBERS KEPT - {len(sug)} review suggestion(s), nothing changed:"]
        L += [f"- {_opc_issue_label(i)} -> {i.get('action', '')}" for i in sug[:15]]
        if len(sug) > 15: L.append(f"- ... {len(sug) - 15} more in the status window / Excel report")
    if flow:
        L += ["", "SHEET FLOW (suggestion only): " + "; ".join(f"{f['series']}: {' -> '.join(f['suggested'])}" for f in flow)]
    L += ["", "NEXT: click Keep on the preview, review and edit the red OPCs in AutoCAD, then run the pass again "
              "- it will report how many were resolved."]
    return "\n".join(L)


def _existing_suggestions(sheets, issues):
    """Issues on OPCs that ALREADY carried a connector number when scanned. Their numbers are kept as they are;
    these lines are advice only (never written to the drawing)."""
    have = {o["handle"] for S in sheets.values() for o in S.get("opcs", []) if _num_ok(o.get("connector", ""))}
    return [i for i in issues if i.get("severity") in ("ERROR", "WARNING") and i.get("handle") in have]


def _opc_status_text(sheets, pairs, issues, mine, flow, diff):
    bad = {str(i.get("handle")) for i in issues
           if i.get("severity") in ("ERROR", "WARNING") and i.get("handle")}
    rows = ["AutoCAD-MCP OPC STATUS", "=" * 28,
            "This window is modeless: move through sheets in AutoCAD; rerun opc_connect after fixes.",
            f"Scope: {len(sheets)} sheet(s), {len(pairs)} matched connection(s)",
            f"Connector numbers: green {sum(_opc_status_color(o, bad) == OPC_STATUS_GREEN for S in sheets.values() for o in S.get('opcs', []))}, "
            f"red {sum(_opc_status_color(o, bad) == OPC_STATUS_RED for S in sheets.values() for o in S.get('opcs', []))}",
            f"New issues: {diff.get('new_issue_count', 0)}   Resolved: {diff.get('resolved_issue_count', 0)}"]
    if flow:
        rows += ["", "Suggested sheet order (suggestion only):"]
        rows += [f"  {f['series']}: {' -> '.join(f['suggested'])}" for f in flow]
    rows += ["", "Per-sheet status:"]
    for s, S in sorted(sheets.items()):
        vals = [_opc_status_color(o, bad) for o in S.get("opcs", [])]
        rows.append(f"  {s}  IN {sum(o.get('io') == 'IN' for o in S.get('opcs', []))} / "
                    f"OUT {sum(o.get('io') == 'OUT' for o in S.get('opcs', []))}  "
                    f"green {vals.count(OPC_STATUS_GREEN)} / red {vals.count(OPC_STATUS_RED)}")
    if mine:
        rows += ["", f"Number/reference changes proposed in one plan: {len(mine)}"]
        rows += [f"  {q['sheet']} {q['handle']}: {q['display_old']} -> {q['display_new']}" for q in mine[:20]]
        if len(mine) > 20:
            rows.append(f"  ... {len(mine) - 20} more in the plan")
    sug = _existing_suggestions(sheets, issues)
    if sug:
        rows += ["", f"Existing numbers - review suggestions, NOT changed ({len(sug)}):"]
        rows += [f"  {_opc_issue_label(i)}  ->  {i.get('action', '')}" for i in sug[:40]]
        if len(sug) > 40:
            rows.append(f"  ... {len(sug) - 40} more; see the Excel report")
    active = [i for i in issues if i.get("severity") in ("ERROR", "WARNING")]
    if active:
        rows += ["", f"Potential OPCs needing attention ({len(active)}):"]
        rows += [f"  {_opc_issue_label(i)}" for i in active[:40]]
        if len(active) > 40:
            rows.append(f"  ... {len(active) - 40} more; see the Excel report")
    if diff.get("resolved_issues"):
        rows += ["", "Resolved since the previous run:"]
        rows += [f"  {x}" for x in diff["resolved_issues"][:30]]
    return "\n".join(rows)


def _status_window_proc(hwnd, msg, wparam, lparam):
    if msg == 0x0010:  # WM_CLOSE
        ctypes.windll.user32.DestroyWindow(hwnd)
        return 0
    if msg == 0x0002:  # WM_DESTROY
        ctypes.windll.user32.PostQuitMessage(0)
        return 0
    if msg == 0x0005 and OPC_STATUS_VIEW.get("edit"):  # WM_SIZE
        width, height = lparam & 0xFFFF, (lparam >> 16) & 0xFFFF
        ctypes.windll.user32.MoveWindow(OPC_STATUS_VIEW["edit"], 8, 8,
                                        max(100, width - 16), max(100, height - 16), True)
        return 0
    return ctypes.windll.user32.DefWindowProcW(hwnd, msg, wparam, lparam)


def _status_window_loop(title, body):
    global OPC_STATUS_VIEW_PROC
    WNDPROC = ctypes.WINFUNCTYPE(ctypes.c_ssize_t, ctypes.c_void_p, ctypes.c_uint,
                                 ctypes.c_size_t, ctypes.c_ssize_t)
    OPC_STATUS_VIEW_PROC = WNDPROC(_status_window_proc)
    class WNDCLASSW(ctypes.Structure):
        _fields_ = [("style", ctypes.c_uint), ("lpfnWndProc", WNDPROC),
                    ("cbClsExtra", ctypes.c_int), ("cbWndExtra", ctypes.c_int),
                    ("hInstance", ctypes.c_void_p), ("hIcon", ctypes.c_void_p),
                    ("hCursor", ctypes.c_void_p), ("hbrBackground", ctypes.c_void_p),
                    ("lpszMenuName", ctypes.c_wchar_p), ("lpszClassName", ctypes.c_wchar_p)]
    class POINT(ctypes.Structure):
        _fields_ = [("x", ctypes.c_long), ("y", ctypes.c_long)]
    class MSG(ctypes.Structure):
        _fields_ = [("hwnd", ctypes.c_void_p), ("message", ctypes.c_uint),
                    ("wParam", ctypes.c_size_t), ("lParam", ctypes.c_ssize_t),
                    ("time", ctypes.c_uint), ("pt", POINT)]
    user32 = ctypes.windll.user32
    user32.CreateWindowExW.restype = ctypes.c_void_p
    hinst = ctypes.windll.kernel32.GetModuleHandleW(None)
    cls = "AutoCADMcpOpcStatus"
    wc = WNDCLASSW(0, OPC_STATUS_VIEW_PROC, 0, 0, hinst, None,
                   user32.LoadCursorW(None, 32512), None, None, cls)
    user32.RegisterClassW(ctypes.byref(wc))
    hwnd = user32.CreateWindowExW(0x80, cls, title, 0x00CF0000 | 0x10000000,
                                  60, 60, 660, 760, None, None, hinst, None)
    edit = user32.CreateWindowExW(0x00000200, "EDIT", body,
                                  0x40000000 | 0x10000000 | 0x00200000 | 0x00000004 |
                                  0x00000800 | 0x00000040 | 0x00000080,
                                  8, 8, 644, 724, hwnd, None, hinst, None)
    with OPC_STATUS_VIEW_LOCK:
        OPC_STATUS_VIEW.update(hwnd=hwnd, edit=edit, body=body)
    user32.ShowWindow(hwnd, 5)
    user32.UpdateWindow(hwnd)
    msg = MSG()
    while user32.GetMessageW(ctypes.byref(msg), None, 0, 0) > 0:
        user32.TranslateMessage(ctypes.byref(msg))
        user32.DispatchMessageW(ctypes.byref(msg))
    with OPC_STATUS_VIEW_LOCK:
        OPC_STATUS_VIEW.update(hwnd=None, edit=None, thread=None)


def _show_opc_status(title, body):
    with OPC_STATUS_VIEW_LOCK:
        hwnd, edit = OPC_STATUS_VIEW.get("hwnd"), OPC_STATUS_VIEW.get("edit")
        OPC_STATUS_VIEW["body"] = body
        if hwnd:
            ctypes.windll.user32.SetWindowTextW(hwnd, title)
            ctypes.windll.user32.SetWindowTextW(edit, body)
            ctypes.windll.user32.ShowWindow(hwnd, 5)
            ctypes.windll.user32.SetForegroundWindow(hwnd)
            return
        th = OPC_STATUS_VIEW.get("thread")
        if th and th.is_alive():
            return
        th = threading.Thread(target=_status_window_loop, args=(title, body), daemon=True)
        OPC_STATUS_VIEW["thread"] = th
        th.start()


# ---------------- tools ----------------
def _make_plan(d, cfg, sheets, off, pairs, issues, mine, title, extra=None, color_ops=None):
    """Shared Level 3: save the change log, then dry_run_steps for `mine` and status colors."""
    color_ops = color_ops or []
    before = {o["handle"]: {"desc_lines": list(o["desc_lines"]), "target_raw": o["target_raw"], "sheet": s}
              for s, S in sheets.items() if same_path(S.get("doc", ""), d.FullName) for o in S["opcs"]}
    logp = _report_path(d, "Plan")
    _write_report(logp, d.Name, sheets, off, pairs, issues, mine,
                  [("Planned changes saved before any edit", "INFO", f"{len(mine)} changes")], _result(issues))
    OPC_LAST.update(doc=d.FullName, props=mine, before=before, time=time.time(), plan=None)
    rep = _summary(sheets, off, pairs, issues, mine, _result(issues),
                   dict({"planned_changes": [f"{q['sheet']} {q['handle']}: [{q['display_old']}] -> [{q['display_new']}] | "
                                             f"{q['what']} | line {q['line_no'] or '-'} | {q['conf']} | {_hide(q['reason'])}"
                                             for q in mine[:200]], "status_color_changes": len(color_ops),
                         "change_log_saved": logp}, **(extra or {})))
    if not mine and not color_ops:
        rep["plan"] = "Nothing to change in this drawing. Run opc_verify() for the verification report."
        return rep
    if len(mine) <= MAX_STEPS:
        steps = [{"type": "set_attribute", "handles": [q["handle"]], "tag": q["tag"], "index": q["index"], "text": q["new"]}
                 for q in mine]
    else:
        grp = {}
        for q in mine: grp.setdefault((q["tag"], q["index"], q["new"]), []).append(q["handle"])
        steps = [{"type": "set_attribute", "handles": h, "tag": t, "index": i, "text": v} for (t, i, v), h in grp.items()]
    if color_ops:
        cgrp = {}
        for q in color_ops:
            cgrp.setdefault((q["tag"], q["index"], q["color"]), []).append(q["handle"])
        steps += [{"type": "set_attribute_color", "handles": h, "tag": t, "index": i, "color": c}
                  for (t, i, c), h in cgrp.items()]
    n = {w: len([q for q in mine if q["what"] == w]) for w in ("connector", "sheet", "description")}
    strategy = (f"{title} in {d.Name}: {n['connector']} connector numbers (right half), {n['sheet']} referenced drawing "
                f"numbers (left half, only where exactly one drawing fits the trace), {n['description']} description lines "
                f"and {len(color_ops)} connector-number color updates; only accepted suggestions are written, never TO/FROM.")
    assumptions = ("IN/OUT from the arrow; pairs need a reciprocal drawing reference plus line number (on the OPC, near it "
                   "or traced along the pipe), existing number, description, equipment at the pipe end, or your acceptance "
                   "in the review. Low-confidence, one-sided, duplicate and conflicting connectors are only reported. Scope: "
                   f"{cfg.get('pair_scope', 'sheet_pair')}; format {cfg.get('number_format', '02')}; existing valid numbers kept. "
                   "Green means verified; red means attention or unverified.")
    plan = dry_run_steps(strategy, assumptions, steps)
    try: OPC_LAST["plan"] = json.loads(plan).get("plan_id")
    except Exception: pass
    rep["plan"] = plan
    return rep


OPC_JOB = {}          # background opc_connect job: thread, started, result, error
OPC_JOB_WAIT = 120    # seconds a call waits for the job; kept well under the client's 180 s tool timeout


def _opc_job_reply(wait):
    """Wait up to `wait` seconds for the background job; return its result or a 'running' note."""
    th = OPC_JOB.get("thread")
    if th is not None:
        th.join(timeout=max(1, min(int(wait), 150)))
    if th is not None and th.is_alive():
        return json.dumps({"status": "running",
                           "elapsed_seconds": int(time.time() - OPC_JOB.get("started", time.time())),
                           "next": "call opc_connect_result() to wait for the plan"})
    if OPC_JOB.get("error"):
        err = OPC_JOB["error"]
        OPC_JOB.clear()
        raise RuntimeError(f"opc_connect failed: {err}")
    if "result" in OPC_JOB:
        out = OPC_JOB.pop("result")
        OPC_JOB.clear()
        return out
    return "No OPC connect job is running. Call opc_connect()."


def _opc_job_start(fn, *args):
    """Start fn(*args) as the background OPC job (or join the one already running) and reply."""
    doc()       # refuses if not connected / expired
    th = OPC_JOB.get("thread")
    if th is not None and th.is_alive():
        return _opc_job_reply(OPC_JOB_WAIT)
    OPC_JOB.clear()
    OPC_JOB.update(started=time.time())
    th = threading.Thread(target=_opc_job_main, args=(fn,) + args, daemon=True)
    OPC_JOB["thread"] = th
    th.start()
    return _opc_job_reply(OPC_JOB_WAIT)


def _opc_job_main(fn, *args):
    pythoncom.CoInitialize()
    try:
        OPC_JOB["result"] = fn(*args)
    except Exception as err:
        log(f"  ERROR opc_connect job: {err}")
        OPC_JOB["error"] = str(err)
    finally:
        pythoncom.CoUninitialize()


@mcp.tool()
@logged
def opc_connect(current_only: bool = True) -> str:
    """P&ID OPC one-shot pass (v1.7): assigns a connector number to EVERY OPC in one dry-run plan (no OPC is
    left blank), colors each CONNECTOR_ID green = OK (confirmed pair, no issue) or red = doubtful (provisional,
    ambiguous, one-sided, or any issue), and shows how many are OK / flagged in a pop-up and the status window,
    with the change since the previous run. Existing valid numbers are kept. Run preview_and_approve(plan_id) once;
    the user then reviews and edits the red OPCs in AutoCAD and runs opc_connect again - each run is one iteration.
    The scan runs in the background (large drawings take over 3 minutes). If it is not
    done within about 2 minutes this returns {"status": "running"}; call
    opc_connect_result() to collect the plan. ALWAYS show the user the returned chat_summary text in chat
    (it is written to be self-explanatory), then preview_and_approve(plan_id) right away (plans expire in 5 minutes)."""
    return _opc_job_start(_opc_connect_impl, current_only)


@mcp.tool()
@logged
def opc_connect_result(wait_seconds: int = 120) -> str:
    """Collect the result of the background opc_connect scan (waits up to wait_seconds, max 150).
    Returns the plan and summary when finished, or {"status": "running"} to call again."""
    return _opc_job_reply(wait_seconds)


def _opc_connect_impl(current_only=True):
    cfg = opc_config()
    d = doc()
    FORCED.clear()
    sheets, off, dup, notes = _scan_all(cfg, ask=True, current_only=current_only)
    if not sheets:
        return "No drawing number found on any sheet. Nothing planned. " + "; ".join(notes)
    pairs, issues, props = _analyse(sheets, off, dup, cfg, _ledger(d))
    for n in notes:
        _iss(issues, "INFORMATION", None, n, "", "", "See note.")
    diff = _opc_issue_diff(d, issues)
    flow = _flow_order(sheets, pairs)
    color_ops = _opc_status_ops(d, sheets, off, issues, cfg)
    # v1.7: ONE pass assigns every OPC (High, Medium and Low alike); only rewrites of an existing drawing number
    # (review_only) are left out. Green = OK, red = doubtful; no suggestion / circling step.
    mine = [q for q in props if same_path(q["doc"], d.FullName) and not q.get("review_only")]
    bad = {str(i.get("handle")) for i in issues if i.get("severity") in ("ERROR", "WARNING") and i.get("handle")}
    allo = [o for S in sheets.values() for o in S.get("opcs", [])]
    n_ok = sum(_opc_status_color(o, bad) == OPC_STATUS_GREEN for o in allo)
    n_flag = len(allo) - n_ok
    run, prev = _opc_run_counts(d, n_ok, n_flag, len(allo))
    head = [f"RUN {run['run']}:  {len(allo)} OPCs  |  OK (green) {n_ok}  |  FLAGGED (red) {n_flag}"]
    if prev:
        head.append(f"Previous run {prev['run']}: OK {prev['ok']}, flagged {prev['flagged']}  ->  "
                    f"flagged {n_flag - prev['flagged']:+d}, issues resolved {diff['resolved_issue_count']}, "
                    f"new {diff['new_issue_count']}")
    head += ["Counts assume the plan is kept. Red = doubtful (provisional number, one-sided, ambiguous or an issue on it).",
             "Next: Keep the plan, review and edit the red ones in AutoCAD, then run opc_connect again.", ""]
    _show_opc_status("AutoCAD-MCP - OPC status",
                     "\n".join(head) + _opc_status_text(sheets, pairs, issues, mine, flow, diff))
    sug = _existing_suggestions(sheets, issues)
    _opc_popup("\n".join(head[:2]) + f"\n\nPlanned changes: {len(mine)} numbers / drawing references"
               + (f"\nExisting numbers kept: {len(sug)} review suggestion(s) listed in the status window (not changed)" if sug else "")
               + "\n\nNext: click Keep on the preview, review and edit the red OPCs, then run the pass again.")
    OPC_LAST.clear()
    rep = _make_plan(d, cfg, sheets, off, pairs, issues, mine, "OPC whole-set status",
                     {"summary": {"run": run["run"], "total": len(allo), "ok_green": n_ok, "flagged_red": n_flag,
                                  "previous_run": prev},
                      "existing_number_suggestions": [f"{_opc_issue_label(i)} -> {i.get('action', '')}" for i in sug[:60]],
                      "next": "preview_and_approve(plan_id) once; review and edit the red OPCs in AutoCAD; rerun opc_connect",
                      "status_view": "modeless OPC status window is open",
                      "new_issue_count": diff["new_issue_count"],
                      "resolved_issue_count": diff["resolved_issue_count"]},
                     color_ops=color_ops)
    # lean result: the full issue list stays in the Excel report; the chat summary is what to show the user
    lean = {"chat_summary": _chat_summary(sheets, issues, mine, run, prev, diff, sug, n_ok, n_flag, bad, flow)}
    for k in ("summary", "result", "confidence", "errors", "warnings", "information", "connections_matched",
              "change_log_saved", "existing_number_suggestions", "next", "plan"):
        if k in rep: lean[k] = rep[k]
    return json.dumps(lean, indent=1)


def _suggest(p):
    """Suggestion for a Low-confidence pair -> (text, [(opc, value) description writes])."""
    x, y = p["x"], p["y"]
    lx, ly = x["line_no"] or x.get("trace_line", ""), y["line_no"] or y.get("trace_line", "")
    writes, bits = [], []
    if lx and not ly: writes.append((y, lx)); bits.append(f"line {lx} found at {p['a']} {x['handle']} - add it to {p['b']} {y['handle']}")
    elif ly and not lx: writes.append((x, ly)); bits.append(f"line {ly} found at {p['b']} {y['handle']} - add it to {p['a']} {x['handle']}")
    eq = x.get("trace_equip") or y.get("trace_equip")
    if eq and not writes:
        for o in (x, y):
            if not o["core"]: writes.append((o, eq))
        if writes: bits.append(f"pipe runs to {eq} - use it as the description")
    if not bits:
        bits.append("no line number or equipment found - partner chosen by position (" + "; ".join(p["why"]) + ")")
    return "; ".join(bits), writes


def _desc_index(o):
    for i, l in enumerate(o["desc_lines"]):
        if not l.strip(): return i
    return None


REVIEW = {}       # background OPC review: state, result


def _flow_order(sheets, pairs):
    """Suggest a sheet order (within each series, e.g. PD-xx) in which lines mostly flow forward."""
    w = {}
    for S in sheets.values():
        for o in S["opcs"]:
            if o["io"] == "OUT" and o["target"] in sheets:
                w[(o["sheet"], o["target"])] = w.get((o["sheet"], o["target"]), 0) + 1
    series = {}
    for s in sheets: series.setdefault(re.sub(r"[\d.]+$", "", s), []).append(s)
    out = []
    for pre, cur in series.items():
        cur = sorted(cur)
        if len(cur) < 3: continue
        back = lambda order: sum(n for (a, b), n in w.items() if a in order and b in order and order.index(b) < order.index(a))
        best, bb = list(cur), back(cur)
        improved = True
        while improved:
            improved = False
            for x in list(best):
                for pos in range(len(best)):
                    trial = [q for q in best if q != x]; trial.insert(pos, x)
                    tb = back(trial)
                    if tb < bb: best, bb, improved = trial, tb, True
        if bb < back(cur):
            moves = [f"{s_} to position {best.index(s_) + 1} (now {cur.index(s_) + 1})" for s_ in best if best.index(s_) != cur.index(s_)]
            out.append({"series": pre, "current": cur, "suggested": best, "backward_links_now": back(cur),
                        "backward_links_suggested": bb, "moves": moves})
    return out


MARK_LAYER = "MCP-REVIEW-TEMP"
MARK_HANDLES = []


def _marks_clear(d):
    """Remove every temporary review marker (also left-overs from an interrupted review)."""
    try:
        try: d.SelectionSets.Item("MCPMARKS").Delete()
        except Exception: pass
        ss = d.SelectionSets.Add("MCPMARKS")
        ss.Select(5, None, None, VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_I2, [8]),
                  VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_VARIANT, [MARK_LAYER]))     # 5 = all, filter by layer
        if ss.Count: ss.Erase()
        ss.Delete()
    except Exception:
        for h in list(MARK_HANDLES):
            try: d.HandleToObject(h).Delete()
            except Exception: pass
    MARK_HANDLES.clear()
    try:
        if d.ActiveLayer.Name == MARK_LAYER: d.ActiveLayer = d.Layers.Item("0")
        d.Layers.Item(MARK_LAYER).Delete()
    except Exception:
        pass


def _marks(d, opcs, colour, numbered=True):
    """Temporary circle (and number) around each OPC on layer MCP-REVIEW-TEMP. Removed after the review."""
    try: lay = d.Layers.Item(MARK_LAYER)
    except Exception: lay = d.Layers.Add(MARK_LAYER)
    lay.color = colour
    hs = []
    for i, o in enumerate(opcs, 1):
        tl = o.get("len", 1.6) * o["scale"]
        cx, cy = o["x"] + o["ax"] * tl / 2, o["y"] + o["ay"] * tl / 2
        c = d.ModelSpace.AddCircle(P(cx, cy), tl * 0.9); c.Layer = MARK_LAYER; hs.append(c.Handle)
        if numbered:
            t = d.ModelSpace.AddText(str(i), P(cx + tl * 0.9, cy + tl * 0.5), tl * 0.35); t.Layer = MARK_LAYER; hs.append(t.Handle)
    MARK_HANDLES.extend(hs)
    try: d.Regen(1)
    except Exception: pass
    return hs


def _zoom_box(d, pts, pad=4.0):
    if not pts: return
    x1, y1 = min(p[0] for p in pts) - pad, min(p[1] for p in pts) - pad
    x2, y2 = max(p[0] for p in pts) + pad, max(p[1] for p in pts) + pad
    try: d.Application.ZoomWindow(P(x1, y1), P(x2, y2))
    except Exception: pass


def _review_run(cfg, d, max_items, current_only):
    """Sheet-by-sheet review: per sheet one summary box (suggest), then issue OPCs marked red and their partners
    marked green on the other sheets (point), then accept / skip. Accepted fixes -> one dry-run plan."""
    FORCED.clear()
    sheets, off, dup, notes = _scan_all(cfg, ask=False, current_only=current_only)
    pairs, issues, props = _analyse(sheets, off, dup, cfg, _ledger(d))
    allo = {o["handle"]: o for S in sheets.values() for o in S["opcs"]}
    partner = {}
    for p in pairs:
        partner[p["x"]["handle"]] = p["y"]; partner[p["y"]["handle"]] = p["x"]
    flow = _flow_order(sheets, pairs)
    names = sorted(s for s in sheets if sheets[s]["opcs"])
    try: d.ActiveLayout = d.Layouts.Item("Model")
    except Exception: pass
    _marks_clear(d)
    if flow:
        txt = "\n".join(f"{f['series']}: now {', '.join(f['current'])}\n   suggested {', '.join(f['suggested'])} "
                        f"({f['backward_links_now']} -> {f['backward_links_suggested']} lines flowing backwards)" for f in flow)
        ctypes.windll.user32.MessageBoxW(0, "Sheet order and flow - suggestion only, no sheet is renumbered:\n\n" + txt,
                                         "AutoCAD-MCP - OPC review", 0x40 | 0x1000 | 0x40000)
    accepted_sheets, accepted, writes, skipped = [], [], [], []
    for si, s in enumerate(names, 1):
        S = sheets[s]
        iss = [q for q in issues if q["drawing"] == s and q["severity"] in ("ERROR", "WARNING")]
        fixes = [q for q in props if q["sheet"] == s and q["conf"] in ("High", "Medium")]
        lows = [p for p in pairs if p["conf"] == "Low" and s in (p["a"], p["b"])]
        if not iss and not fixes and not lows: continue
        nin = len([o for o in S["opcs"] if o["io"] == "IN"]); nout = len([o for o in S["opcs"] if o["io"] == "OUT"])
        lines = []
        for q in iss[:14]:
            lines.append(f"- {q['handle'] or '(sheet)'}: {q['issue'][:95]}")
        if len(iss) > 14: lines.append(f"- ... {len(iss) - 14} more in the Excel report")
        fx = [f"- {q['handle']}: [{q['display_old']}] -> [{q['display_new']}]" for q in fixes[:10]]
        lw = []
        for p in lows[:8]:
            t, w = _suggest(p)
            lw.append(f"- {p['x']['handle']} <-> {p['y']['handle']}: {t[:80]}")
        msg = (f"Sheet {si} of {len(names)}:  {s}  (layout {S['layout']})   lines IN {nin} / OUT {nout}\n\n"
               f"ISSUES ({len(iss)}):\n" + ("\n".join(lines) or "- none") +
               f"\n\nSUGGESTED FIXES ({len(fixes)}):\n" + ("\n".join(fx) or "- none") +
               (f"\n\nPAIRS NEEDING YOUR CONFIRMATION ({len(lows)}):\n" + "\n".join(lw) if lows else "") +
               "\n\nYes = show them on the drawing   No = skip this sheet   Cancel = stop the review")
        ans = ctypes.windll.user32.MessageBoxW(0, msg, f"AutoCAD-MCP - OPC review - {s}", 0x3 | 0x20 | 0x1000 | 0x40000)
        if ans == 2: break
        if ans == 7: skipped.append(s); continue
        # point: issues red, then partners green (temporary markers, removed after the review)
        here = {q["handle"] for q in iss if q["handle"]} | {q["handle"] for q in fixes} | \
               {p["x"]["handle"] if p["x"]["sheet"] == s else p["y"]["handle"] for p in lows}
        ops = [allo[h] for h in here if h in allo]
        win = S["windows"][0] if S.get("windows") else None
        try:
            _marks(d, ops, 1)                                       # red, numbered
            _zoom_box(d, [(win[0], win[1]), (win[2], win[3])] if win else [(o["x"], o["y"]) for o in ops], 1.0)
            ctypes.windll.user32.MessageBoxW(0, f"{s}: {len(ops)} OPC(s) with issues or fixes are circled in RED and numbered.\n\n"
                                                "Look at them, then click OK to see their partners on the other sheets (GREEN).",
                                             f"AutoCAD-MCP - OPC review - {s}", 0x40 | 0x1000 | 0x40000)
            parts = [partner[o["handle"]] for o in ops if o["handle"] in partner]
            if parts:
                _marks(d, parts, 3)                                 # green
                _zoom_box(d, [(o["x"], o["y"]) for o in parts + ops], 4.0)
            ans = ctypes.windll.user32.MessageBoxW(
                0, f"{s}: partners circled in GREEN ({len(parts)}), on: {', '.join(sorted({o['sheet'] for o in parts})) or '-'}.\n\n"
                   f"Accept the {len(fixes)} suggested fix(es)" + (f" and the {len(lows)} pair(s) needing confirmation" if lows else "") +
                   f" for {s}?\n\nYes = accept   No = skip this sheet   Cancel = stop the review",
                f"AutoCAD-MCP - OPC review - {s}", 0x3 | 0x20 | 0x1000 | 0x40000)
        finally:
            _marks_clear(d)
        if ans == 2: break
        if ans == 7: skipped.append(s); continue
        accepted_sheets.append(s)
        for p in lows:
            FORCED.add((p["x"]["handle"], p["y"]["handle"])); accepted.append(p)
            writes += _suggest(p)[1]
        for q in fixes:
            if q.get("review_only"): q["accepted"] = True
    _marks_clear(d)
    if not accepted_sheets:
        FORCED.clear()
        return {"sheets_accepted": [], "sheets_skipped": skipped, "flow_order": flow, "plan": "Nothing accepted - no plan."}
    acc_review_only = {q["handle"] for q in props if q.get("review_only") and q.get("accepted")}
    pairs, issues, props = _analyse(sheets, off, dup, cfg, _ledger(d))
    mine = [q for q in props if same_path(q["doc"], d.FullName) and q["conf"] in ("High", "Medium")
            and (q["sheet"] in accepted_sheets or any(q["handle"] in (p["x"]["handle"], p["y"]["handle"]) for p in accepted))
            and (not q.get("review_only") or q["handle"] in acc_review_only)]
    for o, val in writes:
        k2 = _desc_index(o)
        if k2 is None:
            _iss(issues, "WARNING", o, "no empty DESCRIPTION line for the accepted suggestion", val, "all lines used",
                 "Type it in yourself."); continue
        mine.append({"sheet": o["sheet"], "doc": o["doc"], "handle": o["handle"], "tag": cfg["description_tag"].upper(),
                     "index": k2, "what": "description", "old": o["desc_lines"][k2], "new": val, "referenced": o["target_raw"],
                     "line_no": o["line_no"], "conf": "High", "reason": "accepted by you in the review",
                     "display_old": f"{o['target_raw'] or '--'} | {o['connector'] or '--'}",
                     "display_new": f"{o['target_raw'] or '--'} | {o['connector'] or '--'}  (description line {k2 + 1}: {val})"})
    FORCED.clear()
    OPC_LAST.clear()
    return _make_plan(d, cfg, sheets, off, pairs, issues, mine, "OPC review",
                      {"sheets_accepted": accepted_sheets, "sheets_skipped": skipped, "flow_order": flow})


@mcp.tool()
@logged
def opc_review(max_items: int = 80, current_only: bool = True) -> str:
    """Compatibility alias for the v1.6 whole-set OPC status pass.

    ``max_items`` is retained for callers of the v1.5 tool signature; the v1.6
    workflow reports the whole set and does not paginate by sheet.
    """
    return opc_connect(current_only=current_only)


@mcp.tool()
@logged
def opc_review_status() -> str:
    """Compatibility status endpoint for the v1.6 modeless summary window."""
    if OPC_STATUS_VIEW.get("thread") and OPC_STATUS_VIEW["thread"].is_alive():
        return json.dumps({"status": "open", "next": "move through sheets in AutoCAD or rerun opc_connect"})
    return "No OPC status window is open. Run opc_connect()."


@mcp.tool()
@logged
def opc_show(handle: str) -> str:
    """Points to one OPC: switches to Model, zooms to it and highlights it (view only - nothing in the drawing
    changes). Give the handle from any OPC report, e.g. '3C332'. Says which drawing it is on and its partner
    from the last opc_connect / opc_verify, if known."""
    d = doc()
    try:
        e = d.HandleToObject(handle.strip().upper())
    except Exception:
        return f"No object with handle {handle} in this drawing."
    try:
        d.ActiveLayout = d.Layouts.Item("Model")
    except Exception:
        pass
    _zoom_to(d, [e.Handle])
    try: e.Highlight(True)
    except Exception: pass
    info = {"handle": e.Handle, "type": e.ObjectName, "shown": "zoomed and highlighted in Model"}
    if e.ObjectName == "AcDbBlockReference":
        cfg = opc_config()
        o = _opc_record(e, cfg)
        info.update(x=o["x"], y=o["y"], left_half=o["target"], right_half=o["connector"],
                    description="[hidden]" if private() else " / ".join(l for l in o["desc_lines"] if l.strip()))
    return json.dumps(info)


@mcp.tool()
@logged
def opc_verify(plan_id: str = "", save_as: bool = False, current_only: bool = True) -> str:
    """Level 5 / any 'verify, check, validate, audit, inspect OPC' request: RUNS the verification on the
    open drawings (read-only). Checks referenced drawing number (left half), connector number (right half)
    on both ends, same line (line number / description / pipe), entering and leaving counts, duplicates,
    orphans, missing and mismatched OPCs, no TO/FROM text. Every issue is classified ERROR / WARNING /
    INFORMATION with drawing, handle, location, referenced drawing, connector, line number, expected, actual
    and action. Result: PASS, PASS WITH WARNINGS or FAIL. After a kept plan, give its plan_id: also checks
    the approved changes landed and nothing else changed, then records the numbers in the ledger.
    save_as=True opens a Save As window for the report (else saved in _mcp_reports)."""
    cfg = opc_config()
    d = doc()
    use_plan = bool(plan_id and OPC_LAST.get("plan") == plan_id and plan_id in DONE_JOBS)
    sheets, off, pairs, issues, props, qc, result = _verify(
        cfg, OPC_LAST.get("props") if use_plan else None, OPC_LAST.get("before") if use_plan else None, current_only)
    # ledger: numbers ever used per scope (so retired numbers are not reused)
    led = _ledger(d)
    for p in pairs:
        n = p["x"]["connector"] if p["x"]["connector"] == p["y"]["connector"] and _num_ok(p["x"]["connector"]) else None
        if n:
            k = f"{p['a']}|{p['b']}" if cfg.get("pair_scope", "sheet_pair") == "sheet_pair" else "ALL"
            led.setdefault(k, [])
            if int(n) not in led[k]: led[k].append(int(n))
    try:
        os.makedirs(os.path.dirname(_ledger_path(d)), exist_ok=True)
        with open(_ledger_path(d), "w", encoding="utf-8") as f: json.dump(led, f, indent=1)
    except OSError:
        pass
    name = os.path.basename(_report_path(d, "Verification"))
    path = _ask_save_path(d, name) if save_as else None
    path = path or _report_path(d, "Verification")
    _write_report(path, d.Name, sheets, off, pairs, issues, [], qc, result)
    return json.dumps(_summary(sheets, off, pairs, issues, props, result,
                               {"qc": [f"{c}: {r} - {t}" for c, r, t in qc], "report": path,
                                "approved_plan_checked": use_plan}), indent=1)


@mcp.tool()
@logged
def opc_finish(plan_id: str = "") -> str:
    """After preview_and_approve: opc_verify(plan_id) with a Save As window for the report."""
    return opc_verify(plan_id, save_as=True)


if __name__ == "__main__":
    mcp.run()
