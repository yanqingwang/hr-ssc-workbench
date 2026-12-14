#!/usr/bin/env python3
"""
Web Script Workbench — lightweight, generic, vendor-agnostic script runner.

Every number-prefixed folder under the web root (e.g. "10 demo", "20 Reports")
is shown as a feature module.  Number-prefixed ``.py`` scripts inside them are
auto-discovered and runnable from the web UI; an optional ``description.md`` in
each folder is rendered at the top of that folder's section.  HTML/xlsx/csv
reports are listed under the Reports tab.

No DocuSign / vendor-specific code lives here on purpose.

Usage:
    python run_workbench_dev.py [--host 127.0.0.1] [--port 5000]
"""

import argparse
import ast
import json
import os
import queue
import re
import secrets
import sqlite3
import subprocess
import sys
import threading
import time
import uuid
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Dict, List, Optional

import flask

# CODE_ROOT is where this application code lives (the "_app" folder when
# packaged).  SCRIPTS_ROOT and DATA_DIR are the *user-facing* locations that
# the Settings run configures; they default to living next to the code but can
# be redirected anywhere (even outside the package) via configure().
CODE_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_ROOT = CODE_ROOT
DATA_DIR = CODE_ROOT / "data"
if str(CODE_ROOT) not in sys.path:
    sys.path.insert(0, str(CODE_ROOT))

app = flask.Flask(__name__)
# 运行时生成会话密钥；需要跨重启保持登录态时通过环境变量提供。
app.secret_key = os.environ.get("WORKBENCH_SECRET_KEY") or secrets.token_hex(32)

DATA_DIR.mkdir(parents=True, exist_ok=True)
CACHE_DB = DATA_DIR / "workbench_cache.db"
SCHEDULED_TASKS_FILE = DATA_DIR / "scheduled_tasks.json"
SERVER_START_TIME = datetime.now()
SCHEDULER_POLL_SECONDS = 60

# Runtime branding/theme config (overridden from profile.json by run_workbench).
WORKBENCH_CONFIG = {
    "theme": "classic",
    "workbench_name": "Workbench",
    "logo_path": "",
    # Menu opened at startup: a script folder name, "scheduled", "server",
    # or "" (empty = first menu item).
    "startup_menu": "",
}

# Built-in default logo (used when no custom logo file is configured).
DEFAULT_LOGO_SVG = (
    '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64">'
    '<rect width="64" height="64" rx="12" fill="#1a1a2e"/>'
    '<path d="M20 16h8v32h-8zM36 16h8v32h-8z" fill="#e94560"/>'
    '<circle cx="32" cy="32" r="6" fill="#fff"/></svg>'
)


def configure(scripts_root=None, data_dir=None, theme=None,
              workbench_name=None, logo_path=None, startup_menu=None):
    """Apply the profile (set by the Settings run) to this module's globals.

    Called by ``run_workbench.py`` before ``main()``.  Re-initialises the cache
    database path so it always lives under the (possibly redirected) DATA_DIR.
    """
    global SCRIPTS_ROOT, DATA_DIR, CACHE_DB, SCHEDULED_TASKS_FILE
    if scripts_root:
        SCRIPTS_ROOT = Path(scripts_root)
    if data_dir:
        DATA_DIR = Path(data_dir)
    if theme:
        WORKBENCH_CONFIG["theme"] = theme
    if workbench_name is not None:
        WORKBENCH_CONFIG["workbench_name"] = workbench_name
    if logo_path is not None:
        WORKBENCH_CONFIG["logo_path"] = logo_path
    if startup_menu is not None:
        WORKBENCH_CONFIG["startup_menu"] = startup_menu
    CACHE_DB = DATA_DIR / "workbench_cache.db"
    SCHEDULED_TASKS_FILE = DATA_DIR / "scheduled_tasks.json"
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    _init_db()

_tasks_lock = threading.Lock()
_SCRIPTS_ARGS_CACHE: Dict[str, Dict[str, Any]] = {}
_SCRIPTS_ARGS_CACHE_LOCK = threading.Lock()

# ---------------------------------------------------------------------------
# SQLite cache (single local database under data/)
# ---------------------------------------------------------------------------

def _init_db():
    with sqlite3.connect(str(CACHE_DB)) as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS workbench_cache (
                cache_key TEXT PRIMARY KEY,
                data_json TEXT NOT NULL,
                cached_at TEXT NOT NULL
            )
        """)
        conn.commit()

_init_db()


def _cache_get(key: str) -> Optional[dict]:
    try:
        with sqlite3.connect(str(CACHE_DB)) as conn:
            row = conn.execute(
                "SELECT data_json, cached_at FROM workbench_cache WHERE cache_key = ?", (key,)
            ).fetchone()
            if row:
                return {"data": json.loads(row[0]), "cached_at": row[1]}
    except Exception:
        pass
    return None


def _cache_set(key: str, data: dict):
    try:
        with sqlite3.connect(str(CACHE_DB)) as conn:
            conn.execute(
                "INSERT OR REPLACE INTO workbench_cache (cache_key, data_json, cached_at) VALUES (?, ?, ?)",
                (key, json.dumps(data, ensure_ascii=False, default=str), datetime.now().isoformat(timespec="seconds"))
            )
            conn.commit()
    except Exception:
        pass


# ---------------------------------------------------------------------------
# Script discovery (auto-load py scripts from number-prefixed folders)
# ---------------------------------------------------------------------------

# Bump _DISCOVERY_VERSION whenever the argument-parsing shape changes.
_DISCOVERY_VERSION = 5
_SCRIPTS_CACHE_KEY = f"scripts:discovery:v{_DISCOVERY_VERSION}"
_SCRIPTS_FOLDERS_CACHE_KEY = "scripts:folders"
# Numeric-prefixed scripts (e.g. "10_fix.py", "10 my script.py") are runnable.
SCRIPT_PATTERN = re.compile(r"^\d+[ _].*\.py$")
# A folder is treated as a feature module if its name starts with digits
# (e.g. "10 demo", "20 Reports").
FOLDER_PATTERN = re.compile(r"^\d+")


def _is_runnable_script(name: str, in_module_folder: bool = False) -> bool:
    """A script is runnable only when numeric-prefixed (matches SCRIPT_PATTERN)."""
    if name == "__init__.py" or name.startswith("_"):
        return False
    return bool(SCRIPT_PATTERN.match(name))


def _friendly_name(stem: str) -> str:
    name = stem.replace("_", " ").replace("-", " ").strip()
    return name.title() if name else stem


# Extensions treated as selectable document/data files in the web file picker.
_DOC_EXTS = {
    ".xlsx", ".xlsm", ".xls", ".xlsb", ".csv", ".json", ".txt",
    ".docx", ".doc", ".pdf", ".png", ".jpg", ".jpeg", ".zip",
}


def _is_file_arg(dest: str, help_text: str, default: Any) -> bool:
    """Heuristically decide whether an argparse argument expects a file path.

    The web UI uses this to render a file ``<select>`` (listing available files
    next to the script and in its data folder) instead of a plain text box. It
    matches on common path/file keywords in the dest name or help text, or on
    a path-like default value — but explicitly excludes ids / urls / addresses,
    which are not files even when their name contains "template".
    """
    dl = dest.lower()
    if any(k in dl for k in ("url", "address", "host", "endpoint", "uri")) \
            or dl == "id" or dl.endswith("_id"):
        return False
    if dl == "dir" or dl.endswith("_dir"):
        return False
    hay = dl + " " + (help_text or "").lower()
    if any(k in hay for k in ("path", "file", "workbook", "excel",
                              "spreadsheet", "template", "directory", "folder")):
        return True
    if isinstance(default, str) and default:
        low = default.lower()
        if low.startswith(("http://", "https://")):
            return False
        if os.sep in default or "/" in default or "\\" in default:
            return True
        if Path(default).suffix.lower() in _DOC_EXTS:
            return True
    return False


def _classify_arg_type(dest: str, help_text: str, default: Any,
                       type_kw: Any) -> str:
    """Infer a web-input type for an argparse argument.

    Returns one of ``"date"``, ``"number"``, or ``"text"`` (``"flag"`` is
    handled separately by the caller).
    """
    dl = dest.lower()
    if isinstance(type_kw, ast.Name):
        if type_kw.id in ("int", "float", "complex", "Decimal"):
            return "number"
        if type_kw.id in ("date", "datetime"):
            return "date"
    if isinstance(type_kw, (ast.Name, ast.Attribute)):
        name = (type_kw.id if isinstance(type_kw, ast.Name)
                else getattr(type_kw, "attr", ""))
        if name and "date" in name.lower():
            return "date"
    hay = dl + " " + (help_text or "").lower()
    if dl.endswith("_date") or "_date" in hay or "deadline" in dl or "date" in dl:
        return "date"
    if any(dl.endswith(s) for s in ("_count", "_num", "_number", "_days",
                                    "_limit", "_year", "_month", "_qty",
                                    "_amount", "_total", "_age")) \
            or "number" in hay or "count" in hay or "quantity" in hay:
        return "number"
    if isinstance(default, (int, float)) and not isinstance(default, bool):
        return "number"
    return "text"


def parse_script_args(fpath: Path) -> List[Dict[str, Any]]:
    """Extract argparse arguments via static AST analysis (no execution)."""
    try:
        tree = ast.parse(fpath.read_text(encoding="utf-8"))
    except SyntaxError:
        return []
    args = []
    for node in ast.walk(tree):
        if not isinstance(node, ast.Expr):
            continue
        call = node.value
        if not isinstance(call, ast.Call):
            continue
        func = call.func
        if not (isinstance(func, ast.Attribute) and func.attr == "add_argument"):
            continue
        positional = [str(a.value) for a in call.args if isinstance(a, ast.Constant)]
        kwargs = {}
        type_kw = None
        for kw in call.keywords:
            if kw.arg == "type":
                type_kw = kw.value
                continue
            if isinstance(kw.value, ast.Constant):
                kwargs[kw.arg] = kw.value.value
            elif isinstance(kw.value, ast.Name):
                kwargs[kw.arg] = f"${{{kw.value.id}}}"
        if not positional:
            continue
        names = [p for p in positional if p.startswith("-")]
        dest = str(kwargs.get("dest", ""))
        if not dest:
            dest = names[0].lstrip("-").replace("-", "_") if names else positional[0]
        is_flag = kwargs.get("action", "store") in ("store_true", "store_false") or kwargs.get("const") is not None
        default = kwargs.get("default", "")
        help_text = str(kwargs.get("help", ""))
        args.append({
            "names": names, "dest": dest,
            "type": ("flag" if is_flag
                     else _classify_arg_type(dest, help_text, default, type_kw)),
            "default": default,
            "help": help_text,
            "required": bool(kwargs.get("required", False)),
            "is_positional": bool(positional) and not names,
            "is_file": False if is_flag else _is_file_arg(dest, help_text, default),
        })
    seen = set()
    return [a for a in args if a["dest"] not in seen and not seen.add(a["dest"])] or []


def _disk_folder_set(base_dir: Path) -> set:
    """Number-prefixed folders currently present on disk under ``base_dir``."""
    return {d.name for d in base_dir.iterdir()
            if d.is_dir() and FOLDER_PATTERN.match(d.name)}


def _disk_script_set(base_dir: Path) -> set:
    """Set of runnable script signatures (``rel@mtime_ns``) currently on disk.

    The mtime is included so that *editing* a script (e.g. changing its argparse
    arguments) also triggers a rescan, not just add/rename/delete.
    """
    found = set()
    scan_roots = [(base_dir, False)]
    for d in sorted(base_dir.iterdir()):
        if d.is_dir() and FOLDER_PATTERN.match(d.name):
            scan_roots.append((d, True))
    for root, in_module in scan_roots:
        for f in root.glob("*.py"):
            if _is_runnable_script(f.name, in_module):
                rel = f.relative_to(base_dir).as_posix()
                try:
                    mtime = f.stat().st_mtime_ns
                except OSError:
                    mtime = 0
                found.add(f"{rel}@{mtime}")
    return found


def _scripts_cache_stale(base_dir: Path) -> bool:
    """True when the runnable-script set on disk differs from the recorded set,
    i.e. a folder OR a script was added, renamed, or deleted.  This triggers an
    automatic rescan so the menu stays in sync without a manual refresh button."""
    rec = _cache_get(_SCRIPTS_FOLDERS_CACHE_KEY)
    if not rec:
        return True
    recorded = rec.get("data") or {}
    if not isinstance(recorded, dict):
        return True
    folders = set(recorded.get("folders", []))
    scripts = set(recorded.get("scripts", []))
    return _disk_folder_set(base_dir) != folders or _disk_script_set(base_dir) != scripts


def _load_scripts_cache() -> Optional[List[Dict[str, Any]]]:
    """Return the cached scripts list, or None. Also rebuilds the per-script
    args lookup used by ``_build_command``."""
    cached = _cache_get(_SCRIPTS_CACHE_KEY)
    if not cached:
        return None
    data = cached.get("data") or []
    with _SCRIPTS_ARGS_CACHE_LOCK:
        _SCRIPTS_ARGS_CACHE.clear()
        for s in data:
            for a in s.get("args", []):
                dest = a.get("dest")
                if not dest:
                    continue
                info = {"flag": (a.get("names") or [""])[0],
                        "is_positional": not bool(a.get("names"))}
                _SCRIPTS_ARGS_CACHE[s["filename"]] = info
                _SCRIPTS_ARGS_CACHE[s.get("path", s["filename"])] = info
    return data


def discover_scripts() -> List[Dict[str, Any]]:
    """Discover runnable scripts across ROOT_DIR and its number-prefixed folders.

    Only numeric-prefixed scripts are exposed. The scan result is persisted in
    the cache DB; on a normal request we serve from the cache, and when the
    cache is empty or a folder/script was added/renamed/deleted we rescan."""
    cached = _load_scripts_cache()
    if cached is not None and not _scripts_cache_stale(SCRIPTS_ROOT):
        return cached
    scripts = []
    with _SCRIPTS_ARGS_CACHE_LOCK:
        _SCRIPTS_ARGS_CACHE.clear()
        scan_roots = [(SCRIPTS_ROOT, False)]
        for d in sorted(SCRIPTS_ROOT.iterdir()):
            if d.is_dir() and FOLDER_PATTERN.match(d.name):
                scan_roots.append((d, True))
        for root, in_module in scan_roots:
            for fpath in sorted(root.glob("*.py")):
                if not _is_runnable_script(fpath.name, in_module):
                    continue
                rel = fpath.relative_to(SCRIPTS_ROOT).as_posix()
                parsed = parse_script_args(fpath)
                arg_map = {a["dest"]: {"flag": (a["names"] or [""])[0],
                                       "is_positional": not bool(a.get("names"))} for a in parsed}
                _SCRIPTS_ARGS_CACHE[rel] = arg_map
                _SCRIPTS_ARGS_CACHE[fpath.name] = arg_map  # basename alias
                scripts.append({"filename": rel, "path": str(fpath),
                                "label": _friendly_name(fpath.stem), "args": parsed})
        scripts.sort(key=lambda s: s["filename"])
    _cache_set(_SCRIPTS_FOLDERS_CACHE_KEY,
               {"folders": sorted(_disk_folder_set(SCRIPTS_ROOT)),
                "scripts": sorted(_disk_script_set(SCRIPTS_ROOT))})
    _cache_set(_SCRIPTS_CACHE_KEY, scripts)
    return scripts


def _markdown_to_html(text: str) -> str:
    """Render a markdown string to HTML.

    Uses the ``markdown`` package (with tables + fenced code) when available;
    falls back to an escaped ``<pre>`` block otherwise. Content comes from
    trusted local ``description.md`` files authored by the developer."""
    try:
        import markdown
        return markdown.markdown(
            text,
            extensions=["tables", "fenced_code", "nl2br"],
            output_format="html",
        )
    except Exception:
        from html import escape
        return "<pre>" + escape(text) + "</pre>"


def _render_folder_description(folder_dir: Path) -> Optional[str]:
    """Read an optional ``description.md`` in a folder and render it to HTML.

    Returns the HTML string when such a file exists, otherwise ``None``.
    Matching is case-insensitive and prefers the lowercase ``description.md``."""
    for cand in ("description.md", "Description.md", "DESCRIPTION.md"):
        p = folder_dir / cand
        if p.is_file():
            try:
                text = p.read_text(encoding="utf-8", errors="replace")
            except Exception:
                return None
            return _markdown_to_html(text)
    return None


def _discover_html_files() -> List[Dict[str, Any]]:
    """Discover ``*.html`` files (reports) across ROOT_DIR and its number-prefixed
    folders, so folders auto-load their HTML files alongside runnable scripts."""
    entries = []
    roots = [SCRIPTS_ROOT]
    roots += [d for d in sorted(SCRIPTS_ROOT.iterdir())
              if d.is_dir() and FOLDER_PATTERN.match(d.name)]
    for root in roots:
        for f in sorted(root.glob("*.html")):
            if f.name.startswith("."):
                continue
            rel = f.relative_to(SCRIPTS_ROOT).as_posix()
            entries.append({
                "filename": rel,
                "path": str(f),
                "label": _friendly_name(f.stem),
                "args": [],
                "type": "html",
            })
    return entries


def discover_folders() -> List[Dict[str, Any]]:
    """Group discovered scripts by their containing folder (feature module).

    Folders are sorted by the leading number in the folder name. Root-level
    scripts land in a ``General`` group. Each folder optionally carries a
    pre-rendered ``description_html`` from a ``description.md`` in that folder.
    HTML files inside a folder are appended to its ``scripts`` list as
    ``type: "html"`` entries."""
    by_folder: Dict[str, List[Dict[str, Any]]] = {}
    for s in discover_scripts():
        parts = s["filename"].split("/")
        folder = parts[0] if len(parts) > 1 else ""
        by_folder.setdefault(folder, []).append(s)
    for h in _discover_html_files():
        parts = h["filename"].split("/")
        folder = parts[0] if len(parts) > 1 else ""
        by_folder.setdefault(folder, []).append(h)
    # Ensure every number-prefixed folder appears on the page, even when it
    # contains no runnable .py scripts.
    for d in sorted(SCRIPTS_ROOT.iterdir()):
        if d.is_dir() and FOLDER_PATTERN.match(d.name):
            by_folder.setdefault(d.name, [])
    folders = []
    for name, items in by_folder.items():
        m = FOLDER_PATTERN.match(name)
        order = int(m.group()) if m else 9999
        desc_html = None
        if name:  # "" is the root "General" group — no directory to read from
            fdir = SCRIPTS_ROOT / name
            if fdir.is_dir():
                desc_html = _render_folder_description(fdir)
        folders.append({"name": name or "General", "order": order,
                        "scripts": sorted(items, key=lambda x: x["filename"]),
                        "description_html": desc_html})
    folders.sort(key=lambda f: f["order"])
    return folders


def _is_allowed_script(fpath: Path) -> bool:
    """True if ``fpath`` is a script the web service is allowed to run."""
    if not fpath.is_file() or not fpath.name.endswith(".py"):
        return False
    if fpath.name == "__init__.py" or fpath.name.startswith("_"):
        return False
    return bool(SCRIPT_PATTERN.match(fpath.name))


def _resolve_script(script_id: str) -> Optional[Path]:
    """Resolve a script identifier (relative path or bare filename) to a Path."""
    if not script_id:
        return None
    fpath = SCRIPTS_ROOT / script_id
    if fpath.is_file():
        return fpath
    name = Path(script_id).name
    candidates = [SCRIPTS_ROOT / name]
    for d in SCRIPTS_ROOT.iterdir():
        if d.is_dir() and FOLDER_PATTERN.match(d.name):
            candidates.append(d / name)
    for c in candidates:
        if c.is_file():
            return c
    return None


def _build_command(script_path: str, form_data: Dict[str, Any]) -> List[str]:
    fname = Path(script_path).name
    with _SCRIPTS_ARGS_CACHE_LOCK:
        arg_info = _SCRIPTS_ARGS_CACHE.get(fname, {})
    # Run unbuffered (-u) so the script's stdout flushes line-by-line.
    cmd = [sys.executable, "-u", script_path]
    for key, value in form_data.items():
        if not value:
            continue
        info = arg_info.get(key, {})
        if info.get("is_positional"):
            cmd.append(str(value))
        else:
            flag = info.get("flag", f"--{key.replace('_', '-')}")
            if isinstance(value, bool):
                if value:
                    cmd.append(flag)
            else:
                cmd.extend([flag, str(value)])
    return cmd


_SCRIPT_RUNS_KEY = "script_runs"
_MAX_RUN_HISTORY = 50


def _record_run(script_id: str, exit_code: int, output: str):
    """Append a run record to the per-script run history (persisted in cache)."""
    rec = _cache_get(_SCRIPT_RUNS_KEY) or {"data": {}}
    data = rec.get("data") or {}
    history = data.get(script_id, [])
    history.append({
        "timestamp": datetime.now().isoformat(timespec="seconds"),
        "exit_code": exit_code,
        "output": output[-4000:],  # tail only
    })
    data[script_id] = history[-_MAX_RUN_HISTORY:]
    _cache_set(_SCRIPT_RUNS_KEY, data)


# ---------------------------------------------------------------------------
# Scheduler
# ---------------------------------------------------------------------------

def _load_tasks() -> list:
    try:
        with open(SCHEDULED_TASKS_FILE, "r", encoding="utf-8") as f:
            return json.load(f).get("tasks", [])
    except Exception:
        return []


def _save_tasks(tasks: list):
    with _tasks_lock:
        with open(SCHEDULED_TASKS_FILE, "w", encoding="utf-8") as f:
            json.dump({"tasks": tasks}, f, indent=2, ensure_ascii=False)


def _compute_next_run(schedule: dict, now: datetime | None = None) -> str:
    if now is None:
        now = datetime.now()
    t = schedule.get("type", "hourly")
    if t == "hourly":
        next_time = now + timedelta(hours=1)
    elif t == "daily":
        h, m = int(schedule.get("hour", 2)), int(schedule.get("minute", 0))
        next_time = now.replace(hour=h, minute=m, second=0, microsecond=0)
        if next_time <= now:
            next_time += timedelta(days=1)
    elif t == "weekly":
        h, m = int(schedule.get("hour", 2)), int(schedule.get("minute", 0))
        wd = int(schedule.get("weekday", 0))
        days = (wd - now.weekday()) % 7
        next_time = now.replace(hour=h, minute=m, second=0, microsecond=0) + timedelta(days=days)
        if next_time <= now:
            next_time += timedelta(days=7 if days == 0 else 0)
    else:
        next_time = now + timedelta(hours=1)
    return next_time.isoformat()


def _run_scheduled_task(task: dict):
    fpath = _resolve_script(task["script"])
    if fpath is None or not _is_allowed_script(fpath):
        return
    cmd = _build_command(str(fpath), task.get("args", {}))
    script_env = os.environ.copy()
    # Make project-local modules importable when a script runs.
    _pp = [str(SCRIPTS_ROOT)]
    if script_env.get("PYTHONPATH"):
        _pp += script_env["PYTHONPATH"].split(os.pathsep)
    script_env["PYTHONPATH"] = os.pathsep.join(_pp)
    output_lines = []
    try:
        proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                text=True, cwd=str(SCRIPTS_ROOT), env=script_env)
        for line in iter(proc.stdout.readline, ""):
            if line:
                output_lines.append(line.rstrip())
        proc.wait()
        rc = proc.returncode
    except Exception as e:
        output_lines.append(f"ERROR: {e}")
        rc = -1
    log_entry = {"timestamp": datetime.now().isoformat(), "exit_code": rc,
                 "output": "\n".join(output_lines[-200:])}
    tasks = _load_tasks()
    for t in tasks:
        if t.get("id") == task["id"]:
            t["last_run"] = log_entry["timestamp"]
            t["last_exit_code"] = rc
            logs = t.get("logs", [])
            logs.append(log_entry)
            t["logs"] = logs[-50:]
            t["next_run"] = _compute_next_run(t.get("schedule", {}))
            break
    _save_tasks(tasks)


def _scheduler_loop():
    while True:
        try:
            now = datetime.now()
            for task in _load_tasks():
                if task.get("status") != "active":
                    continue
                nr = task.get("next_run")
                if nr and now >= datetime.fromisoformat(nr):
                    threading.Thread(target=_run_scheduled_task, args=(task,), daemon=True).start()
        except Exception:
            pass
        time.sleep(SCHEDULER_POLL_SECONDS)


threading.Thread(target=_scheduler_loop, daemon=True).start()


# ---------------------------------------------------------------------------
# API — Scripts / Folders
# ---------------------------------------------------------------------------

@app.route("/api/scripts", methods=["GET"])
def api_list_scripts():
    return flask.jsonify(discover_scripts())


@app.route("/api/folders", methods=["GET"])
def api_list_folders():
    """Return scripts grouped by their containing folder (feature module)."""
    folders = discover_folders()
    cached = _cache_get(_SCRIPTS_CACHE_KEY)
    return flask.jsonify({"folders": folders, "cached_at": (cached or {}).get("cached_at")})


@app.route("/api/script-files", methods=["GET"])
def api_script_files():
    """List document/data files available for a script's web file picker.

    Lists files next to the script AND in its data folder
    (``data/<script folder name>/``). Paths are relative to ROOT_DIR so they
    resolve under the subprocess working dir."""
    script_id = flask.request.args.get("script", "")
    fpath = _resolve_script(script_id)
    if fpath is None or not _is_allowed_script(fpath):
        return flask.jsonify({"error": "Script not found"}), 404
    dir_arg = flask.request.args.get("dir", "").strip()
    roots: List[Path] = []
    if dir_arg:
        d = Path(dir_arg)
        if not d.is_absolute():
            d = SCRIPTS_ROOT / d
        if d.is_dir():
            roots.append(d)
    else:
        roots = [fpath.parent]
        if fpath.parent != SCRIPTS_ROOT and FOLDER_PATTERN.match(fpath.parent.name):
            data_dir = DATA_DIR / fpath.parent.name
            if data_dir.is_dir():
                roots.append(data_dir)
    files = []
    seen = set()
    try:
        for base in roots:
            for f in sorted(base.iterdir()):
                if not f.is_file():
                    continue
                if f.name.startswith("~$") or f.name.startswith("."):
                    continue
                if f.suffix.lower() not in _DOC_EXTS:
                    continue
                rel = os.path.relpath(f, SCRIPTS_ROOT).replace("\\", "/")
                if rel in seen:
                    continue
                seen.add(rel)
                files.append(rel)
    except Exception:
        pass
    return flask.jsonify({
        "script": fpath.relative_to(SCRIPTS_ROOT).as_posix(),
        "dir": fpath.parent.relative_to(SCRIPTS_ROOT).as_posix() if fpath.parent != SCRIPTS_ROOT else ".",
        "files": files,
    })


@app.route("/api/scripts/<path:script_id>/runs", methods=["GET"])
def api_script_runs(script_id: str):
    rec = _cache_get(_SCRIPT_RUNS_KEY) or {"data": {}}
    data = rec.get("data") or {}
    return flask.jsonify({"script": script_id, "runs": data.get(script_id, [])})


@app.route("/api/run", methods=["POST"])
def api_run_script():
    data = flask.request.get_json(force=True)
    fpath = _resolve_script(data.get("script", ""))
    if fpath is None or not _is_allowed_script(fpath):
        return flask.jsonify({"error": "Script not found"}), 404
    cmd = _build_command(str(fpath), data.get("args", {}))
    script_id = fpath.relative_to(SCRIPTS_ROOT).as_posix()
    script_env = os.environ.copy()
    _pp = [str(SCRIPTS_ROOT)]
    if script_env.get("PYTHONPATH"):
        _pp += script_env["PYTHONPATH"].split(os.pathsep)
    script_env["PYTHONPATH"] = os.pathsep.join(_pp)

    def generate():
        output_lines = []
        rc = -1
        try:
            proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                    text=True, bufsize=1, cwd=str(SCRIPTS_ROOT), env=script_env)
            # Read stdout in a background thread, pushing each line onto a queue.
            # We stream lines live rather than blocking on EOF: if a
            # child/grandchild process inherits the pipe write-end, the pipe
            # never reaches EOF and readline would block forever.
            q: "queue.Queue" = queue.Queue()

            def _pump():
                try:
                    for line in iter(proc.stdout.readline, ""):
                        q.put(("out", line.rstrip()))
                except Exception:
                    pass
                finally:
                    q.put(("done", None))

            pump = threading.Thread(target=_pump, daemon=True)
            pump.start()
            while True:
                try:
                    kind, val = q.get(timeout=0.5)
                except queue.Empty:
                    if proc.poll() is not None:
                        break  # process finished; don't wait on a held pipe
                    continue
                if kind == "done":
                    break
                if val:
                    output_lines.append(val)
                    yield f"data: {json.dumps({'type': 'stdout', 'text': val})}\n\n"
            while True:
                try:
                    kind, val = q.get_nowait()
                except queue.Empty:
                    break
                if kind == "out" and val:
                    output_lines.append(val)
                    yield f"data: {json.dumps({'type': 'stdout', 'text': val})}\n\n"
            proc.wait()
            rc = proc.returncode
            yield f"data: {json.dumps({'type': 'exit', 'code': rc})}\n\n"
        except Exception as e:
            yield f"data: {json.dumps({'type': 'error', 'text': str(e)})}\n\n"
            rc = -1
        finally:
            _record_run(script_id, rc, "\n".join(output_lines))

    return flask.Response(flask.stream_with_context(generate()), mimetype="text/event-stream")


# ---------------------------------------------------------------------------
# API — Scheduled Tasks
# ---------------------------------------------------------------------------

@app.route("/api/scheduled-tasks", methods=["GET"])
def api_list_scheduled_tasks():
    return flask.jsonify(_load_tasks())


@app.route("/api/scheduled-tasks", methods=["POST"])
def api_create_scheduled_task():
    data = flask.request.get_json(force=True)
    if not data.get("script"):
        return flask.jsonify({"error": "Script required"}), 400
    task = {"id": uuid.uuid4().hex[:12], "script": data["script"], "args": data.get("args", {}),
            "label": data.get("label", data["script"]), "schedule": data.get("schedule", {"type": "hourly"}),
            "status": "active", "created_at": datetime.now().isoformat(),
            "last_run": None, "last_exit_code": None,
            "next_run": _compute_next_run(data.get("schedule", {"type": "hourly"})), "logs": []}
    tasks = _load_tasks()
    tasks.append(task)
    _save_tasks(tasks)
    return flask.jsonify(task), 201


@app.route("/api/scheduled-tasks/<task_id>", methods=["PATCH"])
def api_update_scheduled_task(task_id: str):
    data = flask.request.get_json(force=True)
    tasks = _load_tasks()
    for t in tasks:
        if t.get("id") == task_id:
            if "schedule" in data:
                t["schedule"] = data["schedule"]
                t["next_run"] = _compute_next_run(data["schedule"])
            for k in ("status", "args", "label"):
                if k in data:
                    t[k] = data[k]
            _save_tasks(tasks)
            return flask.jsonify(t)
    return flask.jsonify({"error": "Not found"}), 404


@app.route("/api/scheduled-tasks/<task_id>", methods=["DELETE"])
def api_delete_scheduled_task(task_id: str):
    tasks = _load_tasks()
    n = len(tasks)
    tasks[:] = [t for t in tasks if t.get("id") != task_id]
    if len(tasks) == n:
        return flask.jsonify({"error": "Not found"}), 404
    _save_tasks(tasks)
    return flask.jsonify({"deleted": task_id})


@app.route("/api/scheduled-tasks/<task_id>/run-now", methods=["POST"])
def api_run_task_now(task_id: str):
    for t in _load_tasks():
        if t.get("id") == task_id:
            threading.Thread(target=_run_scheduled_task, args=(t,), daemon=True).start()
            return flask.jsonify({"status": "started"})
    return flask.jsonify({"error": "Not found"}), 404


@app.route("/api/scheduled-tasks/<task_id>/logs", methods=["GET"])
def api_task_logs(task_id: str):
    for t in _load_tasks():
        if t.get("id") == task_id:
            return flask.jsonify(t.get("logs", []))
    return flask.jsonify({"error": "Not found"}), 404


# ---------------------------------------------------------------------------
# API — Reports
# ---------------------------------------------------------------------------

@app.route("/api/reports/list")
def api_reports_list():
    # HTML reports live in number-prefixed folders; xlsx/csv reports under data/.
    report_dir = SCRIPTS_ROOT / "36 HReport"
    data_dir = DATA_DIR
    reports = []
    if report_dir.exists():
        for f in sorted(report_dir.iterdir(), reverse=True):
            if f.suffix == ".html" and not f.name.startswith("."):
                reports.append({
                    "name": f.name, "path": f.name,
                    "size": f.stat().st_size if f.exists() else 0,
                    "modified": datetime.fromtimestamp(f.stat().st_mtime).isoformat(timespec="minutes") if f.exists() else "",
                    "type": f.suffix[1:],
                })
    if data_dir.exists():
        for f in sorted(data_dir.iterdir(), reverse=True):
            if f.suffix in (".xlsx", ".csv") and not f.name.startswith("."):
                reports.append({
                    "name": f.name, "path": f.name,
                    "size": f.stat().st_size if f.exists() else 0,
                    "modified": datetime.fromtimestamp(f.stat().st_mtime).isoformat(timespec="minutes") if f.exists() else "",
                    "type": f.suffix[1:],
                })
    return flask.jsonify(reports)


@app.route("/api/reports/view/<path:filename>")
def api_report_view(filename: str):
    candidates = [
        (SCRIPTS_ROOT / filename).resolve(),                 # relative path, e.g. "36 HReport/x.html"
        (SCRIPTS_ROOT / "36 HReport" / filename).resolve(),  # basename from report root
        (DATA_DIR / filename).resolve(),        # basename from data root
    ]
    for c in candidates:
        if c.is_file() and (c.is_relative_to(SCRIPTS_ROOT) or c.is_relative_to(DATA_DIR)):
            return flask.send_file(str(c))
    return flask.abort(404)


# ---------------------------------------------------------------------------
# API — Server
# ---------------------------------------------------------------------------

@app.route("/api/server/status")
def api_server_status():
    uptime = datetime.now() - SERVER_START_TIME
    return flask.jsonify({
        "pid": os.getpid(),
        "start_time": SERVER_START_TIME.isoformat(),
        "uptime": f"{uptime.days}d {uptime.seconds//3600}h {(uptime.seconds//60)%60}m",
        "uptime_seconds": int(uptime.total_seconds()),
        "python_version": sys.version,
        "platform": sys.platform,
        "script_dir": str(SCRIPTS_ROOT),
        "scripts_count": len(discover_scripts()),
        "server": "waitress/flask",
    })


# ---------------------------------------------------------------------------
# API — Workbench config & branding (theme / name / logo)
# ---------------------------------------------------------------------------

def _profile_path() -> Path:
    """profile.json lives in the unzip root (parent of the ``_app`` code dir)."""
    return CODE_ROOT.parent / "profile.json"


@app.route("/api/config")
def api_config():
    """Return current branding/theme configuration for the SPA."""
    return flask.jsonify({
        "theme": WORKBENCH_CONFIG["theme"],
        "workbench_name": WORKBENCH_CONFIG["workbench_name"],
        "logo_path": WORKBENCH_CONFIG["logo_path"],
        "startup_menu": WORKBENCH_CONFIG["startup_menu"],
    })


@app.route("/api/config", methods=["POST"])
def api_config_update():
    """Persist a theme/name/logo change both in-memory and to profile.json."""
    data = flask.request.get_json(force=True, silent=True) or {}
    allowed_themes = ("classic", "tech", "commercial")
    if "theme" in data and data["theme"] in allowed_themes:
        WORKBENCH_CONFIG["theme"] = data["theme"]
    if "workbench_name" in data:
        WORKBENCH_CONFIG["workbench_name"] = data["workbench_name"]
    if "logo_path" in data:
        WORKBENCH_CONFIG["logo_path"] = data["logo_path"]
    if "startup_menu" in data:
        WORKBENCH_CONFIG["startup_menu"] = data["startup_menu"]
    # Persist to profile.json so the next launch keeps the choice.
    try:
        prof = _profile_path()
        if prof.exists():
            d = json.loads(prof.read_text(encoding="utf-8"))
            d["theme"] = WORKBENCH_CONFIG["theme"]
            d["workbench_name"] = WORKBENCH_CONFIG["workbench_name"]
            d["logo_path"] = WORKBENCH_CONFIG["logo_path"]
            d["startup_menu"] = WORKBENCH_CONFIG["startup_menu"]
            prof.write_text(json.dumps(d, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass
    return flask.jsonify(WORKBENCH_CONFIG)


@app.route("/logo")
def logo():
    """Serve the configured logo, or a built-in default when none is set."""
    lp = WORKBENCH_CONFIG.get("logo_path", "")
    if lp and os.path.isfile(lp):
        try:
            return flask.send_file(lp)
        except Exception:
            pass
    return flask.Response(DEFAULT_LOGO_SVG, mimetype="image/svg+xml")


# ---------------------------------------------------------------------------
# Frontend — unified SPA
# ---------------------------------------------------------------------------

@app.route("/", defaults={"path": ""})
@app.route("/<path:path>")
def spa(path=""):
    return flask.render_template("workbench.html")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(description="Web Script Workbench")
    parser.add_argument("--host", default=os.environ.get("WEBAPP_HOST", "127.0.0.1"))
    parser.add_argument("--port", type=int, default=int(os.environ.get("WEBAPP_PORT", "5000")))
    parser.add_argument("--threads", type=int, default=8)
    parser.add_argument("--debug", action="store_true", help="Flask dev server")
    args = parser.parse_args()

    discover_scripts()
    print(f"\n{'='*60}\n Web Script Workbench\n http://{args.host}:{args.port}\n{'='*60}\n", flush=True)

    if args.debug:
        app.run(host=args.host, port=args.port, debug=True)
    else:
        from waitress import serve
        serve(app, host=args.host, port=args.port, threads=args.threads, ident="web-workbench/1.0")


if __name__ == "__main__":
    main()
