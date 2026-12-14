"""Profile handling for the portable Workbench package.

The package ships with two "runs":

* **Settings run** (``settings_gui.py``) — lets the user choose where scripts
  and data live, a logo, a workbench name and a theme, then copies the bundled
  script/data into those locations and writes ``profile.json``.
* **App run** (``run_workbench.py``) — reads ``profile.json`` (or falls back to
  the default ``wk/`` layout) and launches the web workbench.

This module holds the shared logic so both runs behave identically.  The
*unzip root* is always the parent of the ``_app`` folder that contains this
file, which keeps the package movable: nothing is hard-coded to an absolute
path.
"""

from __future__ import annotations

import json
import re
import shutil
from pathlib import Path
from typing import Dict, Optional, Tuple, List

# _app/settings_core.py  ->  APP_ROOT is the unzip root (parent of _app).
APP_ROOT = Path(__file__).resolve().parent.parent

DEFAULT_THEME = "classic"
VALID_THEMES = ("classic", "tech", "commercial")


def resolve_defaults(app_root: Path = APP_ROOT) -> Dict[str, str]:
    """Default profile: a ``wk/`` folder under the unzip root holds scripts+data."""
    wk = app_root / "wk"
    return {
        "scripts_dir": str(wk / "scripts"),
        "data_dir": str(wk / "data"),
        "theme": DEFAULT_THEME,
        "workbench_name": "Workbench",
        "logo_path": "",
        # Menu opened at startup: a script folder name, "scheduled", "server",
        # or "" (empty = first menu item).
        "startup_menu": "",
    }


# A folder is a feature module when its name starts with digits (e.g. "10 demo").
FOLDER_PATTERN = re.compile(r"^\d+")


def startup_menu_options(scripts_dir: str) -> List[Tuple[str, str]]:
    """Choices for the "startup menu" setting.

    Each script folder plus the built-in Scheduled / Server tabs; an empty
    value means "open the first menu item" (the previous behaviour)."""
    opts: List[Tuple[str, str]] = [("", "First menu item (default)")]
    d = Path(scripts_dir)
    if d.is_dir():
        try:
            names = sorted(p.name for p in d.iterdir()
                           if p.is_dir() and FOLDER_PATTERN.match(p.name))
        except Exception:
            names = []
        for n in names:
            opts.append((n, "📁 " + n))
    opts.append(("scheduled", "⏰ Scheduled"))
    opts.append(("server", "🖥 Server"))
    return opts


def load_profile(app_root: Path = APP_ROOT) -> Dict[str, str]:
    """Load ``profile.json``; fill in any missing keys from the defaults.

    When no profile exists the default profile is returned (the app then runs
    with the ``wk/`` layout without writing anything)."""
    defaults = resolve_defaults(app_root)
    p = app_root / "profile.json"
    if p.exists():
        try:
            data = json.loads(p.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                for k, v in data.items():
                    if k in defaults and v not in (None, ""):
                        defaults[k] = v
        except Exception:
            pass
    return defaults


def save_profile(profile: Dict[str, str], app_root: Path = APP_ROOT) -> None:
    (app_root / "profile.json").write_text(
        json.dumps(profile, ensure_ascii=False, indent=2), encoding="utf-8")


def _copy_bundle_if_needed(src: Path, dst: Path) -> bool:
    """Copy a bundled folder's *contents* into ``dst`` only when ``dst`` does not
    already hold anything.  Returns True when a copy happened.

    We deliberately do not overwrite an already-populated location, so user
    edits to their scripts/data are preserved across re-runs / upgrades."""
    if not src.exists():
        return False
    if dst.exists() and any(dst.iterdir()):
        return False
    dst.mkdir(parents=True, exist_ok=True)
    for item in src.iterdir():
        target = dst / item.name
        if item.is_dir():
            shutil.copytree(item, target, dirs_exist_ok=True)
        else:
            shutil.copy2(item, target)
    return True


def ensure_populated(profile: Dict[str, str], app_root: Path = APP_ROOT) -> Dict[str, bool]:
    """Copy the bundled scripts and data into their configured locations if empty.

    Called by both the Settings run (after apply) and the App run (first launch
    with defaults), so the workbench always has something to show."""
    scripts = Path(profile["scripts_dir"])
    data = Path(profile["data_dir"])
    copied_scripts = _copy_bundle_if_needed(app_root / "_pkg" / "scripts", scripts)
    copied_data = _copy_bundle_if_needed(app_root / "_pkg" / "data_default", data)
    return {"scripts": copied_scripts, "data": copied_data}


def apply_profile(profile: Dict[str, str], app_root: Path = APP_ROOT,
                  copy: bool = True) -> Dict[str, bool]:
    """Persist the profile and (optionally) copy the bundled content."""
    save_profile(profile, app_root)
    if copy:
        return ensure_populated(profile, app_root)
    return {}
