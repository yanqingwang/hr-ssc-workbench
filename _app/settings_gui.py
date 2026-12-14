"""Settings run for the portable Workbench.

Launches a small native (tkinter) window where the user picks:

* Data directory   — where the workbench stores its cache/run data
* Script directory — where the runnable scripts live
* Logo file        — an optional custom logo (PNG/JPG/ICO/SVG)
* Workbench name   — shown in the title bar / sidebar
* Theme            — classic (default) / tech / commercial

On **Apply** the bundled scripts and data are copied into the chosen
directories and ``profile.json`` is written so the next App launch uses them.

Headless mode (used for automated verification) applies a profile without the
GUI:  ``python settings_gui.py --apply --scripts-dir D --data-dir D
--name "X" --theme tech``
"""

from __future__ import annotations

import argparse
import sys
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

# Allow running from any CWD (the App run cd's into _app before launching).
_HERE = Path(__file__).resolve().parent
if str(_HERE) not in sys.path:
    sys.path.insert(0, str(_HERE))

import settings_core  # noqa: E402

THEME_LABELS = {"classic": "Classic (default)", "tech": "Tech", "commercial": "Commercial"}


def _normalize_dir(value: str, default: str) -> str:
    """Empty value -> default; otherwise keep as typed (created on demand)."""
    value = (value or "").strip()
    return value or default


def apply_headless(args) -> int:
    app_root = settings_core.APP_ROOT
    defaults = settings_core.resolve_defaults(app_root)
    profile = {
        "scripts_dir": _normalize_dir(args.scripts_dir, defaults["scripts_dir"]),
        "data_dir": _normalize_dir(args.data_dir, defaults["data_dir"]),
        "theme": args.theme if args.theme in settings_core.VALID_THEMES else defaults["theme"],
        "workbench_name": (args.name or defaults["workbench_name"]).strip() or defaults["workbench_name"],
        "logo_path": (args.logo or "").strip(),
        "startup_menu": (args.startup_menu or defaults["startup_menu"]).strip(),
    }
    res = settings_core.apply_profile(profile, app_root)
    print("[settings] profile written:", app_root / "profile.json")
    print("[settings] copied:", res)
    print("[settings] scripts_dir:", profile["scripts_dir"])
    print("[settings] data_dir:", profile["data_dir"])
    print("[settings] startup_menu:", repr(profile["startup_menu"]))
    return 0


class SettingsWindow:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.app_root = settings_core.APP_ROOT
        self.profile = settings_core.load_profile(self.app_root)

        root.title("Workbench Settings · 工作台设置")
        root.resizable(True, False)
        try:
            root.iconbitmap()  # no-op if none; avoids default tk icon flash on some systems
        except Exception:
            pass

        pad = {"padx": 12, "pady": 5}
        row = 0

        tk.Label(root, text="Workbench Settings", font=("Segoe UI", 14, "bold")).grid(
            row=row, column=0, columnspan=3, sticky="w", **pad)
        row += 1
        tk.Label(root, text="Unzip location: " + str(self.app_root), fg="#666",
                 font=("Segoe UI", 9)).grid(row=row, column=0, columnspan=3, sticky="w", **pad)
        row += 1

        # --- Script directory ---
        tk.Label(root, text="Script directory (脚本目录):").grid(row=row, column=0, sticky="w", **pad)
        self.scripts_var = tk.StringVar(value=self.profile["scripts_dir"])
        tk.Entry(root, textvariable=self.scripts_var, width=50).grid(row=row, column=1, **pad)
        tk.Button(root, text="Browse…", command=self._pick_scripts_dir).grid(row=row, column=2, **pad)
        row += 1

        # --- Data directory ---
        tk.Label(root, text="Data directory (数据目录):").grid(row=row, column=0, sticky="w", **pad)
        self.data_var = tk.StringVar(value=self.profile["data_dir"])
        tk.Entry(root, textvariable=self.data_var, width=50).grid(row=row, column=1, **pad)
        tk.Button(root, text="Browse…", command=lambda: self._pick_dir(self.data_var)).grid(row=row, column=2, **pad)
        row += 1

        # --- Logo file ---
        tk.Label(root, text="Logo file (Logo):").grid(row=row, column=0, sticky="w", **pad)
        self.logo_var = tk.StringVar(value=self.profile.get("logo_path", ""))
        tk.Entry(root, textvariable=self.logo_var, width=50).grid(row=row, column=1, **pad)
        tk.Button(root, text="Browse…", command=self._pick_logo).grid(row=row, column=2, **pad)
        row += 1

        # --- Workbench name ---
        tk.Label(root, text="Workbench name (工作台名称):").grid(row=row, column=0, sticky="w", **pad)
        self.name_var = tk.StringVar(value=self.profile.get("workbench_name", "Workbench"))
        tk.Entry(root, textvariable=self.name_var, width=50).grid(row=row, column=1, **pad)
        row += 1

        # --- Theme ---
        tk.Label(root, text="Theme (主题):").grid(row=row, column=0, sticky="w", **pad)
        self.theme_var = tk.StringVar(value=self.profile.get("theme", "classic"))
        theme_combo = ttk.Combobox(root, textvariable=self.theme_var, state="readonly", width=30)
        theme_combo["values"] = [THEME_LABELS[t] for t in settings_core.VALID_THEMES]
        # Show the current theme label.
        theme_combo.set(THEME_LABELS.get(self.theme_var.get(), THEME_LABELS["classic"]))
        theme_combo.grid(row=row, column=1, sticky="w", **pad)
        row += 1

        # --- Startup menu ---
        tk.Label(root, text="Startup menu (启动菜单):").grid(row=row, column=0, sticky="w", **pad)
        self.startup_var = tk.StringVar(value=self.profile.get("startup_menu", ""))
        self.startup_combo = ttk.Combobox(root, textvariable=self.startup_var,
                                          state="readonly", width=30)
        self.startup_combo.grid(row=row, column=1, sticky="w", **pad)
        tk.Button(root, text="Refresh", command=self._refresh_startup_options).grid(row=row, column=2, **pad)
        row += 1
        # Values are labels; map them back to profile values on apply.
        self._refresh_startup_options()

        # --- Buttons ---
        btn_frame = tk.Frame(root)
        btn_frame.grid(row=row, column=0, columnspan=3, sticky="e", **pad)
        tk.Button(btn_frame, text="Apply (应用)", bg="#1a1a2e", fg="white",
                  command=self._apply).pack(side="right", padx=4)
        tk.Button(btn_frame, text="Restore default (恢复默认)", command=self._restore).pack(side="right", padx=4)
        tk.Button(btn_frame, text="Close (关闭)", command=root.destroy).pack(side="right", padx=4)
        row += 1

        self.status = tk.Label(root, text="", fg="#059669", font=("Segoe UI", 9))
        self.status.grid(row=row, column=0, columnspan=3, sticky="w", **pad)

    def _pick_dir(self, var: tk.StringVar):
        d = filedialog.askdirectory(initialdir=var.get() or str(self.app_root),
                                    title="Select directory")
        if d:
            var.set(d)

    def _pick_scripts_dir(self):
        self._pick_dir(self.scripts_var)
        # Folder list may have changed, so rebuild the startup-menu options.
        self._refresh_startup_options()

    def _refresh_startup_options(self):
        """Rebuild the startup-menu dropdown from the current script directory."""
        opts = settings_core.startup_menu_options(self.scripts_var.get())
        self._startup_map = {label: value for value, label in opts}
        labels = [label for _value, label in opts]
        self.startup_combo["values"] = labels
        # Keep the previously saved choice when it is still available.
        current = self.startup_var.get()
        label = next((l for l, v in self._startup_map.items() if v == current), None)
        self.startup_combo.set(label if label is not None else labels[0])

    def _pick_logo(self):
        f = filedialog.askopenfilename(
            title="Select logo",
            filetypes=[("Images", "*.png *.jpg *.jpeg *.ico *.svg *.bmp"), ("All", "*.*")])
        if f:
            self.logo_var.set(f)

    def _current_profile(self) -> dict:
        defaults = settings_core.resolve_defaults(self.app_root)
        theme_label = self.theme_var.get()
        theme = next((k for k, v in THEME_LABELS.items() if v == theme_label), "classic")
        # The combo holds a display label; map it back to the stored value.
        startup = getattr(self, "_startup_map", {}).get(self.startup_var.get(), "")
        return {
            "scripts_dir": _normalize_dir(self.scripts_var.get(), defaults["scripts_dir"]),
            "data_dir": _normalize_dir(self.data_var.get(), defaults["data_dir"]),
            "theme": theme,
            "workbench_name": (self.name_var.get() or defaults["workbench_name"]).strip()
                              or defaults["workbench_name"],
            "logo_path": (self.logo_var.get() or "").strip(),
            "startup_menu": startup,
        }

    def _apply(self):
        profile = self._current_profile()
        try:
            res = settings_core.apply_profile(profile, self.app_root)
        except Exception as e:
            messagebox.showerror("Error", str(e))
            return
        copied = []
        if res.get("scripts"):
            copied.append("scripts")
        if res.get("data"):
            copied.append("data")
        msg = "Saved. profile.json written."
        if copied:
            msg += " Copied bundle: " + ", ".join(copied) + "."
        self.status.config(text=msg, fg="#059669")
        messagebox.showinfo("Done", msg + "\n\nNext time, launch Workbench to start the app.")

    def _restore(self):
        d = settings_core.resolve_defaults(self.app_root)
        self.scripts_var.set(d["scripts_dir"])
        self.data_var.set(d["data_dir"])
        self.logo_var.set("")
        self.name_var.set(d["workbench_name"])
        self.theme_var.set(THEME_LABELS["classic"])
        self.startup_var.set("")
        self._refresh_startup_options()
        self.status.config(text="Reverted fields to defaults (Apply to save).", fg="#888")


def main():
    parser = argparse.ArgumentParser(description="Workbench Settings")
    parser.add_argument("--apply", action="store_true", help="Headless apply (no GUI)")
    parser.add_argument("--scripts-dir", default="")
    parser.add_argument("--data-dir", default="")
    parser.add_argument("--logo", default="")
    parser.add_argument("--name", default="")
    parser.add_argument("--theme", default="", choices=["", "classic", "tech", "commercial"])
    parser.add_argument("--startup-menu", default="",
                        help='Menu opened at launch: a script folder name, "scheduled", '
                             '"server", or "" for the first item')
    args = parser.parse_args()

    if args.apply or any([args.scripts_dir, args.data_dir, args.logo, args.name,
                          args.theme, args.startup_menu]):
        return apply_headless(args)

    # GUI mode
    root = tk.Tk()
    SettingsWindow(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main())
