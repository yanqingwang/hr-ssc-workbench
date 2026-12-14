"""App run for the portable Workbench.

Reads the (optional) ``profile.json`` from the unzip root, copies the bundled
scripts/data into their configured locations on first launch, configures the
web app accordingly, and starts the server.

The unzip root is the parent of the ``_app`` folder, so the package works from
any location.  Host/port come from argv or the ``WEBAPP_HOST`` / ``WEBAPP_PORT``
environment variables (default 127.0.0.1:5000).
"""

from __future__ import annotations

import os
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent          # the _app folder
APP_ROOT = HERE.parent                           # the unzip root
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))

import settings_core  # noqa: E402


def main():
    profile = settings_core.load_profile(APP_ROOT)
    # First launch (or after a Settings run) makes sure scripts/data exist.
    settings_core.ensure_populated(profile, APP_ROOT)

    import webapp.app as app
    app.configure(
        scripts_root=profile["scripts_dir"],
        data_dir=profile["data_dir"],
        theme=profile.get("theme", "classic"),
        workbench_name=profile.get("workbench_name", "Workbench"),
        logo_path=profile.get("logo_path", ""),
        startup_menu=profile.get("startup_menu", ""),
    )
    # app.main() parses --host/--port from argv (or WEBAPP_HOST/PORT env).
    app.main()


if __name__ == "__main__":
    main()
