# Web Script Workbench

A lightweight, vendor-agnostic script runner web app (no DocuSign code).

## Features

- **Auto-loading scripts** — every number-prefixed folder (e.g. `10 demo`) is a
  feature module; every number-prefixed `.py` file inside is auto-discovered and
  runnable from the **Scripts** tab.
- **`description.md` support** — each folder's `description.md` is rendered as
  Markdown at the top of its section automatically.
- **Script form UI** — `argparse` arguments are turned into a web form
  (text / number / date / flag / file picker), with parameter memory.
- **Live output streaming** — runs stream stdout in real time and keep a run
  history per script.
- **Scheduled tasks** — run scripts hourly / daily / weekly, with logs.
- **Reports** — HTML/xlsx/csv reports listed under the Reports tab.
- **Server status** — process/uptime info.

## Layout

```
web/
  webapp/            Flask app (app.py) + SPA template (workbench.html)
  data/              local cache DB + scheduled tasks (+ per-folder data)
  00dataAnalyze/     existing non-DocuSign script (HR data insight)
  10 demo/           example folder: description.md + 01 hello.py
  run_workbench_dev.py   entry point
  Start_Web.cmd      double-click launcher (port 5000)
```

## Start

Double-click `Start_Web.cmd`, or run:

```
python run_workbench_dev.py --host 127.0.0.1 --port 5000
```

Open http://127.0.0.1:5000

## How discovery works

- A folder is a module when its name starts with digits (`^\d+`).
- A script is runnable when its filename starts with digits (`^\d+[ _].*\.py$`),
  at the root or inside a number-prefixed folder.
- Scripts are rescanned automatically when folders/scripts are added, renamed,
  or edited — no manual refresh.
