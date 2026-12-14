Workbench - portable script workbench
====================================

自解压自动化工作台

1. 很多自动化任务可以通过Python脚本来进行实现。
2. Python安装使用不算复杂，但是对于小白依然过于复杂。
3. 这是一个最精简的HR服务工作台。下载这个包，然后就可以拥有一个可以直接应用于日常工作处理的工作台。
4. 他是一个可以独立运行的python运行环境，而且预先安装了数据处理、邮件处理、文件处理、pdf处理的包。
5. 使用办法。


Unzip this folder anywhere. Two ways to start:

1) Workbench.cmd   "App run". Starts the web workbench on
                   http://127.0.0.1:5000 (opens your browser).
                   If no profile is set, it uses the default "wk/"
                   folder under this directory for scripts and data.

2) Settings.cmd    "Settings run". Opens a window to choose:
                     - Script directory (where scripts live)
                     - Data directory    (where data/cache live)
                     - Logo file
                     - Workbench name
                     - Theme: Classic (default) / Tech / Commercial
                     - Startup menu: which menu opens when you launch
                   On Apply, the bundled scripts/data are copied into
                   the chosen folders and profile.json is written, so
                   the next App run launches with your profile.

Notes
-----
- Python is bundled in _runtime/ - no install needed.
- All paths are relative to this folder, so you can move/copy it freely.
- To reset, delete profile.json (the App run then falls back to wk/).
