#!/usr/bin/env python3
"""Assemble the single-file web form: model JSON + ExcelJS + app template -> one offline HTML file.

Usage: python build_webapp.py [clinnova|standard]         (one file: table view by default + form view; run build_dataset_template.py <variant> first to refresh the model)
"""
import datetime
import json
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).parent
variant = sys.argv[1] if len(sys.argv) > 1 else "clinnova"
model = json.loads((HERE / f"model_{variant}.json").read_text(encoding="utf-8"))
model["release9"] = json.loads((HERE / "release9.json").read_text(encoding="utf-8"))   # which columns are defined in HealthDCAT-AP Release 9 (does not change any field)
lib = (HERE / "vendor" / "exceljs.min.js").read_text(encoding="utf-8")
html = (HERE / "app.template.html").read_text(encoding="utf-8")

assert "</script" not in lib.lower(), "library contains a closing script tag"
payload = json.dumps(model, ensure_ascii=False).replace("</", "<\\/")          # keep the JSON from ending the script block
page_title = f"{model['title']}"
try:        # version stamp shown in the footer of the form: latest git tag (release) if there is one, plus the build date
    rev = subprocess.run(["git", "describe", "--tags", "--abbrev=0"], cwd=HERE, capture_output=True, text=True, timeout=10).stdout.strip()
except Exception:
    rev = ""
build = datetime.date.today().isoformat() + (" (" + rev + ")" if rev else "")
for needle, value in (("__BUILD__", build), ("__PAGE_TITLE__", page_title), ("/*__EXCELJS__*/", lib), ("/*__MODEL__*/null", payload)):
    assert html.count(needle) == 1, needle
    html = html.replace(needle, value)
out_dir = HERE.parent.parent / "docs" / "forms"
out_dir.mkdir(parents=True, exist_ok=True)
out = out_dir / ("clinnova.html" if variant == "clinnova" else "ehds.html")
out.write_text(html, encoding="utf-8")
print(f"saved {out}  ({out.stat().st_size / 1024:.0f} kB)")
