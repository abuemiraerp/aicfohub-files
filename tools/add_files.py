#!/usr/bin/env python3
"""Puts a course's Excel files here with the results of their formulas stored inside.

  python3 tools/add_files.py <course> <film>=<workbook.xlsx> [...]      e.g. odoo-implementation im007=out/gap-sheet-ar.xlsx

A workbook written by a script holds formulas with no results, so a phone, a preview or Excel's Protected View shows empty
cells. LibreOffice works the results out; the rest of the file is not touched. A formula that gives an error stops the file.
"""
import re, subprocess, sys, tempfile, zipfile
from datetime import datetime
from pathlib import Path
from xml.sax.saxutils import escape
import openpyxl
from openpyxl.utils.datetime import to_excel

ROOT = Path(__file__).resolve().parents[1]
CELL = re.compile(r'<c r="([A-Z]+\d+)"([^>]*)><f>(.*?)</f>(?:<v\s*/>|<v></v>)?</c>', re.S)


def store(src, dst):
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run(["soffice", f"-env:UserInstallation=file://{tmp}/p", "--headless", "--convert-to", "xlsx", "--outdir", tmp, str(src)],
                       check=True, capture_output=True)
        done = openpyxl.load_workbook(Path(tmp) / src.name, data_only=True)
    names = [(s.title, f"xl/worksheets/sheet{i}.xml") for i, s in enumerate(openpyxl.load_workbook(src).worksheets, 1)]
    count = 0
    with zipfile.ZipFile(src) as a, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as b:
        for item in a.infolist():
            data = a.read(item)
            for title, part in names:
                if item.filename != part: continue

                def put(m):
                    nonlocal count
                    v, attrs = done[title][m[1]].value, re.sub(r'\s+t="[^"]*"', "", m[2]); count += 1
                    if isinstance(v, str) and v.startswith("#"): raise SystemExit(f"{src.name} {title}!{m[1]}: {v}")
                    if isinstance(v, bool): attrs, v = attrs + ' t="b"', int(v)
                    elif v is None or isinstance(v, str): attrs, v = attrs + ' t="str"', escape(v or "")
                    elif isinstance(v, datetime): v = to_excel(v)
                    elif not isinstance(v, (int, float)): raise SystemExit(f"{src.name} {title}!{m[1]}: {type(v).__name__}, add it here first")
                    return f'<c r="{m[1]}"{attrs}><f>{m[3]}</f><v>{v}</v></c>'
                data = CELL.sub(put, data.decode()).encode()
            b.writestr(item, data)
    return count


if __name__ == "__main__":
    course, *pairs = sys.argv[1:]
    for pair in pairs:
        film, src = pair.split("=", 1); src = Path(src).resolve(); folder = ROOT / course / film
        folder.mkdir(parents=True, exist_ok=True); n = store(src, folder / src.name)
        a, b = (openpyxl.load_workbook(p) for p in (src, folder / src.name))
        assert [[c.value for r in s for c in r] for s in a] == [[c.value for r in s for c in r] for s in b], src.name
        print(film, src.name, n, "formulas")
