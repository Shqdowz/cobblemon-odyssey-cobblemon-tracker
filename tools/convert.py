#!/usr/bin/env python3
"""Rebuild data.js from the tracker spreadsheet (.xlsx).

Usage:  python3 tools/convert.py "Cobblemon Odyssey Tracker.xlsx"

Reads the 'Cobblemon Tracker' sheet (columns A-D: Caught?, Name, Rarity, Area).
Writes ../data.js. updates.js (changelog and renames) is never touched.
"""
import re, sys, json, pathlib
import openpyxl

src = sys.argv[1] if len(sys.argv) > 1 else None
if not src:
    sys.exit(__doc__)
# Corrections applied on every run, so re-converting the sheet does not undo them.
NAME_FIXES = {"Scrafty": "Scraggy"}                    # Cobblemon names

out = pathlib.Path(__file__).resolve().parent.parent / "data.js"

wb = openpyxl.load_workbook(src)
mon = wb["Cobblemon Tracker"]

def clean(v):
    return re.sub(r"\s+", " ", str(v)).strip()

cobblemon = []
for row in mon.iter_rows(min_row=2, max_col=4, values_only=True):
    _, name, rarity, area = row
    if not name:
        continue
    name = clean(name)
    cobblemon.append((NAME_FIXES.get(name, name), clean(rarity or "N/A"), clean(area), name if name in NAME_FIXES else None))

def js(s):
    return json.dumps(s, ensure_ascii=False)

lines = []
lines.append("// Cobblemon Odyssey Tracker - game data.")
lines.append("// Edit by hand or regenerate with tools/convert.py. Players' progress is matched by name,")
lines.append("// so adding rows is always safe. To rename a Cobblemon, add it to `renames` in updates.js.")
lines.append("window.TRACKER_DATA = {")
lines.append("  // name, rarity (Common / Uncommon / Rare / Ultra Rare / N/A), area")
lines.append("  // (sheetName is only used when players import from the old Google Sheet)")
lines.append("  cobblemon: [")
for n, r, a, was in cobblemon:
    extra = f", sheetName: {js(was)}" if was else ""
    lines.append(f"    {{ name: {js(n)}, rarity: {js(r)}, area: {js(a)}{extra} }},")
lines.append("  ],")
lines.append("};")
out.write_text("\n".join(lines) + "\n", encoding="utf-8")
print(f"wrote {out}: {len(cobblemon)} spawn rows, {len({n.lower() for n,_,_,_ in cobblemon})} species")