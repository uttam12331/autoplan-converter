#!/usr/bin/env python3
"""Convert diamond planning exports (.exl / .txt, CSV text, one stone per file) into
the goal Excel layout: one workbook per stone plus one combined workbook.

Usage
    python convert.py INPUT_DIR --rates rates.json [--out OUTPUT_DIR]
                      [--template goal.xlsx] [--rename LOT [--start N]]

See README.md for the input format and the rules.
"""
import argparse
import csv
import json
import re
import sys
from copy import copy
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from pricing import RateSheets

HEADERS = [
    "PKT NO", "RO WT", "NET %", "PART WT", "POLISH", "CUT", "SHAPE", "COL.", "PURITY",
    "RAP", "DISC.", "PRICE", "TOTAL", "F. TOTAL", "OK", "COMMENT", "RATION", "DEPTH",
    "WIDTH", "LENGTH", "MM", "TABPER", "CrownAngle", "CrownHeight", "PavilAngle",
    "PavilDepth", "Signer", "SawName", 1, "LABOUR",
]
SHAPE_CODES = {"ROUND": "RBC", "EMERALD 4STEP": "EM", "CU-LONG": "CUS-L", "RADIANTB": "RDNT",
               "S.MARQUISE": "MQ", "LEOOVAL": "OV", "LEOPEAR1": "PAN"}
# output column -> raw column
NUMERIC_MAP = {
    "PART WT": "WT", "POLISH": "Pw", "RATION": "Ratio", "DEPTH": "TD(%)", "WIDTH": "W",
    "LENGTH": "L", "MM": "TD(MM)", "TABPER": "Table(%)", "CrownAngle": "Crown",
    "CrownHeight": "Crown H(%)", "PavilAngle": "Pavil", "PavilDepth": "Pavil D(%)",
}
TEXT_MAP = {"CUT": "Cut", "COL.": "Color", "PURITY": "Clarity", "Signer": "UserName", "SawName": "saw"}

LABOUR_ROUND, LABOUR_FANCY = 200, 400
COMMENT_FANCY_SI = "Push to VS"
COMMENT_MAIN_FANCY_SI = "Prefer if fancy can be pushed to VS"
COMMENT_NO_RATE = "No rate in sheet"
SAW_RE = re.compile(r"^(?:Saw|Pie)(\d+)-\d+$")
BLANK_ROWS = 2


def num(text):
    v = float(text)
    return int(v) if v.is_integer() else v


def is_fancy(p):
    return p["SHape"].strip().upper() != "ROUND"


def labour(p):
    return LABOUR_FANCY if is_fancy(p) else LABOUR_ROUND


# ------------------------------------------------------------------ reading
def read_parts(path: Path):
    """Part rows of one export file (rows with a WT; filler rows are skipped)."""
    with open(path, newline="", encoding="utf-8-sig") as f:
        rows = [r for r in csv.reader(f) if r]
    header = rows[0]
    parts = []
    for r in rows:
        if r == header:
            continue
        if len(r) != len(header):
            raise ValueError(f"{path.name}: row has {len(r)} fields, header has {len(header)}")
        d = dict(zip(header, r))
        if d["WT"].strip():
            parts.append(d)
    if not parts:
        raise ValueError(f"{path.name}: no part rows")
    if len({p["Stone Name"] for p in parts}) != 1 or len({p["Rough Weight"] for p in parts}) != 1:
        raise ValueError(f"{path.name}: more than one stone in the file")
    return parts


def group_plans(parts):
    """A plan = consecutive parts whose saw names share a saw number (Saw17-1, Pie17-3).
    A part without a saw name is a plan on its own."""
    plans, cur = [], object()
    for p in parts:
        saw = p["saw"].strip()
        m = SAW_RE.match(saw)
        if saw and not m:
            raise ValueError(f"unrecognised saw name {saw!r}")
        key = m.group(1) if m else None
        if key is None or key != cur:
            plans.append([])
        plans[-1].append(p)
        cur = key
    return plans


def dedupe(plans):
    """Drop plans that exactly repeat an earlier plan of the same file."""
    seen, kept = set(), []
    for pl in plans:
        sig = tuple(tuple(sorted(p.items())) for p in pl)
        if sig not in seen:
            seen.add(sig)
            kept.append(pl)
    return kept


# ------------------------------------------------------------------ rows
def stone_rows(parts, sheets, name=None):
    """Goal-layout rows of one stone (None = blank separator row)."""
    stone = name or parts[0]["Stone Name"]
    rough = float(parts[0]["Rough Weight"])
    rows = []
    for pi, plan in enumerate(dedupe(group_plans(parts))):
        if pi:
            rows.extend([None] * BLANK_ROWS)
        plan = sorted(plan, key=lambda p: -float(p["Pw"]))       # heaviest first (stable)
        net = round(sum(float(p["Pw"]) for p in plan) / rough * 100, 2)
        priced = [sheets.price(p["SHape"], p["Cut"].strip(), p["Clarity"].strip(), float(p["Pw"]))
                  for p in plan]
        total = sum(v for _, v in priced)
        for i, p in enumerate(plan):
            row = {}
            if pi == 0 and i == 0:
                row["PKT NO"], row["RO WT"] = stone, num(parts[0]["Rough Weight"])
            if i == 0:
                row["NET %"] = int(net) if float(net).is_integer() else net
            for out_h, raw_h in NUMERIC_MAP.items():
                if p[raw_h].strip():
                    row[out_h] = num(p[raw_h].strip())
            for out_h, raw_h in TEXT_MAP.items():
                if p[raw_h].strip():
                    row[out_h] = p[raw_h].strip()
            shape = p["SHape"].strip()
            row["SHAPE"] = SHAPE_CODES.get(shape.upper(), shape)
            rate, value = priced[i]
            row["RAP"] = int(rate) if float(rate).is_integer() else rate
            row["DISC."] = 0
            row["PRICE"] = value
            row["LABOUR"] = labour(p)
            if is_fancy(p) and p["Clarity"].strip().upper().startswith("SI"):
                row["COMMENT"] = COMMENT_MAIN_FANCY_SI if i == 0 else COMMENT_FANCY_SI
            elif not value:
                row["COMMENT"] = COMMENT_NO_RATE
            if i == len(plan) - 1:
                row["TOTAL"] = total
                row["F. TOTAL"] = total - sum(labour(q) for q in plan)
            rows.append(row)
    return stone, rows


# ------------------------------------------------------------------ writing
THIN = Side(style="thin")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center")
HEAD = dict(font=Font(name="Calibri", size=12, bold=True, color="FFFFFFFF"),
            fill=PatternFill("solid", fgColor="FF000000"), border=BORDER, alignment=CENTER)
DATA = dict(font=Font(name="Calibri", size=11), fill=PatternFill(), border=BORDER, alignment=CENTER)


def style(cell, s):
    for k, v in s.items():
        setattr(cell, k, copy(v))


def new_sheet(template):
    """Start from the goal workbook (keeps its look) or a plain sheet with the same styles."""
    if template and template.exists():
        wb = load_workbook(template)
        ws = wb.active
        head = {k: getattr(ws["A1"], k) for k in HEAD}
        data = {k: getattr(ws["A2"], k) for k in DATA}
        ws.delete_rows(2, ws.max_row)
        for c, h in enumerate(HEADERS, start=1):
            cell = ws.cell(row=1, column=c, value=h)
            if h == "LABOUR":   # not in the goal file: new column, header style
                style(cell, head)
                ws.column_dimensions[get_column_letter(c)].width = 10
        return wb, ws, data
    wb = Workbook()
    ws = wb.active
    ws.title = "Output"
    for c, h in enumerate(HEADERS, start=1):
        style(ws.cell(row=1, column=c, value=h), DATA if h == 1 else HEAD)
    ws.freeze_panes = "A2"
    return wb, ws, DATA


def write_workbook(path, stones, template):
    wb, ws, data = new_sheet(template)
    r = 2
    for si, (_, rows) in enumerate(stones):
        for row in ([None] * BLANK_ROWS if si else []) + rows:
            for c, h in enumerate(HEADERS, start=1):
                cell = ws.cell(row=r, column=c)
                cell.value = 1 if h == 1 else (row or {}).get(h)
                style(cell, data)
            r += 1
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


# ------------------------------------------------------------------ main
def g_number(name):
    m = re.search(r"-G(\d+)$", name)
    return int(m.group(1)) if m else 0


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("input_dir", help="folder with the .exl / .txt files")
    ap.add_argument("--rates", required=True, help="rate sheets JSON (see README)")
    ap.add_argument("--out", help="output folder (default: output/<input folder name>)")
    ap.add_argument("--template", help="goal workbook to copy the look from (optional)")
    ap.add_argument("--rename", metavar="LOT", help="name stones LOT-G1, LOT-G2, ... continuing "
                    "from the last number saved in numbers.json")
    ap.add_argument("--start", type=int, help="with --rename: first G number (default: saved + 1)")
    args = ap.parse_args(argv)

    in_dir = Path(args.input_dir)
    files = sorted([*in_dir.glob("*.exl"), *in_dir.glob("*.txt")],
                   key=lambda f: (f.stem.split("-G")[0], g_number(f.stem), f.stem))
    if not files:
        sys.exit(f"no .exl / .txt files in {in_dir}")
    out_dir = Path(args.out or Path("output") / in_dir.name)
    template = Path(args.template) if args.template else None
    sheets = RateSheets(args.rates)

    numbers_file = Path(__file__).resolve().parent / "numbers.json"
    numbers = json.loads(numbers_file.read_text()) if numbers_file.exists() else {}
    first = args.start or numbers.get(args.rename, 0) + 1 if args.rename else 0

    stones = []
    for k, f in enumerate(files):
        name = f"{args.rename}-G{first + k}" if args.rename else None
        stone, rows = stone_rows(read_parts(f), sheets, name)
        write_workbook(out_dir / f"{stone}.xlsx", [(stone, rows)], template)
        stones.append((stone, rows))
        print(f"  {f.name:<16} -> {stone}.xlsx")
    combined = out_dir / f"{in_dir.name}-all.xlsx"
    write_workbook(combined, stones, template)
    print(f"{len(stones)} stones -> {out_dir}  (combined: {combined.name})")

    if args.rename:
        numbers[args.rename] = max(numbers.get(args.rename, 0), first + len(files) - 1)
        numbers_file.write_text(json.dumps(numbers, indent=2))
        print(f"last number for {args.rename}: G{numbers[args.rename]}")


if __name__ == "__main__":
    main()
