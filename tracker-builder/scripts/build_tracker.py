#!/usr/bin/env python3
"""Build an .xlsx tracker from a JSON spec. Usage: build_tracker.py spec.json out.xlsx"""
import json, re, sys, datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

INK, CREAM, GOLD = "0B1220", "F4EDE0", "C9A24B"
BAND, AUTO = "FBF8F2", "EFE6D2"
BODY = "Calibri"
FMT = {"date": "yyyy-mm-dd", "percent": "0.0%", "number": "#,##0.##", "text": "@"}
AGG = {"sum": 9, "avg": 1, "count": 3, "min": 5, "max": 4}  # SUBTOTAL codes
thin = Side(style="thin", color="E3D9C3")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

def money(cur):
    return f'"{cur}"#,##0.00' if cur else "#,##0.00"

def colfmt(col, cur):
    t = col.get("format") or col["type"]
    return money(cur) if t == "currency" else FMT.get(t, "General")

def build(spec, out):
    cur = spec.get("currency", "")
    wb = Workbook(); wb.remove(wb.active)
    problems = []
    for sh in spec["sheets"]:
        ws = wb.create_sheet(sh["name"][:31])
        cols = sh["columns"]; n = sh.get("rows", 200); ncol = len(cols)
        names = [c["name"] for c in cols]
        if len(set(names)) != len(names): problems.append(f"{sh['name']}: duplicate column names")
        idx = {c["name"]: i + 1 for i, c in enumerate(cols)}
        T, S, H, D = 1, 2, 3, 4          # title, summary, header, first data row
        last = H + n
        if sh.get("rtl"): ws.sheet_view.rightToLeft = True
        ws.cell(T, 1, spec.get("title", sh["name"]) if len(spec["sheets"]) == 1 else f'{spec.get("title","")} - {sh["name"]}')
        ws.cell(T, 1).font = Font(name="Georgia", bold=True, size=16, color=INK)
        ws.row_dimensions[T].height = 26
        ws.cell(S, 1, "Totals" if not sh.get("rtl") else "الإجمالي").font = Font(name=BODY, bold=True, color=INK)
        for i, c in enumerate(cols, 1):
            h = ws.cell(H, i, c["name"])
            h.font = Font(name=BODY, bold=True, color=CREAM); h.fill = PatternFill("solid", fgColor=INK)
            h.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True); h.border = BORDER
            ws.column_dimensions[L(i)].width = c.get("width", 16 if c["type"] != "text" else 24)
        ws.row_dimensions[H].height = 24
        # summary row
        for name, fn in sh.get("summary", {}).items():
            if name not in idx: problems.append(f"{sh['name']}: summary column '{name}' not found"); continue
            i = idx[name]; code = AGG[fn]
            cell = ws.cell(S, i, f"=SUBTOTAL({code},{L(i)}{D}:{L(i)}{last})")
            cell.font = Font(name=BODY, bold=True, color=INK); cell.fill = PatternFill("solid", fgColor=GOLD); cell.border = BORDER
            cell.number_format = ("0" if i > 1 else '"Total: "0') if fn == "count" else colfmt(cols[i-1], cur)
        # data cells
        for r in range(D, last + 1):
            for i, c in enumerate(cols, 1):
                cell = ws.cell(r, i); cell.border = BORDER
                cell.font = Font(name=BODY, color=INK)
                if (r - D) % 2: cell.fill = PatternFill("solid", fgColor=BAND)
                cell.number_format = colfmt(c, cur)
                if c["type"] == "formula":
                    f = c["formula"]
                    refs = re.findall(r"\{([^}]+)\}", f)
                    for ref in refs:
                        if ref not in idx: problems.append(f"{sh['name']}: formula uses unknown column '{ref}'")
                    expr = re.sub(r"\{([^}]+)\}", lambda m: f"{L(idx.get(m.group(1),1))}{r}", f)
                    first = L(idx.get(refs[0], 1)) + str(r) if refs else None
                    cell.value = f'=IF({first}="","",{expr})' if first else f"={expr}"
                    cell.fill = PatternFill("solid", fgColor=AUTO)
        # sample rows
        for k, row in enumerate(sh.get("sample", [])):
            for i, v in enumerate(row, 1):
                c = cols[i-1]
                if v is None or c["type"] == "formula": continue
                if c["type"] == "date" and isinstance(v, str):
                    v = datetime.date.fromisoformat(v)
                ws.cell(D + k, i, v)
        # dropdowns
        for i, c in enumerate(cols, 1):
            if c["type"] == "choice":
                lst = ",".join(c["choices"])
                if len(lst) > 255: problems.append(f"{sh['name']}: choices for '{c['name']}' too long")
                dv = DataValidation(type="list", formula1=f'"{lst}"', allow_blank=True)
                dv.add(f"{L(i)}{D}:{L(i)}{last}"); ws.add_data_validation(dv)
        for i in range(1, ncol + 1):   # gold rule under the header
            ws.cell(H, i).border = Border(bottom=Side(style="medium", color=GOLD), left=thin, right=thin, top=thin)
        if sh is spec["sheets"][0]:
            m = ws.cell(last + 2, 1, "Made with Nilowave")
            m.font = Font(name=BODY, italic=True, size=8, color="9A8F78")
        ws.freeze_panes = ws.cell(D, 1 if ncol < 2 else 2)
        ws.auto_filter.ref = f"A{H}:{L(ncol)}{last}"
        ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_title_rows = f"{H}:{H}"
    wb.save(out)
    return problems

if __name__ == "__main__":
    if len(sys.argv) != 3: sys.exit(__doc__)
    spec = json.load(open(sys.argv[1]))
    probs = build(spec, sys.argv[2])
    if probs:
        print("PROBLEMS:"); [print(" -", p) for p in probs]; sys.exit(1)
    print(f"OK: {sys.argv[2]} ({len(spec['sheets'])} sheet(s))")
