"""Build web templates from the PTG Excel files.

Reads PTG_Lusso.xlsm and PTG_Zenia_Risa.xlsm and writes:
  site/templates.js   - layout, styles and formulas (translated to JS) of each quote sheet
  site/tpl_lusso.xlsx, site/tpl_zr.xlsx - the workbooks without macros, for the Excel download
Usage: python3 build_templates.py SRC_DIR SITE_DIR
"""
import json, re, sys, warnings, colorsys
import xml.etree.ElementTree as ET
import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string, range_boundaries

warnings.filterwarnings("ignore")
SRC, OUT = sys.argv[1], sys.argv[2]

SHEETS = {
    "lusso": ("PTG_Lusso.xlsm", [
        ("vay", "1. TIẾN ĐỘ VAY", "vay"),
        ("c18", "2. TIẾN ĐỘ 18 THÁNG ", "vay"),
        ("s50", "3. TIẾN ĐỘ THANH TOÁN SỚM 50%", "vay"),
        ("s70", "4. TIẾN ĐỘ THANH TOÁN SỚM 70%", "vay"),
    ]),
    "zr": ("PTG_Zenia_Risa.xlsm", [
        ("vp", "1. VAY HTLS ĐẾN BÀN GIAO -VP ", "vay"),
        ("mb", "1. VAY HTLS ĐẾN BÀN GIAO -MB", "vay"),
        ("c18", "2. TIẾN ĐỘ 18 THÁNG ", "chuan"),
        ("s70", "3. TIẾN ĐỘ THANH TOÁN SỚM 70%", "chuan"),
    ]),
}

# ---------- theme colours ----------
def theme_colors(wb):
    ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
    root = ET.fromstring(wb.loaded_theme)
    cs = root.find(".//a:clrScheme", ns)
    out = []
    for el in cs:
        c = el[0]
        out.append(c.get("lastClr") or c.get("val"))
    # Excel theme index order: lt1, dk1, lt2, dk2, accents...
    out[0], out[1], out[2], out[3] = out[1], out[0], out[3], out[2]
    return out

def apply_tint(hexrgb, tint):
    r, g, b = (int(hexrgb[i:i + 2], 16) / 255 for i in (0, 2, 4))
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    l = l * (1 + tint) if tint < 0 else l * (1 - tint) + tint
    r, g, b = colorsys.hls_to_rgb(h, l, s)
    return "%02X%02X%02X" % (round(r * 255), round(g * 255), round(b * 255))

INDEXED = {8: "000000", 9: "FFFFFF", 10: "FF0000", 64: "000000"}

def color(c, theme, default=None):
    if c is None:
        return default
    t = getattr(c, "type", None)
    if t == "rgb" and isinstance(c.rgb, str):
        return "#" + c.rgb[-6:]
    if t == "theme" and isinstance(c.theme, int):
        base = theme[c.theme] if c.theme < len(theme) else "000000"
        return "#" + (apply_tint(base, c.tint) if c.tint else base)
    if t == "indexed" and isinstance(c.indexed, int):
        return "#" + INDEXED.get(c.indexed, "000000")
    return default

# ---------- formula translation ----------
REF = r"\$?[A-Z]{1,2}\$?\d+"

def translate(f, data):
    f = f[1:]
    # VLOOKUP on the Data sheet with a constant key -> constant
    def vlookup(m):
        key_ref, col = m.group(1), int(m.group(3))
        return "VL(%s,%d)" % (json.dumps(key_ref.replace("$", "")), col)
    f = re.sub(r"VLOOKUP\((" + REF + r"),Data!([A-Z$0-9:]+),(\d+),0\)", vlookup, f)
    f = re.sub(r"Data!(" + REF + ")", lambda m: repr(data.get(m.group(1).replace("$", ""), 0) or 0), f)
    f = f.replace('TEXT(TODAY(),"dd/mm/yyyy")', "TXTTODAY()")
    f = re.sub(r"SUM\((" + REF + "):(" + REF + r")\)", lambda m: "SUM(%s,%s)" % (
        json.dumps(m.group(1).replace("$", "")), json.dumps(m.group(2).replace("$", ""))), f)
    # tokens: strings, numbers with %, refs, operators
    out, i = [], 0
    while i < len(f):
        ch = f[i]
        if ch == '"':
            j = f.index('"', i + 1)
            out.append(json.dumps(f[i + 1:j])); i = j + 1; continue
        m = re.match(REF, f[i:])
        if m and not (out and re.match(r"[A-Za-z_]$", out[-1][-1:])):
            out.append('v("%s")' % m.group(0).replace("$", "")); i += len(m.group(0)); continue
        m = re.match(r"\d+(\.\d+)?%", f[i:])
        if m:
            out.append("(%s/100)" % m.group(0)[:-1]); i += len(m.group(0)); continue
        if f.startswith("<>", i): out.append("!="); i += 2; continue
        if f.startswith("<=", i) or f.startswith(">=", i): out.append(f[i:i + 2]); i += 2; continue
        if ch == "=": out.append("=="); i += 1; continue
        if ch == "&": out.append("+''+"); i += 1; continue
        m = re.match(r"[A-Za-z_]+\(", f[i:])
        if m:
            out.append(m.group(0)); i += len(m.group(0)); continue
        out.append(ch); i += 1
    return "".join(out)

# ---------- input cells (found by label in column C) ----------
LABELS = [
    ("cus", lambda s: s == "khách hàng"),
    ("dep", lambda s: s.startswith("ngày cọc")),
    ("agent", lambda s: s == "đại lý"),
    ("code", lambda s: s == "mã căn hộ"),
    ("dt", lambda s: s.startswith("diện tích tim tường")),
    ("tt", lambda s: s.startswith("diện tích thông thủy")),
    ("base", lambda s: s.startswith("tổng giá bán (chưa bao gồm chiết khấu")),
    ("bl", lambda s: "không nhận bảo lãnh" in s),
    ("P", lambda s: s.startswith("tổng giá bán chưa bao gồm thuế")),
    ("VAT", lambda s: "thuế gtgt (tạm tính)" in s),
    ("KPBT", lambda s: s.lstrip("- ").startswith("kpbt")),
    ("T", lambda s: s == "tổng giá bán bao gồm thuế gtgt"),
    ("TT", lambda s: s == "tổng giá bán bao gồm thuế gtgt và kpbt"),
    ("deposit", lambda s: s.startswith("ký thỏa thuận đặt cọc")),
]

def build_sheet(ws, data, theme):
    minc, minr, maxc, maxr = range_boundaries(ws.print_area[0].split("!")[-1] if isinstance(ws.print_area, (list, tuple)) else ws.print_area.split("!")[-1])
    hidden_rows = {r for r, d in ws.row_dimensions.items() if d.hidden}
    hidden_cols = {column_index_from_string(k) for k, d in ws.column_dimensions.items() if d.hidden}
    cols = [c for c in range(minc, maxc + 1) if c not in hidden_cols]
    rows = [r for r in range(minr, maxr + 1) if r not in hidden_rows]
    defh = ws.sheet_format.defaultRowHeight or 15
    widths = []
    for c in cols:
        d = ws.column_dimensions.get(get_column_letter(c))
        w = d.width if d is not None and d.width else 8.43
        widths.append(round(w * 7 + 5))
    heights = []
    for r in rows:
        d = ws.row_dimensions.get(r)
        heights.append(round(((d.height if d is not None and d.height else defh)) * 4 / 3, 1))
    merges = {}
    covered = set()
    for m in ws.merged_cells.ranges:
        if m.min_row > maxr or m.min_col > maxc:
            continue
        rs = [r for r in range(m.min_row, m.max_row + 1) if r in rows]
        cs = [c for c in range(m.min_col, min(m.max_col, maxc) + 1) if c in cols]
        if not rs or not cs:
            continue
        merges[(rs[0], cs[0])] = (len(rs), len(cs), m)
        for r in rs:
            for c in cs:
                if (r, c) != (rs[0], cs[0]):
                    covered.add((r, c))
    cells, formulas, inputs = [], {}, {}
    valcol = get_column_letter(cols[-1])
    for r in range(minr, maxr + 1):  # formulas of hidden rows still needed
        for c in range(minc, ws.max_column + 1):
            v = ws.cell(r, c).value
            if isinstance(v, str) and v.startswith("="):
                formulas[get_column_letter(c) + str(r)] = translate(v, data)
    for r in range(minr, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            v = ws.cell(r, c).value
            if not isinstance(v, str) or v.startswith("="):
                if v is not None and not (isinstance(v, str)):
                    pass
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                formulas.setdefault(get_column_letter(c) + str(r), repr(v))
    # inputs
    for r in range(minr, maxr + 1):
        lab = ws.cell(r, 3).value
        if not isinstance(lab, str):
            continue
        s = " ".join(lab.lower().split())
        for key, test in LABELS:
            if key not in inputs and test(s):
                col = "G" if key == "deposit" else valcol
                inputs[key] = col + str(r)
    # the "Ngày cọc" cell is =TODAY(): the deposit date overrides it
    for ri, r in enumerate(rows):
        line = []
        for c in cols:
            if (r, c) in covered:
                continue
            cell = ws.cell(r, c)
            addr = get_column_letter(c) + str(r)
            st = {}
            f = cell.font
            st["f"] = [f.name or "Times New Roman", f.sz or 11, 1 if f.b else 0, 1 if f.i else 0, color(f.color, theme, "#000000"), 1 if f.u else 0]
            if cell.fill is not None and cell.fill.fill_type == "solid":
                fc = color(cell.fill.fgColor, theme)
                if fc and fc.upper() != "#000000" or (cell.fill.fgColor.type == "rgb" and cell.fill.fgColor.rgb not in ("00000000",)):
                    st["bg"] = fc
            a = cell.alignment
            st["h"] = a.horizontal or ""
            st["v"] = a.vertical or "bottom"
            st["w"] = 1 if a.wrap_text else 0
            if a.indent:
                st["ind"] = a.indent
            bd = {}
            b = cell.border
            for side in ("left", "right", "top", "bottom"):
                s = getattr(b, side)
                if s is not None and s.style:
                    bd[side[0]] = [s.style, color(s.color, theme, "#000000")]
            if (r, c) in merges:
                rs_, cs_, m = merges[(r, c)]
                # outer borders of a merged range come from its edge cells
                last = ws.cell(m.min_row, min(m.max_col, maxc)).border.right
                if last is not None and last.style:
                    bd["r"] = [last.style, color(last.color, theme, "#000000")]
                bot = ws.cell(m.max_row, m.min_col).border.bottom
                if bot is not None and bot.style:
                    bd["b"] = [bot.style, color(bot.color, theme, "#000000")]
                st["cs"], st["rs"] = cs_, rs_
            st["bd"] = bd
            st["nf"] = cell.number_format
            v = cell.value
            if isinstance(v, str) and v.startswith("="):
                item = {"a": addr, "x": 1}
            elif v is None:
                item = {"a": addr}
            elif isinstance(v, (int, float)):
                item = {"a": addr, "x": 1}
            else:
                item = {"a": addr, "t": str(v)}
            item["s"] = st
            line.append(item)
        cells.append(line)
    return {"widths": widths, "heights": heights, "rows": cells, "formulas": formulas,
            "inputs": inputs, "valcol": valcol}

def data_sheet(wb):
    ws = wb["Data"]
    d = {}
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None:
                d[c.coordinate] = c.value
    return d

result = {}
for zone, (fname, sheets) in SHEETS.items():
    import os
    path = f"{SRC}/{fname}"
    if not os.path.exists(path):  # bản không macro trong repo cũng dùng được
        path = f"{SRC}/tpl_{zone}.xlsx"
    wb = openpyxl.load_workbook(path)
    theme = theme_colors(wb)
    data = data_sheet(wb)
    # Data sheet as lookup table (column B -> columns C..)
    table = {}
    for r in range(1, wb["Data"].max_row + 1):
        k = wb["Data"].cell(r, 2).value
        if isinstance(k, str):
            table[k.strip()] = [wb["Data"].cell(r, c).value for c in range(2, 8)]
    result[zone] = {}
    for key, name, col in sheets:
        ws = wb[name]
        t = build_sheet(ws, data, theme)
        t["sheet"] = name
        t["col"] = col
        t["lookup"] = {k: v for k, v in table.items()}
        t["texts"] = {get_column_letter(c.column) + str(c.row): c.value
                      for row in ws.iter_rows() for c in row if isinstance(c.value, str) and not c.value.startswith("=")}
        result[zone][key] = t
    # workbook for the Excel download: drop macros and the hidden unused sheet
    for name in list(wb.sheetnames):
        if name != "Data" and name not in [s[1] for s in sheets]:
            del wb[name]
    wb.save(f"{OUT}/tpl_{zone}.xlsx")

with open(f"{OUT}/templates.js", "w", encoding="utf-8") as fh:
    fh.write("// Tạo tự động từ file PTG Excel bằng build_templates.py. Không sửa tay.\n")
    fh.write("window.PTG_TEMPLATES = " + json.dumps(result, ensure_ascii=False, default=str) + ";\n")
print("ok", {z: {k: (len(v["rows"]), len(v["formulas"]), v["inputs"]) for k, v in result[z].items()} for z in result})
