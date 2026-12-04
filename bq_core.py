"""Logik teras Auto BQ Generator (tiada GUI): harga, bacaan PDF, projek, Excel dan PDF."""
import ast
import json
import operator
import os
import re
import sys
from decimal import ROUND_HALF_UP, Decimal

import openpyxl
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.worksheet.page import PageMargins
from openpyxl.worksheet.pagebreak import Break
from pypdf import PdfReader


def get_app_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def get_data_file():
    """Guna rates_db.json di sebelah exe jika sudah ada (pengguna lama), jika tidak %APPDATA%."""
    local = os.path.join(get_app_dir(), "rates_db.json")
    if os.path.exists(local) or not os.environ.get("APPDATA"):
        return local
    folder = os.path.join(os.environ["APPDATA"], "AutoBQ")
    os.makedirs(folder, exist_ok=True)
    return os.path.join(folder, "rates_db.json")


DEFAULT_SPECS = {
    "TRAFFIC LIGHT CONTROLLER CABINET": {
        "section": "TRAFFIC LIGHT CONTROLLER & ACCESSORIES",
        "subhead": "Traffic light Controller",
        "unit": "No.",
        "rate": "=21600+1300+1500+4500",
        "desc": (
            "Supply, deliver and install microprocessor-based fully vehicle-actuated traffic signal controller "
            "c/w modular construction, manual control panel, vehicle detector interface, multiplan, semi and "
            "full vehicle-actuated (VA), fixed-time and amber flashing modes, real-time clock, USB/Bluetooth "
            "programming interface, fault and event logging, remote monitoring, Greenwave linking capability, "
            "weatherproof cabinet, concrete plinth, earthing, surge protection and testing & commissioning "
            "in accordance with drawings and specifications."
        ),
    },
    "TNB KIOSK": {
        "section": "TRAFFIC LIGHT CONTROLLER & ACCESSORIES",
        "subhead": "Power Supply / TNB Kiosk",
        "unit": "No.",
        "rate": 3200.00,
        "desc": (
            "Supply, deliver, install and commission weatherproof TNB meter/feeder kiosk c/w incoming isolator, "
            "protection switchgear, concrete plinth, earthing and all necessary accessories in accordance with "
            "drawings and specifications."
        ),
    },
    "AI PANEL": {
        "section": "TRAFFIC LIGHT CONTROLLER & ACCESSORIES",
        "subhead": "AI Traffic Processing Panel",
        "unit": "No.",
        "rate": 8500.00,
        "desc": (
            "Supply, deliver, install, configure and commission AI traffic processing panel c/w industrial "
            "enclosure, power supply, network switch, surge protection and full integration with traffic signal "
            "system in accordance with drawings and specifications."
        ),
    },
    "SIGNAL ASPECT": {
        "section": "SIGNAL ASPECT",
        "subhead": "300mm LED Traffic Signal Aspect",
        "unit": "Nos",
        "rate": 1450.00,
        "desc": (
            "Supply, deliver and install 300mm vertical traffic signal heads of Hi-Flux LED type c/w minimum "
            "IP65 protection, UV-resistant lenses, glare and sun phantom reduction, integral fuse and transient "
            "surge protection, sun visors, mounting brackets and warranty in accordance with drawings and specifications."
        ),
    },
    "VERTICAL POLE": {
        "section": "SIGNAL POST",
        "subhead": "Vertical Straight Signal Pole",
        "unit": "Nos",
        "rate": 950.00,
        "desc": (
            "Supply, deliver and install hot-dip galvanised steel vertical straight traffic signal pole of "
            "flange-mounted type c/w gusset plates, hinged service door with locking facilities, cable "
            "termination facilities, weatherproof top cap, anchor bolts, reinforced concrete footing, excavation, "
            "backfilling, bolting and earthing connections in accordance with drawings and specifications."
        ),
    },
    "OVERHEAD POLE": {
        "section": "SIGNAL POST",
        "subhead": "Overhead Cantilever Signal Pole",
        "unit": "Nos",
        "rate": 4800.00,
        "desc": (
            "Supply, deliver and install hot-dip galvanised steel traffic signal overhead pole of flange-mounted "
            "type c/w gusset plates, outreach arm, hinged service doors with locking facilities, cable termination "
            "facilities, anchor bolts, reinforced concrete footing, excavation, backfilling and earthing in "
            "accordance with drawings and specifications."
        ),
    },
    "EXTENDED POLE": {
        "section": "SIGNAL POST",
        "subhead": "Extended Signal Pole",
        "unit": "Nos",
        "rate": 2800.00,
        "desc": (
            "Supply, deliver and install hot-dip galvanised steel extended traffic signal pole c/w mounting "
            "accessories, service door, anchor bolts, reinforced concrete footing, excavation, backfilling and "
            "earthing in accordance with drawings and specifications."
        ),
    },
    "CABLE PIT": {
        "section": "DUCTING AND UNDERGROUND CABLING",
        "subhead": "Cable Entry Precast Manhole / Pit",
        "unit": "Nos",
        "rate": 450.00,
        "desc": (
            "Supply, deliver and install cable entry precast manhole / pit complete with sand filling, heavy-duty "
            "cover, pipe end seals, excavation, bedding, backfilling and surface reinstatement in accordance "
            "with drawings and specifications."
        ),
    },
    "PIPE": {
        "section": "DUCTING AND UNDERGROUND CABLING",
        "subhead": "Underground Ducting Pipe",
        "unit": "Mtr",
        "rate": 65.00,
        "desc": (
            "Supply, deliver and install underground ducting pipe complete with draw wires at road crossings, "
            "verges, traffic islands and medians including trench excavation, sand bedding, backfilling, "
            "compaction and surface reinstatement in accordance with drawings and specifications."
        ),
    },
    "RADAR FUSION": {
        "section": "WIRELESS VEHICLE DETECTOR",
        "subhead": "Above-Ground Radar Vehicle Detector",
        "unit": "Nos",
        "rate": 2800.00,
        "desc": (
            "Supply, deliver, install, calibrate and commission above-ground radar vehicle detector c/w mounting "
            "bracket, power/data cabling, configuration and system integration in accordance with drawings and "
            "specifications."
        ),
    },
    "COUNTDOWN": {
        "section": "DIGITAL VEHICLE COUNTDOWN",
        "subhead": "Wireless Digital Vehicle Countdown",
        "unit": "Nos",
        "rate": 5500.00,
        "desc": (
            "Supply, deliver and install digital vehicle countdown display unit c/w weatherproof enclosure, "
            "controller data interface, power/communication cabling and testing & commissioning in accordance "
            "with drawings and specifications."
        ),
    },
    "PTZ CAMERA": {
        "section": "WIRELESS VEHICLE DETECTOR",
        "subhead": "PTZ Traffic Surveillance Camera",
        "unit": "Nos",
        "rate": 3800.00,
        "desc": (
            "Supply, deliver, install, configure and commission PTZ camera c/w mounting bracket, power/network "
            "interface and testing & commissioning in accordance with drawings and specifications."
        ),
    },
    "SABER LIGHTS": {
        "section": "SIGNAL ASPECT",
        "subhead": "Saber / Safety Signal Light",
        "unit": "Nos",
        "rate": 650.00,
        "desc": (
            "Supply, deliver and install traffic safety / saber light c/w mounting bracket, cable termination "
            "and testing & commissioning in accordance with drawings and specifications."
        ),
    },
    "LOOP DETECTOR": {
        "section": "WIRELESS VEHICLE DETECTOR",
        "subhead": "Inductive Loop Vehicle Detector",
        "unit": "Nos",
        "rate": 1200.00,
        "desc": (
            "Supply, deliver and install inductive loop detector c/w road slot cutting, loop wire, sealant, "
            "feeder cable and controller interface in accordance with drawings and specifications."
        ),
    },
}


def default_rates():
    return {k: v["rate"] for k, v in DEFAULT_SPECS.items()}


def read_json(path, fallback):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return fallback


def write_json(path, data):
    """Tulis secara atomik supaya fail tidak rosak jika proses terhenti."""
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)
    os.replace(tmp, path)


def load_rates(path):
    merged = default_rates()
    data = read_json(path, {})
    if isinstance(data, dict):
        merged.update({str(k).upper(): v for k, v in data.items()})
    return merged


_OPS = {ast.Add: operator.add, ast.Sub: operator.sub, ast.Mult: operator.mul, ast.Div: operator.truediv}


def _calc(node):
    if isinstance(node, ast.Constant) and type(node.value) in (int, float):
        return node.value
    if isinstance(node, ast.BinOp) and type(node.op) in _OPS:
        return _OPS[type(node.op)](_calc(node.left), _calc(node.right))
    if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.UAdd, ast.USub)):
        v = _calc(node.operand)
        return -v if isinstance(node.op, ast.USub) else v
    raise ValueError("Formula tidak sah")


def parse_rate(text):
    """Pulangkan nombor, atau string formula '=...' yang sah. ValueError jika tidak sah."""
    if isinstance(text, (int, float)):
        return float(text)
    s = str(text).strip().replace(",", "")
    try:
        if s.startswith("="):
            _calc(ast.parse(s[1:].strip(), mode="eval").body)
            return s
        v = float(s)
    except (SyntaxError, ZeroDivisionError, RecursionError) as e:
        raise ValueError("Formula tidak sah") from e
    if v != v or v in (float("inf"), float("-inf")):
        raise ValueError("Nombor tidak sah")
    return v


def eval_rate_number(rate):
    try:
        v = parse_rate(rate)
        if isinstance(v, str):
            return float(_calc(ast.parse(v[1:].strip(), mode="eval").body))
        return v
    except ValueError:
        return 0.0


def format_rate_display(rate):
    num = f"{eval_rate_number(rate):,.2f}"
    if isinstance(rate, str) and rate.strip().startswith("="):
        return f"{rate} ({num})"
    return num


def find_spec_key(up):
    for k in DEFAULT_SPECS:
        if k in up:
            return k
    return None


def lookup_rate(key, subhead, rates):
    """Cari harga: nama item sebenar, sub-tajuk (format simpanan lama), kemudian harga standard."""
    for k in (key, subhead):
        k = (k or "").upper().strip()
        if k in rates:
            return rates[k]
    matched = find_spec_key((key or subhead or "").upper())
    return rates.get(matched, 0.0) if matched else 0.0


def make_item(raw_desc, qty, rates, auto_price=True, bill=0):
    up = raw_desc.upper().strip()
    matched = find_spec_key(up)
    if matched:
        spec = DEFAULT_SPECS[matched]
        section, unit, desc = spec["section"], spec["unit"], spec["desc"]
        subhead = f"{spec['subhead']} — {up}"
    else:
        section, unit, subhead = "OTHER ITEM", "Nos", up
        desc = f"Supply, deliver, install, testing and commissioning of {up} in accordance with drawings and specifications."
    return {
        "bill": bill, "key": up, "section": section, "subhead": subhead, "description": desc,
        "unit": unit, "qty": qty, "rate": lookup_rate(up, subhead, rates) if auto_price else 0.0,
    }


def clean_cad_text(text):
    for code, rep in (("%%U", ""), ("%%C", "Ø"), ("%%D", "°")):
        text = text.replace(code, rep).replace(code.lower(), rep)
    return re.sub(r"\s+", " ", text).strip()


def parse_qty(text):
    m = re.search(r"\d+(?:\.\d+)?", text.replace(",", ""))
    if not m or text.strip().upper() in ("N/A", "NA", "-"):
        return 0
    v = float(m.group(0))
    return int(v) if v.is_integer() else v


def page_nodes(page):
    nodes = []
    for a in page.get("/Annots") or []:
        obj = a.get_object()
        rect, contents = obj.get("/Rect"), obj.get("/Contents")
        if not rect or not contents:
            continue
        x0, y0, x1, y1 = [float(v) for v in rect]
        txt = clean_cad_text(str(contents))
        if txt:
            nodes.append({"x0": min(x0, x1), "x1": max(x0, x1), "xc": (x0 + x1) / 2,
                          "y0": min(y0, y1), "y1": max(y0, y1), "yc": (y0 + y1) / 2, "text": txt})
    return nodes


def parse_legend(nodes, rates, auto_price, bill):
    aspect_items = []
    type_nodes = [n for n in nodes if re.match(r"^TYPE\s+\w+$", n["text"], re.IGNORECASE)]
    type_nodes.sort(key=lambda n: n["xc"])
    for t in type_nodes:
        best_spec = None
        best_dist = 999
        for n in nodes:
            if n["yc"] < t["yc"] and (t["yc"] - n["yc"]) < 35 and abs(n["xc"] - t["xc"]) < 25:
                m = re.search(r"(\d+x\d+mm)?\s*\((\d+)\s*Nos\)", n["text"], re.IGNORECASE)
                if m:
                    dist = t["yc"] - n["yc"]
                    if dist < best_dist:
                        best_dist = dist
                        best_spec = (m.group(1) or "", int(m.group(2)))
        if best_spec:
            size_str, qty_val = best_spec
            label = f"SIGNAL ASPECT {size_str.upper()} ({t['text'].upper()})".replace("  ", " ")
            aspect_items.append(make_item(label, qty_val, rates, auto_price, bill))

    details_hdr = None
    qty_hdr = None
    for n in nodes:
        if n["text"].upper() == "DETAILS":
            for m in nodes:
                if m["text"].upper() == "QTY" and abs(n["yc"] - m["yc"]) < 15 and m["xc"] > n["xc"]:
                    details_hdr = n
                    qty_hdr = m
                    break
        if details_hdr:
            break

    final_items = []
    if details_hdr and qty_hdr:
        header_y = details_hdr["yc"]
        qty_x_center = qty_hdr["xc"]
        details_x_min = details_hdr["x0"] - 100
        details_x_max = qty_hdr["x0"] - 5

        detail_candidates = [
            n for n in nodes
            if n["yc"] < header_y - 5
            and details_x_min <= n["x0"] <= details_x_max
            and n["x1"] < qty_hdr["x0"]
        ]
        qty_candidates = [
            n for n in nodes
            if n["yc"] < header_y - 5
            and abs(n["xc"] - qty_x_center) < 35
        ]
        detail_candidates.sort(key=lambda n: -n["yc"])

        for d in detail_candidates:
            matched_q = None
            best_dy = 999
            for q in qty_candidates:
                dy = abs(q["yc"] - d["yc"])
                if dy < 8 and dy < best_dy:
                    best_dy = dy
                    matched_q = q
            if matched_q:
                desc_up = d["text"].upper()
                if "SIGNAL LIGHT" in desc_up and aspect_items:
                    final_items.extend(aspect_items)
                    continue

                final_items.append(make_item(desc_up, parse_qty(matched_q["text"]), rates, auto_price, bill))

    return final_items


def extract_from_cad_pdf(pdf_path, rates, auto_price=True, bill=0):
    """Baca semua muka surat. Pulangkan (senarai item, bilangan muka surat, muka surat yang ada item)."""
    reader = PdfReader(pdf_path)
    items, hit = [], []
    for number, page in enumerate(reader.pages, start=1):
        found = parse_legend(page_nodes(page), rates, auto_price, bill)
        if found:
            items.extend(found)
            hit.append(number)
    return items, len(reader.pages), hit


# ---------------------------------------------------------------- Projek
DEFAULT_BILL = "TRAFFIC LIGHT SYSTEM"
DEFAULT_NOTES = [
    "The price of each item in this bill shall include testing and commissioning in accordance with details in Specification, Drawings and to comply with latest local authority requirements.",
    "1) To supply, deliver and complete installation in accordance with details in specification, drawing and latest authority requirements.",
    "2) To carry out testing and commissioning of the entire Traffic Light System by competent personnel from the system manufacturer in the presence of the Superintending Officer's (S.O.) representatives, inclusive of warranty certificate issuance.",
    "3) To prepare, compile, and submit all necessary documentation—including technical catalogues, Shop Drawings, As-Built Drawings, Operation & Maintenance (O&M) Manuals, testing & commissioning reports, and warranty certificates upon handing over.",
]


def new_project():
    return {"name": "", "title": "PROPOSED TRAFFIC LIGHT SYSTEM WORKS", "bills": [DEFAULT_BILL],
            "items": [], "contingency": 0.0, "sst": 0.0, "notes": list(DEFAULT_NOTES), "summary": False}


def save_project(path, project):
    write_json(path, {"format": "autobq-project", "version": 1, **project})


def load_project(path):
    data = read_json(path, None)
    if not isinstance(data, dict) or data.get("format") != "autobq-project":
        raise ValueError("Fail ini bukan projek Auto BQ yang sah.")
    project = new_project()
    project.update({k: data[k] for k in project if k in data})
    project["bills"] = [str(b) for b in project["bills"]] or [DEFAULT_BILL]
    project["notes"] = [str(n) for n in project["notes"]]
    for it in project["items"]:
        for field in ("section", "subhead", "description", "unit", "qty", "rate"):
            if field not in it:
                raise ValueError("Data item dalam projek tidak lengkap.")
        it.setdefault("key", it["subhead"])
        it["bill"] = min(max(int(it.get("bill", 0)), 0), len(project["bills"]) - 1)
    return project


def item_amount(item):
    return float(item["qty"]) * eval_rate_number(item["rate"])


def round_money(value):
    """Bundar 2 titik perpuluhan seperti ROUND Excel."""
    return float(Decimal(f"{value:.10f}").quantize(Decimal("0.01"), ROUND_HALF_UP))


def totals(project):
    bills = [0.0] * len(project["bills"])
    for it in project["items"]:
        bills[it["bill"]] += item_amount(it)
    sub = sum(bills)
    cont = round_money(sub * float(project["contingency"]) / 100)
    sst = round_money((sub + cont) * float(project["sst"]) / 100)
    return {"bills": bills, "subtotal": sub, "contingency": cont, "sst": sst, "grand": sub + cont + sst}


def bill_letter(index):
    # Bill pertama ialah "B" seperti format asal.
    return chr(ord("B") + index) if index < 25 else str(index + 2)


def item_code(n):
    return chr(ord("A") + n) if n < 26 else f"A{n - 25}"


def group_sections(items):
    grouped = {}
    for it in items:
        grouped.setdefault(it.get("section") or "OTHER ITEM", []).append(it)
    return grouped


def used_bills(project):
    out = []
    for i, name in enumerate(project["bills"]):
        items = [it for it in project["items"] if it["bill"] == i]
        if items:
            out.append((i, bill_letter(i), name, items))
    return out


# ---------------------------------------------------------------- Pangkalan harga Excel
def export_rates_xlsx(path, rates):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "RATES"
    ws.append(["ITEM", "RATE (RM)"])
    for c in ws[1]:
        c.font = Font(bold=True)
    for k, v in sorted(rates.items()):
        ws.append([k, v])
        ws.cell(ws.max_row, 2).number_format = "#,##0.00"
    ws.column_dimensions["A"].width = 70
    ws.column_dimensions["B"].width = 28
    wb.save(path)


def import_rates_file(path):
    """Baca .xlsx (lajur A = item, B = harga/formula) atau rates_db.json. Pulangkan (harga, baris dilangkau)."""
    if path.lower().endswith(".json"):
        data = read_json(path, None)
        if not isinstance(data, dict):
            raise ValueError("Fail JSON harga tidak sah.")
        rows = list(data.items())
    else:
        wb = openpyxl.load_workbook(path, read_only=True)
        rows = [(r[0], r[1]) for r in wb.active.iter_rows(values_only=True) if len(r) > 1]
        wb.close()
        if rows and str(rows[0][0]).strip().upper() == "ITEM":
            rows = rows[1:]
    result, skipped = {}, 0
    for key, value in rows:
        try:
            if not key or value is None:
                raise ValueError
            result[str(key).strip().upper()] = parse_rate(value)
        except ValueError:
            skipped += 1
    return result, skipped


# ---------------------------------------------------------------- Excel BQ (templat BQ pengguna)
_THIN = Side(style="thin", color="000000")
_MEDIUM = Side(style="medium", color="000000")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_SIDES = Border(left=_THIN, right=_THIN)
_MONEY = '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)'
_FONT = "Arial Narrow"
_WIDTHS = (6.140625, 49.28515625, 5.0, 5.7109375, 9.42578125, 13.85546875)
_LINE = 12.75
_CHARS = 58           # anggaran aksara satu baris dalam lajur huraian
_BODY = 620.0         # tinggi (pt) isi setiap muka A4; ada ruang lebih supaya pencetak tidak melimpah
_MAX_ROW = 390.0      # Excel hadkan tinggi baris 409pt
_PER_COLLECTION = 18  # baris kutipan bagi setiap muka Collection


def _put(ws, row, col, value, bold=False, italic=False, underline=False, h=None, v="top",
         wrap=False, money=False):
    c = ws.cell(row=row, column=col, value=value)
    # Teks daripada PDF/pengguna tidak boleh menjadi formula Excel.
    if isinstance(value, str) and value.startswith("=") and col not in (5, 6):
        c.data_type = "s"
    c.font = Font(name=_FONT, size=10, bold=bold, italic=italic, underline="single" if underline else None)
    c.alignment = Alignment(horizontal=h, vertical=v, wrap_text=wrap)
    if money:
        c.number_format = _MONEY
    return c


def _text_height(text):
    lines = sum(max(1, -(-len(part) // _CHARS)) for part in str(text).split("\n"))
    return lines * _LINE


def _row(ws, r, height, cells=None):
    """Satu baris isi dengan garisan menegak pada semua lajur."""
    for col in range(1, 7):
        ws.cell(row=r, column=col).border = _SIDES
        ws.cell(row=r, column=col).font = Font(name=_FONT, size=10)
    for col, value, style in cells or ():
        _put(ws, r, col, value, **style)
    ws.row_dimensions[r].height = height


def _text_row(text, code=None, **style):
    style.setdefault("wrap", True)
    cells = [(2, text, style)]
    if code:
        cells.insert(0, (1, code, {"h": "center", "bold": style.get("bold", False)}))
    return {"height": _text_height(text), "cells": cells}


def _gap(height=9.0):
    return {"height": height, "cells": []}


def short_label(item):
    """Label ringkas untuk item yang berkongsi huraian, cth. '3 x 300mm. (Type 1A)'."""
    label = item["subhead"].split(" — ")[-1].strip()
    m = re.match(r"SIGNAL ASPECT (\d+)X(\d+)MM \(TYPE (\w+)\)$", label, re.IGNORECASE)
    return f"{m[1]} x {m[2]}mm. (Type {m[3].upper()})" if m else label


def _item_row(item, text):
    return {"height": _text_height(text), "item": item, "cells": [
        (2, text, {"wrap": True, "h": "justify"}), (3, item["unit"], {"h": "center"}),
        (4, item["qty"], {"h": "center"}), (5, parse_rate(item["rate"]), {"h": "center", "money": True})]}


def _blocks(name, items, notes):
    """Senarai blok; baris dalam satu blok tidak dipisahkan antara muka surat."""
    head = name.upper() + ("S" if name.upper() == DEFAULT_BILL else "")
    intro = [_text_row(head, bold=True, underline=True)]
    notes = [n for n in notes if n.strip()]
    if notes:
        intro.append(_text_row("NOTE", bold=True, underline=True))
    blocks = [intro + [_text_row(n, h="justify") for n in notes] + [_gap(18)]]
    for section, sec_items in group_sections(items).items():
        lead = [_text_row(section, bold=True, underline=True), _gap()]
        groups = []
        for it in sec_items:
            if groups and groups[-1][0]["description"] == it["description"]:
                groups[-1].append(it)
            else:
                groups.append([it])
        for group in groups:
            first = group[0]
            if len(group) == 1:
                rows = [_text_row(first["subhead"].split(" — ")[0], underline=True),
                        _item_row(first, first["description"]), _gap(18)]
            else:
                rows = [_text_row(first["description"], h="justify"), _gap()]
                rows += [_item_row(it, short_label(it)) for it in group] + [_gap(18)]
            blocks.append(lead + rows)
            lead = []
    return blocks


def _chunks(text):
    """Pecahkan teks yang terlalu panjang untuk satu baris Excel."""
    limit = int(_MAX_ROW / _LINE) * _CHARS
    parts, current = [], ""
    for word in re.split(r"(?<=\s)", str(text)):
        if current and _text_height(current + word) > _MAX_ROW:
            parts.append(current.rstrip())
            current = ""
        while len(word) > limit:
            parts.append(word[:limit])
            word = word[limit:]
        current += word
    parts.append(current.rstrip())
    return parts


def _split_rows(block):
    out = []
    for spec in block:
        if spec["height"] <= _MAX_ROW:
            out.append(spec)
            continue
        text = next(v for col, v, _ in spec["cells"] if col == 2)
        for i, part in enumerate(_chunks(text)):
            cells = [(col, part if col == 2 else v, st) for col, v, st in spec["cells"] if i == 0 or col == 2]
            new = {"height": _text_height(part), "cells": cells}
            if i == 0 and "item" in spec:
                new["item"] = spec["item"]
            out.append(new)
    return out


def _paginate(blocks, body):
    units = []
    for block in blocks:
        block = _split_rows(block)
        # Blok yang lebih tinggi daripada satu muka dipecahkan mengikut baris.
        if sum(x["height"] for x in block) > body:
            units.extend([x] for x in block)
        else:
            units.append(block)
    pages, used = [[]], 0.0
    for block in units:
        height = sum(x["height"] for x in block)
        if pages[-1] and used + height > body:
            pages.append([])
            used = 0.0
        pages[-1].extend(block)
        used += height
    return pages


def _title_height(title):
    return max(41.25, -(-len(title) // 80) * _LINE + 3)


def _sheet_setup(ws, title, bill_line, footer):
    for letter, width in zip("ABCDEF", _WIDTHS):
        ws.column_dimensions[letter].width = width
    ws.merge_cells("A1:F1")
    _put(ws, 1, 1, title, bold=True, v="center", wrap=True)
    ws.row_dimensions[1].height = _title_height(title)
    ws.row_dimensions[2].height = 11.25
    _put(ws, 3, 1, bill_line, bold=True)
    ws["A3"].border = Border(left=_MEDIUM, top=_MEDIUM, bottom=_MEDIUM)
    ws["B3"].border = Border(right=_MEDIUM, top=_MEDIUM, bottom=_MEDIUM)
    ws.row_dimensions[3].height = 14.45
    ws.row_dimensions[4].height = 12.75
    for col in range(1, 7):
        ws.cell(row=4, column=col).border = Border(bottom=_THIN)
    for col, text in enumerate(["ITEM", "DESCRIPTION", "UNIT", "QTY", "RATE \n(RM)", "AMOUNT \n(RM)"], 1):
        _put(ws, 5, col, text, bold=True, h="center", v="center", wrap=True).border = _BOX
    ws.row_dimensions[5].height = 25.5
    ws.print_title_rows = "1:5"
    ws.page_setup.paperSize = 9
    ws.page_setup.orientation = "portrait"
    ws.page_margins = PageMargins(left=0.9055, right=0.315, top=0.3543, bottom=0.3543,
                                  header=0.315, footer=0.1181)
    ws.print_options.horizontalCentered = True
    ws.oddFooter.center.text = footer


def _finish(ws, last):
    ws.print_area = f"A1:F{last}"
    ws.sheet_view.view = "pageBreakPreview"
    ws.sheet_view.zoomScale = 100
    ws.sheet_view.zoomScaleNormal = 100
    ws.sheet_view.zoomScaleSheetLayoutView = 100


def _total_row(ws, r, label, formula, height, h="right"):
    for col in range(1, 7):
        ws.cell(row=r, column=col).border = _BOX
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    _put(ws, r, 1, label, bold=True, h=h, v="center")
    _put(ws, r, 6, formula, bold=True, h="center", v="center", money=True)
    ws.row_dimensions[r].height = height


def _bill_sheet(ws, title, letter, name, items, notes):
    _sheet_setup(ws, title, f"BILL {letter} - {name.upper()}", f"BILL {letter} - &P/&N")
    _row(ws, 6, 6.0)
    body = _BODY - (_title_height(title) - 41.25)
    r, collection = 7, []
    for number, page in enumerate(_paginate(_blocks(name, items, notes), body), 1):
        start, code, used = r, 0, 0.0
        for spec in page:
            _row(ws, r, spec["height"], spec["cells"])
            if "item" in spec:
                _put(ws, r, 1, item_code(code), h="center")
                _put(ws, r, 6, f"=E{r}*$D{r}", h="center", money=True)
                code += 1
            used += spec["height"]
            r += 1
        _row(ws, r, max(6.0, min(body - used, _MAX_ROW)))
        label = f"TO COLLECTION PAGE '{letter}' -{number}"
        r += 1
        _total_row(ws, r, label, f"=SUM(F{start}:F{r - 1})", 21)
        collection.append((label, f"F{r}"))
        ws.row_breaks.append(Break(id=r))
        r += 1
    first = None
    for start in range(0, len(collection), _PER_COLLECTION):
        if start:
            ws.row_breaks.append(Break(id=r - 1))
        part = collection[start:start + _PER_COLLECTION]
        _row(ws, r, 12.0)
        r += 1
        _row(ws, r, _LINE, [(2, "COLLECTION", {"bold": True, "underline": True})])
        r += 1
        first = first or r
        for i, (label, ref) in enumerate(part, start + 1):
            _row(ws, r, _LINE)
            r += 1
            _row(ws, r, 15, [(1, i, {"h": "center"}), (2, label, {}),
                             (6, f"={ref}", {"h": "center", "money": True})])
            r += 1
        used = 12 + _LINE + len(part) * (_LINE + 15)
        _row(ws, r, max(9.0, min(body - used - 9, _MAX_ROW)))
        r += 1
    _total_row(ws, r, f"TOTAL BILL {letter} CARRIED FORWARD TO SUMMARY OF PRICE", f"=SUM(F{first}:F{r - 1})", 30, "center")
    _finish(ws, r)
    return f"F{r}"


def _full_title(project):
    return (project["title"].strip() or project["name"].strip()).upper()


def _sheet_name(letter, name, taken):
    short = "TRAFFIC LIGHT" if name.upper() == DEFAULT_BILL else name.upper()
    base = re.sub(r"[\[\]:*?/\\']", " ", f"{letter}-{short}")[:31].strip()
    candidate, i = base, 2
    while candidate in taken:
        candidate, i = f"{base[:28]} {i}", i + 1
    return candidate


def wants_summary(project):
    return bool(project["summary"] or float(project["contingency"]) or float(project["sst"]))


def build_bq_excel(project, path):
    bills = used_bills(project)
    if not bills:
        raise ValueError("Tiada item untuk dieksport.")
    wb = openpyxl.Workbook()
    blank = wb.active
    title = _full_title(project)
    refs = []
    for _, letter, name, items in bills:
        ws = wb.create_sheet(_sheet_name(letter, name, wb.sheetnames))
        notes = project["notes"] if name.upper() == DEFAULT_BILL else []
        cell = _bill_sheet(ws, title, letter, name, items, notes)
        refs.append((letter, name, f"='{ws.title}'!{cell}"))
    wb.remove(blank)
    if wants_summary(project):
        _summary_sheet(wb.create_sheet("SUMMARY"), project, title, refs)
    wb.save(path)


def _summary_sheet(ws, project, title, refs):
    _sheet_setup(ws, title, "SUMMARY OF PRICE", "SUMMARY - &P/&N")
    for col, text in enumerate(["BILL", "DESCRIPTION", "", "", "", "AMOUNT \n(RM)"], 1):
        ws.cell(row=5, column=col).value = text

    def line(row, label, value, code=None, bold=False):
        _row(ws, row, 21, [(2, label, {"bold": bold, "v": "center"}),
                           (6, value, {"bold": bold, "h": "center", "v": "center", "money": True})])
        if code:
            _put(ws, row, 1, code, h="center", v="center")
        for col in range(1, 7):
            ws.cell(row=row, column=col).border = _BOX

    r = 6
    for letter, name, formula in refs:
        line(r, f"BILL {letter} - {name.upper()}", formula, letter)
        r += 1
    line(r, "SUB-TOTAL (RM)", f"=SUM(F6:F{r - 1})", bold=True)
    base = r
    cont, sst = float(project["contingency"]), float(project["sst"])
    if cont:
        r += 1
        line(r, f"CONTINGENCY ({cont:g}%)", f"=ROUND(F{base}*{cont}/100,2)")
    if sst:
        r += 1
        line(r, f"SST ({sst:g}%)", f"=ROUND(SUM(F{base}:F{r - 1})*{sst}/100,2)")
    r += 1
    line(r, "GRAND TOTAL (RM)", f"=SUM(F{base}:F{r - 1})", bold=True)
    _finish(ws, r)


# ---------------------------------------------------------------- PDF BQ
def _pdf_font():
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    folder = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
    try:
        pdfmetrics.registerFont(TTFont("BQ", os.path.join(folder, "arial.ttf")))
        pdfmetrics.registerFont(TTFont("BQ-B", os.path.join(folder, "arialbd.ttf")))
        return "BQ", "BQ-B"
    except Exception:
        return "Helvetica", "Helvetica-Bold"


def build_bq_pdf(project, path):
    from xml.sax.saxutils import escape
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    bills = used_bills(project)
    if not bills:
        raise ValueError("Tiada item untuk dieksport.")
    regular, bold = _pdf_font()
    body = ParagraphStyle("b", fontName=regular, fontSize=8, leading=10)
    strong = ParagraphStyle("s", parent=body, fontName=bold)
    head = ParagraphStyle("h", parent=strong, fontSize=11, leading=14, spaceAfter=4)

    def p(text, style=body):
        return Paragraph(escape(str(text)), style)

    widths = [13 * mm, 87 * mm, 13 * mm, 14 * mm, 27 * mm, 28 * mm]

    def table(rows, shaded):
        t = Table(rows, colWidths=widths, repeatRows=1)
        style = [("GRID", (0, 0), (-1, -1), 0.4, colors.grey), ("VALIGN", (0, 0), (-1, -1), "TOP"),
                 ("FONT", (0, 0), (-1, -1), regular, 8), ("ALIGN", (2, 0), (3, -1), "CENTER"),
                 ("ALIGN", (4, 0), (5, -1), "RIGHT"), ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#D9E1F2")),
                 ("FONT", (0, 0), (-1, 0), bold, 8)]
        style += [("BACKGROUND", (0, i), (-1, i), colors.HexColor("#E9EDF4")) for i in shaded]
        t.setStyle(TableStyle(style))
        return t

    header = ["ITEM", "DESCRIPTION", "UNIT", "QTY", "RATE (RM)", "AMOUNT (RM)"]
    title = _full_title(project)
    sums = totals(project)
    rows, shaded = [header], []
    for index, letter, name, _ in bills:
        rows.append([letter, p(f"BILL {letter} - {name.upper()}"), "", "", "", f"{sums['bills'][index]:,.2f}"])

    def total_row(label, value):
        shaded.append(len(rows))
        rows.append(["", p(label, strong), "", "", "", f"{value:,.2f}"])

    total_row("SUB-TOTAL (RM)", sums["subtotal"])
    if sums["contingency"]:
        total_row(f"CONTINGENCY ({float(project['contingency']):g}%)", sums["contingency"])
    if sums["sst"]:
        total_row(f"SST ({float(project['sst']):g}%)", sums["sst"])
    total_row("GRAND TOTAL (RM)", sums["grand"])
    story = [p(title, head), p("SUMMARY OF PRICE", strong), Spacer(1, 4 * mm), table(rows, shaded)]

    for index, letter, name, items in bills:
        rows, shaded, n = [header], [], 0
        for section, sec_items in group_sections(items).items():
            shaded.append(len(rows))
            rows.append(["", p(section, strong), "", "", "", ""])
            for it in sec_items:
                rows.append([item_code(n), [p(it["subhead"], strong), p(it["description"])], it["unit"],
                             f"{it['qty']:g}", f"{eval_rate_number(it['rate']):,.2f}", f"{item_amount(it):,.2f}"])
                n += 1
        shaded.append(len(rows))
        rows.append(["", p(f"TOTAL BILL {letter} (RM)", strong), "", "", "", f"{sums['bills'][index]:,.2f}"])
        story += [PageBreak(), p(title, head), p(f"BILL {letter} - {name.upper()}", strong), Spacer(1, 3 * mm)]
        if name.upper() == DEFAULT_BILL:
            story += [p(x) for x in project["notes"]] + [Spacer(1, 3 * mm)]
        story.append(table(rows, shaded))

    def footer(canvas, doc):
        canvas.setFont(regular, 7)
        canvas.drawRightString(A4[0] - 14 * mm, 8 * mm, str(doc.page))

    SimpleDocTemplate(path, pagesize=A4, leftMargin=14 * mm, rightMargin=14 * mm, topMargin=14 * mm,
                      bottomMargin=14 * mm, title=title).build(story, onFirstPage=footer, onLaterPages=footer)


# ---------------------------------------------------------------- Versi
def version_tuple(v):
    return tuple(int(x) for x in re.findall(r"\d+", v)[:3])


def is_newer(latest, current):
    return version_tuple(latest) > version_tuple(current)


# ---------------------------------------------------------------- Kemaskini
def update_script(current, new):
    """Skrip .bat: tunggu app lama tutup, ganti exe, hidupkan semula dalam persekitaran bersih."""
    return "\n".join([
        "@echo off",
        "set PYINSTALLER_RESET_ENVIRONMENT=1",
        "set _MEIPASS2=",
        "set tries=0",
        ":ulang",
        "ping -n 2 127.0.0.1 > nul",
        f'move /y "{new}" "{current}" > nul 2>&1',
        "if not errorlevel 1 goto mula",
        "set /a tries+=1",
        "if %tries% lss 60 goto ulang",
        ":mula",
        f'start "" "{current}"',
        'del "%~f0"',
        "",
    ])
