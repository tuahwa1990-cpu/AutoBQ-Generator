import os
import sys
import re
import json
import urllib.request
import subprocess
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from pypdf import PdfReader
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill

APP_VERSION = "2.2.0"
GITHUB_REPO = "tuahwa1990-cpu/AutoBQ-Generator"


def get_app_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


RATES_FILE = os.path.join(get_app_dir(), "rates_db.json")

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


def load_rates():
    base_rates = {k: v["rate"] for k, v in DEFAULT_SPECS.items()}
    if not os.path.exists(RATES_FILE):
        save_rates(base_rates)
        return base_rates
    try:
        with open(RATES_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
            merged = dict(base_rates)
            for k, v in data.items():
                merged[k.upper()] = v
            return merged
    except Exception:
        return base_rates


def save_rates(rates_dict):
    try:
        with open(RATES_FILE, "w", encoding="utf-8") as f:
            json.dump(rates_dict, f, indent=2, ensure_ascii=False)
    except Exception:
        pass


def eval_rate_number(rate_val):
    if isinstance(rate_val, (int, float)):
        return float(rate_val)
    s = str(rate_val).strip()
    if s.startswith("="):
        expr = s[1:]
        if re.fullmatch(r"[0-9+\-*/().\s]+", expr):
            try:
                return float(eval(expr, {"__builtins__": None}, {}))
            except Exception:
                return 0.0
    try:
        return float(s)
    except Exception:
        return 0.0


def format_rate_display(rate_val):
    if isinstance(rate_val, str) and rate_val.strip().startswith("="):
        num = eval_rate_number(rate_val)
        return f"{rate_val} ({num:,.2f})"
    return f"{eval_rate_number(rate_val):,.2f}"


def match_spec_and_rate(raw_desc, rates_dict, auto_price=True):
    up = raw_desc.upper().strip()
    matched_key = None
    for k in DEFAULT_SPECS:
        if k in up:
            matched_key = k
            break

    if matched_key:
        spec = dict(DEFAULT_SPECS[matched_key])
        rate_val = rates_dict.get(up, rates_dict.get(matched_key, spec["rate"])) if auto_price else 0.0
        spec["rate"] = rate_val
        spec["subhead"] = f"{spec['subhead']} — {up}"
        return spec

    rate_val = rates_dict.get(up, 0.0) if auto_price else 0.0
    return {
        "section": "OTHER ITEM",
        "subhead": up,
        "unit": "Nos",
        "rate": rate_val,
        "desc": f"Supply, deliver, install, testing and commissioning of {up} in accordance with drawings and specifications.",
    }


def clean_cad_text(text):
    text = text.replace("%%U", "").replace("%%u", "")
    text = text.replace("%%C", "Ø").replace("%%c", "Ø")
    text = text.replace("%%D", "°").replace("%%d", "°")
    return re.sub(r"\s+", " ", text).strip()


def extract_from_cad_pdf(pdf_path, rates_dict, auto_price=True):
    reader = PdfReader(pdf_path)
    page = reader.pages[0]
    annots = page.get("/Annots") or []

    nodes = []
    for a in annots:
        obj = a.get_object()
        rect = obj.get("/Rect")
        contents = obj.get("/Contents")
        if rect and contents:
            x0, y0, x1, y1 = [float(v) for v in rect]
            xmin, xmax = min(x0, x1), max(x0, x1)
            ymin, ymax = min(y0, y1), max(y0, y1)
            txt = clean_cad_text(str(contents))
            if txt:
                nodes.append({
                    "x0": xmin, "x1": xmax, "xc": (xmin + xmax) / 2.0,
                    "y0": ymin, "y1": ymax, "yc": (ymin + ymax) / 2.0,
                    "text": txt
                })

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
            sp = match_spec_and_rate(label, rates_dict, auto_price)
            aspect_items.append({
                "section": sp["section"],
                "subhead": sp["subhead"],
                "description": sp["desc"],
                "unit": sp["unit"],
                "qty": qty_val,
                "rate": sp["rate"],
            })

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

                q_str = matched_q["text"].upper()
                if q_str in ("N/A", "NA", "-"):
                    qty_val = 0
                else:
                    num_match = re.search(r"\d+(?:\.\d+)?", q_str)
                    qty_val = int(float(num_match.group(0))) if num_match else 0

                sp = match_spec_and_rate(desc_up, rates_dict, auto_price)
                final_items.append({
                    "section": sp["section"],
                    "subhead": sp["subhead"],
                    "description": sp["desc"],
                    "unit": sp["unit"],
                    "qty": qty_val,
                    "rate": sp["rate"],
                })

    return final_items


def build_bq_excel(project_name, items, output_filename):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "B-TRAFFIC LIGHT"

    font_project = Font(name="Calibri", size=12, bold=True)
    font_bill = Font(name="Calibri", size=11, bold=True)
    font_header = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_section = Font(name="Calibri", size=10, bold=True)
    font_subhead = Font(name="Calibri", size=10, bold=True, italic=True)
    font_regular = Font(name="Calibri", size=10)
    font_note = Font(name="Calibri", size=9)

    fill_header = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_section = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    fill_collection = PatternFill(start_color="E9EDF4", end_color="E9EDF4", fill_type="solid")
    fill_total = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")

    thin_side = Side(style="thin", color="808080")
    border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    ws.merge_cells("A1:F1")
    ws["A1"] = f"PROPOSED TRAFFIC LIGHT SYSTEM WORKS - {project_name.upper()}"
    ws["A1"].font = font_project
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 28

    ws["B3"] = "BILL B - TRAFFIC LIGHT SYSTEM"
    ws["B3"].font = font_bill

    headers = ["ITEM", "DESCRIPTION", "UNIT", "QTY", "RATE\n(RM)", "AMOUNT\n(RM)"]
    ws.row_dimensions[5].height = 26
    for col_idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=5, column=col_idx, value=text)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border_all

    note_lines = [
        ("NOTE", True, 18),
        ("The price of each item in this bill shall include testing and commissioning in accordance with details in Specification, Drawings and to comply with latest local authority requirements.", False, 28),
        ("1) To supply, deliver and complete installation in accordance with details in specification, drawing and latest authority requirements.", False, 24),
        ("2) To carry out testing and commissioning of the entire Traffic Light System by competent personnel from the system manufacturer in the presence of the Superintending Officer's (S.O.) representatives, inclusive of warranty certificate issuance.", False, 32),
        ("3) To prepare, compile, and submit all necessary documentation—including technical catalogues, Shop Drawings, As-Built Drawings, Operation & Maintenance (O&M) Manuals, testing & commissioning reports, and warranty certificates upon handing over.", False, 34),
    ]

    r = 7
    for txt, is_bold, rh in note_lines:
        c = ws.cell(row=r, column=2, value=txt)
        c.font = font_section if is_bold else font_note
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[r].height = rh
        r += 1

    grouped = {}
    for it in items:
        sec = it.get("section") or "OTHER ITEM"
        grouped.setdefault(sec, []).append(it)

    alphabet = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
    item_counter = 0
    collection_entries = []

    for sec_name, sec_items in grouped.items():
        r += 1
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
        c_sec = ws.cell(row=r, column=2, value=sec_name)
        c_sec.font = font_section
        c_sec.alignment = Alignment(horizontal="left", vertical="center")
        for c in range(1, 7):
            ws.cell(row=r, column=c).fill = fill_section
            ws.cell(row=r, column=c).border = border_all
        ws.row_dimensions[r].height = 22
        r += 1

        sec_amount_refs = []
        for it in sec_items:
            sub_lbl = it.get("subhead") or it["description"]
            c_sub = ws.cell(row=r, column=2, value=sub_lbl)
            c_sub.font = font_subhead
            c_sub.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            ws.row_dimensions[r].height = 20
            r += 1

            code = alphabet[item_counter % 26] if item_counter < 26 else f"A{item_counter - 25}"
            item_counter += 1

            c1 = ws.cell(row=r, column=1, value=code)
            c2 = ws.cell(row=r, column=2, value=it["description"])
            c3 = ws.cell(row=r, column=3, value=it["unit"])
            c4 = ws.cell(row=r, column=4, value=it["qty"])
            c5 = ws.cell(row=r, column=5, value=it["rate"])
            c6 = ws.cell(row=r, column=6, value=f"=E{r}*$D{r}")

            c1.alignment = Alignment(horizontal="center", vertical="top")
            c2.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            c3.alignment = Alignment(horizontal="center", vertical="top")
            c4.alignment = Alignment(horizontal="center", vertical="top")
            c5.alignment = Alignment(horizontal="right", vertical="top")
            c6.alignment = Alignment(horizontal="right", vertical="top")

            c5.number_format = "#,##0.00"
            c6.number_format = "#,##0.00"

            for c in (c1, c2, c3, c4, c5, c6):
                c.font = font_regular
                c.border = border_all

            est_lines = max(3, len(it["description"]) // 56 + 2)
            ws.row_dimensions[r].height = est_lines * 14.5
            sec_amount_refs.append(f"F{r}")
            r += 1

        r += 1
        col_label = f"TO COLLECTION - {sec_name}"
        c_col_lbl = ws.cell(row=r, column=2, value=col_label)
        c_col_lbl.font = font_section
        c_col_lbl.alignment = Alignment(horizontal="right", vertical="center")
        c_col_amt = ws.cell(row=r, column=6, value=f"=SUM({sec_amount_refs[0]}:{sec_amount_refs[-1]})")
        c_col_amt.font = font_section
        c_col_amt.number_format = "#,##0.00"
        c_col_amt.alignment = Alignment(horizontal="right", vertical="center")
        for c in range(1, 7):
            ws.cell(row=r, column=c).fill = fill_collection
            ws.cell(row=r, column=c).border = border_all
        ws.row_dimensions[r].height = 22
        collection_entries.append((col_label, f"F{r}"))
        r += 1

    r += 1
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
    c_coll_hdr = ws.cell(row=r, column=2, value="COLLECTION")
    c_coll_hdr.font = font_bill
    c_coll_hdr.alignment = Alignment(horizontal="left", vertical="center")
    for c in range(1, 7):
        ws.cell(row=r, column=c).fill = fill_section
        ws.cell(row=r, column=c).border = border_all
    ws.row_dimensions[r].height = 24
    r += 1

    coll_sum_refs = []
    for idx, (col_lbl, ref_cell) in enumerate(collection_entries, start=1):
        c_no = ws.cell(row=r, column=1, value=idx)
        c_lbl = ws.cell(row=r, column=2, value=col_lbl)
        c_val = ws.cell(row=r, column=6, value=f"={ref_cell}")

        c_no.alignment = Alignment(horizontal="center", vertical="center")
        c_lbl.alignment = Alignment(horizontal="left", vertical="center")
        c_val.alignment = Alignment(horizontal="right", vertical="center")
        c_val.number_format = "#,##0.00"

        for c in (c_no, c_lbl, c_val):
            c.font = font_regular
        for c in range(1, 7):
            ws.cell(row=r, column=c).border = border_all
        ws.row_dimensions[r].height = 20
        coll_sum_refs.append(f"F{r}")
        r += 1

    r += 1
    c_tot_lbl = ws.cell(row=r, column=2, value="TOTAL BILL B CARRIED FORWARD TO SUMMARY OF PRICE (RM)")
    c_tot_lbl.font = font_bill
    c_tot_lbl.alignment = Alignment(horizontal="left", vertical="center")

    c_tot_val = ws.cell(row=r, column=6, value=f"=SUM({coll_sum_refs[0]}:{coll_sum_refs[-1]})" if coll_sum_refs else 0)
    c_tot_val.font = font_bill
    c_tot_val.number_format = "#,##0.00"
    c_tot_val.alignment = Alignment(horizontal="right", vertical="center")

    for c in range(1, 7):
        ws.cell(row=r, column=c).fill = fill_total
        ws.cell(row=r, column=c).border = border_all
    ws.row_dimensions[r].height = 26

    col_widths = {"A": 10, "B": 68, "C": 10, "D": 10, "E": 18, "F": 18}
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width

    wb.save(output_filename)


class AutoBQApp:
    def __init__(self, root):
        self.root = root
        self.root.title(f"Auto BQ Generator v{APP_VERSION} - Drawing (PDF) ke BQ Excel")
        self.root.geometry("1120x700")
        self.root.minsize(960, 600)

        self.bg_main = "#111827"
        self.bg_card = "#1f2937"
        self.bg_table = "#182232"
        self.fg_text = "#f9fafb"
        self.fg_muted = "#9ca3af"
        self.accent_blue = "#38bdf8"
        self.accent_green = "#34d399"
        self.accent_amber = "#fbbf24"
        self.accent_purple = "#c084fc"
        self.accent_red = "#fb7185"
        self.accent_slate = "#64748b"

        self.root.configure(bg=self.bg_main)

        self.pdf_path = tk.StringVar()
        self.project_name = tk.StringVar()
        self.status_var = tk.StringVar(value="Sedia — Pilih fail pelan AutoCAD (.pdf) untuk bermula.")
        self.auto_price_var = tk.BooleanVar(value=True)
        self.total_var = tk.StringVar(value="Jumlah Keseluruhan: RM 0.00")
        self.rates_db = load_rates()
        self.items = []

        self.setup_ui()

    def setup_ui(self):
        style = ttk.Style()
        style.theme_use("clam")

        style.configure(
            "Modern.Treeview",
            background=self.bg_table,
            foreground=self.fg_text,
            fieldbackground=self.bg_table,
            borderwidth=0,
            rowheight=28,
            font=("Segoe UI", 9)
        )
        style.configure(
            "Modern.Treeview.Heading",
            background="#273549",
            foreground="#e5e7eb",
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padding=(6, 6)
        )
        style.map(
            "Modern.Treeview",
            background=[("selected", "#0284c7")],
            foreground=[("selected", "#ffffff")]
        )
        style.configure("Vertical.TScrollbar", background="#273549", troughcolor=self.bg_table, bordercolor=self.bg_main)
        style.configure("Horizontal.TScrollbar", background="#273549", troughcolor=self.bg_table, bordercolor=self.bg_main)

        # Kad Atas: Tajuk & Butang Utiliti
        top_card = tk.Frame(self.root, bg=self.bg_card, padx=16, pady=12, highlightbackground="#374151", highlightthickness=1)
        top_card.pack(fill="x", padx=16, pady=(14, 8))

        title_row = tk.Frame(top_card, bg=self.bg_card)
        title_row.pack(fill="x", pady=(0, 10))

        tk.Label(
            title_row,
            text=f"AUTO BQ GENERATOR  ·  v{APP_VERSION}",
            font=("Segoe UI", 14, "bold"),
            bg=self.bg_card,
            fg=self.accent_blue
        ).pack(side="left")

        tk.Label(
            title_row,
            text="  Format BQ Lengkap (BILL B)",
            font=("Segoe UI", 10),
            bg=self.bg_card,
            fg=self.fg_muted
        ).pack(side="left", pady=(3, 0))

        tk.Button(
            title_row,
            text="Kemaskini App",
            command=self.check_for_updates,
            bg=self.accent_purple,
            fg="#111827",
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            padx=12,
            pady=5,
            cursor="hand2"
        ).pack(side="right", padx=(6, 0))

        tk.Button(
            title_row,
            text="Urus Harga (Rate DB)",
            command=self.manage_rates_popup,
            bg=self.accent_amber,
            fg="#111827",
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            padx=12,
            pady=5,
            cursor="hand2"
        ).pack(side="right", padx=(6, 0))

        tk.Button(
            title_row,
            text="Clear Dokumen",
            command=self.clear_document,
            bg=self.accent_slate,
            fg="#ffffff",
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            padx=12,
            pady=5,
            cursor="hand2"
        ).pack(side="right")

        # Bar Input Fail PDF & Nama Projek
        input_grid = tk.Frame(top_card, bg=self.bg_card)
        input_grid.pack(fill="x")
        input_grid.columnconfigure(1, weight=1)

        tk.Label(input_grid, text="Fail Drawing (PDF):", bg=self.bg_card, fg="#e5e7eb", font=("Segoe UI", 9, "bold"), width=18, anchor="w").grid(row=0, column=0, pady=4)
        tk.Entry(input_grid, textvariable=self.pdf_path, bg="#111827", fg="#f9fafb", insertbackground="#ffffff", relief="flat", font=("Segoe UI", 9)).grid(row=0, column=1, sticky="ew", padx=(0, 8), ipady=4)
        tk.Button(input_grid, text="Pilih PDF", command=self.load_pdf, bg=self.accent_blue, fg="#111827", font=("Segoe UI", 9, "bold"), relief="flat", padx=14, pady=4, cursor="hand2").grid(row=0, column=2)

        tk.Label(input_grid, text="Nama Projek (BQ):", bg=self.bg_card, fg="#e5e7eb", font=("Segoe UI", 9, "bold"), width=18, anchor="w").grid(row=1, column=0, pady=4)
        tk.Entry(input_grid, textvariable=self.project_name, bg="#111827", fg="#f9fafb", insertbackground="#ffffff", relief="flat", font=("Segoe UI", 9)).grid(row=1, column=1, columnspan=2, sticky="ew", ipady=4)

        tk.Checkbutton(
            top_card,
            text="Isi Rate (RM) automatik daripada Pangkalan Harga (nyah-tanda untuk kosongkan harga / isi manual)",
            variable=self.auto_price_var,
            command=self.toggle_pricing_mode,
            bg=self.bg_card,
            fg=self.accent_green,
            selectcolor="#111827",
            activebackground=self.bg_card,
            activeforeground=self.accent_green,
            font=("Segoe UI", 9, "bold")
        ).pack(anchor="w", pady=(8, 0))

        # Kad Tengah: Jadual Item dengan Scrollbar
        table_card = tk.Frame(self.root, bg=self.bg_card, padx=12, pady=10, highlightbackground="#374151", highlightthickness=1)
        table_card.pack(fill="both", expand=True, padx=16, pady=4)

        cols = ("no", "section", "subhead", "unit", "qty", "rate", "amount")
        self.tree = ttk.Treeview(table_card, columns=cols, show="headings", style="Modern.Treeview")

        self.tree.heading("no", text="No")
        self.tree.heading("section", text="Kategori BQ")
        self.tree.heading("subhead", text="Item / Sub-Tajuk")
        self.tree.heading("unit", text="Unit")
        self.tree.heading("qty", text="QTY")
        self.tree.heading("rate", text="Rate (RM)")
        self.tree.heading("amount", text="Amount (RM)")

        self.tree.column("no", width=48, minwidth=42, anchor="center", stretch=False)
        self.tree.column("section", width=265, minwidth=180, anchor="w", stretch=True)
        self.tree.column("subhead", width=410, minwidth=240, anchor="w", stretch=True)
        self.tree.column("unit", width=65, minwidth=55, anchor="center", stretch=False)
        self.tree.column("qty", width=70, minwidth=60, anchor="center", stretch=False)
        self.tree.column("rate", width=135, minwidth=110, anchor="e", stretch=False)
        self.tree.column("amount", width=135, minwidth=110, anchor="e", stretch=False)

        self.tree.tag_configure("oddrow", background="#182232")
        self.tree.tag_configure("evenrow", background="#1e293b")

        vsb = ttk.Scrollbar(table_card, orient="vertical", command=self.tree.yview, style="Vertical.TScrollbar")
        hsb = ttk.Scrollbar(table_card, orient="horizontal", command=self.tree.xview, style="Horizontal.TScrollbar")
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        table_card.rowconfigure(0, weight=1)
        table_card.columnconfigure(0, weight=1)
        self.tree.bind("<Double-1>", self.edit_item_popup)

        # Kad Bawah: Ringkasan Jumlah & Butang Tindakan
        bottom_card = tk.Frame(self.root, bg=self.bg_card, padx=16, pady=10, highlightbackground="#374151", highlightthickness=1)
        bottom_card.pack(fill="x", padx=16, pady=(4, 14))

        info_row = tk.Frame(bottom_card, bg=self.bg_card)
        info_row.pack(fill="x", pady=(0, 8))

        tk.Label(
            info_row,
            textvariable=self.status_var,
            bg=self.bg_card,
            fg=self.fg_muted,
            font=("Segoe UI", 9, "italic")
        ).pack(side="left")

        tk.Label(
            info_row,
            textvariable=self.total_var,
            bg=self.bg_card,
            fg=self.accent_green,
            font=("Segoe UI", 11, "bold")
        ).pack(side="right")

        btn_row = tk.Frame(bottom_card, bg=self.bg_card)
        btn_row.pack(fill="x")

        tk.Button(
            btn_row,
            text="+ Tambah Item",
            command=self.add_item_popup,
            bg=self.accent_green,
            fg="#111827",
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            padx=14,
            pady=7,
            cursor="hand2"
        ).pack(side="left", padx=(0, 8))

        tk.Button(
            btn_row,
            text="Padam Item Terpilih",
            command=self.delete_selected_item,
            bg=self.accent_red,
            fg="#111827",
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            padx=14,
            pady=7,
            cursor="hand2"
        ).pack(side="left")

        tk.Button(
            btn_row,
            text="JANA & SIMPAN BQ EXCEL (.xlsx)",
            command=self.export_excel,
            bg=self.accent_blue,
            fg="#111827",
            font=("Segoe UI", 10, "bold"),
            relief="flat",
            padx=18,
            pady=7,
            cursor="hand2"
        ).pack(side="right")

    def clear_document(self):
        if self.items or self.pdf_path.get() or self.project_name.get():
            if not messagebox.askyesno("Clear Dokumen", "Kosongkan dokumen semasa dan set semula senarai item?"):
                return
        self.pdf_path.set("")
        self.project_name.set("")
        self.items = []
        self.refresh_table()
        self.status_var.set("Dokumen dikosongkan. Sedia untuk memuat naik fail PDF baharu.")

    def toggle_pricing_mode(self):
        if not self.items:
            return
        use_auto = self.auto_price_var.get()
        for it in self.items:
            if use_auto:
                sp = match_spec_and_rate(it.get("subhead", it["description"]), self.rates_db, True)
                it["rate"] = sp["rate"]
            else:
                it["rate"] = 0.0
        self.refresh_table()

    def load_pdf(self):
        path = filedialog.askopenfilename(filetypes=[("PDF Drawings", "*.pdf")])
        if not path:
            return
        self.pdf_path.set(path)
        self.project_name.set(os.path.splitext(os.path.basename(path))[0])
        try:
            self.items = extract_from_cad_pdf(path, self.rates_db, self.auto_price_var.get())
            self.refresh_table()
            if not self.items:
                self.status_var.set("Tiada jadual LEGEND (DETAILS & QTY) dijumpai dalam PDF ini.")
                messagebox.showwarning("Tiada Legend", "Tiada jadual LEGEND (DETAILS & QTY) dijumpai dalam PDF ini.")
            else:
                self.status_var.set(f"{len(self.items)} item dimuatkan. Klik dua kali pada baris untuk sunting.")
        except Exception as e:
            self.status_var.set("Ralat semasa membaca fail PDF.")
            messagebox.showerror("Ralat", f"Gagal membaca PDF:\n{e}")

    def refresh_table(self):
        for r in self.tree.get_children():
            self.tree.delete(r)
        grand_total = 0.0
        for idx, it in enumerate(self.items):
            r_num = eval_rate_number(it["rate"])
            amt = float(it["qty"]) * r_num
            grand_total += amt
            tag = "evenrow" if idx % 2 == 1 else "oddrow"
            self.tree.insert(
                "", "end", iid=str(idx), tags=(tag,),
                values=(
                    idx + 1,
                    it.get("section", "OTHER ITEM"),
                    it.get("subhead", it["description"]),
                    it["unit"],
                    it["qty"],
                    format_rate_display(it["rate"]),
                    f"{amt:,.2f}"
                )
            )
        self.total_var.set(f"Jumlah Keseluruhan: RM {grand_total:,.2f}")

    def edit_item_popup(self, event):
        sel = self.tree.focus()
        if not sel:
            return
        idx = int(sel)
        item = self.items[idx]

        popup = tk.Toplevel(self.root)
        popup.title("Sunting Item & Harga BQ")
        popup.geometry("480x310")
        popup.configure(bg=self.bg_card)

        tk.Label(popup, text="Kategori:", bg=self.bg_card, fg="#e5e7eb").grid(row=0, column=0, padx=12, pady=6, sticky="w")
        e_sec = tk.Entry(popup, width=40)
        e_sec.insert(0, item.get("section", "OTHER ITEM"))
        e_sec.grid(row=0, column=1, padx=12, pady=6)

        tk.Label(popup, text="Sub-Tajuk:", bg=self.bg_card, fg="#e5e7eb").grid(row=1, column=0, padx=12, pady=6, sticky="w")
        e_sub = tk.Entry(popup, width=40)
        e_sub.insert(0, item.get("subhead", item["description"]))
        e_sub.grid(row=1, column=1, padx=12, pady=6)

        tk.Label(popup, text="Unit:", bg=self.bg_card, fg="#e5e7eb").grid(row=2, column=0, padx=12, pady=6, sticky="w")
        e_unit = tk.Entry(popup, width=16)
        e_unit.insert(0, item["unit"])
        e_unit.grid(row=2, column=1, padx=12, pady=6, sticky="w")

        tk.Label(popup, text="QTY:", bg=self.bg_card, fg="#e5e7eb").grid(row=3, column=0, padx=12, pady=6, sticky="w")
        e_qty = tk.Entry(popup, width=16)
        e_qty.insert(0, str(item["qty"]))
        e_qty.grid(row=3, column=1, padx=12, pady=6, sticky="w")

        tk.Label(popup, text="Rate (RM):", bg=self.bg_card, fg="#e5e7eb").grid(row=4, column=0, padx=12, pady=6, sticky="w")
        e_rate = tk.Entry(popup, width=24)
        e_rate.insert(0, str(item["rate"]))
        e_rate.grid(row=4, column=1, padx=12, pady=6, sticky="w")

        save_to_db_var = tk.BooleanVar(value=True)
        tk.Checkbutton(
            popup,
            text="Simpan harga ini ke Pangkalan Harga Auto",
            variable=save_to_db_var,
            bg=self.bg_card,
            fg=self.accent_green,
            selectcolor="#111827"
        ).grid(row=5, column=1, sticky="w", padx=12, pady=4)

        def save():
            try:
                q_val = float(e_qty.get())
                raw_r = e_rate.get().strip().replace(",", "")
                r_num = eval_rate_number(raw_r)
                item["section"] = e_sec.get().strip().upper()
                item["subhead"] = e_sub.get().strip().upper()
                item["unit"] = e_unit.get().strip()
                item["qty"] = int(q_val) if q_val.is_integer() else q_val
                item["rate"] = float(raw_r) if not raw_r.startswith("=") else raw_r
                if save_to_db_var.get() and r_num > 0:
                    self.rates_db[item["subhead"]] = item["rate"]
                    save_rates(self.rates_db)
                self.refresh_table()
                popup.destroy()
            except ValueError:
                messagebox.showerror("Ralat", "QTY dan Rate mestilah nilai atau formula sah.")

        tk.Button(popup, text="Simpan", command=save, bg=self.accent_blue, fg="#111827", font=("Segoe UI", 9, "bold"), relief="flat", padx=16, pady=5).grid(row=6, column=1, pady=12, sticky="e", padx=12)

    def add_item_popup(self):
        self.items.append({
            "section": "OTHER ITEM",
            "subhead": "ITEM TAMBAHAN BARU",
            "description": "Supply, deliver, install, testing and commissioning of additional item in accordance with drawings and specifications.",
            "unit": "Nos",
            "qty": 1,
            "rate": 0.0,
        })
        self.refresh_table()
        last_id = str(len(self.items) - 1)
        self.tree.selection_set(last_id)
        self.tree.focus(last_id)
        self.edit_item_popup(None)

    def delete_selected_item(self):
        sel = self.tree.focus()
        if not sel:
            return
        del self.items[int(sel)]
        self.refresh_table()

    def manage_rates_popup(self):
        win = tk.Toplevel(self.root)
        win.title("Pangkalan Harga Automatik (rates_db.json)")
        win.geometry("660x440")
        win.configure(bg=self.bg_card)

        tree_r = ttk.Treeview(win, columns=("desc", "rate"), show="headings", height=14, style="Modern.Treeview")
        tree_r.heading("desc", text="Nama Item Standard")
        tree_r.heading("rate", text="Harga / Formula Rujukan (RM)")
        tree_r.column("desc", width=430)
        tree_r.column("rate", width=180, anchor="e")
        tree_r.pack(fill="both", expand=True, padx=12, pady=10)

        def reload_r():
            for row in tree_r.get_children():
                tree_r.delete(row)
            for k, v in sorted(self.rates_db.items()):
                tree_r.insert("", "end", iid=k, values=(k, format_rate_display(v)))

        reload_r()

        frm = tk.Frame(win, bg=self.bg_card)
        frm.pack(fill="x", padx=12, pady=8)
        tk.Label(frm, text="Item:", bg=self.bg_card, fg="#e5e7eb").pack(side="left")
        ent_k = tk.Entry(frm, width=30)
        ent_k.pack(side="left", padx=4)
        tk.Label(frm, text="RM:", bg=self.bg_card, fg="#e5e7eb").pack(side="left")
        ent_v = tk.Entry(frm, width=16)
        ent_v.pack(side="left", padx=4)

        def on_select(e):
            s = tree_r.focus()
            if s:
                ent_k.delete(0, tk.END)
                ent_k.insert(0, s)
                ent_v.delete(0, tk.END)
                ent_v.insert(0, str(self.rates_db[s]))

        tree_r.bind("<<TreeviewSelect>>", on_select)

        def upsert_rate():
            k = ent_k.get().strip().upper()
            raw_v = ent_v.get().strip().replace(",", "")
            if not k or not raw_v:
                return
            if not raw_v.startswith("="):
                try:
                    raw_v = float(raw_v)
                except ValueError:
                    messagebox.showerror("Ralat", "Masukkan harga nombor atau formula bermula dengan '='.")
                    return
            self.rates_db[k] = raw_v
            save_rates(self.rates_db)
            reload_r()
            if self.auto_price_var.get():
                self.toggle_pricing_mode()

        tk.Button(frm, text="Simpan / Kemaskini", command=upsert_rate, bg=self.accent_green, fg="#111827", font=("Segoe UI", 9, "bold"), relief="flat", padx=10).pack(side="left", padx=6)

    def check_for_updates(self):
        api_url = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"
        try:
            req = urllib.request.Request(api_url, headers={"User-Agent": "AutoBQ-Updater"})
            with urllib.request.urlopen(req, timeout=10) as resp:
                data = json.loads(resp.read().decode("utf-8"))

            latest_tag = data.get("tag_name", "").lstrip("v")
            if not latest_tag or latest_tag == APP_VERSION:
                messagebox.showinfo("Kemaskini", f"Aplikasi anda sudah menggunakan versi terkini (v{APP_VERSION}).")
                return

            exe_url = None
            for asset in data.get("assets", []):
                if asset.get("name", "").endswith(".exe"):
                    exe_url = asset.get("browser_download_url")
                    break

            if not exe_url:
                messagebox.showwarning("Kemaskini", f"Versi baharu v{latest_tag} dijumpai, tetapi fail .exe belum tersedia dalam Release.")
                return

            if not messagebox.askyesno("Versi Baharu Dijumpai", f"Versi baharu v{latest_tag} tersedia (Semasa: v{APP_VERSION}).\n\nMuat turun dan pasang kemaskini sekarang?"):
                return

            if not getattr(sys, "frozen", False):
                messagebox.showinfo("Mod Skrip", "Fungsi auto-ganti .exe hanya aktif apabila dijalankan daripada fail AutoBQ_Generator.exe.")
                return

            current_exe = sys.executable
            new_exe = current_exe + ".new"
            urllib.request.urlretrieve(exe_url, new_exe)

            exe_name = os.path.basename(current_exe)
            bat_path = os.path.join(get_app_dir(), "update_autobq.bat")
            with open(bat_path, "w", encoding="utf-8") as bf:
                bf.write(
                    f'@echo off\n'
                    f'taskkill /F /IM "{exe_name}" /T > nul 2>&1\n'
                    f'timeout /t 2 /nobreak > nul\n'
                    f'move /y "{new_exe}" "{current_exe}"\n'
                    f'start "" "{current_exe}"\n'
                    f'del "%~f0"\n'
                )

            subprocess.Popen(["cmd", "/c", bat_path], creationflags=0x08000000)
            self.root.destroy()
            sys.exit(0)

        except urllib.error.HTTPError as e:
            if e.code == 404:
                messagebox.showinfo("Kemaskini", f"Tiada keluaran (Release) baharu diterbitkan lagi. Versi semasa: v{APP_VERSION}.")
            else:
                messagebox.showerror("Ralat Kemaskini", f"Gagal menyemak kemaskini (HTTP {e.code}).")
        except Exception as e:
            messagebox.showerror("Ralat Kemaskini", f"Gagal menyambung ke pelayan kemaskini:\n{e}")

    def export_excel(self):
        if not self.items:
            messagebox.showwarning("Kosong", "Sila pilih fail Drawing PDF terlebih dahulu.")
            return
        default_name = f"BQ_{self.project_name.get()[:30].strip()}.xlsx"
        save_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel Files", "*.xlsx")], initialfile=default_name)
        if not save_path:
            return
        build_bq_excel(self.project_name.get() or "PROJEK BARU", self.items, save_path)
        self.status_var.set(f"Fail BQ berjaya disimpan: {os.path.basename(save_path)}")
        messagebox.showinfo("Berjaya", f"Fail BQ Excel berjaya dijana di:\n{save_path}")


if __name__ == "__main__":
    root = tk.Tk()
    app = AutoBQApp(root)
    root.mainloop()
