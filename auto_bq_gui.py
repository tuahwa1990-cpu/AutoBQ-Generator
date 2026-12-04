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

APP_VERSION = "2.0.0"
GITHUB_REPO = "tuahwa1990-cpu/AutoBQ-Generator"


def get_app_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


RATES_FILE = os.path.join(get_app_dir(), "rates_db.json")

DEFAULT_RATES = {
    "TRAFFIC LIGHT CONTROLLER CABINET": 18500.00,
    "TNB KIOSK": 3200.00,
    "AI PANEL": 8500.00,
    "SIGNAL ASPECT 3X300MM (TYPE 1A)": 1450.00,
    "SIGNAL ASPECT 3X300MM (TYPE 1B)": 1450.00,
    "SIGNAL ASPECT 3X300MM (TYPE 1C)": 1450.00,
    "SIGNAL ASPECT 3X300MM (TYPE 1D)": 1450.00,
    "SIGNAL ASPECT 6X300MM (TYPE 2A)": 2650.00,
    "SIGNAL ASPECT 6X300MM (TYPE 2B)": 2650.00,
    "SIGNAL ASPECT 6X300MM (TYPE 2C)": 2650.00,
    "VERTICAL POLE 3.5M": 950.00,
    "OVERHEAD POLE 6.5M": 4800.00,
    "EXTENDED POLE 6M": 2800.00,
    "CABLE PIT": 450.00,
    "Ø100 G.I. PIPE CLASS B": 85.00,
    "Ø100 H.D.P.E PIPE CLASS B": 38.00,
    "RADAR FUSION": 6200.00,
    "COUNDOWN 800MM": 1950.00,
    "COUNTDOWN 800MM": 1950.00,
    "PTZ CAMERA": 3800.00,
    "SABER LIGHTS": 650.00,
    "LOOP DETECTOR": 1200.00,
}


def load_rates():
    if not os.path.exists(RATES_FILE):
        save_rates(DEFAULT_RATES)
        return dict(DEFAULT_RATES)
    try:
        with open(RATES_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
            return {k.upper(): float(v) for k, v in data.items()}
    except Exception:
        return dict(DEFAULT_RATES)


def save_rates(rates_dict):
    try:
        with open(RATES_FILE, "w", encoding="utf-8") as f:
            json.dump(rates_dict, f, indent=2, ensure_ascii=False)
    except Exception:
        pass


def lookup_auto_rate(desc, rates_dict):
    desc_up = desc.upper().strip()
    if desc_up in rates_dict:
        return rates_dict[desc_up]
    for key, val in rates_dict.items():
        if key in desc_up or desc_up in key:
            return val
    return 0.0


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
            rate_val = lookup_auto_rate(label, rates_dict) if auto_price else 0.0
            aspect_items.append({"description": label, "unit": "Nos", "qty": qty_val, "rate": rate_val})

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

                unit = "Mtr" if ("PIPE" in desc_up or "DUCT" in desc_up or ("CABLE" in desc_up and "PIT" not in desc_up)) else "Nos"
                rate_val = lookup_auto_rate(desc_up, rates_dict) if auto_price else 0.0
                final_items.append({"description": desc_up, "unit": unit, "qty": qty_val, "rate": rate_val})

    return final_items


def build_bq_excel(project_name, items, output_filename):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "BILL OF QUANTITIES"

    font_title = Font(name="Arial", size=12, bold=True)
    font_header = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    font_bold = Font(name="Arial", size=10, bold=True)
    font_regular = Font(name="Arial", size=10)

    fill_header = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_sub = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    thin_side = Side(style="thin", color="000000")
    border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    ws.merge_cells("A1:F1")
    ws["A1"] = f"BILL OF QUANTITIES - PROJEK: {project_name.upper()}"
    ws["A1"].font = font_title
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 28

    headers = ["ITEM", "DESCRIPTION", "UNIT", "QTY", "RATE (RM)", "AMOUNT (RM)"]
    ws.row_dimensions[3].height = 24
    for col_idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=3, column=col_idx, value=text)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border_all

    ws.cell(row=4, column=2, value="SUPPLY, DELIVER, INSTALL, TESTING & COMMISSIONING OF SYSTEM").font = font_bold
    for c in range(1, 7):
        ws.cell(row=4, column=c).fill = fill_sub
        ws.cell(row=4, column=c).border = border_all

    current_row = 5
    alphabet = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"

    for idx, item in enumerate(items):
        item_code = alphabet[idx % 26] if idx < 26 else f"A{idx-25}"
        ws.row_dimensions[current_row].height = 22

        c1 = ws.cell(row=current_row, column=1, value=item_code)
        c2 = ws.cell(row=current_row, column=2, value=item["description"])
        c3 = ws.cell(row=current_row, column=3, value=item["unit"])
        c4 = ws.cell(row=current_row, column=4, value=item["qty"])
        c5 = ws.cell(row=current_row, column=5, value=item["rate"])
        c6 = ws.cell(row=current_row, column=6, value=f"=D{current_row}*E{current_row}")

        c1.alignment = Alignment(horizontal="center", vertical="center")
        c2.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c3.alignment = Alignment(horizontal="center", vertical="center")
        c4.alignment = Alignment(horizontal="center", vertical="center")
        c5.alignment = Alignment(horizontal="right", vertical="center")
        c6.alignment = Alignment(horizontal="right", vertical="center")

        c5.number_format = "#,##0.00"
        c6.number_format = "#,##0.00"

        for c in (c1, c2, c3, c4, c5, c6):
            c.font = font_regular
            c.border = border_all

        current_row += 1

    total_row = current_row + 1
    ws.row_dimensions[total_row].height = 25
    ws.cell(row=total_row, column=2, value="TOTAL AMOUNT CARRIED TO SUMMARY (RM)").font = font_bold
    ws.cell(row=total_row, column=6, value=f"=SUM(F5:F{current_row-1})").font = font_bold
    ws.cell(row=total_row, column=6).number_format = "#,##0.00"
    ws.cell(row=total_row, column=6).alignment = Alignment(horizontal="right", vertical="center")

    for c in range(1, 7):
        ws.cell(row=total_row, column=c).border = border_all
        ws.cell(row=total_row, column=c).fill = fill_sub

    for col_letter, width in {"A": 8, "B": 52, "C": 10, "D": 10, "E": 15, "F": 18}.items():
        ws.column_dimensions[col_letter].width = width

    wb.save(output_filename)


class AutoBQApp:
    def __init__(self, root):
        self.root = root
        self.root.title(f"Auto BQ Generator v{APP_VERSION} - Drawing (PDF) ke Excel")
        self.root.geometry("950x650")
        self.root.configure(bg="#1e1e2e")

        self.pdf_path = tk.StringVar()
        self.project_name = tk.StringVar()
        self.auto_price_var = tk.BooleanVar(value=True)
        self.total_var = tk.StringVar(value="Anggaran Jumlah Keseluruhan: RM 0.00")
        self.rates_db = load_rates()
        self.items = []

        self.setup_ui()

    def setup_ui(self):
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Treeview", background="#2b2b3c", foreground="white", fieldbackground="#2b2b3c", rowheight=26)
        style.configure("Treeview.Heading", background="#3b3b52", foreground="white", font=("Segoe UI", 10, "bold"))

        header_bar = tk.Frame(self.root, bg="#1e1e2e")
        header_bar.pack(fill="x", padx=20, pady=(10, 5))

        tk.Label(
            header_bar,
            text=f"AUTO BQ GENERATOR v{APP_VERSION} (AUTOCAD PDF KE EXCEL)",
            font=("Segoe UI", 13, "bold"),
            bg="#1e1e2e",
            fg="#89b4fa"
        ).pack(side="left")

        tk.Button(
            header_bar,
            text="Kemaskini App (Update)",
            command=self.check_for_updates,
            bg="#cba6f7",
            fg="#11111b",
            font=("Segoe UI", 9, "bold"),
            padx=10,
            pady=4
        ).pack(side="right", padx=(6, 0))

        tk.Button(
            header_bar,
            text="Urus Harga Auto (Rate DB)",
            command=self.manage_rates_popup,
            bg="#f9e2af",
            fg="#11111b",
            font=("Segoe UI", 9, "bold"),
            padx=10,
            pady=4
        ).pack(side="right")

        top_frame = tk.Frame(self.root, bg="#1e1e2e")
        top_frame.pack(fill="x", padx=20, pady=5)

        tk.Label(top_frame, text="Fail Drawing (PDF):", bg="#1e1e2e", fg="white", width=18, anchor="w").grid(row=0, column=0, pady=4)
        tk.Entry(top_frame, textvariable=self.pdf_path, width=62).grid(row=0, column=1, padx=5)
        tk.Button(top_frame, text="Pilih PDF", command=self.load_pdf, bg="#89b4fa", fg="#11111b", font=("Segoe UI", 9, "bold"), padx=12).grid(row=0, column=2)

        tk.Label(top_frame, text="Nama Projek (Tajuk BQ):", bg="#1e1e2e", fg="white", width=18, anchor="w").grid(row=1, column=0, pady=4)
        tk.Entry(top_frame, textvariable=self.project_name, width=62).grid(row=1, column=1, padx=5)

        mode_frame = tk.Frame(self.root, bg="#1e1e2e")
        mode_frame.pack(fill="x", padx=20, pady=(2, 6))

        tk.Checkbutton(
            mode_frame,
            text="Isi Harga (Rate RM) Secara Automatik dari Pangkalan Harga (Nyah-tanda untuk kosongkan semua harga / isi manual)",
            variable=self.auto_price_var,
            command=self.toggle_pricing_mode,
            bg="#1e1e2e",
            fg="#a6e3a1",
            selectcolor="#2b2b3c",
            activebackground="#1e1e2e",
            activeforeground="#a6e3a1",
            font=("Segoe UI", 9, "bold")
        ).pack(side="left")

        cols = ("no", "desc", "unit", "qty", "rate", "amount")
        self.tree = ttk.Treeview(self.root, columns=cols, show="headings", height=14)
        self.tree.heading("no", text="No")
        self.tree.heading("desc", text="Deskripsi Item (Legend / Aspect)")
        self.tree.heading("unit", text="Unit")
        self.tree.heading("qty", text="QTY")
        self.tree.heading("rate", text="Rate (RM)")
        self.tree.heading("amount", text="Amount (RM)")

        self.tree.column("no", width=45, anchor="center")
        self.tree.column("desc", width=410)
        self.tree.column("unit", width=65, anchor="center")
        self.tree.column("qty", width=70, anchor="center")
        self.tree.column("rate", width=110, anchor="e")
        self.tree.column("amount", width=130, anchor="e")
        self.tree.pack(fill="both", expand=True, padx=20, pady=6)
        self.tree.bind("<Double-1>", self.edit_item_popup)

        summary_bar = tk.Frame(self.root, bg="#1e1e2e")
        summary_bar.pack(fill="x", padx=20, pady=2)

        tk.Label(
            summary_bar,
            text="* Klik dua kali pada mana-mana baris untuk ubah QTY, Unit, atau Rate (RM) secara manual",
            bg="#1e1e2e",
            fg="#bac2de",
            font=("Segoe UI", 9, "italic")
        ).pack(side="left")

        tk.Label(
            summary_bar,
            textvariable=self.total_var,
            bg="#1e1e2e",
            fg="#a6e3a1",
            font=("Segoe UI", 11, "bold")
        ).pack(side="right")

        btn_frame = tk.Frame(self.root, bg="#1e1e2e")
        btn_frame.pack(pady=12)
        tk.Button(btn_frame, text="+ Tambah Item Manual", command=self.add_item_popup, bg="#a6e3a1", fg="#11111b", font=("Segoe UI", 10, "bold"), padx=12, pady=6).pack(side="left", padx=6)
        tk.Button(btn_frame, text="Padam Item Terpilih", command=self.delete_selected_item, bg="#fab387", fg="#11111b", font=("Segoe UI", 10, "bold"), padx=12, pady=6).pack(side="left", padx=6)
        tk.Button(btn_frame, text="JANA & SIMPAN BQ EXCEL (.xlsx)", command=self.export_excel, bg="#f38ba8", fg="#11111b", font=("Segoe UI", 10, "bold"), padx=16, pady=6).pack(side="left", padx=6)

    def toggle_pricing_mode(self):
        if not self.items:
            return
        use_auto = self.auto_price_var.get()
        for it in self.items:
            it["rate"] = lookup_auto_rate(it["description"], self.rates_db) if use_auto else 0.0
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
                messagebox.showwarning("Tiada Legend", "Tiada jadual LEGEND (DETAILS & QTY) dijumpai dalam PDF ini.")
        except Exception as e:
            messagebox.showerror("Ralat", f"Gagal membaca PDF:\n{e}")

    def refresh_table(self):
        for r in self.tree.get_children():
            self.tree.delete(r)
        grand_total = 0.0
        for idx, it in enumerate(self.items):
            amt = float(it["qty"]) * float(it["rate"])
            grand_total += amt
            self.tree.insert(
                "", "end", iid=str(idx),
                values=(idx + 1, it["description"], it["unit"], it["qty"], f"{it['rate']:,.2f}", f"{amt:,.2f}")
            )
        self.total_var.set(f"Anggaran Jumlah Keseluruhan: RM {grand_total:,.2f}")

    def edit_item_popup(self, event):
        sel = self.tree.focus()
        if not sel:
            return
        idx = int(sel)
        item = self.items[idx]

        popup = tk.Toplevel(self.root)
        popup.title("Sunting Item & Harga BQ")
        popup.geometry("410x245")

        tk.Label(popup, text="Deskripsi:").grid(row=0, column=0, padx=10, pady=6, sticky="w")
        e_desc = tk.Entry(popup, width=36)
        e_desc.insert(0, item["description"])
        e_desc.grid(row=0, column=1, padx=10, pady=6)

        tk.Label(popup, text="Unit:").grid(row=1, column=0, padx=10, pady=6, sticky="w")
        e_unit = tk.Entry(popup, width=15)
        e_unit.insert(0, item["unit"])
        e_unit.grid(row=1, column=1, padx=10, pady=6, sticky="w")

        tk.Label(popup, text="QTY:").grid(row=2, column=0, padx=10, pady=6, sticky="w")
        e_qty = tk.Entry(popup, width=15)
        e_qty.insert(0, str(item["qty"]))
        e_qty.grid(row=2, column=1, padx=10, pady=6, sticky="w")

        tk.Label(popup, text="Rate (RM):").grid(row=3, column=0, padx=10, pady=6, sticky="w")
        e_rate = tk.Entry(popup, width=15)
        e_rate.insert(0, str(item["rate"]))
        e_rate.grid(row=3, column=1, padx=10, pady=6, sticky="w")

        save_to_db_var = tk.BooleanVar(value=True)
        tk.Checkbutton(popup, text="Simpan harga ini ke Pangkalan Harga Auto", variable=save_to_db_var).grid(row=4, column=1, sticky="w", padx=10)

        def save():
            try:
                q_val = float(e_qty.get())
                r_val = float(e_rate.get())
                new_desc = e_desc.get().strip().upper()
                item["description"] = new_desc
                item["unit"] = e_unit.get().strip()
                item["qty"] = int(q_val) if q_val.is_integer() else q_val
                item["rate"] = r_val
                if save_to_db_var.get() and r_val > 0:
                    self.rates_db[new_desc] = r_val
                    save_rates(self.rates_db)
                self.refresh_table()
                popup.destroy()
            except ValueError:
                messagebox.showerror("Ralat", "QTY dan Rate mestilah nombor sah.")

        tk.Button(popup, text="Simpan", command=save, bg="#89b4fa", font=("Segoe UI", 9, "bold"), padx=14).grid(row=5, column=1, pady=10, sticky="e", padx=10)

    def add_item_popup(self):
        self.items.append({"description": "ITEM TAMBAHAN BARU", "unit": "Nos", "qty": 1, "rate": 0.0})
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
        win.geometry("620x430")

        tree_r = ttk.Treeview(win, columns=("desc", "rate"), show="headings", height=14)
        tree_r.heading("desc", text="Nama Item Standard")
        tree_r.heading("rate", text="Harga Rujukan (RM)")
        tree_r.column("desc", width=430)
        tree_r.column("rate", width=130, anchor="e")
        tree_r.pack(fill="both", expand=True, padx=12, pady=10)

        def reload_r():
            for row in tree_r.get_children():
                tree_r.delete(row)
            for k, v in sorted(self.rates_db.items()):
                tree_r.insert("", "end", iid=k, values=(k, f"{v:,.2f}"))

        reload_r()

        frm = tk.Frame(win)
        frm.pack(fill="x", padx=12, pady=8)
        tk.Label(frm, text="Item:").pack(side="left")
        ent_k = tk.Entry(frm, width=32)
        ent_k.pack(side="left", padx=4)
        tk.Label(frm, text="RM:").pack(side="left")
        ent_v = tk.Entry(frm, width=10)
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
            try:
                v = float(ent_v.get())
                if k:
                    self.rates_db[k] = v
                    save_rates(self.rates_db)
                    reload_r()
                    if self.auto_price_var.get():
                        self.toggle_pricing_mode()
            except ValueError:
                messagebox.showerror("Ralat", "Masukkan harga nombor yang sah.")

        tk.Button(frm, text="Simpan / Kemaskini", command=upsert_rate, bg="#a6e3a1", font=("Segoe UI", 9, "bold")).pack(side="left", padx=6)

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

            bat_path = os.path.join(get_app_dir(), "update_autobq.bat")
            with open(bat_path, "w", encoding="utf-8") as bf:
                bf.write(
                    f'@echo off\n'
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
        messagebox.showinfo("Berjaya", f"Fail BQ Excel berjaya dijana di:\n{save_path}")


if __name__ == "__main__":
    root = tk.Tk()
    app = AutoBQApp(root)
    root.mainloop()
