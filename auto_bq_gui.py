"""Auto BQ Generator - antara muka desktop."""
import copy
import ctypes
import json
import os
import subprocess
import sys
import tkinter as tk
import urllib.error
import urllib.request
import webbrowser
from tkinter import filedialog, messagebox, simpledialog, ttk

import bq_core as core

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except ImportError:
    TkinterDnD = None

APP_VERSION = "3.1.1"
GITHUB_REPO = "tuahwa1990-cpu/AutoBQ-Generator"
EXE_ASSET = "AutoBQ_Generator.exe"
FONT = "Segoe UI"

THEMES = {
    "gelap": {"bg": "#0f172a", "card": "#1e293b", "field": "#0b1220", "fg": "#f8fafc", "muted": "#94a3b8",
              "line": "#334155", "head": "#334155", "alt": "#223049", "accent": "#38bdf8", "on": "#0f172a",
              "good": "#34d399", "sel": "#0369a1"},
    "cerah": {"bg": "#f1f5f9", "card": "#ffffff", "field": "#f8fafc", "fg": "#0f172a", "muted": "#475569",
              "line": "#cbd5e1", "head": "#e2e8f0", "alt": "#eef2f7", "accent": "#0369a1", "on": "#ffffff",
              "good": "#047857", "sel": "#0284c7"},
}


class AutoBQApp:
    def __init__(self, root):
        self.root = root
        self.rates_file = core.get_data_file()
        self.settings_file = os.path.join(os.path.dirname(self.rates_file), "settings.json")
        settings = core.read_json(self.settings_file, {})
        self.theme = settings.get("theme") if settings.get("theme") in THEMES else "gelap"
        self.rates = core.load_rates(self.rates_file)
        notes = settings.get("notes")
        self.default_notes = notes if isinstance(notes, list) else list(core.DEFAULT_NOTES)
        self.project = self.blank_project()
        self.project_path = None
        self.undo_stack, self.redo_stack = [], []
        self.saved_state = copy.deepcopy(self.project)
        self.syncing = False
        self.body = None

        self.name_var = tk.StringVar()
        self.title_var = tk.StringVar()
        self.cont_var = tk.StringVar()
        self.sst_var = tk.StringVar()
        self.bill_var = tk.StringVar()
        self.search_var = tk.StringVar()
        self.summary_var = tk.BooleanVar()
        self.auto_price_var = tk.BooleanVar(value=True)
        self.status_var = tk.StringVar(value="Sedia. Pilih atau seret fail pelan (.pdf) ke dalam tetingkap.")
        self.total_var = tk.StringVar()

        scale = root.winfo_fpixels("1i") / 96
        width = min(int(1200 * scale), int(root.winfo_screenwidth() * 0.94))
        height = min(int(760 * scale), int(root.winfo_screenheight() * 0.88))
        root.geometry(f"{width}x{height}")
        root.minsize(min(int(900 * scale), width), min(int(560 * scale), height))
        self.scale = scale

        self.build_ui()
        self.bind_shortcuts()
        self.search_var.trace_add("write", lambda *_: self.refresh_table())
        root.protocol("WM_DELETE_WINDOW", self.quit_app)
        self.load_vars()

    # ------------------------------------------------------------ UI
    def px(self, n):
        return int(n * self.scale)

    def button(self, parent, text, command, primary=False):
        c = self.colors
        return tk.Button(parent, text=text, command=command, relief="flat", cursor="hand2", bd=0,
                         bg=c["accent"] if primary else c["head"], fg=c["on"] if primary else c["fg"],
                         activebackground=c["sel"], activeforeground="#ffffff",
                         font=(FONT, 9, "bold"), padx=self.px(12), pady=self.px(5))

    def label(self, parent, text="", **kw):
        kw.setdefault("fg", self.colors["fg"])
        kw.setdefault("font", (FONT, 9))
        return tk.Label(parent, text=text, bg=parent["bg"], **kw)

    def entry(self, parent, var, width=20):
        c = self.colors
        return tk.Entry(parent, textvariable=var, width=width, bg=c["field"], fg=c["fg"], relief="flat",
                        insertbackground=c["fg"], font=(FONT, 10), highlightthickness=1,
                        highlightbackground=c["line"], highlightcolor=c["accent"])

    def card(self, parent, **pack):
        c = self.colors
        f = tk.Frame(parent, bg=c["card"], padx=self.px(12), pady=self.px(10),
                     highlightbackground=c["line"], highlightthickness=1)
        f.pack(**pack)
        return f

    def build_ui(self):
        c = self.colors = THEMES[self.theme]
        if self.body:
            self.body.destroy()
        self.root.configure(bg=c["bg"])
        self.build_menu()
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("BQ.Treeview", background=c["card"], fieldbackground=c["card"], foreground=c["fg"],
                        borderwidth=0, rowheight=self.px(28), font=(FONT, 9))
        style.configure("BQ.Treeview.Heading", background=c["head"], foreground=c["fg"], relief="flat",
                        font=(FONT, 9, "bold"), padding=(6, 6))
        style.map("BQ.Treeview", background=[("selected", c["sel"])], foreground=[("selected", "#ffffff")])
        for name in ("Vertical.TScrollbar", "Horizontal.TScrollbar"):
            style.configure(name, background=c["head"], troughcolor=c["card"], bordercolor=c["card"],
                            arrowcolor=c["fg"])

        self.body = tk.Frame(self.root, bg=c["bg"], padx=self.px(12), pady=self.px(10))
        self.body.pack(fill="both", expand=True)

        top = self.card(self.body, side="top", fill="x")
        row = tk.Frame(top, bg=c["card"])
        row.pack(fill="x")
        self.label(row, "AUTO BQ GENERATOR", font=(FONT, 14, "bold"), fg=c["accent"]).pack(side="left")
        self.label(row, f"  v{APP_VERSION}", fg=c["muted"]).pack(side="left")
        self.button(row, "Pilih PDF  (Ctrl+O)", self.import_pdfs, True).pack(side="right")
        for text, cmd in (("Simpan", self.save), ("Buka", self.open_project), ("Baharu", self.new)):
            self.button(row, text, cmd).pack(side="right", padx=(0, self.px(6)))

        grid = tk.Frame(top, bg=c["card"])
        grid.pack(fill="x", pady=(self.px(8), 0))
        grid.columnconfigure(1, weight=1)
        grid.columnconfigure(3, weight=1)
        for col, (text, var) in enumerate((("Tajuk BQ:", self.title_var), ("Nama Fail:", self.name_var))):
            self.label(grid, text).grid(row=0, column=col * 2, sticky="w", padx=(0, 6))
            e = self.entry(grid, var)
            e.grid(row=0, column=col * 2 + 1, sticky="ew", padx=(0, self.px(12)), ipady=3)
            e.bind("<FocusOut>", lambda _e: self.apply_vars())
            e.bind("<Return>", lambda _e: self.apply_vars())

        bar = tk.Frame(top, bg=c["card"])
        bar.pack(fill="x", pady=(self.px(8), 0))
        self.label(bar, "Bill aktif:").pack(side="left")
        self.bill_box = ttk.Combobox(bar, textvariable=self.bill_var, state="readonly", width=34)
        self.bill_box.pack(side="left", padx=6)
        self.bill_box.bind("<<ComboboxSelected>>", lambda _e: self.refresh_table())
        self.button(bar, "+ Bill", self.add_bill).pack(side="left")
        self.button(bar, "Namakan Semula", self.rename_bill).pack(side="left", padx=6)
        self.button(bar, "Padam Bill", self.delete_bill).pack(side="left")
        tk.Checkbutton(bar, text="Isi harga automatik", variable=self.auto_price_var, command=self.toggle_pricing,
                       bg=c["card"], fg=c["good"], selectcolor=c["field"], activebackground=c["card"],
                       activeforeground=c["good"], font=(FONT, 9, "bold")).pack(side="right")

        # Kad bawah dipasang dahulu supaya sentiasa kelihatan pada skrin kecil.
        bottom = self.card(self.body, side="bottom", fill="x")
        sums = tk.Frame(bottom, bg=c["card"])
        sums.pack(fill="x", pady=(0, self.px(6)))
        for text, var in (("Contingency %:", self.cont_var), ("SST %:", self.sst_var)):
            self.label(sums, text).pack(side="left")
            e = self.entry(sums, var, 6)
            e.pack(side="left", padx=(4, self.px(12)))
            e.bind("<FocusOut>", lambda _e: self.apply_vars())
            e.bind("<Return>", lambda _e: self.apply_vars())
        tk.Checkbutton(sums, text="Helaian Summary", variable=self.summary_var, command=self.apply_vars,
                       bg=c["card"], fg=c["fg"], selectcolor=c["field"], activebackground=c["card"],
                       activeforeground=c["fg"], font=(FONT, 9)).pack(side="left", padx=(0, self.px(8)))
        self.button(sums, "Nota BQ", self.edit_notes).pack(side="left")
        self.label(sums, textvariable=self.total_var, fg=c["good"], font=(FONT, 11, "bold")).pack(side="right")
        actions = tk.Frame(bottom, bg=c["card"])
        actions.pack(fill="x")
        self.button(actions, "+ Tambah Item", self.add_item).pack(side="left")
        self.button(actions, "Sunting", self.edit_selected).pack(side="left", padx=6)
        self.button(actions, "Padam", self.delete_selected).pack(side="left")
        self.button(actions, "Harga (Rate DB)", self.manage_rates).pack(side="left", padx=6)
        self.button(actions, "Eksport Excel  (Ctrl+E)", self.export_excel, True).pack(side="right")
        self.button(actions, "Eksport PDF", self.export_pdf).pack(side="right", padx=6)
        self.label(bottom, textvariable=self.status_var, fg=c["muted"], anchor="w").pack(fill="x", pady=(self.px(6), 0))

        mid = self.card(self.body, side="top", fill="both", expand=True, pady=self.px(8))
        search = tk.Frame(mid, bg=c["card"])
        search.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 6))
        self.label(search, "Cari (Ctrl+F):").pack(side="left")
        self.search_entry = self.entry(search, self.search_var, 40)
        self.search_entry.pack(side="left", padx=6)
        cols = (("no", "No", 48, False), ("bill", "Bill", 50, False), ("section", "Kategori BQ", 230, True),
                ("subhead", "Item / Sub-Tajuk", 340, True), ("unit", "Unit", 60, False),
                ("qty", "QTY", 65, False), ("rate", "Rate (RM)", 130, False), ("amount", "Amaun (RM)", 130, False))
        self.tree = ttk.Treeview(mid, columns=[x[0] for x in cols], show="headings", style="BQ.Treeview",
                                 selectmode="extended")
        for key, text, width, stretch in cols:
            self.tree.heading(key, text=text)
            self.tree.column(key, width=self.px(width), minwidth=self.px(40), stretch=stretch,
                             anchor="e" if key in ("rate", "amount") else "w" if stretch else "center")
        self.tree.tag_configure("alt", background=c["alt"])
        vsb = ttk.Scrollbar(mid, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(mid, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.grid(row=1, column=0, sticky="nsew")
        vsb.grid(row=1, column=1, sticky="ns")
        hsb.grid(row=2, column=0, sticky="ew")
        mid.rowconfigure(1, weight=1)
        mid.columnconfigure(0, weight=1)
        self.tree.bind("<Double-1>", lambda e: self.tree.identify_row(e.y) and self.edit_selected())
        self.tree.bind("<Return>", lambda _e: self.edit_selected())
        self.tree.bind("<Delete>", lambda _e: self.delete_selected())

    def build_menu(self):
        bar = tk.Menu(self.root)
        menus = (
            ("Fail", (("Projek Baharu", self.new, "Ctrl+N"), ("Buka Projek...", self.open_project, "Ctrl+Shift+O"),
                      ("Simpan Projek", self.save, "Ctrl+S"), ("Simpan Sebagai...", self.save_as, "Ctrl+Shift+S"),
                      None, ("Tambah PDF...", self.import_pdfs, "Ctrl+O"), ("Eksport Excel...", self.export_excel, "Ctrl+E"),
                      ("Eksport PDF...", self.export_pdf, "Ctrl+P"), None, ("Keluar", self.quit_app, ""))),
            ("Sunting", (("Undo", self.undo, "Ctrl+Z"), ("Redo", self.redo, "Ctrl+Y"), None,
                         ("Tambah Item", self.add_item, "Ctrl+I"), ("Sunting Item", self.edit_selected, "Enter"),
                         ("Padam Item", self.delete_selected, "Delete"), None, ("Sunting Nota BQ...", self.edit_notes, ""))),
            ("Harga", (("Pangkalan Harga...", self.manage_rates, ""), ("Import (Excel/JSON)...", self.import_rates, ""),
                       ("Eksport ke Excel...", self.export_rates, ""))),
            ("Paparan", (("Tukar Tema Cerah / Gelap", self.toggle_theme, "Ctrl+T"),)),
            ("Bantuan", (("Semak Kemaskini", self.check_for_updates, ""),
                         ("Halaman Keluaran", lambda: webbrowser.open(f"https://github.com/{GITHUB_REPO}/releases"), ""))),
        )
        for title, entries in menus:
            m = tk.Menu(bar, tearoff=0)
            for entry in entries:
                if entry is None:
                    m.add_separator()
                else:
                    m.add_command(label=entry[0], command=entry[1], accelerator=entry[2])
            bar.add_cascade(label=title, menu=m)
        self.root.config(menu=bar)

    def bind_shortcuts(self):
        keys = {"n": self.new, "o": self.import_pdfs, "s": self.save, "e": self.export_excel,
                "p": self.export_pdf, "z": self.undo, "y": self.redo, "i": self.add_item,
                "t": self.toggle_theme, "f": lambda: self.search_entry.focus_set()}

        def run(fn):
            def handler(event):
                # Abaikan pintasan semasa dialog dibuka.
                if event.widget.winfo_toplevel() is self.root:
                    self.apply_vars()
                    fn()
                return "break"
            return handler

        for key, fn in keys.items():
            for k in (key, key.upper()):
                self.root.bind_all(f"<Control-{k}>", run(fn))
        self.root.bind_all("<Control-Shift-S>", run(self.save_as))
        self.root.bind_all("<Control-Shift-O>", run(self.open_project))
        # Elak tindakan lalai Tk (Ctrl+O/I/T) dalam kotak teks.
        for seq in ("<Control-o>", "<Control-i>", "<Control-t>"):
            self.root.unbind_class("Entry", seq)
            self.root.unbind_class("Text", seq)
        if TkinterDnD and hasattr(self.root, "drop_target_register"):
            self.root.drop_target_register(DND_FILES)
            self.root.dnd_bind("<<Drop>>", self.on_drop)

    def toggle_theme(self):
        self.apply_vars()
        self.theme = "cerah" if self.theme == "gelap" else "gelap"
        self.save_settings()
        index = self.bill_index()
        self.build_ui()
        self.load_vars(index)

    # ------------------------------------------------------------ Keadaan
    def bill_index(self):
        current = self.bill_box.current()
        return current if 0 <= current < len(self.project["bills"]) else 0

    def load_vars(self, bill=0):
        p = self.project
        self.title_var.set(p["title"])
        self.name_var.set(p["name"])
        self.cont_var.set(f"{p['contingency']:g}")
        self.sst_var.set(f"{p['sst']:g}")
        self.summary_var.set(p["summary"])
        values = [f"{core.bill_letter(i)} - {n}" for i, n in enumerate(p["bills"])]
        self.bill_box["values"] = values
        self.bill_box.current(min(max(bill, 0), len(values) - 1))
        self.refresh_table()

    def snapshot(self):
        self.undo_stack.append(copy.deepcopy(self.project))
        del self.undo_stack[:-100]
        self.redo_stack.clear()

    def apply_vars(self):
        new = {"title": self.title_var.get().strip(), "name": self.name_var.get().strip(),
               "summary": self.summary_var.get()}
        for key, var in (("contingency", self.cont_var), ("sst", self.sst_var)):
            try:
                v = float(var.get() or 0)
                if not 0 <= v <= 100:
                    raise ValueError
                new[key] = v
            except ValueError:
                var.set(f"{self.project[key]:g}")
                self.status_var.set("Peratus mestilah nombor antara 0 dan 100.")
        if any(self.project[k] != v for k, v in new.items()):
            self.snapshot()
            self.project.update(new)
            self.refresh_table()

    def undo(self, source=None, target=None):
        source = self.undo_stack if source is None else source
        target = self.redo_stack if target is None else target
        if source:
            index = self.bill_index()
            target.append(copy.deepcopy(self.project))
            self.project = source.pop()
            self.load_vars(index)

    def redo(self):
        self.undo(self.redo_stack, self.undo_stack)

    def refresh_table(self):
        selected = self.tree.selection()
        self.tree.delete(*self.tree.get_children())
        query = self.search_var.get().strip().lower()
        shown = 0
        for idx, it in enumerate(self.project["items"]):
            text = f"{it['section']} {it['subhead']} {it['description']}".lower()
            if query and query not in text:
                continue
            self.tree.insert("", "end", iid=str(idx), tags=("alt",) if shown % 2 else (), values=(
                idx + 1, core.bill_letter(it["bill"]), it["section"], it["subhead"], it["unit"], it["qty"],
                core.format_rate_display(it["rate"]), f"{core.item_amount(it):,.2f}"))
            shown += 1
        keep = [s for s in selected if self.tree.exists(s)]
        if keep:
            self.tree.selection_set(keep)
        t = core.totals(self.project)
        index = self.bill_index()
        self.total_var.set(f"Bill {core.bill_letter(index)}: RM {t['bills'][index]:,.2f}    "
                           f"Jumlah Besar: RM {t['grand']:,.2f}")
        mark = "* " if self.project != self.saved_state else ""
        name = os.path.basename(self.project_path) if self.project_path else "Projek belum disimpan"
        self.root.title(f"{mark}{name} - Auto BQ Generator v{APP_VERSION}")

    # ------------------------------------------------------------ Projek
    def confirm_discard(self):
        self.apply_vars()
        if self.project == self.saved_state:
            return True
        answer = messagebox.askyesnocancel("Belum Disimpan", "Simpan perubahan pada projek semasa?")
        if answer is None:
            return False
        return self.save() if answer else True

    def set_project(self, project, path):
        self.project, self.project_path = project, path
        self.saved_state = copy.deepcopy(project)
        self.undo_stack.clear()
        self.redo_stack.clear()
        self.search_var.set("")
        self.load_vars()

    def new(self):
        if self.confirm_discard():
            self.set_project(self.blank_project(), None)
            self.status_var.set("Projek baharu.")

    def open_project(self, path=None):
        if not self.confirm_discard():
            return
        path = path or filedialog.askopenfilename(filetypes=[("Projek Auto BQ", "*.abq")])
        if not path:
            return
        try:
            self.set_project(core.load_project(path), path)
            self.status_var.set(f"Projek dibuka: {os.path.basename(path)}")
        except Exception as e:
            messagebox.showerror("Ralat", f"Gagal membuka projek:\n{e}")

    def save(self):
        self.apply_vars()
        if not self.project_path:
            return self.save_as()
        try:
            core.save_project(self.project_path, self.project)
        except OSError as e:
            messagebox.showerror("Ralat", f"Gagal menyimpan projek:\n{e}")
            return False
        self.saved_state = copy.deepcopy(self.project)
        self.refresh_table()
        self.status_var.set("Projek disimpan.")
        return True

    def save_as(self):
        path = filedialog.asksaveasfilename(defaultextension=".abq", filetypes=[("Projek Auto BQ", "*.abq")],
                                            initialfile=self.file_stem("Projek") + ".abq")
        if not path:
            return False
        self.project_path = path
        return self.save()

    def quit_app(self):
        if self.confirm_discard():
            self.root.destroy()

    # ------------------------------------------------------------ PDF
    def on_drop(self, event):
        paths = self.root.tk.splitlist(event.data)
        projects = [p for p in paths if p.lower().endswith(".abq")]
        if projects:
            self.open_project(projects[0])
            return
        self.import_pdfs([p for p in paths if p.lower().endswith(".pdf")])

    def import_pdfs(self, paths=None):
        if paths is None:
            paths = filedialog.askopenfilenames(filetypes=[("Pelan PDF", "*.pdf")])
        if not paths:
            return
        self.apply_vars()
        bill = self.bill_index()
        found, report = [], []
        self.root.config(cursor="watch")
        self.root.update_idletasks()
        for path in paths:
            name = os.path.basename(path)
            try:
                items, pages, hit = core.extract_from_cad_pdf(path, self.rates, self.auto_price_var.get(), bill)
                found += items
                if items:
                    report.append(f"{name}: {len(items)} item (muka surat {', '.join(map(str, hit))} daripada {pages})")
                else:
                    report.append(f"{name}: tiada jadual LEGEND (DETAILS & QTY)")
            except Exception as e:
                report.append(f"{name}: gagal dibaca ({e})")
        self.root.config(cursor="")
        if found:
            self.snapshot()
            self.project["items"] += found
            if not self.project["name"]:
                self.project["name"] = os.path.splitext(os.path.basename(paths[0]))[0]
            self.load_vars(bill)
        self.status_var.set(f"{len(found)} item ditambah ke Bill {core.bill_letter(bill)}.")
        messagebox.showinfo("Hasil Bacaan PDF", "\n".join(report))

    # ------------------------------------------------------------ Bill
    def ask_bill_name(self, initial=""):
        name = simpledialog.askstring("Bill", "Nama Bill (cth: ROAD LIGHTING SYSTEM):",
                                      initialvalue=initial, parent=self.root)
        return (name or "").strip().upper()

    def add_bill(self):
        name = self.ask_bill_name()
        if name:
            self.snapshot()
            self.project["bills"].append(name)
            self.load_vars(len(self.project["bills"]) - 1)

    def rename_bill(self):
        index = self.bill_index()
        name = self.ask_bill_name(self.project["bills"][index])
        if name:
            self.snapshot()
            self.project["bills"][index] = name
            self.load_vars(index)

    def delete_bill(self):
        index = self.bill_index()
        if len(self.project["bills"]) == 1:
            messagebox.showinfo("Bill", "Projek mesti ada sekurang-kurangnya satu Bill.")
            return
        count = sum(it["bill"] == index for it in self.project["items"])
        if not messagebox.askyesno("Padam Bill", f"Padam Bill ini berserta {count} item di dalamnya?"):
            return
        self.snapshot()
        del self.project["bills"][index]
        self.project["items"] = [it for it in self.project["items"] if it["bill"] != index]
        for it in self.project["items"]:
            if it["bill"] > index:
                it["bill"] -= 1
        self.load_vars(0)

    def blank_project(self):
        project = core.new_project()
        project["notes"] = list(self.default_notes)
        return project

    def save_settings(self):
        try:
            core.write_json(self.settings_file, {"theme": self.theme, "notes": self.default_notes})
        except OSError:
            pass

    def edit_notes(self):
        self.apply_vars()
        c = self.colors
        win = self.dialog("Nota BQ")
        self.label(win, "Satu perenggan setiap baris. Tukar nama pihak berkuasa mengikut projek.").pack(anchor="w")
        text = tk.Text(win, width=90, height=14, wrap="word", bg=c["field"], fg=c["fg"], relief="flat",
                       insertbackground=c["fg"], font=(FONT, 10), undo=True)
        text.insert("1.0", "\n".join(self.project["notes"]))
        text.pack(fill="both", expand=True, pady=8)
        keep = tk.BooleanVar(value=True)
        tk.Checkbutton(win, text="Jadikan nota ini lalai untuk projek baharu", variable=keep, bg=c["card"],
                       fg=c["good"], selectcolor=c["field"], activebackground=c["card"]).pack(anchor="w")

        def ok():
            notes = [x.strip() for x in text.get("1.0", "end").split("\n") if x.strip()]
            self.snapshot()
            self.project["notes"] = notes
            if keep.get():
                self.default_notes = list(notes)
                self.save_settings()
            win.destroy()
            self.refresh_table()

        self.button(win, "Simpan", ok, True).pack(anchor="e")

    # ------------------------------------------------------------ Item
    def toggle_pricing(self):
        if not self.project["items"]:
            return
        auto = self.auto_price_var.get()
        if not auto and not messagebox.askyesno("Kosongkan Harga", "Set semua harga item kepada 0?"):
            self.auto_price_var.set(True)
            return
        self.snapshot()
        self.reprice(auto)

    def reprice(self, auto=True):
        for it in self.project["items"]:
            it["rate"] = core.lookup_rate(it.get("key"), it["subhead"], self.rates) if auto else 0.0
        self.refresh_table()

    def add_item(self):
        self.item_dialog(None)

    def edit_selected(self):
        sel = self.tree.selection()
        if sel:
            self.item_dialog(int(sel[0]))

    def delete_selected(self):
        sel = sorted((int(s) for s in self.tree.selection()), reverse=True)
        if not sel:
            return
        self.snapshot()
        for i in sel:
            del self.project["items"][i]
        self.tree.selection_set(())
        self.refresh_table()
        self.status_var.set(f"{len(sel)} item dipadam. Ctrl+Z untuk batalkan.")

    def dialog(self, title):
        win = tk.Toplevel(self.root)
        win.title(title)
        win.configure(bg=self.colors["card"], padx=self.px(14), pady=self.px(12))
        win.transient(self.root)
        win.bind("<Escape>", lambda _e: win.destroy())
        win.after(50, lambda: win.winfo_exists() and win.grab_set())
        return win

    def item_dialog(self, index):
        self.apply_vars()
        if index is None:
            item = {"bill": self.bill_index(), "key": "", "section": "OTHER ITEM", "subhead": "",
                    "description": "Supply, deliver, install, testing and commissioning of additional item in accordance with drawings and specifications.",
                    "unit": "Nos", "qty": 1, "rate": 0.0}
        else:
            item = self.project["items"][index]
        c = self.colors
        win = self.dialog("Tambah Item" if index is None else "Sunting Item")
        win.columnconfigure(1, weight=1)
        bills = list(self.bill_box["values"])
        bill_var = tk.StringVar(value=bills[item["bill"]])
        self.label(win, "Bill:").grid(row=0, column=0, sticky="w", pady=3)
        box = ttk.Combobox(win, textvariable=bill_var, values=bills, state="readonly", width=48)
        box.grid(row=0, column=1, sticky="ew", pady=3)
        fields = {}
        for row, (key, text) in enumerate((("section", "Kategori:"), ("subhead", "Sub-Tajuk:"), ("unit", "Unit:"),
                                           ("qty", "QTY:"), ("rate", "Rate (RM):")), start=1):
            fields[key] = tk.StringVar(value=str(item[key]))
            self.label(win, text).grid(row=row, column=0, sticky="w", pady=3, padx=(0, 8))
            self.entry(win, fields[key], 52).grid(row=row, column=1, sticky="ew", pady=3, ipady=2)
        self.label(win, "Huraian:").grid(row=6, column=0, sticky="nw", pady=3)
        desc = tk.Text(win, width=52, height=6, wrap="word", bg=c["field"], fg=c["fg"], relief="flat",
                       insertbackground=c["fg"], font=(FONT, 10), highlightthickness=1,
                       highlightbackground=c["line"])
        desc.insert("1.0", item["description"])
        desc.grid(row=6, column=1, sticky="nsew", pady=3)
        remember = tk.BooleanVar(value=True)
        tk.Checkbutton(win, text="Simpan harga ini ke Pangkalan Harga", variable=remember, bg=c["card"],
                       fg=c["good"], selectcolor=c["field"], activebackground=c["card"]).grid(row=7, column=1, sticky="w")

        def ok(_e=None):
            try:
                qty = float(fields["qty"].get().replace(",", ""))
                rate = core.parse_rate(fields["rate"].get())
                if not 0 <= qty < 1e12:
                    raise ValueError
            except ValueError:
                messagebox.showerror("Ralat", "QTY dan Rate mestilah nombor atau formula sah.", parent=win)
                return
            subhead = fields["subhead"].get().strip().upper()
            if not subhead:
                messagebox.showerror("Ralat", "Sub-Tajuk diperlukan.", parent=win)
                return
            new = dict(item, bill=bills.index(bill_var.get()), subhead=subhead,
                       section=fields["section"].get().strip().upper() or "OTHER ITEM",
                       unit=fields["unit"].get().strip(), qty=int(qty) if qty.is_integer() else qty,
                       rate=rate, description=desc.get("1.0", "end").strip())
            new["key"] = item["key"] or subhead
            self.snapshot()
            if index is None:
                self.project["items"].append(new)
            else:
                self.project["items"][index] = new
            if remember.get() and core.eval_rate_number(rate) > 0:
                # Disimpan ikut nama item dalam PDF supaya digunakan semula pada pelan lain.
                self.rates[new["key"]] = rate
                self.rates[subhead] = rate
                self.persist_rates()
            win.destroy()
            self.refresh_table()

        self.button(win, "Simpan", ok, True).grid(row=8, column=1, sticky="e", pady=(10, 0))
        win.bind("<Control-Return>", ok)

    # ------------------------------------------------------------ Harga
    def persist_rates(self):
        try:
            core.write_json(self.rates_file, self.rates)
        except OSError as e:
            messagebox.showerror("Ralat", f"Harga tidak dapat disimpan:\n{e}")

    def manage_rates(self):
        win = self.dialog("Pangkalan Harga")
        win.geometry(f"{self.px(720)}x{self.px(480)}")
        tree = ttk.Treeview(win, columns=("item", "rate"), show="headings", style="BQ.Treeview")
        tree.heading("item", text="Nama Item")
        tree.heading("rate", text="Harga / Formula (RM)")
        tree.column("item", width=self.px(480))
        tree.column("rate", width=self.px(190), anchor="e")
        form = tk.Frame(win, bg=self.colors["card"])
        form.pack(side="bottom", fill="x", pady=(8, 0))
        tree.pack(fill="both", expand=True)
        key, value = tk.StringVar(), tk.StringVar()

        def reload():
            tree.delete(*tree.get_children())
            for k, v in sorted(self.rates.items()):
                tree.insert("", "end", iid=k, values=(k, core.format_rate_display(v)))

        def pick(_e):
            if tree.selection():
                k = tree.selection()[0]
                key.set(k)
                value.set(str(self.rates[k]))

        def commit():
            self.persist_rates()
            if self.auto_price_var.get() and self.project["items"] and messagebox.askyesno(
                    "Kemaskini Item", "Gunakan harga ini pada item projek semasa?", parent=win):
                self.snapshot()
                self.reprice()
            reload()

        def upsert():
            try:
                k = key.get().strip().upper()
                if not k:
                    raise ValueError
                self.rates[k] = core.parse_rate(value.get())
            except ValueError:
                messagebox.showerror("Ralat", "Isi nama item dan harga (nombor atau formula '=').", parent=win)
                return
            commit()

        def remove():
            if tree.selection():
                for k in tree.selection():
                    self.rates.pop(k, None)
                self.persist_rates()
                self.rates = core.load_rates(self.rates_file)
                reload()

        tree.bind("<<TreeviewSelect>>", pick)
        self.label(form, "Item:").pack(side="left")
        self.entry(form, key, 28).pack(side="left", padx=4)
        self.label(form, "RM:").pack(side="left")
        self.entry(form, value, 14).pack(side="left", padx=4)
        self.button(form, "Simpan", upsert, True).pack(side="left", padx=4)
        self.button(form, "Padam", remove).pack(side="left")
        self.button(form, "Import", lambda: (self.import_rates(), reload())).pack(side="right")
        self.button(form, "Eksport", self.export_rates).pack(side="right", padx=4)
        reload()

    def import_rates(self):
        path = filedialog.askopenfilename(filetypes=[("Excel atau JSON", "*.xlsx *.json")])
        if not path:
            return
        try:
            new, skipped = core.import_rates_file(path)
        except Exception as e:
            messagebox.showerror("Ralat", f"Gagal import harga:\n{e}")
            return
        if not new or not messagebox.askyesno("Import Harga", f"Import {len(new)} harga ({skipped} baris dilangkau)? "
                                              "Harga sedia ada dengan nama sama akan diganti."):
            return
        self.rates.update(new)
        self.persist_rates()
        self.status_var.set(f"{len(new)} harga diimport.")
        if self.auto_price_var.get() and self.project["items"] and messagebox.askyesno(
                "Kemaskini Item", "Gunakan harga baharu pada item projek semasa?"):
            self.snapshot()
            self.reprice()

    def export_rates(self):
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")],
                                            initialfile="Pangkalan_Harga.xlsx")
        if path:
            self.export_file(lambda: core.export_rates_xlsx(path, self.rates), path)

    # ------------------------------------------------------------ Eksport
    def file_stem(self, prefix):
        clean = "".join(ch for ch in self.project["name"] if ch not in '<>:"/\\|?*').strip()[:50]
        return f"{prefix}_{clean}" if clean else prefix

    def export_file(self, action, path):
        try:
            action()
        except PermissionError:
            messagebox.showerror("Ralat", "Fail tidak dapat ditulis. Tutup fail itu jika sedang dibuka, kemudian cuba lagi.")
            return
        except Exception as e:
            messagebox.showerror("Ralat", f"Gagal mengeksport:\n{e}")
            return
        self.status_var.set(f"Disimpan: {os.path.basename(path)}")
        if messagebox.askyesno("Berjaya", f"Fail disimpan di:\n{path}\n\nBuka sekarang?") and hasattr(os, "startfile"):
            try:
                os.startfile(path)
            except OSError as e:
                messagebox.showerror("Ralat", str(e))

    def export_bq(self, builder, ext, kind):
        self.apply_vars()
        if not self.project["items"]:
            messagebox.showwarning("Kosong", "Tiada item. Pilih PDF atau tambah item dahulu.")
            return
        path = filedialog.asksaveasfilename(defaultextension=ext, filetypes=[(kind, "*" + ext)],
                                            initialfile=self.file_stem("BQ") + ext)
        if path:
            self.export_file(lambda: builder(self.project, path), path)

    def export_excel(self):
        self.export_bq(core.build_bq_excel, ".xlsx", "Excel")

    def export_pdf(self):
        self.export_bq(core.build_bq_pdf, ".pdf", "PDF")

    # ------------------------------------------------------------ Kemaskini
    def check_for_updates(self):
        try:
            req = urllib.request.Request(f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest",
                                         headers={"User-Agent": "AutoBQ-Updater"})
            with urllib.request.urlopen(req, timeout=10) as resp:
                data = json.loads(resp.read().decode("utf-8"))
            latest = data.get("tag_name", "").lstrip("v")
            if not core.is_newer(latest, APP_VERSION):
                messagebox.showinfo("Kemaskini", f"Anda sudah menggunakan versi terkini (v{APP_VERSION}).")
                return
            asset = next((a for a in data.get("assets", []) if a.get("name") == EXE_ASSET), None)
            if not asset:
                messagebox.showwarning("Kemaskini", f"v{latest} dijumpai tetapi fail .exe belum tersedia.")
                return
            notes = (data.get("body") or "").strip()[:700]
            if not messagebox.askyesno("Versi Baharu", f"v{latest} tersedia (semasa v{APP_VERSION}).\n\n{notes}\n\nPasang sekarang?"):
                return
            if not getattr(sys, "frozen", False):
                messagebox.showinfo("Mod Skrip", "Kemaskini automatik hanya untuk fail .exe.")
                return
            if not self.confirm_discard():
                return
            self.install_update(asset)
        except urllib.error.HTTPError as e:
            messagebox.showerror("Ralat Kemaskini", f"Gagal menyemak kemaskini (HTTP {e.code}).")
        except Exception as e:
            messagebox.showerror("Ralat Kemaskini", f"Kemaskini gagal:\n{e}")

    def install_update(self, asset):
        current = sys.executable
        new = current + ".new"
        self.status_var.set("Memuat turun kemaskini...")
        self.root.update_idletasks()
        urllib.request.urlretrieve(asset["browser_download_url"], new)
        if os.path.getsize(new) != asset.get("size"):
            os.remove(new)
            raise OSError("Muat turun tidak lengkap.")
        bat = os.path.join(core.get_app_dir(), "update_autobq.bat")
        with open(bat, "w", encoding="mbcs") as f:
            f.write(core.update_script(current, new))
        # Proses baharu mesti mengekstrak fail PyInstaller sendiri.
        env = dict(os.environ, PYINSTALLER_RESET_ENVIRONMENT="1")
        subprocess.Popen(["cmd", "/c", bat], creationflags=0x08000000, env=env)
        self.root.destroy()


def enable_dpi_awareness():
    if sys.platform == "win32":
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except (AttributeError, OSError):
            pass


def main():
    enable_dpi_awareness()
    root = None
    if TkinterDnD:
        try:
            root = TkinterDnD.Tk()
        except (RuntimeError, tk.TclError):
            globals()["TkinterDnD"] = None
    root = root or tk.Tk()
    icon = os.path.join(getattr(sys, "_MEIPASS", core.get_app_dir()), "autobq.ico")
    if sys.platform == "win32" and os.path.exists(icon):
        root.iconbitmap(default=icon)
    app = AutoBQApp(root)
    if len(sys.argv) > 1 and sys.argv[1].lower().endswith(".abq"):
        root.after(100, lambda: app.open_project(sys.argv[1]))
    root.mainloop()


if __name__ == "__main__":
    main()
