"""Semak setiap helaian Excel muat pada A4 tanpa scaling."""
import os
import tempfile

import openpyxl

import bq_core as core

A4_W, A4_H = 595.3, 841.9


def check(project, label):
    path = os.path.join(tempfile.mkdtemp(), "bq.xlsx")
    core.build_bq_excel(project, path)
    for ws in openpyxl.load_workbook(path):
        m = ws.page_margins
        width = sum(int(ws.column_dimensions[c].width * 7) * 0.75 for c in "ABCDEF")
        usable_w = A4_W - (m.left + m.right) * 72
        usable_h = A4_H - (m.top + m.bottom) * 72
        assert not ws.sheet_properties.pageSetUpPr or not ws.sheet_properties.pageSetUpPr.fitToPage
        assert ws.page_setup.scale in (None, 100)
        assert width <= usable_w * 0.95, (label, ws.title, width, usable_w)
        height = lambda r: ws.row_dimensions[r].height or 12.75
        titles = sum(height(r) for r in range(1, 6))
        last = int(ws.print_area.split("$")[-1])
        start = 6
        for end in sorted(b.id for b in ws.row_breaks.brk) + [last]:
            total = titles + sum(height(r) for r in range(start, end + 1))
            assert total <= usable_h * 0.98, (label, ws.title, start, end, total, usable_h)
            start = end + 1
        assert max(height(r) for r in range(1, last + 1)) <= 409
    print(label, "LULUS")


rates = core.default_rates()
project = core.new_project()
project["items"] = [core.make_item(k, 2, rates) for k in core.DEFAULT_SPECS]
check(project, "semua item standard")
project["title"] = "CADANGAN MEMBEKAL DAN MEMASANG LAMPU ISYARAT " * 12
check(project, "tajuk panjang")
project["items"] = [core.make_item(f"PIPE {i}", 1, rates) for i in range(300)]
check(project, "300 item berkongsi huraian")
project["items"] = [core.make_item(f"BARANG {i}", 1, rates) for i in range(250)]
check(project, "250 item berasingan")
project["items"] = [core.make_item("TNB KIOSK", 1, rates)]
project["items"][0]["description"] = "huraian panjang " * 800
project["notes"] = ["nota panjang " * 500]
project["contingency"] = 5
check(project, "huraian dan nota sangat panjang")
