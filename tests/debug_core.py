# -*- coding: utf-8 -*-
import sys, tempfile
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from tests.workbook_factory import build_template_workbook
import excel_cleaner_core as core

rows = [
    {"sku": "S1", "i": "3.73", "j": "2.99"},
    {"sku": "S2", "i": "11.00", "j": "3.10"},
    {"sku": "S4", "i": 12, "j": 3.2},
]
p = Path(tempfile.gettempdir()) / "dbg.xlsx"
build_template_workbook(p, rows)
wb = core.load_workbook(p)
ws = wb.worksheets[2]
layout = core.locate_header_layout(ws)
print("layout", layout)
print("data rows", core._collect_data_rows(ws))
print("cells sample", list(ws._cells.items())[:12])
print("I3 direct", repr(ws._cells.get("I3")), ws["I3"].value, ws["I3"].data_type)
print("cell_at I3", core._cell_at(ws, 3, layout.col_i))
print("normalize", core._normalize_price_cell(ws["I3"]), ws["I3"].value)
print("dropdown exists", core._l_dropdown_exists(ws, layout.col_l))
print("merges", list(ws.merged_cells.ranges))
wb.close()
r = core.process_workbook(p, p.with_name("dbg_out.xlsx"))
print(r)
