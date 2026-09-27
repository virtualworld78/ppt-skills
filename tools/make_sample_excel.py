"""Dev helper: write tests/fixtures/sales.xlsx with data blocks, number formats and native Excel charts."""

from __future__ import annotations

import datetime as dt
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference


def make(path: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Revenue"
    ws.append(["Quarter", "Revenue", "Gross margin"])
    for q, r, m in [("Q1 2026", 4100000, 0.39), ("Q2 2026", 4400000, 0.392), ("Q3 2026", 4900000, 0.38)]:
        ws.append([q, r, m])
    for row in ws.iter_rows(min_row=2, min_col=2, max_col=2):
        row[0].number_format = "$#,##0"
    for row in ws.iter_rows(min_row=2, min_col=3, max_col=3):
        row[0].number_format = "0.0%"
    ch = BarChart()
    ch.type = "col"
    ch.title = "Quarterly revenue"
    ch.add_data(Reference(ws, min_col=2, min_row=1, max_row=4), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=2, max_row=4))
    ws.add_chart(ch, "E2")

    ws.append([])
    ws.append([])
    ws.append(["Region", "Q3 revenue", "Share"])
    for reg, v, s in [
        ("EMEA", 2100000, 0.43),
        ("APJ", 1500000, 0.31),
        ("Americas", 1300000, 0.26),
        ("Total", 4900000, 1.0),
    ]:
        ws.append([reg, v, s])

    ws2 = wb.create_sheet("Monthly")
    ws2.append(["Month", "Orders", "Returns"])
    start = dt.date(2025, 10, 1)
    for i in range(12):
        m = dt.date(start.year + (start.month + i - 1) // 12, (start.month + i - 1) % 12 + 1, 1)
        ws2.append([m, 1000 + i * 55 + (i % 3) * 20, 40 + i])
    line = LineChart()
    line.title = "Orders trend"
    line.add_data(Reference(ws2, min_col=2, min_row=1, max_row=13, max_col=3), titles_from_data=True)
    line.set_categories(Reference(ws2, min_col=1, min_row=2, max_row=13))
    ws2.add_chart(line, "E2")

    ws3 = wb.create_sheet("Mix")
    ws3.append(["Segment", "Revenue share"])
    for seg, v in [("Enterprise", 0.55), ("Mid-market", 0.3), ("SMB", 0.15)]:
        ws3.append([seg, v])
        ws3.cell(ws3.max_row, 2).number_format = "0%"
    pie = PieChart()
    pie.title = "Revenue mix"
    pie.add_data(Reference(ws3, min_col=2, min_row=1, max_row=4), titles_from_data=True)
    pie.set_categories(Reference(ws3, min_col=1, min_row=2, max_row=4))
    ws3.add_chart(pie, "D2")

    ws4 = wb.create_sheet("Bridge")
    ws4.append(["Driver", "Impact ($M)"])
    for d, v in [("Budget", 5.0), ("Volume", 0.4), ("Price", 0.1), ("FX", -0.6)]:
        ws4.append([d, v])
    ws4.append(["Total actual", 4.9])
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


if __name__ == "__main__":
    print(make(Path(__file__).resolve().parents[1] / "tests" / "fixtures" / "sales.xlsx"))
