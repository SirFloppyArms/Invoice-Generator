#!/usr/bin/env python3
"""Build a synthetic Kingsbury billing workbook for demos and tests.

Numbers are made up. There are no patient names, health numbers, or
other clinical records in this file.
"""
from __future__ import annotations

import argparse
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook


def _owners_block(ws, start_row: int, doctor: str, dates: list[datetime], columns: dict[str, list]) -> int:
    """Write one doctor block in the Owners OH layout. Returns the next free row."""
    ws.cell(start_row, 1, doctor)
    date_row = start_row + 1
    for offset, when in enumerate(dates):
        ws.cell(date_row, 3 + offset, when)

    labels = [
        (1, "Mid month", 2, "MB Health", "mid_month_mb"),
        (1, None, 2, "WCB", "mid_month_wcb"),
        (1, "Month end", 2, "MB Health", "month_end_mb"),
        (1, None, 2, "WCB", "month_end_wcb"),
        (1, None, 2, "Private billings", "private"),
        (1, None, 2, "Total earnings", "total_earnings"),
        (1, None, 2, "Flat overhead", "flat_overhead"),
        (1, None, 2, "OH minus private", "owners_net"),
    ]
    for index, (col_a, label_a, col_b, label_b, key) in enumerate(labels, start=1):
        row = date_row + index
        if label_a:
            ws.cell(row, col_a, label_a)
        ws.cell(row, col_b, label_b)
        for offset, _when in enumerate(dates):
            ws.cell(row, 3 + offset, columns[key][offset])
    return date_row + len(labels) + 2


def build(path: Path) -> Path:
    wb = Workbook()

    owners = wb.active
    owners.title = "Owners OH year ended Oct 31, 26"

    buchel_dates = [
        datetime(2025, 11, 30),
        datetime(2025, 12, 31),
        datetime(2026, 1, 31),
    ]

    def series(rows: list[tuple]) -> dict[str, list]:
        data = {key: [] for key in (
            "mid_month_mb", "mid_month_wcb", "month_end_mb", "month_end_wcb",
            "private", "total_earnings", "flat_overhead", "owners_net",
        )}
        for mid_mb, mid_wcb, end_mb, end_wcb, private, flat in rows:
            total = mid_mb + mid_wcb + end_mb + end_wcb + private
            data["mid_month_mb"].append(mid_mb)
            data["mid_month_wcb"].append(mid_wcb)
            data["month_end_mb"].append(end_mb)
            data["month_end_wcb"].append(end_wcb)
            data["private"].append(private)
            data["total_earnings"].append(total)
            data["flat_overhead"].append(flat)
            data["owners_net"].append(flat - private)
        return data

    # November stands alone (over $150). December and January are each
    # under $150 and combine into the January invoice ($160).
    buchel = series([
        (2000, 0, 1500, 200, 100, 500),   # net 400
        (1000, 0, 500, 100, 20, 100),     # net 80
        (800, 50, 400, 0, 10, 90),        # net 80
    ])
    row = _owners_block(owners, 1, "BUCHEL", buchel_dates, buchel)

    simple_dates = [datetime(2026, 1, 31)]
    simple_doctors = [
        ("GLAZNER", (900, 100, 700, 50, 40, 240)),
        ("LAW", (1200, 0, 600, 80, 25, 225)),
        ("HEINRICHS", (500, 50, 500, 50, 0, 180)),
        ("MCCANNELL", (700, 25, 650, 25, 30, 230)),
        ("OLIVIER", (800, 0, 400, 0, 15, 215)),
        ("LAFOURNAISE", (650, 75, 550, 25, 50, 250)),
    ]
    for name, amounts in simple_doctors:
        row = _owners_block(owners, row, name, simple_dates, series([amounts]))

    def sc_sheet(title: str, mb: float, ics: float, wcb: float, age: float, disease: float, private: float):
        ws = wb.create_sheet(title)
        headers = ["Date", "MB HEALTH", "ICS", "WCB", "Age", "Disease clusters", "Private"]
        for col, header in enumerate(headers, start=1):
            ws.cell(1, col, header)
        ws.cell(2, 1, datetime(2026, 1, 31))
        for col, value in enumerate((mb, ics, wcb, age, disease, private), start=2):
            ws.cell(2, col, value)
        return ws

    # Amount due = 25% of (MB - ICS - age - disease + WCB) + 15% of (age + disease) - 75% of private
    # = 0.25*(10000-1000-400-600+2000) + 0.15*(1000) - 0.75*400 = 2500 + 150 - 300 = 2350
    sc_sheet("SALTER", 10000, 1000, 2000, 400, 600, 400)
    # = 0.25*(4000-200-100-100+500) + 0.15*200 - 0.75*80 = 0.25*4100 + 30 - 60 = 1025 + 30 - 60 = 995
    sc_sheet("COLLISTER", 4000, 200, 500, 100, 100, 80)

    def classic_sheet(title: str, mb: float, wcb: float, private: float, rate: float, credit_rate: float):
        ws = wb.create_sheet(title)
        ws.cell(1, 1, f"Dr. {title.title()} - Fiscal Year Nov 1, 2025 to Oct 31, 2026")
        headers = {
            2: "Date",
            3: "MB HEALTH",
            4: "WCB",
            5: "TOTAL",
            6: f"x {int(rate * 100)}%",
            7: "Private",
            8: f"x {int(credit_rate * 100)}%",
            9: "Amount due",
        }
        for col, header in headers.items():
            ws.cell(3, col, header)
        total = mb + wcb
        overhead = round(total * rate, 2)
        credit = round(private * credit_rate, 2)
        ws.cell(4, 2, datetime(2026, 1, 31))
        ws.cell(4, 3, mb)
        ws.cell(4, 4, wcb)
        ws.cell(4, 5, total)
        ws.cell(4, 6, overhead)
        ws.cell(4, 7, private)
        ws.cell(4, 8, credit)
        ws.cell(4, 9, round(overhead - credit, 2))
        return ws

    classic_sheet("SAWA", 8000, 2000, 500, 0.20, 0.80)       # 2000 - 400 = 1600
    classic_sheet("RAMNAUTH", 6000, 1500, 250, 0.20, 0.80)   # 1500 - 200 = 1300

    notes = wb.create_sheet("Notes")
    notes["A1"] = "Synthetic example workbook. All dollar amounts are fake. No patient data."

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "path",
        nargs="?",
        default="examples/Kingsbury Family Medical Centre Master Template.xlsx",
        help="Where to write the workbook",
    )
    args = parser.parse_args()
    written = build(Path(args.path))
    print(written)


if __name__ == "__main__":
    main()
