"""Build the synthetic regression inputs: a total row, a title line above the header, mixed formats.

Synthetic data. Run from anywhere: python tests/regression/files/make_synthetic.py
"""
from pathlib import Path

from openpyxl import Workbook

here = Path(__file__).parent

wb = Workbook()
ws = wb.active
for row in (["지점", "금액"], ["강남", 1000], ["역삼", 2000], ["합계", 3000]):
    ws.append(row)
wb.save(here / "total-row.xlsx")

wb = Workbook()
ws = wb.active
for row in (["지점", "금액", "메모"], ["강남", None, None], ["역삼", 2000, "x"], ["선릉", "1,500", "  -  "]):
    ws.append(row)
wb.save(here / "sparse-first-row.xlsx")

(here / "title-line.csv").write_text("2026년 1월 매출\n지점,금액\n강남,1000\n역삼,2000\n", encoding="utf-8")
(here / "title-line-feb-cp949.csv").write_bytes("2026년 2월 매출\n지점,금액\n강남,1200\n삼성,(300)\n".encode("cp949"))
