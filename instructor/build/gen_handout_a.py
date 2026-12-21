"""Recreate Due's Day 1 practice table "Handout A" as data/dummy/handout_a.xlsx.

8 survey rows (Excel rows 2-9) with the REAL Thai column names of the survey file.
The mistakes are on purpose (Day 1 answers): trailing space (row 4), price typed in million baht (row 5),
price written as text (row 8), "1,2" and "-" in ห้องนอน (rows 5, 7), dates as Buddhist-Era text.
Run: .venv/bin/python instructor/build/gen_handout_a.py
"""
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

ROOT = Path(__file__).resolve().parent.parent.parent   # repo root
OUT = ROOT / "data" / "dummy" / "handout_a.xlsx"

HEADER = ["เลขที่แบบสอบถาม", "ชื่อโครงการ", "ประเภทบ้าน/ห้องชุด", "สถานะโครงการ", "หน่วยในผัง", "ขายได้",
          "เหลือขาย", "สร้างเสร็จ", "โอนกรรมสิทธิ์ทั้งหมด", "ราคาขาย/ยูนิต (ต่ำสุด)", "วันเปิดขาย", "ห้องนอน"]
ROWS = [  # Excel rows 2-9
    ["69Q1-3H-13-0001", "สวนสุข วิลเลจ", "บ้านเดี่ยว", "อยู่ระหว่างขาย", 120, 80, 40, 100, 75, 4590000, "15/3/2566", 3],
    ["69Q1-3H-13-0001", "สวนสุข วิลเลจ", "ทาวน์เฮ้าส์", "อยู่ระหว่างขาย", 60, 60, 0, 60, 58, 2190000, "15/3/2566", 3],
    ["69Q1-1C-10-0002", "เดอะ ริเวอร์ไซด์ คอนโด ", "อาคารชุด", "ปิดการขาย", 300, 290, 10, 300, 285, 1890000, "1/7/2565", 1],
    ["69Q1-1C-10-0003", "ซิตี้ วิว เรสซิเดนซ์", "อาคารชุด", "อยู่ระหว่างขาย", 250, 120, 120, 0, 0, 2.59, "4/10/2567", "1,2"],
    ["69Q1-3H-12-0004", "กรีนพาร์ค โฮม", "บ้านแฝด", "อนาคต", 80, 5, 75, 0, 0, 3290000, "1/2/2570", 3],
    ["69Q1-3H-13-0005", "บ้านร่มไม้", "บ้านเดี่ยว", "อยู่ระหว่างขาย", 45, 30, 15, 20, 25, 6900000, "21/9/2562", "-"],
    ["69Q1-3H-13-0006", "เดอะ แกรนด์ ทาวน์", "ทาวน์เฮ้าส์", "อยู่ระหว่างขาย", 100, 70, 30, 90, 60, "1,990,000 บาท", "7/12/2567", 2],
    ["69Q1-1C-10-0002", "เดอะ ริเวอร์ไซด์ คอนโด", "อาคารชุด", "ปิดการขาย", 300, 290, 10, 300, 285, 1890000, "1/7/2565", 1],
]
WIDTHS = [18, 26, 18, 16, 11, 9, 10, 11, 20, 22, 12, 10]


def main():
    wb = Workbook()
    ws = wb.active
    ws.title = "Handout A"
    ws.append(HEADER)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for row in ROWS:
        ws.append(row)
    for r in range(2, len(ROWS) + 2):
        price = ws.cell(r, 10)
        # whole-baht prices get #,##0; 2.59 (typed in million baht) stays General so it is visible as 2.59
        if isinstance(price.value, (int, float)) and price.value >= 1000:
            price.number_format = "#,##0"
        for c in range(5, 10):
            ws.cell(r, c).number_format = "#,##0"
    for i, w in enumerate(WIDTHS):
        ws.column_dimensions[chr(ord("A") + i)].width = w
    ws.freeze_panes = "A2"
    OUT.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT)
    print("wrote", OUT.relative_to(ROOT))


if __name__ == "__main__":
    main()
