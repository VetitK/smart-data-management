"""Extra course assets: Day 1 messy sheet, data dictionary, OCR form images, Day 1 Excel reference workbook."""
import random
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from PIL import Image, ImageDraw, ImageFilter, ImageFont

ROOT = Path(__file__).resolve().parent.parent.parent   # repo root
DATA, TRAINER = ROOT / "data", ROOT / "instructor" / "answer_keys"
R = random.Random(43)
HEAD = PatternFill("solid", fgColor="1F4E78")

# ----------------------------------------------------------------------------- 1. Day 1 messy (non-atomic) sheet
wb = Workbook()
ws = wb.active
ws.title = "สรุปโครงการ"
ws["A1"] = "สรุปผลสำรวจโครงการบ้านจัดสรร ครึ่งปีแรก 2569 (ตัวอย่างตารางที่ไม่เป็น atomic)"
ws.merge_cells("A1:G1")
ws.append([])
ws.append(["ลำดับ", "ชื่อโครงการ / บริษัท", "ที่ตั้ง", "ประเภทบ้าน", "ยอดขาย", "ราคา", "วันเปิดขาย"])
rows = [
    [1, "ชวนชม วิลล์ บางนา / บจก. ชวนชม แลนด์", "บางนาเหนือ, บางนา, กรุงเทพฯ", "บ้านเดี่ยว, ทาวน์เฮาส์", "ขายได้ 45 / เหลือ 30", "4.5 ล้าน", "15/03/2567"],
    [2, "ร่มรื่น พาร์ค ลำลูกกา / บริษัท ร่มรื่น เรียลเอสเตท จำกัด", "คูคต, ลำลูกกา, ปทุมธานี", "ทาวน์เฮาส์", "ขายได้ 120 / เหลือ 8", "2,350,000 บาท", "1 ก.พ. 2566"],
    [3, "ภูมิใจ โฮม บางพลี  /  ภูมิใจ พร็อพเพอร์ตี้", "บางพลีใหญ่, บางพลี, สมุทรปราการ", "บ้านแฝด, บ้านเดี่ยว, อาคารพาณิชย์", "ขายหมด", "3,900,000", "2568-11-20"],
    [4, "ฟ้าคราม การ์เด้น ปากเกร็ด / บจก.ฟ้าคราม โฮลดิ้ง", "บางตลาด, ปากเกร็ด, นนทบุรี", "บ้านเดี่ยว", "ขายได้ 12 / เหลือ 40", "6.2 ลบ.", "รอเปิดขาย"],
]
for r in rows:
    ws.append(r)
ws.append(["", "รวม", "", "", "ขายได้ 177", "", ""])
ws.merge_cells("A8:D8")
for c in ws[3]:
    c.font = Font(bold=True, color="FFFFFF")
    c.fill = HEAD
for col, w in zip("ABCDEFG", (7, 46, 32, 30, 22, 16, 14)):
    ws.column_dimensions[col].width = w
wb.save(DATA / "practice" / "day1_messy_example.xlsx")

# ----------------------------------------------------------------------------- 2. data dictionary
DD = [
    # column, Thai name, meaning, type, unit, allowed values / format, required, applies to
    ("Row_No", "ลำดับ", "ลำดับแถวในไฟล์", "จำนวนเต็ม", "", "1, 2, 3, ...", "ใช่", "ทั้งสอง"),
    ("Questionnaire_No", "เลขที่แบบสอบถาม", "เลขแบบสอบถาม 2 หลักแรกต้องเป็นรหัสจังหวัด; โครงการเก่าใช้เลขเดิมทุกรอบ", "ข้อความ", "", "PP-NNNN เช่น 10-0012", "ใช่", "ทั้งสอง"),
    ("Province_Code", "รหัสจังหวัด", "รหัสจังหวัด 2 หลัก", "ข้อความ", "", "10, 11, 12, 13", "ใช่", "ทั้งสอง"),
    ("Province", "จังหวัด", "", "ข้อความ", "", "ตามตาราง Provinces", "ใช่", "ทั้งสอง"),
    ("District", "อำเภอ/เขต", "", "ข้อความ", "", "", "ใช่", "ทั้งสอง"),
    ("Subdistrict", "ตำบล/แขวง", "ใช้ตรวจโครงการซ้ำ", "ข้อความ", "", "", "ใช่", "ทั้งสอง"),
    ("Project_ID", "รหัสโครงการ", "รหัสถาวรของโครงการ ใช้เชื่อมข้อมูลระหว่างรอบสำรวจ", "ข้อความ", "", "H-PP-NNN (บ้าน) / C-PP-NNN (ห้องชุด)", "ใช่", "ทั้งสอง"),
    ("Project_Name", "ชื่อโครงการ", "สะกดตามป้ายโครงการ", "ข้อความ", "", "", "ใช่", "ทั้งสอง"),
    ("Phase", "เฟส", "เฟสของโครงการ แต่ละเฟสใช้วันเปิดขายครั้งแรกของเฟสนั้น", "จำนวนเต็ม", "", "1, 2, ...", "ใช่", "บ้านจัดสรร"),
    ("Building_Name", "อาคาร", "ชื่ออาคารในโครงการอาคารชุด (ตรวจการโอนรายอาคาร)", "ข้อความ", "", "อาคาร A, B, ...", "ใช่", "อาคารชุด"),
    ("Company", "บริษัทผู้ประกอบการ", "ชื่อเต็มตามหนังสือรับรองบริษัท", "ข้อความ", "", "ตามตาราง Companies", "ใช่", "ทั้งสอง"),
    ("Road", "ถนน", "ใช้คำว่า 'ถนน' เต็ม ไม่ใช้ 'ถ.'", "ข้อความ", "", "ถนน...", "ไม่", "ทั้งสอง"),
    ("Soi", "ซอย", "", "ข้อความ", "", "ซอย N", "ไม่", "บ้านจัดสรร"),
    ("Website", "เว็บไซต์", "", "ข้อความ", "", "https://...", "ไม่", "ทั้งสอง"),
    ("House_Type", "ประเภทที่อยู่อาศัย", "หนึ่งแถว = หนึ่งประเภทบ้านของโครงการ/เฟส", "ข้อความ (รหัส)", "", "บ้านเดี่ยว, บ้านแฝด, ทาวน์เฮาส์, อาคารพาณิชย์, ที่ดินเปล่า", "ใช่", "บ้านจัดสรร"),
    ("Status", "สถานะโครงการ", "", "ข้อความ (รหัส)", "", "เปิดขาย, ขายหมด, ชะลอการขาย, ยังไม่เปิดขาย", "ใช่", "ทั้งสอง"),
    ("Remark", "หมายเหตุ", "ต้องไม่ขัดกับสถานะ", "ข้อความ", "", "", "ไม่", "ทั้งสอง"),
    ("Open_Date", "วันเปิดขายครั้งแรก", "วันที่จริง (ค.ศ.) ไม่ใช่ข้อความ", "วันที่", "", "dd/mm/yyyy (ค.ศ.)", "ใช่", "ทั้งสอง"),
    ("Plan_Units", "หน่วยในผัง", "ต้องเท่ากับผลรวมหน่วยทุกประเภท (หรือทุกอาคาร)", "จำนวนเต็ม", "หน่วย", "≥ 0", "ใช่", "ทั้งสอง"),
    ("Total_Units", "หน่วยทั้งหมด", "= ยังไม่สร้าง + กำลังสร้าง + สร้างเสร็จ = ขายได้สะสม + เหลือขาย", "จำนวนเต็ม", "หน่วย", "≥ 0", "ใช่", "ทั้งสอง"),
    ("Unbuilt", "หน่วยยังไม่ก่อสร้าง", "", "จำนวนเต็ม", "หน่วย", "≥ 0", "ใช่", "ทั้งสอง"),
    ("Under_Construction", "หน่วยกำลังก่อสร้าง", "", "จำนวนเต็ม", "หน่วย", "≥ 0", "ใช่", "ทั้งสอง"),
    ("Finished", "หน่วยก่อสร้างแล้วเสร็จ", "", "จำนวนเต็ม", "หน่วย", "≥ 0", "ใช่", "ทั้งสอง"),
    ("Sold_Total", "ขายได้สะสม", "โครงการเปิดใหม่ในรอบ = ขายได้ใหม่; โครงการเก่า > ขายได้ใหม่", "จำนวนเต็ม", "หน่วย", "≥ 0", "ใช่", "ทั้งสอง"),
    ("Sold_New", "ขายได้ใหม่ในรอบ", "", "จำนวนเต็ม", "หน่วย", "≥ 0", "ใช่", "ทั้งสอง"),
    ("Remaining", "หน่วยเหลือขาย", "ขายหมด < 6; เปิดขาย ≥ 6", "จำนวนเต็ม", "หน่วย", "≥ 0", "ใช่", "ทั้งสอง"),
    ("Transferred", "หน่วยโอนกรรมสิทธิ์", "≤ สร้างเสร็จ (ยกเว้นที่ดินเปล่า) และ ≤ ขายได้สะสม; ห้องชุดตรวจรายอาคาร", "จำนวนเต็ม", "หน่วย", "≥ 0", "ใช่", "ทั้งสอง"),
    ("New_Start", "เริ่มสร้างใหม่ในรอบ", "≤ กำลังสร้าง + สร้างเสร็จ", "จำนวนเต็ม", "หน่วย", "≥ 0", "ใช่", "ทั้งสอง"),
    ("New_Finish", "สร้างเสร็จใหม่ในรอบ", "≤ สร้างเสร็จ", "จำนวนเต็ม", "หน่วย", "≥ 0", "ใช่", "ทั้งสอง"),
    ("Build_Start", "วันเริ่มก่อสร้าง", "ต้องไม่อยู่หลังช่วงสำรวจ", "วันที่", "", "dd/mm/yyyy", "ถ้ามีการก่อสร้าง", "ทั้งสอง"),
    ("Build_Finish", "วันก่อสร้างแล้วเสร็จ (ล่าสุด)", "ต้องไม่อยู่หลังช่วงสำรวจ", "วันที่", "", "dd/mm/yyyy", "ถ้ามีหน่วยสร้างเสร็จ", "ทั้งสอง"),
    ("Land_Sqwah", "เนื้อที่ดิน", "บ้านเดี่ยว > 50, บ้านแฝด ≥ 35, ทาวน์เฮาส์ ≥ 16", "ตัวเลข", "ตารางวา", "", "ใช่", "บ้านจัดสรร"),
    ("Usable_Area_Sqm", "พื้นที่ใช้สอย", "", "ตัวเลข", "ตารางเมตร", "ตามตาราง Type_Ranges", "ใช่ (ยกเว้นที่ดินเปล่า)", "บ้านจัดสรร"),
    ("Frontage_m", "หน้ากว้าง", "", "ตัวเลข", "เมตร", "ตามตาราง Type_Ranges", "ใช่ (ยกเว้นที่ดินเปล่า)", "บ้านจัดสรร"),
    ("Floors", "จำนวนชั้น", "", "จำนวนเต็ม", "ชั้น", "", "ใช่", "ทั้งสอง"),
    ("Height_m", "ความสูงอาคาร", "ความสูงต่อชั้นประมาณ 2.6–4.5 ม.", "ตัวเลข", "เมตร", "", "ใช่", "อาคารชุด"),
    ("Unit_Size_Sqm", "ขนาดห้องชุดเฉลี่ย", "", "ตัวเลข", "ตารางเมตร", "22–150", "ใช่", "อาคารชุด"),
    ("Price", "ราคาขาย (เฉลี่ยต่อหน่วย)", "หน่วยเป็นบาท ไม่ใช่ล้านบาท; ที่ดินเปล่า = ราคาแปลงเฉลี่ย", "ตัวเลข", "บาท", "ตามตาราง Type_Ranges", "ใช่", "ทั้งสอง"),
    ("Price_per_Sqm", "ราคาต่อตารางเมตร", "≈ ราคา ÷ พื้นที่ใช้สอย (คลาดได้ไม่เกิน 5%)", "ตัวเลข", "บาท/ตร.ม.", "", "ใช่ (ยกเว้นที่ดินเปล่า)", "ทั้งสอง"),
    ("Latitude", "ละติจูด", "ต้องอยู่ในพื้นที่สำรวจ", "ตัวเลข", "องศา", "13.45–14.15", "ใช่", "ทั้งสอง"),
    ("Longitude", "ลองจิจูด", "ต้องอยู่ในพื้นที่สำรวจ", "ตัวเลข", "องศา", "100.25–100.95", "ใช่", "ทั้งสอง"),
]
dd = pd.DataFrame(DD, columns=["Column", "Thai_Name", "Meaning_and_Rule", "Type", "Unit", "Allowed_Values_Format", "Required", "Applies_To"])
dd.to_excel(DATA / "practice" / "data_dictionary.xlsx", sheet_name="Data_Dictionary", index=False)

# ----------------------------------------------------------------------------- 3. OCR forms (printed, scanned look)
truth = pd.read_csv(TRAINER / "ocr_forms_truth.csv", dtype={"Questionnaire_No": str})
FONT = "/Users/vetitk/Library/Fonts/THSarabunNew.ttf"
FONT_B = "/Users/vetitk/Library/Fonts/THSarabunNew Bold.ttf"
THAI_DIGITS = str.maketrans("0123456789", "๐๑๒๓๔๕๖๗๘๙")
(DATA / "ocr_forms").mkdir(exist_ok=True)
for k, r in truth.iterrows():
    img = Image.new("RGB", (1240, 1000), "white")
    d = ImageDraw.Draw(img)
    fb, f, fs = ImageFont.truetype(FONT_B, 46), ImageFont.truetype(FONT, 40), ImageFont.truetype(FONT, 30)
    d.text((60, 40), "แบบสอบถามโครงการบ้านจัดสรร  ครึ่งปีแรก 2569", font=fb, fill="black")
    d.text((60, 100), "(ตัวอย่างสำหรับฝึกอบรม ข้อมูลสมมติ)", font=fs, fill="black")
    thai = k % 2 == 1          # every other form writes numbers in Thai digits
    num = (lambda v: f"{v:,}".translate(THAI_DIGITS)) if thai else (lambda v: f"{v:,}")
    fields = [("เลขที่แบบสอบถาม", r["Questionnaire_No"].translate(THAI_DIGITS) if thai else r["Questionnaire_No"]),
              ("ชื่อโครงการ", r["Project_Name"]), ("ประเภทบ้าน", r["House_Type"]),
              ("จำนวนหน่วยทั้งหมด", num(int(r["Total_Units"])) + " หน่วย"),
              ("ขายได้สะสม", num(int(r["Sold_Total"])) + " หน่วย"),
              ("เหลือขาย", num(int(r["Remaining"])) + " หน่วย"),
              ("ราคาเฉลี่ย", num(int(r["Price"])) + " บาท")]
    y = 190
    for label, val in fields:
        d.rectangle((50, y - 10, 1190, y + 70), outline="black", width=2)
        d.text((70, y), f"{label} :", font=f, fill="black")
        d.text((470, y), str(val), font=f, fill=(20, 20, 90))
        y += 95
    d.text((60, y + 40), "ลงชื่อผู้สำรวจ ................................", font=fs, fill="black")
    img = img.rotate(R.uniform(-1.2, 1.2), expand=False, fillcolor="white").filter(ImageFilter.GaussianBlur(0.6))
    px = img.load()
    for _ in range(4000):     # specks, like a photocopy
        x, yy = R.randrange(img.width), R.randrange(img.height)
        px[x, yy] = (110, 110, 110)
    img.save(DATA / "ocr_forms" / r["Form_File"])

# ----------------------------------------------------------------------------- 4. Day 1 Excel reference workbook (formulas live in Excel)
src = load_workbook(DATA / "practice" / "housing_round_current_2569H1.xlsx")["Housing"]
ref = pd.read_excel(DATA / "practice" / "reference_tables.xlsx", sheet_name="Type_Ranges")
wb = Workbook()
ws = wb.active
ws.title = "Data"
for row in src.iter_rows(values_only=True):
    ws.append(list(row))
for row in src.iter_rows(min_row=2):
    for cell in row:
        if cell.number_format == "dd/mm/yyyy":
            ws.cell(row=cell.row, column=cell.column).number_format = "dd/mm/yyyy"
head = {ws.cell(1, c).value: get_column_letter(c) for c in range(1, ws.max_column + 1)}
n = ws.max_row
L = lambda name: head[name]

st = wb.create_sheet("Settings")
st.append(["Name", "Value", "Note"])
import datetime as dt
for name, val, note in [("SURVEY_START", dt.date(2026, 1, 1), "วันเริ่มช่วงสำรวจ"), ("SURVEY_END", dt.date(2026, 6, 30), "วันสิ้นสุดช่วงสำรวจ"),
                        ("SOLD_OUT_LIMIT", 6, "เกณฑ์ขายหมด (เหลือขายน้อยกว่า)")]:
    st.append([name, val, note])
st["B2"].number_format = st["B3"].number_format = "dd/mm/yyyy"
for i, name in enumerate(["SURVEY_START", "SURVEY_END", "SOLD_OUT_LIMIT"], start=2):
    wb.defined_names[name] = DefinedName(name, attr_text=f"Settings!$B${i}")

ty = wb.create_sheet("Types")
ty.append(list(ref.columns))
for r in ref.itertuples(index=False):
    ty.append([None if pd.isna(v) else v for v in r])
lk = wb.create_sheet("Lookups")
lk.append(["Status", "House_Type"])
for a, b in zip(["เปิดขาย", "ขายหมด", "ชะลอการขาย", "ยังไม่เปิดขาย", None], ["บ้านเดี่ยว", "บ้านแฝด", "ทาวน์เฮาส์", "อาคารพาณิชย์", "ที่ดินเปล่า"]):
    lk.append([a, b])

price, land, typ, status, rem = L("Price"), L("Land_Sqwah"), L("House_Type"), L("Status"), L("Remaining")
tot, ub, uc, fin, sold, sn = L("Total_Units"), L("Unbuilt"), L("Under_Construction"), L("Finished"), L("Sold_Total"), L("Sold_New")
od = L("Open_Date")
req = [L(c) for c in ("Project_Name", "House_Type", "Status", "Open_Date", "Total_Units", "Price")]
checks = [
    ("chk_blank", "ข้อมูลสำคัญว่าง", lambda r: "=IF(" + "+".join(f'(${c}{r}="")' for c in req) + ">0,1,0)"),
    ("chk_text_number", "ราคาเป็นข้อความ", lambda r: f"=IF(ISTEXT(${price}{r}),1,0)"),
    ("chk_million_baht", "ราคาเป็นล้านบาท", lambda r: f'=IF(AND(ISNUMBER(${price}{r}),${price}{r}>0,${price}{r}<1000),1,0)'),
    ("chk_date", "วันเปิดขายไม่ใช่วันที่ (หรือเป็นปี พ.ศ.)", lambda r: f'=IF(${od}{r}="",0,IF(ISNUMBER(${od}{r}),IF(YEAR(${od}{r})>2400,1,0),1))'),
    ("chk_land_unit", "เนื้อที่ดินน่าจะเป็น ตร.ม.", lambda r: f'=IFERROR(IF(AND(${land}{r}>_xlfn.XLOOKUP(${typ}{r},Types!$A:$A,Types!$L:$L),${land}{r}/4<=_xlfn.XLOOKUP(${typ}{r},Types!$A:$A,Types!$L:$L)),1,0),0)'),
    ("chk_sum_parts", "หน่วยทั้งหมด ≠ ยังไม่สร้าง+กำลังสร้าง+เสร็จ", lambda r: f"=IF(${tot}{r}<>${ub}{r}+${uc}{r}+${fin}{r},1,0)"),
    ("chk_sum_sold", "หน่วยทั้งหมด ≠ ขายได้+เหลือขาย", lambda r: f"=IF(${tot}{r}<>${sold}{r}+${rem}{r},1,0)"),
    ("chk_soldout", "ขายหมดแต่เหลือ ≥ 6", lambda r: f'=IF(AND(${status}{r}="ขายหมด",${rem}{r}>=SOLD_OUT_LIMIT),1,0)'),
    ("chk_selling", "เปิดขายแต่เหลือ < 6", lambda r: f'=IF(AND(${status}{r}="เปิดขาย",${rem}{r}<SOLD_OUT_LIMIT),1,0)'),
    ("chk_future_sales", "ยังไม่เปิดขายแต่มียอดขาย", lambda r: f'=IF(AND(${status}{r}="ยังไม่เปิดขาย",${sold}{r}>0),1,0)'),
    ("chk_land_min", "เนื้อที่ดินต่ำกว่าเกณฑ์", lambda r: f'=_xlfn.IFS(${typ}{r}="บ้านเดี่ยว",--(${land}{r}<=50),${typ}{r}="บ้านแฝด",--(${land}{r}<35),${typ}{r}="ทาวน์เฮาส์",--(${land}{r}<16),TRUE,0)'),
    ("chk_dup", "ชื่อ+ตำบล+ประเภทซ้ำ", lambda r: f'=IF(COUNTIFS(${L("Project_Name")}:${L("Project_Name")},${L("Project_Name")}{r},${L("Subdistrict")}:${L("Subdistrict")},${L("Subdistrict")}{r},${typ}:${typ},${typ}{r})>1,1,0)'),
]
start_col = ws.max_column + 1
for j, (name, desc, f) in enumerate(checks):
    col = start_col + j
    ws.cell(1, col, name).comment = None
    for r in range(2, n + 1):
        ws.cell(r, col, f(r))
total_col = start_col + len(checks)
ws.cell(1, total_col, "total_problems")
fc, lc = get_column_letter(start_col), get_column_letter(total_col - 1)
for r in range(2, n + 1):
    ws.cell(r, total_col, f"=SUM({fc}{r}:{lc}{r})")
tc = get_column_letter(total_col)
for c in range(1, total_col + 1):
    cell = ws.cell(1, c)
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor="C00000" if c >= start_col else "1F4E78")
ws.freeze_panes = "H2"
ws.conditional_formatting.add(f"A2:{tc}{n}", FormulaRule(formula=[f"${tc}2>0"], fill=PatternFill("solid", fgColor="FFE699")))
dv1 = DataValidation(type="list", formula1="=Lookups!$A$2:$A$5", allow_blank=False, showErrorMessage=True,
                     errorTitle="สถานะไม่ถูกต้อง", error="เลือกจากรายการเท่านั้น")
dv2 = DataValidation(type="list", formula1="=Lookups!$B$2:$B$6", allow_blank=False, showErrorMessage=True,
                     errorTitle="ประเภทบ้านไม่ถูกต้อง", error="เลือกจากรายการเท่านั้น")
dv3 = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0", showErrorMessage=True,
                     errorTitle="จำนวนหน่วย", error="ต้องเป็นจำนวนเต็มตั้งแต่ 0")
ws.add_data_validation(dv1); ws.add_data_validation(dv2); ws.add_data_validation(dv3)
dv1.add(f"{status}2:{status}{n}"); dv2.add(f"{typ}2:{typ}{n}"); dv3.add(f"{tot}2:{rem}{n}")

sm = wb.create_sheet("Summary", 1)
sm.append(["ตรวจ", "คำอธิบาย", "จำนวนแถวที่ไม่ผ่าน"])
for j, (name, desc, _) in enumerate(checks):
    col = get_column_letter(start_col + j)
    sm.append([name, desc, f"=SUM(Data!{col}2:{col}{n})"])
sm.append(["", "แถวที่มีปัญหาอย่างน้อย 1 ข้อ", f'=COUNTIF(Data!{tc}2:{tc}{n},">0")'])
sm.append([])
sm.append(["จังหวัด", "", "แถวที่มีปัญหา (แทน PivotTable)"])
for p in ["กรุงเทพมหานคร", "สมุทรปราการ", "นนทบุรี", "ปทุมธานี"]:
    sm.append([p, "", f'=COUNTIFS(Data!${L("Province")}$2:${L("Province")}${n},A{sm.max_row + 1},Data!${tc}$2:${tc}${n},">0")'])
for c in sm[1]:
    c.font = Font(bold=True, color="FFFFFF"); c.fill = HEAD
sm.column_dimensions["A"].width = 22; sm.column_dimensions["B"].width = 44; sm.column_dimensions["C"].width = 24
wb.save(TRAINER / "Day1_Excel_QC_reference.xlsx")
print("extras written")
