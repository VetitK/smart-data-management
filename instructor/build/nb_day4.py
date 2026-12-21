import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import ai_lab
import qc_pipeline as qc
from nb_ai_lab import ANSWER, TrainerOnly, add_ai_lab
from nb_common import NB, ROOT, SETUP

n = NB()
n.md("""
# วันที่ 4 · หมวดวิชาที่ 4
## การประยุกต์ใช้ OCR และการพัฒนากระบวนการตรวจสอบคุณภาพข้อมูลอสังหาริมทรัพย์แบบครบวงจร

> **Notebook อ้างอิงสำหรับวิทยากร** · ส่วน OCR เป็น **การสาธิตบนเครื่องวิทยากรเท่านั้น** (ต้องมี Tesseract + ภาษาไทย) ผู้เรียนไม่ต้องติดตั้งอะไรเพิ่ม

| เวลา | หัวข้อ (ตามเอกสารหลักสูตร) | ส่วนใน notebook |
|---|---|---|
| 08.00–08.30 | ลงทะเบียน | – |
| 08.30–10.30 | การประยุกต์ใช้ OCR และการตรวจสอบข้อมูลจากเอกสารประกอบ · แปลงข้อมูลจากแบบสอบถาม | ช่วงที่ 1 (+ แล็บ AI vs เขียนเอง 35 นาที · พิกัด GPS เสริม) |
| 10.30–12.00 | ออกแบบโครงงาน · กำหนดโจทย์และเลือกกฎ QC | ช่วงที่ 2 |
| 13.00–14.30 | ฝึกปฏิบัติระบบตรวจสอบแบบครบวงจร · บูรณาการ Excel, Python และกฎ QC เพื่อจัดทำรายงาน | ช่วงที่ 3 |
| 14.30–16.00 | นำเสนอผลงานกลุ่มและประเมินผลการฝึกอบรม | ช่วงที่ 4 (+ แบบทดสอบหลังอบรม) |
| 16.00–16.30 | พิธีรับมอบวุฒิบัตร | – |

**ผลผลิต (ตามเอกสาร):** ผลการทดลองใช้ OCR · โครงงานกลุ่ม · ชุดคำสั่งตรวจแบบครบวงจร · รายงาน QC และผลงานนำเสนอ
**เกณฑ์ผ่าน (ตามเอกสาร):** เข้าอบรม ≥ 80% และผลประเมินหลังอบรม ≥ 70%
""")
n.code(SETUP + """
sys.path.insert(0, ".")
import qc_pipeline as qc
import re
from IPython.display import Image as ShowImage, display

ref = qc.load_reference(DATA / "practice")
raw = pd.read_excel(DATA / "practice" / "housing_round_current_2569H1.xlsx")
prev = pd.read_excel(DATA / "practice" / "housing_round_previous_2568H2.xlsx")
condo_raw = pd.read_excel(DATA / "practice" / "condo_round_current_2569H1.xlsx")
condo_prev = pd.read_excel(DATA / "practice" / "condo_round_previous_2568H2.xlsx")
new_launch = pd.read_excel(DATA / "practice" / "new_launch_db_2569H1.xlsx")
""")

# ---------------------------------------------------------------- block 1
n.md("""
---
## ช่วงที่ 1 (08.30–10.30) · OCR กับแบบสอบถามกระดาษ

**OCR คืออะไร:** โปรแกรมที่เปลี่ยนรูปภาพของตัวอักษรเป็นข้อความ
- ตัวพิมพ์อ่านได้ดีกว่าลายมือมาก · ที่สับสนบ่อย: ตัว O กับเลข 0, ตัวอักษรไทยที่หน้าตาคล้ายกัน, **เลขไทย**
- **ความเป็นส่วนตัว:** แบบสอบถามอยู่ในเครื่องของหน่วยงานเท่านั้น ห้ามอัปโหลดขึ้นบริการออนไลน์โดยไม่ได้รับอนุญาต (Tesseract ทำงานในเครื่อง ไม่ส่งข้อมูลออก)
- **ผลจาก OCR เป็นแค่คำแนะนำเสมอ** คนต้องตรวจ

ภาพในโฟลเดอร์ `data/ocr_forms/` เป็นแบบสอบถามสมมติ 6 ใบ ใบเลขคู่เขียนตัวเลขเป็น **เลขไทย** (ใบที่ 2, 4, 6)

> วิทยากร: **ตั้งใจโชว์ผลที่แย่ก่อน** ความเชื่อใจเกิดขึ้นเมื่อผู้เรียนเห็นว่าเครื่องมือพลาดตรงไหน
""")
n.code("""
FORMS = sorted((DATA / "ocr_forms").glob("form_*.png"))
display(ShowImage(filename=str(FORMS[1]), width=650))
""")
n.code("""
import pytesseract                      # ต้องมีโปรแกรม Tesseract และข้อมูลภาษาไทย (tha) บนเครื่องวิทยากร
from PIL import Image, ImageOps

# ลองแบบง่ายที่สุด: อ่านทั้งหน้า
print(pytesseract.image_to_string(Image.open(FORMS[1]), lang="tha+eng"))
""")
n.md("""
ผลแย่มาก: กรอบตารางทำให้ OCR สับสน อ่านได้แค่หัวกระดาษ

**วิธีแก้: อ่านเป็นช่อง (zone OCR)** แบบสอบถามมีรูปแบบตายตัว เรารู้ว่าแต่ละช่องอยู่ตรงไหน จึงตัดภาพเฉพาะช่องคำตอบ ทำภาพให้ขาวดำชัด แล้วให้ OCR อ่านทีละบรรทัด (`--psm 7`)
""")
n.code("""
FIELDS = ["Questionnaire_No", "Project_Name", "House_Type", "Total_Units", "Sold_Total", "Remaining", "Price"]
TOP, STEP = 190, 95                      # ตำแหน่งช่องแรก และระยะห่างระหว่างช่อง (พิกเซล) วัดจากแบบฟอร์ม

def read_form(path):
    img = Image.open(path).convert("L")
    out = {"Form_File": path.name}
    for k, field in enumerate(FIELDS):
        y = TOP + STEP * k
        box = img.crop((455, y - 5, 1100, y + 62))                 # เฉพาะช่องคำตอบ
        box = box.point(lambda p: 255 if p > 170 else 0)           # ขาวดำ ตัดจุดสกปรก
        box = ImageOps.expand(box, border=20, fill=255)
        out[field] = pytesseract.image_to_string(box, lang="tha+eng", config="--psm 7").strip()
    return out

ocr_raw = pd.DataFrame([read_form(p) for p in FORMS])
ocr_raw
""")
# ---------------------------------------------------------------- AI vs hand-written lab (OCR text)
LAB_FIELDS = ["Total_Units", "Price"]
LAB_SETUP = """
import ai_lab                                                       # ตัวช่วยของแล็บนี้ (instructor/ai_lab.py)
df = pd.read_csv(DATA / "ocr_forms" / "ocr_text.csv", dtype=str)    # ข้อความที่ OCR อ่านได้ (บันทึกไว้ ใช้ได้แม้เครื่องไม่มี Tesseract)
if "ocr_raw" in globals():                                          # เครื่องวิทยากร: ไฟล์นี้ตรงกับผล OCR ด้านบนไหม
    print("ตรงกับผล OCR ด้านบน:", df.fillna("").astype(str).equals(ocr_raw.fillna("").astype(str)))
my_result, result = None, None                                      # ✍️ คำตอบเขียนเอง · 🤖 คำตอบจาก AI
df[["Form_File", "Total_Units", "Price"]]
"""
LAB_PROMPT = """
ai_lab.make_prompt(
    task="ดึงจำนวนหน่วยทั้งหมดและราคาจากข้อความที่ OCR อ่านได้ ให้เป็นตัวเลข โดยแปลงเลขไทยเป็นเลขอารบิก",
    columns=["Form_File", "Total_Units", "Price"],
    notes=["ทุกคอลัมน์เป็นข้อความ (str) · 1 แถว = แบบสอบถาม 1 ใบ",
           "Total_Units = ข้อความจากช่อง 'จำนวนหน่วยทั้งหมด' ตัวเลขตามด้วยคำว่า หน่วย",
           "Price = ข้อความจากช่อง 'ราคา' ตัวเลขมีจุลภาค (,) ตามด้วยคำว่า บาท",
           "บางใบเขียนด้วยเลขไทย (๐–๙) บางใบเลขอารบิก บางช่องปนกัน",
           "OCR มีตัวอักษรขยะปนหน้า/หลัง และอาจอ่านคำว่า หน่วย/บาท ผิด",
           "ถ้าอ่านตัวเลขไม่ได้แน่ชัด ให้เป็นค่าว่าง (None) ห้ามเดา"],
    output="ตารางใหม่ 3 คอลัมน์ Form_File, Total_Units, Price โดย Total_Units และ Price เป็นตัวเลข",
    examples="\\n".join(["Form_File | Total_Units | Price",
                         "form_A.png | ๑๒๓ หน่วย  . | ๓,๙๕๐,๐๐๐ บาท",
                         "form_B.png | 88 หน่วย | 2,790,000 บาท   ;"]),
    df=df,
)
"""
LAB_HAND = """
# ✍️ แล็บ · เขียนเอง
THAI = str.maketrans(«"๐๑๒๓๔๕๖๗๘๙"», «"0123456789"»)          # 💡 ตารางแปลง เลขไทย → เลขอารบิก

def read_number(text, unit):
    s = str(text).translate(THAI).replace(«","», "")           # 1) แปลงเลขไทย  2) ตัดจุลภาค
    m = re.search(r"(\\d+)\\s*" + unit, s)                        # 3) ตัวเลขที่อยู่หน้าคำว่า หน่วย / บาท
    return int(m.group(1)) if m else None                       # อ่านไม่ได้ → ว่าง (ไม่เดา)

my_result = pd.DataFrame({"Form_File": df["Form_File"],
                          "Total_Units": df["Total_Units"].apply(read_number, unit=«"หน่วย"»),
                          "Price": df["Price"].apply(read_number, unit=«"บาท"»)})
my_result
"""
LAB_AI = """
# 🧑‍🏫 ตัวอย่างคำตอบแบบที่ AI มักให้ (ตัวอย่างประกอบการสอน) · ให้ผู้เรียนหาจุดผิดก่อนรัน cell ตรวจ
result = df[["Form_File"]].copy()
for col in ["Total_Units", "Price"]:
    number = df[col].str.extract(r"(\\d+)")[0]                  # ตัวเลขชุดแรกในข้อความ
    result[col] = pd.to_numeric(number, errors="coerce")
result
"""
LAB_CHECK = """
truth = pd.read_csv("answer_keys/ocr_forms_truth.csv")          # คำตอบที่เชื่อถือได้ = ค่าบนกระดาษจริง (ไฟล์ผู้สอน)
ai_lab.check_answer(my_result, truth, "✍️ เขียนเอง", id_col="Form_File", fields=["Total_Units", "Price"])
ai_lab.check_answer(result, truth, "🤖 AI", id_col="Form_File", fields=["Total_Units", "Price"])
"""


def lab_facts():
    """Run the lab cells' own code on the saved OCR text, so every number in the lab text comes from that code."""
    import re
    import pandas as pd
    df = pd.read_csv(ROOT / "data" / "ocr_forms" / "ocr_text.csv", dtype=str)
    truth = pd.read_csv(ROOT / "instructor" / "answer_keys" / "ocr_forms_truth.csv")
    ns = {"df": df, "pd": pd, "re": re}
    exec(ANSWER.sub(r"\1", LAB_HAND), ns)
    exec(LAB_AI, ns)
    hand = ai_lab.compare(ns["my_result"], truth, id_col="Form_File", fields=LAB_FIELDS)
    ai = ai_lab.compare(ns["result"], truth, id_col="Form_File", fields=LAB_FIELDS)
    assert hand["kind"] == ai["kind"] == "cells", (hand, ai)
    hand_wrong = {k for k, _, _ in hand["wrong"]}
    # the hand-written code is right: what it still gets wrong is what OCR misread on the image
    assert hand_wrong == {("form_002.png", "Price"), ("form_004.png", "Price"),
                          ("form_006.png", "Total_Units"), ("form_006.png", "Price")}, hand_wrong
    f6 = df.set_index("Form_File").loc["form_006.png", "Total_Units"]
    t6 = int(truth.set_index("Form_File").loc["form_006.png", "Total_Units"])
    blank = sum(g is None for _, g, _ in hand["wrong"])
    ai_price_4 = sorted(ns["result"].loc[ns["result"]["Price"] < 10, "Form_File"])
    return {"cells": hand["n_cells"], "hand_wrong": len(hand["wrong"]), "hand_blank": blank,
            "ai_wrong": len(ai["wrong"]), "f6_text": f6.split()[0], "f6_truth": t6,
            "ai_tiny_price": len(ai_price_4), "ai_nan_units": int(ns["result"]["Total_Units"].isna().sum())}


L = lab_facts()

add_ai_lab(
    TrainerOnly(n),
    heading="### 🤖 แล็บ: AI vs เขียนเอง · ดึงตัวเลขจากข้อความ OCR (09.15–09.50)",
    task="เขียนโค้ดดึงจำนวนหน่วยทั้งหมดและราคาจากข้อความที่ OCR อ่านได้ แปลงเลขไทยเป็นเลขอารบิก",
    shape="ตาราง 1 แถวต่อแบบสอบถาม 1 ใบ คอลัมน์ `Form_File`, `Total_Units`, `Price` (ตัวเลข · อ่านไม่ได้ = ว่าง)",
    setup=LAB_SETUP, prompt=LAB_PROMPT, hand=LAB_HAND,
    hand_intro="3 ขั้น: แปลงเลขไทยด้วย `str.maketrans` · ตัดจุลภาค · หาตัวเลขที่อยู่หน้าคำว่า หน่วย/บาท ด้วย `re.search` · ช่อง 💡 คือจุดที่ผู้เรียนต้องคิดเอง",
    ai_example=LAB_AI,
    ai_intro=(f"ใช้ \"ตัวเลขชุดแรก\" ของข้อความ → ราคา `4,680,000` ได้แค่ **4** (หยุดที่จุลภาค) และ `pd.to_numeric` อ่านเลขไทยไม่ได้ → ว่าง "
              f"ไม่ตรงกับกระดาษ {L['ai_wrong']} จาก {L['cells']} ช่อง ไม่มี error เตือนเลย"),
    check=LAB_CHECK,
    after_check=f"""
**อ่านผล:** โค้ดเขียนเองที่ถูกต้อง ก็ยังไม่ตรงกับกระดาษ {L['hand_wrong']} ช่อง เพราะ **OCR อ่านภาพผิดเอง**
เช่น ใบที่ 6 ช่องจำนวนหน่วย OCR อ่านได้ `{L['f6_text']}` แต่บนกระดาษคือ {L['f6_truth']} · อีก {L['hand_blank']} ช่องโค้ดตอบว่า "ว่าง" เพราะ OCR อ่านคำว่า บาท ไม่ออก (และตัวเลขในช่องนั้นก็อ่านผิดด้วย)
→ โค้ดแก้ภาพที่อ่านผิดไม่ได้ ต้องให้คนเปิดภาพใน `data/ocr_forms/` ตัดสิน · คำตอบ "ว่าง" คือโค้ดบอกว่าไม่แน่ใจ ซึ่งปลอดภัยกว่าเดาตัวเลขผิด
""",
    questions="""
    1. AI จัดการเลขไทยและจุลภาคอย่างไร ราคาที่ได้สมเหตุสมผลไหม (บ้านราคา 4 บาท?)
    2. ช่องไหนที่ทั้งสองวิธีไม่ตรงเหมือนกัน เปิดภาพใน `data/ocr_forms/` ดูว่าใครผิด: โค้ด หรือ OCR
    3. ตอบ "ว่าง" กับตอบตัวเลขที่ผิด แบบไหนอันตรายกว่าเมื่ออยู่ในรายงาน
    4. งานแบบสอบถามกระดาษ ส่งอะไรให้ AI ได้ อะไรห้ามส่ง (ภาพแบบสอบถามจริงและข้อความ OCR จริง = ข้อมูลลูกค้า)
    """,
    note=f"""
    **เวลา 35 นาที (09.15–09.50 หลังสาธิต OCR):** 5 โจทย์ + กติกา · 10 เขียนเอง · 10 ถาม AI · 5 ตรวจ · 5 คุย · แล้วใช้ cell "เปลี่ยนข้อความเป็นฟิลด์" ถัดไปเป็นเฉลย
    - แล็บใช้ข้อความ OCR ที่บันทึกไว้ใน `data/ocr_forms/ocr_text.csv` (ผลของ `read_form` ด้านบน) เครื่องผู้เรียนจึงไม่ต้องมี Tesseract
    - คำตอบที่เชื่อถือได้: ค่าบนกระดาษใน `instructor/answer_keys/ocr_forms_truth.csv` · โค้ดที่ถูกต้องยังต่าง {L['hand_wrong']} จาก {L['cells']} ช่อง (OCR อ่านผิด) · ตัวอย่าง AI ต่าง {L['ai_wrong']} ช่อง
    - ข้อผิดพลาดที่ AI มักทำกับโจทย์นี้:
      - ไม่แปลงเลขไทย: `pd.to_numeric("๑๒๑")` ได้ค่าว่าง (ตัวอย่างใน cell ผู้สอน: จำนวนหน่วยว่าง {L['ai_nan_units']} ใบ) · ระวัง `int("๑๒๑")` ของ Python แปลงได้ จึงอาจดูเหมือนถูกในบางโค้ด
      - ไม่ตัดจุลภาค: ได้ตัวเลขก่อนจุลภาคแรก (ราคา 3–4 บาท {L['ai_tiny_price']} ใบ)
      - หยิบผิดตัว: ตัวเลขชุดแรกหรือชุดสุดท้ายของบรรทัด แทนตัวเลขหน้าคำว่า หน่วย/บาท · หรือเอาตัวเลขทุกตัวในบรรทัดมาต่อกัน
      - เดาค่าเมื่ออ่านไม่ออก (เช่น ใส่ 0) แทนการเว้นว่างให้คนตรวจ
    - **ไม่มีอินเทอร์เน็ต:** ฉาย cell "ตัวอย่างคำตอบแบบที่ AI มักให้" ให้ผู้เรียนหาจุดผิดก่อน แล้วรัน cell ตรวจ (ตัวอย่างนี้แต่งขึ้นเพื่อการสอน อย่าบอกว่ามาจาก AI ตัวใด)
    - **เตรียมล่วงหน้า:** Wi-Fi · ผู้เรียนล็อกอินแชต AI แบบฟรีไว้ก่อน · โปรเจกเตอร์ · ไฟล์ `data/ocr_forms/` (ภาพ + ocr_text.csv) บนเครื่องผู้เรียน · ย้ำว่าห้ามอัปโหลดภาพแบบสอบถามจริงเข้า AI
    """,
    extra_no=" · ข้อความ OCR จริงจากแบบสอบถาม",
)
n.md("""
### เปลี่ยนข้อความเป็นฟิลด์
- เลขไทย → เลขอารบิก: `str.maketrans("๐๑๒๓๔๕๖๗๘๙", "0123456789")`
- ดึงตัวเลขที่อยู่หน้าคำว่า หน่วย/บาท ด้วย pattern ง่าย ๆ
- อ่านไม่ได้ → ว่าง (NaN) แล้ว **ติดธงให้คนเปิดกระดาษดู**
""")
n.code("""
THAI_DIGITS = str.maketrans("๐๑๒๓๔๕๖๗๘๙", "0123456789")

def to_number(text):
    s = str(text).translate(THAI_DIGITS).replace(",", "")
    m = re.search(r"(\\d+)\\s*(หน่วย|บาท|$)", s)
    return int(m.group(1)) if m else None

def to_questionnaire(text):
    m = re.search(r"(\\d{2})-(\\d{4})", str(text).translate(THAI_DIGITS))
    return f"{m.group(1)}-{m.group(2)}" if m else None

ocr = ocr_raw.copy()
ocr["Questionnaire_No"] = ocr_raw["Questionnaire_No"].apply(to_questionnaire)
for col in ["Total_Units", "Sold_Total", "Remaining", "Price"]:
    ocr[col] = ocr_raw[col].apply(to_number)
ocr["Project_Name"] = ocr_raw["Project_Name"].str.replace(r"[^\\u0E00-\\u0E7F A-Za-z]", "", regex=True).str.strip()
ocr
""")
n.md("""
### กระทบยอดกับไฟล์อิเล็กทรอนิกส์
1. จับคู่ด้วยเลขแบบสอบถาม (เหมือน merge ในวันที่ 3) · ถ้าอ่านเลขไม่ออก ใช้ชื่อโครงการที่คล้ายที่สุดช่วย
2. เทียบตัวเลขทีละช่อง → ไม่ตรง = ติดธง
3. เก็บชื่อไฟล์ภาพไว้เสมอ คนจะได้เปิดกระดาษต้นฉบับตัดสิน
""")
n.code("""
from rapidfuzz import process, fuzz

elec = qc.clean(raw)
names = elec["Project_Name_clean"].dropna().unique().tolist()

def match_row(r):
    # เลขแบบสอบถามก่อน (ตรวจกับชื่อโครงการ) ถ้าไม่ได้ ใช้ชื่อที่คล้ายที่สุด
    name = re.sub(r"\\s+", " ", str(r["Project_Name"]))
    proj = elec[elec["Questionnaire_No"] == r["Questionnaire_No"]]
    if len(proj) and fuzz.partial_ratio(str(proj["Project_Name_clean"].iloc[0]), name) < 85:
        proj = proj.iloc[0:0]                                   # เลขที่อ่านได้ไม่ตรงกับชื่อ -> ไม่เชื่อเลขนั้น
    if len(proj) == 0:
        best = process.extractOne(name, names, scorer=fuzz.partial_ratio)
        if best and best[1] >= 85:
            proj = elec[elec["Project_Name_clean"] == best[0]]
    if len(proj) == 0:
        return None
    if proj["House_Type"].nunique() > 1:                        # หลายประเภท -> เลือกประเภทที่ใกล้กับที่อ่านได้
        t = process.extractOne(str(r["House_Type"]), proj["House_Type"].unique().tolist(), scorer=fuzz.partial_ratio)
        proj = proj[proj["House_Type"] == t[0]]
    return proj.iloc[0]

rows = []
for _, r in ocr.iterrows():
    e = match_row(r)
    row = {"Form_File": r["Form_File"], "Questionnaire_No_ocr": r["Questionnaire_No"],
           "Project_ID": None if e is None else e["Project_ID"], "Row_No": None if e is None else e["Row_No"]}
    for col in ["Total_Units", "Sold_Total", "Remaining", "Price"]:
        row[col + "_ocr"] = r[col]
        row[col + "_file"] = None if e is None else e[col if col != "Price" else "Price_clean"]
        row["diff_" + col] = int(e is None or r[col] is None or float(r[col]) != float(row[col + "_file"]))
    rows.append(row)
recon = pd.DataFrame(rows)
recon["chk_O01"] = recon.filter(like="diff_").max(axis=1)
recon
""")
n.md("""
**อ่านผลอย่างซื่อตรง (สำหรับวิทยากร):** ธง O01 มีสองสาเหตุที่ต่างกันมาก
1. **OCR อ่านผิด** (มักเป็นใบที่ใช้เลขไทย) → ไฟล์ถูก กระดาษถูก เครื่องอ่านพลาด
2. **คนกรอกไฟล์ผิดจริง** → ตัวเลขในกระดาษกับไฟล์ไม่ตรงกันจริง

เครื่องแยกสองอย่างนี้ไม่ได้ จึงต้องให้คนเปิดภาพดู ด้านล่างเทียบกับค่าที่อยู่บนกระดาษจริง (เฉลย) ให้เห็นว่า OCR อ่านถูกกี่ช่อง
""")
n.code("""
truth = pd.read_csv("answer_keys/ocr_forms_truth.csv", dtype={"Questionnaire_No": str})
acc = []
for _, t in truth.iterrows():
    o = ocr[ocr["Form_File"] == t["Form_File"]].iloc[0]
    for col in ["Questionnaire_No", "Total_Units", "Sold_Total", "Remaining", "Price"]:
        same = (str(o[col]) == str(t[col])) if col == "Questionnaire_No" else (pd.to_numeric(o[col], errors="coerce") == float(t[col]))
        acc.append({"Form_File": t["Form_File"], "field": col, "on_paper": t[col], "ocr": o[col], "ocr_correct": bool(same)})
acc = pd.DataFrame(acc)
acc["thai_digits"] = acc["Form_File"].isin(["form_002.png", "form_004.png", "form_006.png"])
display(acc.groupby("thai_digits")["ocr_correct"].mean().rename("สัดส่วนช่องที่ OCR อ่านถูก").to_frame())

paper_vs_file = truth.merge(qc.clean(raw)[["Questionnaire_No", "House_Type", "Phase", "Sold_Total"]], on=["Questionnaire_No", "House_Type", "Phase"], suffixes=("_paper", "_file"))
paper_vs_file["keying_error"] = paper_vs_file["Sold_Total_paper"] != paper_vs_file["Sold_Total_file"]
paper_vs_file[["Form_File", "Project_ID", "Sold_Total_paper", "Sold_Total_file", "keying_error"]]
""")
n.md("""
### (เสริม) พิกัด GPS
จากรายการ QC: เมื่อหาเขต/อำเภอจากพิกัดแล้ว ให้ตัดพื้นที่ที่อยู่นอกเขตสำรวจออก
ข้อผิดพลาดที่พบบ่อย: ไม่มีพิกัด · สลับละติจูดกับลองจิจูด · ตกเครื่องหมายหรือตัวเลขไปหนึ่งหลัก

แบบหยาบด้วย pandas อย่างเดียว: กรอบสี่เหลี่ยมรอบพื้นที่สำรวจ (Settings: LAT_MIN … LON_MAX) อะไรอยู่นอกกรอบ = น่าสงสัย
(แบบละเอียดต้องใช้ไฟล์ขอบเขตอำเภอ + geopandas ซึ่งยังไม่มีไฟล์จากหน่วยงาน)
""")
n.source(qc.rules_location)
n.code("""
loc = qc.rules_location(qc.clean(raw), ref)
loc.loc[loc[["chk_G01", "chk_G02", "chk_G03"]].sum(axis=1) > 0, ["Row_No", "Project_Name", "Province", "Latitude", "Longitude", "chk_G01", "chk_G02", "chk_G03"]]
""")

# ---------------------------------------------------------------- block 2
n.md("""
---
## ช่วงที่ 2 (10.30–12.00) · ออกแบบโครงงานกลุ่ม

**โจทย์:** ข้อมูลรอบนี้และรอบที่แล้ว (บ้านจัดสรร หรือ อาคารชุด) · รันกฎ QC ของหน่วยงาน · หาปัญหา · รายงาน

**ผลงานที่ต้องส่ง**
1. Notebook ที่รันได้ตั้งแต่ต้นจนจบ (Restart & Run All)
2. รายงาน Excel ที่มีชีต Issues · Summary · Checked
3. รายการสั้น ๆ ชื่อ **"สิ่งที่เรายังไม่แน่ใจ"**

**กลุ่มละ 3–4 คน บทบาทหมุนเวียน:** คนพิมพ์ · คนนำทาง · คนรีวิว (อ่านรายการปัญหาแบบที่เพื่อนร่วมงานจะอ่าน) · คนนำเสนอ

**โครง notebook ที่แนะนำ**
```
1 Settings (เกณฑ์ วันที่ ชื่อไฟล์)          6 เทียบรอบสำรวจ (วันที่ 3 ช่วง 3)
2 Load (รอบนี้ รอบที่แล้ว)                   7 ค่าผิดปกติ ราคา พื้นที่ (วันที่ 3 ช่วง 2)
3 Clean (วันที่ 2 ทวน, วันที่ 3 ช่วง 1)       8 ฐานข้อมูลเปิดใหม่ / OCR / GPS
4 Rules (วันที่ 2 ช่วง 1–3)                  9 Report to Excel (วันที่ 2 ช่วง 4)
5 Duplicates (วันที่ 3 ช่วง 1)
```
""")
n.code("""
rules_table = pd.DataFrame([(k, *v) for k, v in qc.RULES.items()], columns=["code", "family", "severity", "description"])
rules_table.groupby("family")["code"].apply(", ".join).to_frame("กฎในหมวด")
""")
n.code("""
# ตัวช่วยแบ่งงาน: กระจายหมวดกฎให้สมาชิกในกลุ่ม (แก้รายชื่อได้)
members = ["คนที่ 1", "คนที่ 2", "คนที่ 3", "คนที่ 4"]
families = rules_table["family"].unique().tolist()
pd.DataFrame({"family": families, "ผู้รับผิดชอบ": [members[i % len(members)] for i in range(len(families))]})
""")

# ---------------------------------------------------------------- block 3
n.md("""
---
## ช่วงที่ 3 (13.00–14.30) · ระบบตรวจสอบคุณภาพข้อมูลแบบครบวงจร

ทุกอย่างจากวันที่ 1–3 รวมอยู่ใน **`qc_pipeline.py`** (ไฟล์เดียว ใช้ซ้ำได้ทุกรอบสำรวจ)
หนึ่งคำสั่งต่อหนึ่งไฟล์ แล้วรวมผล OCR เข้าไป แยกผลเป็น **ผ่าน / ไม่ผ่าน / ต้องตรวจสอบเพิ่ม**

> วิทยากร: เวลาช่วงนี้มีแค่ 1.5 ชั่วโมง ให้กลุ่มเริ่มจาก cell ด้านล่างนี้ แล้วใช้เวลาไปกับ **การอ่านและตัดสินผล** มากกว่าการเขียนโค้ดใหม่
""")
n.code("""
housing = qc.run_qc(raw, "housing", ref, prev=prev, new_launch=new_launch)
housing = qc.standardise_names(housing, ref)
condo = qc.run_qc(condo_raw, "condo", ref, prev=condo_prev)
_, gone_h = qc.compare_rounds(qc.clean(raw), prev, ref)
_, gone_c = qc.compare_rounds(qc.clean(condo_raw), condo_prev, ref)

# เพิ่มผล OCR (O01) เข้าไปในแถวที่ตรงกัน
o01 = set(recon.loc[recon["chk_O01"] == 1, "Row_No"].dropna().astype(int))
housing["chk_O01"] = housing["Row_No"].isin(o01).astype(int)
housing = qc.add_reasons(housing.drop(columns=["n_problems", "codes", "reasons", "qc_result"]))

pd.concat({"บ้านจัดสรร": housing["qc_result"].value_counts(), "อาคารชุด": condo["qc_result"].value_counts()}, axis=1)
""")
n.code("""
# สรุปตามหมวดกฎ (แทน PivotTable)
s = qc.summary_table(housing)
s.groupby(["family", "severity"])["problems"].sum().unstack(fill_value=0)
""")
n.code("""
# สรุปตามจังหวัด
pd.crosstab(housing["Province"], housing["qc_result"], margins=True, margins_name="รวม")
""")
n.code("""
not_sure = pd.DataFrame({
    "ประเด็น": ["ยอดขายสะสมลดลงได้หรือไม่ (ยกเลิกสัญญา)", "เกณฑ์ cut-off ของชื่อคล้ายกัน", "ช่วงราคาของแต่ละประเภทเป็นค่าที่ทีมตกลงหรือยัง",
                "ผล OCR ใบที่ใช้เลขไทยเชื่อถือได้แค่ไหน"],
    "ใครตัดสิน": ["หัวหน้าทีมสำรวจ", "ทีม QC", "ทีมวิเคราะห์", "ผู้ตรวจแบบสอบถาม"],
    "ต้องใช้หลักฐานอะไร": ["สัญญา/ใบยกเลิก", "คู่ชื่อจริง 20 คู่", "ข้อมูลตลาดรอบก่อน", "ภาพแบบสอบถามต้นฉบับ"],
})
extra = {"Duplicate_Review": qc.fuzzy_pairs(housing, 90).drop_duplicates(["Project_ID_A", "Project_ID_B"]),
         "Missing_Projects": gone_h, "OCR_Reconcile": recon, "Not_Sure": not_sure}
qc.write_report(housing, OUT / "final_qc_report_housing.xlsx", extra)
qc.write_report(condo, OUT / "final_qc_report_condo.xlsx", {"Missing_Projects": gone_c})
print("บันทึก: final_qc_report_housing.xlsx, final_qc_report_condo.xlsx")
""")
n.md("""
**ตรวจตัวเองก่อนนำเสนอ (แต่ละกลุ่ม)**
- [ ] Notebook รันตั้งแต่ต้นจนจบโดยไม่มี error
- [ ] ทุกคอลัมน์กฎขึ้นต้นด้วย `chk_` และมีคำอธิบายภาษาไทย
- [ ] มีอย่างน้อยหนึ่งคู่ชื่อคล้ายหรือหนึ่งรายการไม่ตรงที่คนตรวจแล้ว และเขียนการตัดสินไว้
- [ ] รายงาน Excel อ่านเข้าใจได้โดยคนที่ไม่เคยเห็น notebook
- [ ] เลือก 5 ปัญหาที่สำคัญที่สุด ตรวจด้วยตาทีละข้อ: ปัญหาจริง หรือกฎเข้มเกินไป?
""")

# ---------------------------------------------------------------- block 4
n.md("""
---
## ช่วงที่ 4 (14.30–16.00) · นำเสนอผลงานกลุ่มและประเมินผล

**นำเสนอกลุ่มละ 5 นาที + คำถาม:** เรารันอะไร · เจออะไร · **ไม่แน่ใจอะไร**
หน้าที่ผู้ฟัง: ถาม "มั่นใจแค่ไหน?" อย่างน้อยหนึ่งครั้งต่อกลุ่ม

**ตกลงร่วมกันทั้งห้อง (ใช้กับงานจริง)**
- เกณฑ์ cut-off ของชื่อคล้ายกัน · กฎที่เข้มเกินหรือยังขาด
- ยอดขายสะสมลดลงระหว่างรอบได้ไหม (ค้างจากวันที่ 3)
- ใช้ทุกรอบสำรวจ: ไฟล์อยู่ที่ไหน · แก้เกณฑ์ที่ชีต Settings / Type_Ranges · ใครรีวิวรายการปัญหา · เก็บการตัดสินไว้ที่ไหน · บันทึกเวอร์ชัน (วันที่ อะไรเปลี่ยน ใครเปลี่ยน)

**ปิดท้าย:** ความคิดเห็น คำถาม และหัวข้อสำหรับหลักสูตรต่อไป (เช่น การถดถอยและสหสัมพันธ์ หรือภาษา R)
""")
# ---------------------------------------------------------------- real data (2569 Q1–Q3)
n.md("""
---
## ข้อมูลจริง (ปี 2569 Q1–Q3)

รันระบบตรวจครบวงจรกับ **ไฟล์สำรวจจริงทั้งไฟล์** ด้วยคำสั่งเดียว `qc.run_real_qc` (รวมทุกอย่างจากส่วนข้อมูลจริงของวันที่ 2–3)
- ระดับแถว: เลขคณิต (U · N · T · H · X) · ราคาต่อ ตร.ม. (P06) · ชื่อบริษัท/เว็บไซต์ (F05 · F06)
- ระดับโครงการต่อไตรมาส แล้วส่งผลกลับไปทุกแถวของโครงการ: สถานะ (S01 · S05 · S06) · เทียบไตรมาสก่อน (R02 · R06 · R07)
- ระดับไฟล์: รหัสช่องว่าง `"-"` / `"0"` ต่อไตรมาส (`qc.real_blank_codes`)

ไม่มี OCR ในส่วนนี้ เพราะข้อมูลจริงไม่มีภาพแบบสอบถาม
""")
n.source(qc.run_real_qc,
         note="จาก qc_pipeline.py: ทุกขั้นตอนของข้อมูลจริงในคำสั่งเดียว\n"
              "from qc_pipeline import (REAL_SETTINGS, REAL_QUARTER, REAL_QNO, prepare_real, real_rules_rows, real_price_per_sqm,\n"
              "                         real_standardise, real_projects, real_status_rules, real_compare_quarters, real_reasons)")
n.code("""
import time
t0 = time.perf_counter()
real_raw = qc.load_real(DATA, OUT)
t1 = time.perf_counter()
checked, projects = qc.run_real_qc(real_raw)
t2 = time.perf_counter()
print(f"อ่านไฟล์ {t1 - t0:.1f} วินาที · ตรวจทุกกฎ {t2 - t1:.1f} วินาที · {len(checked):,} แถว · {len(projects):,} โครงการ-ไตรมาส")
pd.crosstab(checked[qc.REAL_QUARTER], checked["qc_result"], margins=True, margins_name="รวม")
""")
n.code("""
# สรุปตามกฎ: จำนวนแถว · จำนวนโครงการ-ไตรมาส · แถวต่อไตรมาส
real_summary = qc.real_summary(checked)
real_summary
""")
n.code("""
# สรุปตามหมวด × ไตรมาส (เฉพาะกฎที่เจอ) และระดับไฟล์
hits = real_summary[real_summary["rows"] > 0]
display(hits.groupby(["family", "severity"])[[c for c in hits.columns if c.startswith("2569")]].sum())
blank = qc.real_blank_codes(real_raw)
print("คอลัมน์ที่วิธีกรอกช่องว่างเปลี่ยนระหว่างไตรมาส:", len(blank))
blank
""")
n.code("""
issues = qc.write_real_report(checked, OUT / "real_qc_report.xlsx", {
    "Projects": projects.loc[projects.filter(like="chk_").sum(axis=1) > 0].drop(columns=["q_key", "name_key", "name_key_ก่อน"]),
    "Blank_Codes": blank.reset_index(),
})
print("บันทึก: real_qc_report.xlsx | Issues", f"{len(issues):,}", "แถว (ไม่รวมแถวที่ผ่าน) · Summary · Projects · Blank_Codes")
issues["codes"].value_counts().head(8).rename("แถว").to_frame()
""")
n.md("""
**อ่านผล:** ทั้งไฟล์ 39,372 แถว ใช้เวลาตรวจราวหนึ่งวินาที (การอ่าน xlsx ครั้งแรกนานกว่าการตรวจ)
- กฎระดับ **error ได้ 0 ทั้งหมด** → ไม่มีแถว "ไม่ผ่าน" (ผู้ผลิตตรวจเลขคณิตและสถานะมาแล้ว)
- **ต้องตรวจสอบเพิ่ม 6,444 แถว** ทั้งหมดเป็น review: เว็บไซต์ไม่เป็นมาตรฐาน 5,433 แถว มากที่สุดแต่สำคัญน้อยที่สุด
- ที่ควรตรวจก่อน (นับเป็นโครงการ-ไตรมาส): R02 ยอดขายสะสมลดลง 136 · S06 สถานะ 139 · R06 หน่วยในผังเปลี่ยน 58 · P06 ราคาต่อ ตร.ม. 42 · R07 เลขแบบสอบถามกับชื่อไม่ตรง 5
- รหัสช่องว่างที่เปลี่ยน (9 คอลัมน์ ส่วนใหญ่เปลี่ยนใน Q3) ไม่ใช่ปัญหารายแถว แต่ต้องคุยกับผู้ผลิตข้อมูลหนึ่งครั้ง

### ใช้ทุกไตรมาส: เช็กลิสต์
1. วางไฟล์ไตรมาสใหม่ใน `data/real/` แล้วเรียก `qc.load_real(DATA, OUT, file=...)` (ถ้าไฟล์รวมหลายไตรมาสเหมือนไฟล์นี้ การเทียบไตรมาสทำให้อัตโนมัติ)
2. เช็กหัวคอลัมน์ก่อนรัน: คอลัมน์ที่กฎใช้ (`qc.REAL_NUM_COLS` ฯลฯ) ต้องมีครบ ชื่อสะกดเหมือนเดิม
3. ดูตาราง `real_blank_codes`: ช่องว่างยังเป็น `"-"` เหมือนเดิมไหม ถ้าเปลี่ยน แจ้งผู้ผลิตก่อนเทียบไตรมาส
4. รัน `qc.run_real_qc` → เปิดชีต Summary: กฎ **error ต้องเป็น 0** ถ้าไม่ใช่ ส่งกลับผู้ผลิตก่อนใช้ข้อมูล
5. กฎ **review** เรียงตามความสำคัญ (R02 · S06 · R07 · P06 ก่อน F05 · F06) ส่งให้ทีมสำรวจตัดสิน แล้วจดผลตัดสินไว้ในไฟล์
6. ปรับเกณฑ์ที่ `qc.REAL_SETTINGS` ที่เดียว (เกณฑ์ 6 หน่วย ช่วงราคาต่อ ตร.ม.) แล้วรันใหม่
7. เก็บรายงานแยกชื่อตามไตรมาส (เช่น `real_qc_report_2569Q4.xlsx`) เพื่อเทียบจำนวนธงย้อนหลัง
""")

n.md("""
### แบบทดสอบหลังอบรม (20 ข้อ · ผ่าน ≥ 14 ข้อ = 70%)
ใช้ 20–25 นาที · เฉลยอยู่ท้าย notebook (ลบส่วนเฉลยก่อนแจก notebook ให้ผู้เรียน)

1. ข้อใดเป็นข้อมูลแบบ atomic
   ก. "ขายได้ 45 / เหลือ 30" ข. "บ้านเดี่ยว, ทาวน์เฮาส์" ค. ช่อง Sold_Total = 45 ง. "4.5 ล้าน"
2. ในหลักสูตรนี้ ผลของกฎ QC ที่เท่ากับ 1 หมายถึง
   ก. ผ่าน ข. มีปัญหา ค. ไม่มีข้อมูล ง. ต้องลบแถว
3. สูตร Excel ใดตรวจว่า "ขายหมดแต่เหลือขายตั้งแต่ 6 หน่วย" ได้ถูกต้อง (O = สถานะ, Y = เหลือขาย)
   ก. `=IF(AND(O2="ขายหมด",Y2>6),1,0)` ข. `=IF(AND(O2="ขายหมด",Y2>=6),1,0)` ค. `=IF(OR(O2="ขายหมด",Y2>=6),1,0)` ง. `=IF(Y2<6,1,0)`
4. บ้านเดี่ยวเนื้อที่ดิน 50 ตารางวา ตามเกณฑ์ "มากกว่า 50" ผลคือ
   ก. ผ่าน ข. ไม่ผ่าน ค. ต้องดูประเภทอื่นก่อน ง. ต้องหาร 4
5. ราคาบ้านบันทึกเป็น 4.25 ควรติดธงว่าอะไร
   ก. พิมพ์ 0 เกิน ข. กรอกเป็นล้านบาท ค. ข้อมูลซ้ำ ง. ผ่าน
6. ใน pandas ข้อใดเป็นการรวมเงื่อนไข "และ" บนทั้งคอลัมน์ที่ถูกต้อง
   ก. `a and b` ข. `(a) & (b)` ค. `a + b` ง. `AND(a, b)`
7. `pd.to_numeric(x, errors="coerce")` ทำอะไรกับค่าที่แปลงเป็นตัวเลขไม่ได้
   ก. error ข. เป็น 0 ค. เป็นค่าว่าง (NaN) ง. ลบแถวนั้น
8. วันที่ "15/03/2567" ควรแปลงเป็นปี ค.ศ. ใด
   ก. 2567 ข. 2024 ค. 2025 ง. 2023
9. โครงการเปิดขายใหม่ในช่วงสำรวจ ยอดขายสะสมกับยอดขายใหม่ควรเป็นอย่างไร
   ก. สะสม > ใหม่ ข. สะสม = ใหม่ ค. สะสม < ใหม่ ง. ไม่เกี่ยวกัน
10. หน่วยทั้งหมด 80 ยังไม่สร้าง 20 กำลังสร้าง 30 สร้างเสร็จ 25 ผลกฎ U01 คือ
   ก. 0 ข. 1 ค. 75 ง. 5
11. การโอนกรรมสิทธิ์มากกว่าหน่วยสร้างเสร็จ ยอมรับได้ในกรณีใด
   ก. บ้านเดี่ยว ข. ทาวน์เฮาส์ ค. ที่ดินเปล่า ง. ไม่มีกรณีใดเลย
12. อาคารชุดควรตรวจการโอนกรรมสิทธิ์อย่างไร
   ก. รวมทั้งโครงการ ข. รายอาคาร ค. รายจังหวัด ง. ไม่ต้องตรวจ
13. `df.duplicated(subset=[...], keep=False)` ต่างจาก keep แบบปกติอย่างไร
   ก. ลบแถวซ้ำ ข. ติดธงทุกแถวที่ซ้ำ ไม่ใช่แค่แถวหลัง ค. นับจำนวนซ้ำ ง. เรียงข้อมูล
14. คะแนน `fuzz.ratio` ใช้ทำอะไร
   ก. หาชื่อที่คล้ายกัน (0–100) ข. คำนวณราคาต่อ ตร.ม. ค. แปลงวันที่ ง. นับช่องว่าง
15. ราคาทาวน์เฮาส์ 28,500,000 บาท แต่หาร 10 แล้วเข้าช่วง ควรสรุปว่า
   ก. น่าจะพิมพ์ 0 เกิน ให้คนตรวจ ข. ลบแถวทิ้ง ค. แก้เป็น 2,850,000 อัตโนมัติ ง. ผ่าน
16. merge แบบ outer ระหว่างรอบนี้กับรอบที่แล้ว แถวที่เป็น `right_only` (มีแค่รอบที่แล้ว) และรอบที่แล้ว "เปิดขาย" หมายถึง
   ก. โครงการเปิดใหม่ ข. อาจตกหล่นจากการสำรวจรอบนี้ ค. ข้อมูลซ้ำ ง. ผ่าน
17. เลขแบบสอบถาม 2 หลักแรกต้องตรงกับอะไร
   ก. ปีที่สำรวจ ข. รหัสจังหวัด ค. รหัสโครงการ ง. เฟส
18. ทำไมเก็บเกณฑ์ (เช่น 6 หน่วย ช่วงราคา) ไว้ในชีต Settings / ตาราง แทนการเขียนในสูตร
   ก. ไฟล์เล็กลง ข. แก้ที่เดียว ทุกกฎใช้ค่าเดียวกัน และทีมแก้เองได้ ค. Excel บังคับ ง. ทำให้เร็วขึ้น
19. ผล OCR จากแบบสอบถามที่ไม่ตรงกับไฟล์ ควรทำอย่างไร
   ก. เชื่อ OCR แล้วแก้ไฟล์ ข. เชื่อไฟล์แล้วไม่ต้องสนใจ ค. ให้คนเปิดภาพต้นฉบับแล้วตัดสิน ง. ลบแถว
20. ข้อใดคือหลักการทำความสะอาดข้อมูลที่ใช้ตลอดหลักสูตร
   ก. แก้ค่าดิบทับเลย ข. เก็บค่าดิบไว้ เขียนผลลงคอลัมน์ใหม่ และให้คนตัดสินรายการที่ไม่แน่ใจ ค. ลบแถวที่มีปัญหาทั้งหมด ง. ใช้ Remove Duplicates ก่อนเสมอ
""")
n.md("""
---
### สำหรับวิทยากร
**เฉลยแบบทดสอบ:** 1 ค · 2 ข · 3 ข · 4 ข · 5 ข · 6 ข · 7 ค · 8 ข · 9 ข · 10 ข · 11 ค · 12 ข · 13 ข · 14 ก · 15 ก · 16 ข · 17 ข · 18 ข · 19 ค · 20 ข

**เทียบระบบครบวงจรกับเฉลยข้อผิดพลาดทั้งหมดที่ฝังไว้**
""")
n.code("""
KEY = Path("answer_keys/answer_key.xlsx")
key_rows = pd.read_excel(KEY, sheet_name="Row_Errors")
codes_h = sorted(set(key_rows.loc[key_rows.Dataset == "housing", "Rule"]))
codes_c = sorted(set(key_rows.loc[key_rows.Dataset == "condo", "Rule"]))
ch = qc.compare_with_answer_key(housing, KEY, "housing", codes_h)
cc = qc.compare_with_answer_key(condo, KEY, "condo", codes_c)
print("บ้านจัดสรร: พบครบ", ch["matched"].sum(), "/", ch["planted"].sum(), "| เกิน", sum(map(len, ch["extra"])))
print("อาคารชุด: พบครบ", cc["matched"].sum(), "/", cc["planted"].sum(), "| เกิน", sum(map(len, cc["extra"])))

rk = pd.read_excel(KEY, sheet_name="Round_and_DB_Errors")
found = {(p, c[4:]) for c in housing.filter(regex="chk_(R0[2-5]|NL0[1-3])").columns for p in housing.loc[housing[c] == 1, "Project_ID"]}
found |= {(p, "R01") for p in gone_h["Project_ID"]}
exp = {(r.Project_ID, r.Rule) for r in rk[rk.Dataset == "housing"].itertuples()}
print("ระดับโครงการ: พบครบ", len(exp & found), "/", len(exp), "| เกิน", found - exp)
ocr_exp = set(rk.loc[rk.Rule == "O01", "Project_ID"])
print("OCR: กระดาษไม่ตรงกับไฟล์จริง", ocr_exp, "| ธง O01 ทั้งหมด", set(recon.loc[recon.chk_O01 == 1, "Project_ID"].fillna("จับคู่ไม่ได้: " + recon["Form_File"])), "(ที่เกินมาคือ OCR อ่านผิด)")
""")
n.save("Day4_OCR_and_full_pipeline.ipynb")
print("day4 ok")
