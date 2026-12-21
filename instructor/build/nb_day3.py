import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import ai_lab
import qc_pipeline as qc
from nb_ai_lab import ANSWER, TrainerOnly, add_ai_lab
from nb_common import NB, ROOT, SETUP

n = NB()
n.md("""
# วันที่ 3 · หมวดวิชาที่ 3
## การทำความสะอาด การตรวจจับข้อมูลผิดปกติ และการเปรียบเทียบข้อมูลระหว่างรอบสำรวจด้วย Python

> **Notebook อ้างอิงสำหรับวิทยากร** · กฎแรงที่สุดของวันนี้ (เขียนบนกระดาน): **โค้ดเสนอ คนตัดสิน** ไม่มีการลบหรือแทนค่าอัตโนมัติ

| เวลา | หัวข้อ (ตามเอกสารหลักสูตร) | ส่วนใน notebook | กฎ |
|---|---|---|---|
| 08.30–10.30 | ตรวจจับโครงการซ้ำ Exact / Fuzzy Matching · ชื่อโครงการ ที่ตั้ง ผู้ประกอบการ (+ ปรับมาตรฐานการสะกด) | ช่วงที่ 1 | D01–D03 + ชื่อบริษัท/ถนน/เว็บไซต์ |
| 10.30–12.00 | ความผิดปกติของราคาและพื้นที่ · ราคาต่อ ตร.ม. · หน่วยวัด · ค่าผิดปกติ | ช่วงที่ 2 | P01–P05, F01, F03, A01–A03 |
| 13.00–14.30 | เปรียบเทียบระหว่างรอบสำรวจ · เปิดใหม่ / ขายหมด / ต่อเนื่อง / ตกหล่น · เลขแบบสอบถาม · ฐานข้อมูลโครงการเปิดใหม่ | ช่วงที่ 3 | R01–R05, Q01, NL01–NL03 |
| 14.30–15.05 | ฝึกปฏิบัติ: แล็บ AI vs เขียนเอง (ราคาต่อ ตร.ม. บนข้อมูลจริง) | แล็บ AI ในส่วน "ข้อมูลจริง" | P06 |
| 15.05–16.30 | ฝึกปฏิบัติทำความสะอาด ปรับมาตรฐาน ตรวจจับข้อผิดพลาด · Cleaning Notebook | ช่วงที่ 4 | รวมทั้งหมด |

**ผลผลิต (ตามเอกสาร):** ชุดข้อมูลที่ตรวจและทำความสะอาดแล้ว · รายงานโครงการซ้ำ/ผิดปกติ/ต้องตรวจเพิ่ม · รายงานเปรียบเทียบระหว่างรอบ · Cleaning Notebook ที่ใช้ซ้ำได้
""")
n.code(SETUP + """
sys.path.insert(0, ".")
import qc_pipeline as qc
import re, datetime as dt
import numpy as np
from rapidfuzz import fuzz, process
from qc_pipeline import S_SELL, S_SOLDOUT, S_PAUSE, S_FUTURE, OPENED, VACANT, UNIT_COLS, RULES, clean, clean_text, to_date

ref = qc.load_reference(DATA / "practice")
SURVEY_START, SURVEY_END = ref["SURVEY_START"], ref["SURVEY_END"]

raw = pd.read_excel(DATA / "practice" / "housing_round_current_2569H1.xlsx")
prev = pd.read_excel(DATA / "practice" / "housing_round_previous_2568H2.xlsx")
condo_raw = pd.read_excel(DATA / "practice" / "condo_round_current_2569H1.xlsx")
condo_prev = pd.read_excel(DATA / "practice" / "condo_round_previous_2568H2.xlsx")
new_launch = pd.read_excel(DATA / "practice" / "new_launch_db_2569H1.xlsx")
df = clean(raw)
print("รอบนี้", df.shape, "| รอบที่แล้ว", prev.shape, "| ฐานข้อมูลเปิดใหม่", new_launch.shape)
""")

# ---------------------------------------------------------------- block 1
n.md("""
---
## ช่วงที่ 1 (08.30–10.30) · โครงการซ้ำ และการปรับมาตรฐานการสะกด

### D01 · ซ้ำแบบตรงกัน (Exact)
จากรายการ QC: ตรวจโครงการซ้ำหรือข้อมูลซ้ำ โดยดูตำบลประกอบ
1. สร้าง **คีย์** ที่สะอาด: ตัดช่องว่างทั้งหมด ตัวอักษรอังกฤษเป็นตัวเล็ก (`name_key` สร้างไว้แล้วใน `clean()`)
2. ซ้ำ = ชื่อ + ตำบล + เฟส + ประเภท เหมือนกัน
3. `keep=False` ติดธง **ทุกแถว** ที่ซ้ำ จะได้เห็นทั้งคู่
""")
n.code("""
df["chk_D01"] = df.duplicated(subset=["name_key", "Subdistrict", "Phase", "House_Type"], keep=False).astype(int)
df.loc[df["chk_D01"] == 1, ["Row_No", "Project_ID", "Project_Name", "Subdistrict", "House_Type", "Total_Units", "Sold_Total"]].sort_values("Project_ID")
""")
n.code("""
# ทำไมต้องทำความสะอาดชื่อก่อน: ชื่อดิบต่างกันแค่ช่องว่างท้ายชื่อ
dup = df[df["chk_D01"] == 1].sort_values("Project_ID")
[repr(x) for x in dup["Project_Name"]]
""")
n.md("""
### D02 · ตัวเลขชุดเดียวกันแต่ชื่อต่างกัน
ตำบล + ประเภท + หน่วยทั้งหมด + ขายได้สะสม + เหลือขาย เหมือนกันทุกตัว → น่าจะเป็นโครงการเดียวกันที่ตั้งชื่อต่างกัน (หรือคัดลอกแถวผิด)
""")
n.code("""
df["chk_D02"] = df.duplicated(subset=["Subdistrict", "House_Type", "Total_Units", "Sold_Total", "Remaining"], keep=False).astype(int)
df.loc[df["chk_D02"] == 1, ["Row_No", "Project_ID", "Project_Name", "Subdistrict", "Total_Units", "Sold_Total", "Remaining"]].sort_values(["Subdistrict", "Total_Units"])
""")
n.md("""
### D03 · ซ้ำแบบใกล้เคียง (Fuzzy Matching)
การเทียบตรงตัวพลาดเมื่อสะกดต่างกันนิดเดียว · `fuzz.ratio(a, b)` ให้คะแนนความเหมือน 0–100
เทียบเฉพาะชื่อ **ในตำบลเดียวกัน** (คู่ที่ต้องเทียบน้อยลง และตรงกับวิธีในรายการ QC)
""")
n.code("""
for a, b in [("ชวนชม วิลล์ บางนา", "ชวนชม วิล บางนา"), ("ชวนชม วิลล์ บางนา", "ชวนชม พาร์ค บางนา"), ("ชวนชม วิลล์ บางนา", "ภูมิใจ โฮม บางแค")]:
    print(f"{fuzz.ratio(a, b):5.1f}  {a}  vs  {b}")
""")
n.md("""
**เกณฑ์ตัด (cut-off) เป็นการตัดสินใจของทีม** หลังจากดูคู่จริง ต่ำไปเตือนผิดเยอะ สูงไปพลาดของซ้ำจริง ในข้อมูลฝึกนี้ใช้ 90
""")
n.source(qc.fuzzy_pairs)
n.code("""
pairs = fuzzy_pairs(df, cutoff=90)
pairs.drop_duplicates(["Project_ID_A", "Project_ID_B"])
""")
n.code("""
# ส่งให้คนตัดสิน: ช่อง Decision = เก็บทั้งคู่ / รวมเป็นโครงการเดียว / ลบหนึ่งรายการ
review = pairs.drop_duplicates(["Project_ID_A", "Project_ID_B"])
review.to_excel(OUT / "day3_near_duplicates_to_review.xlsx", index=False)

for k, cut in enumerate([80, 85, 90, 95]):
    print("cut-off", cut, "→ คู่ที่ต้องตรวจ", fuzzy_pairs(df, cut).drop_duplicates(["Project_ID_A", "Project_ID_B"]).shape[0])
""")
n.source(qc.rules_duplicates)
n.code("""
check = rules_duplicates(clean(raw), ref)
df["chk_D03"] = check["chk_D03"]
assert check[["chk_D01", "chk_D02"]].equals(df[["chk_D01", "chk_D02"]])
df[["chk_D01", "chk_D02", "chk_D03"]].sum().to_frame("แถวที่ติดธง")
""")
n.md("""
### ปรับมาตรฐานการสะกด: ชื่อบริษัท ถนน เว็บไซต์
จากรายการ QC: การสะกดชื่อโครงการ ชื่อซอย ชื่อถนน ชื่อบริษัทผู้ประกอบการ และเว็บไซต์
- **ชื่อบริษัท:** เทียบกับรายชื่อทางการ (ชีต `Companies`) ด้วย `process.extractOne` แล้วเขียนเป็น **คำแนะนำ** ในคอลัมน์ใหม่ ห้ามแทนค่าเดิมอัตโนมัติ
- **ถนน:** ตารางแปลงค่าเดิม → ค่ามาตรฐาน (ชีต `Road_Map`) เช่น `ถ.บางนา-ตราด` → `ถนนบางนา-ตราด`
- **เว็บไซต์:** ตัวเล็กทั้งหมด ขึ้นต้น `https://` ไม่มี `/` ท้าย
""")
n.md("เทียบตรง ๆ ได้คะแนนต่ำ เพราะคำว่า บริษัท / บจก. / จำกัด / (มหาชน) และช่องว่าง ต่างกัน → ตัดคำเหล่านี้ออกก่อน เหลือ \"แก่น\" ของชื่อ แล้วค่อยเทียบ")
n.source(qc.company_core)
n.code("""
official = ref["Companies"]["Company"].tolist()
cores = [company_core(o) for o in official]
for name in ["บจก. ชวนชม แลนด์", "บริษัท ร่มรื่นเรียลเอสเตท จำกัด", "ภูมิใจ พร็อพเพอร์ตี้ จำกัด"]:
    raw_hit = process.extractOne(name, official, scorer=fuzz.ratio)
    core_hit = process.extractOne(company_core(name), cores, scorer=fuzz.ratio)
    print(name, "| เทียบตรง:", round(raw_hit[1]), "| เทียบแก่นชื่อ:", round(core_hit[1]), "→", official[core_hit[2]])
""")
n.source(qc.standardise_names)
n.code("""
df = standardise_names(df, ref)
suggest = df.loc[(df["Company_changed"] == 1) | df["Company_std"].isna() | (df["Road_std"] != df["Road"]),
                 ["Row_No", "Company", "Company_std", "Company_score", "Road", "Road_std"]]
suggest
""")

# ---------------------------------------------------------------- block 2
n.md("""
---
## ช่วงที่ 2 (10.30–12.00) · ความสมเหตุสมผลของราคาและพื้นที่

ช่วงค่าที่ยอมรับได้ตามประเภท อยู่ในชีต `Type_Ranges` (ตัวเลขในข้อมูลฝึกเป็นค่าสมมติ ให้ทีมใส่ช่วงจริงของหน่วยงาน)
**ทำไมเก็บในชีต ไม่ใช่ในโค้ด:** ทีมแก้ช่วงใน Excel ได้เองโดยไม่ต้องแตะ notebook
""")
n.code("""
ranges = ref["Type_Ranges"]
ranges
""")
n.md("""
### P01 · P02 · F01 · ราคานอกช่วง และเหตุผลที่น่าจะเป็น
จากรายการ QC: พื้นที่ใช้สอย ราคาบ้าน ราคาที่ดิน ความสูง ต้องไม่ต่ำหรือสูงเกินจริง (มักเกิดจากทศนิยมผิดหรือพิมพ์ 0 เกิน)
- นอกช่วง แต่ **หาร 10** แล้วเข้าช่วง → น่าจะพิมพ์ 0 เกิน (P02)
- นอกช่วง แต่ **คูณล้าน** แล้วเข้าช่วง → กรอกเป็นล้านบาท (F01)
- นอกช่วงโดยอธิบายไม่ได้ → ให้คนตรวจ (P01)
""")
n.code("""
t = ranges.set_index("House_Type")
lo = df["House_Type"].map(t["Price_Min"])
hi = df["House_Type"].map(t["Price_Max"])
p = df["Price_clean"]
built = df["House_Type"] != "ที่ดินเปล่า"
fits = lambda x: (x >= lo) & (x <= hi)

out_of_range = built & p.notna() & ~fits(p)
extra_zero = out_of_range & fits(p / 10)
million = out_of_range & fits(p * 1_000_000)
df["chk_P02"] = extra_zero.astype(int)
df["chk_F01"] = million.astype(int)
df["chk_P01"] = (out_of_range & ~extra_zero & ~million).astype(int)
df.loc[out_of_range, ["Row_No", "Project_Name", "House_Type", "Price", "Price_clean", "chk_P01", "chk_P02", "chk_F01"]]
""")
n.code("""
# เทคนิคนักสืบ: เรียงราคาจากน้อยไปมาก ค่าที่กรอกเป็นล้านบาทจะลอยขึ้นมาบนสุด
df.loc[built, ["Row_No", "House_Type", "Price_clean"]].sort_values("Price_clean").head(5)
""")
n.md("""
### P04 · ราคาต่อตารางเมตรต้องสอดคล้องกับ ราคา ÷ พื้นที่ใช้สอย (คลาดได้ไม่เกิน 5%)
### P05 · ราคาที่ดินเปล่าต่อตารางวา ต้องอยู่ในช่วง
""")
n.code("""
calc = df["Price_clean"] / df["Usable_Area_Sqm"]
df["chk_P04"] = (calc.notna() & df["Price_per_Sqm"].notna() & ((df["Price_per_Sqm"] - calc).abs() / calc > ref["PPSM_TOLERANCE"])).astype(int)

ppsw = df["Price_clean"] / df["Land_Sqwah"]
vac = df["House_Type"] == "ที่ดินเปล่า"
df["chk_P05"] = (vac & ((ppsw < t.at["ที่ดินเปล่า", "Land_Price_Sqwah_Min"]) | (ppsw > t.at["ที่ดินเปล่า", "Land_Price_Sqwah_Max"]))).astype(int)

show = df.assign(calc_ppsm=calc.round(), price_per_sqwah=ppsw.round())
show.loc[(df["chk_P04"] == 1) | (df["chk_P05"] == 1), ["Row_No", "House_Type", "Price_clean", "Usable_Area_Sqm", "Price_per_Sqm", "calc_ppsm", "Land_Sqwah", "price_per_sqwah", "chk_P04", "chk_P05"]]
""")
n.md("""
### A01–A03 · ความสอดคล้องระหว่างประเภทบ้าน พื้นที่ใช้สอย หน้ากว้าง และจำนวนชั้น
### F03 · หน่วยพื้นที่: ตารางวา vs ตารางเมตร (1 ตร.ว. = 4 ตร.ม.)
เนื้อที่ดินเกินเพดานของประเภท แต่ **หาร 4** แล้วเข้าช่วง → น่าจะกรอกเป็นตารางเมตร
""")
n.code("""
def outside(col, a, b):
    v = df[col]
    return v.notna() & ((v < df["House_Type"].map(t[a])) | (v > df["House_Type"].map(t[b])))

df["chk_A01"] = (built & outside("Usable_Area_Sqm", "Area_Min", "Area_Max")).astype(int)
df["chk_A02"] = (built & outside("Frontage_m", "Frontage_Min", "Frontage_Max")).astype(int)
df["chk_A03"] = (built & outside("Floors", "Floors_Min", "Floors_Max")).astype(int)

land_max = df["House_Type"].map(t["Land_Max"])
land_min = df["House_Type"].map(t["Land_Min"]).fillna(0)
df["chk_F03"] = ((df["Land_Sqwah"] > land_max) & (df["Land_Sqwah"] / 4 >= land_min) & (df["Land_Sqwah"] / 4 <= land_max)).astype(int)

df.loc[df[["chk_A01", "chk_A02", "chk_A03", "chk_F03"]].sum(axis=1) > 0,
       ["Row_No", "House_Type", "Land_Sqwah", "Usable_Area_Sqm", "Frontage_m", "Floors", "chk_A01", "chk_A02", "chk_A03", "chk_F03"]]
""")
n.md("""
#### ทางเลือกสำหรับทีมสถิติ (เสริม): รั้วแบบควอร์ไทล์ (IQR)
แทนที่จะใช้ช่วงที่กำหนดเอง ใช้ข้อมูลของรอบนั้นเอง: ต่ำกว่า Q1 − 1.5×IQR หรือสูงกว่า Q3 + 1.5×IQR ของประเภทเดียวกัน
คำถามชวนคุย: กฎแบบไหนน่าเชื่อกว่า เพราะอะไร? (ช่วงที่กำหนดเองคงที่และอธิบายได้ · IQR ปรับตามตลาด แต่ถ้าข้อมูลผิดเยอะ รั้วก็เพี้ยนตาม)
""")
n.code("""
def iqr_flag(s):
    q1, q3 = s.quantile([0.25, 0.75])
    return ((s < q1 - 1.5 * (q3 - q1)) | (s > q3 + 1.5 * (q3 - q1))).astype(int)

df["iqr_price_ppsm"] = df[built].groupby("House_Type")["Price_per_Sqm"].transform(iqr_flag)
pd.crosstab(df["iqr_price_ppsm"], df["chk_P01"] + df["chk_P02"] + df["chk_F01"], rownames=["IQR ติดธง"], colnames=["กฎช่วงราคา ติดธง"])
""")
n.md("""
#### อาคารชุด: ตัดสินจากราคาต่อตารางเมตร (เพราะขนาดห้องต่างกันมาก) และความสูงต่อชั้น
ความสูงต่อชั้นปกติประมาณ 2.6–4.5 เมตร (ชีต `Condo_Ranges`)
""")
n.source(qc.rules_price_area)
n.code("""
check = rules_price_area(clean(raw), ref)
cols = ["chk_P01", "chk_P02", "chk_F01", "chk_P04", "chk_P05", "chk_A01", "chk_A02", "chk_A03"]
assert check[cols].equals(df[cols])

condo = rules_price_area(clean(condo_raw), ref)
condo["height_per_floor"] = (condo["Height_m"] / condo["Floors"]).round(2)
condo.loc[condo[["chk_P01", "chk_P02", "chk_P04", "chk_A01", "chk_A03"]].sum(axis=1) > 0,
          ["Row_No", "Project_Name", "Building_Name", "Price_clean", "Unit_Size_Sqm", "Price_per_Sqm", "Floors", "Height_m", "height_per_floor", "chk_P02", "chk_P04", "chk_A03"]]
""")

# ---------------------------------------------------------------- block 3
n.md("""
---
## ช่วงที่ 3 (13.00–14.30) · เปรียบเทียบข้อมูลระหว่างรอบสำรวจ

**merge = XLOOKUP ทั้งตาราง** · `how="outer"` เก็บทุกแถวของทั้งสองฝั่ง · `indicator=True` เพิ่มคอลัมน์บอกว่าแถวมาจากฝั่งไหน
- `left_only` = มีแค่รอบนี้ → โครงการเปิดใหม่ (หรือรอบที่แล้วตกหล่น)
- `right_only` = มีแค่รอบที่แล้ว → ขายหมด/ปิดโครงการ หรือ **หายไปจากการสำรวจ**
- `both` = โครงการต่อเนื่อง → ตรวจต่อ
""")
n.code("""
keys = ["Project_ID", "Phase", "House_Type"]
both = df.merge(prev[keys + ["Status", "Sold_Total", "Questionnaire_No"]], on=keys, how="outer",
                suffixes=("", "_prev"), indicator=True)
both["_merge"].value_counts()
""")
n.code("""
only_prev = both[both["_merge"] == "right_only"]
only_prev[["Project_ID", "Phase", "House_Type", "Status_prev", "Sold_Total_prev"]]
""")
n.md("""
อ่านผล: รอบที่แล้ว **ขายหมด** แล้วหายไป = ปกติ (ปิดโครงการ) · รอบที่แล้ว **ยังเปิดขาย** แล้วหายไป = ต้องตามว่าตกหล่นหรือไม่ (R01)

| กฎ | ตรวจอะไร |
|---|---|
| R01 | รอบที่แล้วยังเปิดขาย แต่รอบนี้ไม่มี |
| R02 | ยอดขายสะสมลดลงจากรอบที่แล้ว (ถามคนในห้องสด ๆ: ยอดขายสะสมลดได้ไหม? ถ้ามีการยกเลิกสัญญาก็ลดได้ ทีมต้องตกลงกัน) |
| R03 | รอบที่แล้วขายหมด แต่รอบนี้กลับมาเปิดขาย: เปลี่ยนจริงหรือกรอกผิด? |
| R04 | เลขแบบสอบถามของโครงการเก่าต้องตรงกับรอบที่แล้ว (เชื่อมเลขเดิมกับฐานข้อมูลเดิม) |
| R05 | โครงการเปิดขายมานานแล้ว แต่ไม่มีในรอบที่แล้ว (รอบที่แล้วอาจตกหล่น หรือเป็นรายการซ้ำที่ตั้งรหัสใหม่) |
""")
n.source(qc.compare_rounds)
n.code("""
df, gone = compare_rounds(df, prev, ref)
display(gone[["Project_ID", "Project_Name", "Status", "Sold_Total", "Rule"]])
df.loc[df[["chk_R02", "chk_R03", "chk_R04", "chk_R05"]].sum(axis=1) > 0,
       ["Row_No", "Project_ID", "Project_Name", "Status", "Sold_Total", "Questionnaire_No", "chk_R02", "chk_R03", "chk_R04", "chk_R05"]]
""")
n.md("""
### Q01 · เลขแบบสอบถามต้องขึ้นต้นด้วยรหัสจังหวัด
""")
n.code("""
df["chk_Q01"] = (df["Questionnaire_No"].astype("string").str[:2] != df["Province_Code"]).astype(int)
df.loc[df["chk_Q01"] == 1, ["Row_No", "Project_ID", "Questionnaire_No", "Province_Code", "Province"]]
""")
n.md("""
### โครงการเปิดขายใหม่ เทียบกับฐานข้อมูลโครงการเปิดใหม่
จากรายการ QC: เปรียบเทียบทุกรายการของโครงการเปิดใหม่กับฐานข้อมูลโครงการเปิดใหม่
ฐานข้อมูลนี้มีรหัสของตัวเอง (Launch_ID) จึงจับคู่ด้วย **ชื่อที่ทำความสะอาดแล้ว + ตำบล + เฟส**
""")
n.source(qc.check_new_launch)
n.code("""
df, nl_check = check_new_launch(df, new_launch, ref)
nl_check[["Project_ID", "Phase", "Launch_ID", "Open_Date", "Open_Date_db", "Total_Units", "Total_Units_db", "chk_NL01", "chk_NL02", "chk_NL03"]]
""")

# ---------------------------------------------------------------- block 4
n.md("""
---
## ช่วงที่ 4 (15.05–16.30) · Cleaning Notebook

ทำงานกลุ่มเล็ก: ประกอบ notebook เดียวที่มีส่วน **ทำความสะอาดข้อความ · โครงการซ้ำ · เทียบรอบ · ค่าผิดปกติ**
แต่ละส่วนเป็นฟังก์ชันที่คืนตารางพร้อมคอลัมน์ `chk_` ใหม่ (นี่คือ `run_qc` ใน `qc_pipeline.py`)
""")
n.source(qc.run_qc)
n.code("""
housing_qc = qc.run_qc(raw, "housing", ref, prev=prev, new_launch=new_launch, with_location=False)
housing_qc["chk_Q01"] = (housing_qc["Questionnaire_No"].astype("string").str[:2] != housing_qc["Province_Code"]).astype(int)
housing_qc = qc.add_reasons(housing_qc.drop(columns=["n_problems", "codes", "reasons", "qc_result"]))
housing_qc = standardise_names(housing_qc, ref)
condo_qc = qc.run_qc(condo_raw, "condo", ref, prev=condo_prev, with_location=False)
_, condo_gone = compare_rounds(clean(condo_raw), condo_prev, ref)

housing_qc["qc_result"].value_counts().to_frame("บ้านจัดสรร").join(condo_qc["qc_result"].value_counts().to_frame("อาคารชุด"), how="outer")
""")
n.code("""
extra = {
    "Duplicate_Review": fuzzy_pairs(housing_qc, 90).drop_duplicates(["Project_ID_A", "Project_ID_B"]),
    "Missing_Projects": gone,
    "New_Launch_Check": nl_check,
    "Name_Suggestions": housing_qc.loc[(housing_qc["Company_changed"] == 1) | (housing_qc["Road_std"] != housing_qc["Road"]),
                                       ["Row_No", "Company", "Company_std", "Road", "Road_std", "Website", "Website_std"]],
}
qc.write_report(housing_qc, OUT / "day3_cleaning_report_housing.xlsx", extra)
qc.write_report(condo_qc, OUT / "day3_cleaning_report_condo.xlsx", {"Missing_Projects": condo_gone})

# ชุดข้อมูลที่ทำความสะอาดแล้ว: คอลัมน์ดิบ + คอลัมน์ _clean / _std + ผล QC (ไม่มีการแก้ค่าดิบ)
keep = [c for c in raw.columns] + ["Project_Name_clean", "Price_clean", "Open_Date_clean", "Company_std", "Road_std", "Website_std", "qc_result", "codes", "reasons"]
housing_qc[keep].to_excel(OUT / "housing_clean_2569H1.xlsx", index=False)
print("บันทึก: day3_cleaning_report_housing.xlsx, day3_cleaning_report_condo.xlsx, housing_clean_2569H1.xlsx")
""")
n.md("""
**แบ่งปัน (15 นาที):** แต่ละกลุ่มเลือกธงหนึ่งตัว เล่าว่า (1) จับอะไรได้ (2) มั่นใจแค่ไหน (3) คนต้องไปตรวจอะไรต่อ

ถ้าเหลือเวลา: บันทึก notebook เป็นไฟล์ Python (File → Download as → .py) เพื่อใช้รันกับรอบหน้า
""")
# ---------------------------------------------------------------- real data (2569 Q1–Q3)
n.md("""
---
## ข้อมูลจริง (ปี 2569 Q1–Q3)

ใช้ไฟล์สำรวจจริงชุดเดียวกับวันที่ 2 (`qc.load_real` อ่านสำเนา `.pkl` ใน `outputs/` จึงเร็ว) ทำ 3 เรื่องของวันนี้กับข้อมูลจริง:
1. ราคาต่อตารางเมตรที่ผิดปกติ แยกตามประเภท พร้อมเหตุผลที่น่าจะเป็น
2. ปรับมาตรฐานชื่อบริษัทและเว็บไซต์ (นับก่อน/หลัง)
3. เทียบไตรมาส Q1 → Q2 → Q3: ยอดขายสะสมลดลง หน่วยในผังเปลี่ยน และ **คีย์ที่ใช้จับคู่**

เริ่มด้วยแล็บ AI vs เขียนเอง (เรื่องที่ 1) แล้วใช้ส่วน "ราคาต่อตารางเมตร" ถัดไปเป็นเฉลยพร้อมเหตุผลรายกรณี
""")
# ---------------------------------------------------------------- AI vs hand-written lab (real data)
LAB_SETUP = """
import ai_lab                                 # ตัวช่วยของแล็บนี้ (instructor/ai_lab.py)
real_raw = qc.load_real(DATA, OUT)            # ไฟล์จริง ทุกช่องเป็นข้อความ เหมือนที่เห็นใน Excel ("-" = ว่าง)
df = real_raw.copy()
df.index = df.index + 2                       # index ของ df = เลขแถวใน Excel (แถว 1 คือหัวตาราง)
my_result, result = None, None                # ✍️ คำตอบเขียนเอง · 🤖 คำตอบจาก AI
print(f"df พร้อมแล้ว: {len(df):,} แถว")
"""
LAB_PROMPT = """
ai_lab.make_prompt(
    task="หาแถวที่ราคาขายต่อตารางเมตรต่ำกว่า 10,000 หรือสูงกว่า 600,000 บาท โดยใช้ ราคาขายต่ำสุด ÷ พื้นที่ใช้สอยจริงต่ำสุด",
    columns=["ประเภทบ้าน/ห้องชุด", "ราคาขาย/ยูนิต (ต่ำสุด)", "ราคาขาย/ยูนิต (สูงสุด)", "พื้นที่ใช้สอยตาม อช./ขอจัดสรร-ต่ำสุด (ตรม.)",
             "พื้นที่ใช้สอยจริง-ต่ำสุด (ตรม.)", "พื้นที่ใช้สอยจริง-สูงสุด (ตรม.)"],
    notes=["df อ่านจาก Excel โดยเก็บทุกช่องเป็นข้อความ (str) ต้องแปลงเป็นตัวเลขก่อนคำนวณ",
           "ช่องที่ไม่มีข้อมูลเขียนเป็นเครื่องหมาย '-'",
           "ที่ดินเปล่าไม่มีพื้นที่ใช้สอย (ช่องพื้นที่เป็น '-')",
           "1 แถว = 1 ประเภทบ้าน/ระดับราคาในโครงการ ตรวจทีละแถว",
           "ราคาต่อ ตร.ม. เท่ากับ 10,000 หรือ 600,000 พอดี ถือว่าผ่าน",
           "index ของ df คือเลขแถวใน Excel ห้าม reset_index"],
    output="แถวของ df ที่ผิดปกติ โดยคง index เดิมไว้",
    examples="\\n".join(["ประเภทบ้าน/ห้องชุด | ราคาขาย/ยูนิต (ต่ำสุด) | พื้นที่ใช้สอยจริง-ต่ำสุด (ตรม.)",
                         "ทาวน์เฮ้าส์ | 2590000 | 120",
                         "อาคารชุด | 1890000 | 28.5",
                         "ที่ดินเปล่า | 1500000 | -"]),
    df=df,
)
"""
LAB_HAND = """
# ✍️ แล็บ · เขียนเอง
price = qc.to_num(df[«"ราคาขาย/ยูนิต (ต่ำสุด)"»])               # ข้อความ → ตัวเลข ("-" = ว่าง) แบบวันที่ 2
area = qc.to_num(df[«"พื้นที่ใช้สอยจริง-ต่ำสุด (ตรม.)"»])         # 💡 พื้นที่ใช้สอย "จริง" ต่ำสุด
ppsm = price / area                                            # ว่าง ÷ อะไรก็ได้ = ว่าง → ที่ดินเปล่าหลุดออกเอง
my_result = df[(ppsm < «10_000») | (ppsm > «600_000»)]           # 💡 | = หรือ (OR) · ทุกเงื่อนไขมีวงเล็บ
print("เขียนเอง:", len(my_result), "แถว")
"""
LAB_AI = """
# 🧑‍🏫 ตัวอย่างคำตอบแบบที่ AI มักให้ (ตัวอย่างประกอบการสอน) · ให้ผู้เรียนหาจุดผิดก่อนรัน cell ตรวจ
cols = ["ราคาขาย/ยูนิต (ต่ำสุด)", "พื้นที่ใช้สอยจริง-ต่ำสุด (ตรม.)"]
num = df[cols].replace("-", 0).astype(float)            # แทน "-" ด้วย 0 แล้วแปลงเป็นตัวเลข
price_per_sqm = num[cols[0]] / num[cols[1]]
result = df[(price_per_sqm < 10000) | (price_per_sqm > 600000)]
print("AI:", len(result), "แถว")
"""
LAB_CHECK = """
trusted = qc.real_price_per_sqm(qc.prepare_real(real_raw))     # คำตอบที่เชื่อถือได้ = กฎ P06 ใน qc_pipeline
expected = trusted[trusted["chk_P06"] == 1].index + 2            # เลขแถว Excel แบบเดียวกับ index ของ df
ai_lab.check_answer(my_result, expected, "✍️ เขียนเอง", id_name="แถว Excel")
ai_lab.check_answer(result, expected, "🤖 AI", id_name="แถว Excel")
"""


def lab_facts():
    """Run the lab cells' own code on the real file, so every number in the lab text comes from that code."""
    raw = qc.load_real(ROOT / "data", ROOT / "instructor" / "outputs")
    df = raw.copy()
    df.index = df.index + 2
    ns = {"df": df, "qc": qc, "print": lambda *a, **k: None}
    exec(ANSWER.sub(r"\1", LAB_HAND), ns)
    exec(LAB_AI, ns)
    trusted = qc.real_price_per_sqm(qc.prepare_real(raw))
    expected = trusted[trusted["chk_P06"] == 1].index + 2
    hand, ai = ai_lab.compare(ns["my_result"], expected), ai_lab.compare(ns["result"], expected)
    assert hand["kind"] == "ids" and not hand["extra"] and not hand["missing"], hand
    assert ai["kind"] == "ids" and ai["extra"] and not ai["missing"], ai
    extra_types = df.loc[sorted(ai["extra"]), qc.REAL_TYPE].value_counts()
    price = qc.to_num(df["ราคาขาย/ยูนิต (ต่ำสุด)"])
    other = price / qc.to_num(df["พื้นที่ใช้สอยตาม อช./ขอจัดสรร-ต่ำสุด (ตรม.)"])
    by_area = ai_lab.compare(df[(other < 10_000) | (other > 600_000)], expected)
    p06 = trusted[trusted["chk_P06"] == 1]
    return {"expected": hand["n_expected"], "projects": len(p06[[qc.REAL_QUARTER, qc.REAL_QNO]].drop_duplicates()),
            "ai": ai["n_got"], "ai_extra": len(ai["extra"]), "extra_types": extra_types.to_dict(),
            "other_area": by_area["n_got"], "other_area_diff": len(by_area["extra"]) + len(by_area["missing"]),
            "dash": int((df["พื้นที่ใช้สอยจริง-ต่ำสุด (ตรม.)"] == "-").sum()),
            "area_rows_differ": int((df["พื้นที่ใช้สอยจริง-ต่ำสุด (ตรม.)"] != df["พื้นที่ใช้สอยตาม อช./ขอจัดสรร-ต่ำสุด (ตรม.)"]).sum())}


L = lab_facts()
assert list(L["extra_types"]) == [qc.VACANT] and L["ai_extra"] == L["dash"], L
fmt = lambda x: f"{x:,}"

add_ai_lab(
    TrainerOnly(n),
    heading="### 🤖 แล็บ: AI vs เขียนเอง · ราคาต่อตารางเมตร (ช่วงที่ 4 · 14.30–15.05)",
    task="หาแถวที่ราคาขายต่อตารางเมตรต่ำกว่า 10,000 หรือสูงกว่า 600,000 บาท โดยใช้ ราคาต่ำสุด ÷ พื้นที่ใช้สอยจริงต่ำสุด",
    shape="แถวของไฟล์จริงที่ผิดปกติ (ตาราง) โดย index = เลขแถวใน Excel เพื่อเปิดดูในไฟล์ต้นฉบับได้",
    setup=LAB_SETUP, prompt=LAB_PROMPT, hand=LAB_HAND,
    hand_intro="ใช้ `qc.to_num` (วันที่ 2) แปลงข้อความเป็นตัวเลข แล้วหารแบบ P04 ของช่วงที่ 2 · ช่อง 💡 คือจุดที่ผู้เรียนต้องคิดเอง",
    ai_example=LAB_AI,
    ai_intro=(f"แทน `\"-\"` ด้วย **0** แล้วหาร → ราคา ÷ 0 = อนันต์ (inf) ซึ่ง \"สูงกว่า 600,000\" → ที่ดินเปล่าทุกแถวติดธง "
              f"ได้ {fmt(L['ai'])} แถว แทน {fmt(L['expected'])} (เกินมา {fmt(L['ai_extra'])} แถว เป็นที่ดินเปล่าทั้งหมด) ไม่มี error เตือนเลย"),
    check=LAB_CHECK,
    questions="""
    1. AI ทำอะไรกับ `"-"` · ช่องว่างกับ 0 ต่างกันอย่างไรเมื่อนำไปหาร (ลองคิด 1,500,000 ÷ 0)
    2. แถวที่เกินมาหรือขาดไปเป็นบ้านประเภทไหน (เปิด Excel ไปที่เลขแถวจากข้อ 6) กติกาข้อไหนใน prompt ที่ AI ไม่ได้ทำตาม
    3. AI ใช้คอลัมน์พื้นที่ตัวไหน ("จริง" หรือ "ตาม อช./ขอจัดสรร") รู้ได้อย่างไรว่าถูกตัว
    4. ถ้าจะใช้โค้ดของ AI กับไตรมาสหน้า ต้องตรวจอะไรก่อน (นึกถึงไฟล์ Q3 ที่เปลี่ยนช่องว่างจาก "-" เป็น 0)
    """,
    note=f"""
    **เวลา 35 นาที (14.30–15.05 ก่อนเริ่มงานกลุ่ม):** 5 โจทย์ + กติกา · 10 เขียนเอง · 10 ถาม AI · 5 ตรวจ · 5 คุย
    - คำตอบที่เชื่อถือได้: **{fmt(L['expected'])}** แถว ({L['projects']} โครงการ-ไตรมาส) = P06 ใน `qc.real_price_per_sqm` (ส่วนถัดไปของ notebook อธิบายเหตุผลรายกรณี ใช้เป็นเฉลยหลังแล็บ)
    - ข้อผิดพลาดที่ AI มักทำกับโจทย์นี้ (ตัวเลขคำนวณจากไฟล์จริง):
      - แทน `"-"` ด้วย 0 (`replace("-", 0)` หรือ `fillna(0)`) → หารด้วย 0 ได้ inf → ที่ดินเปล่า {fmt(L['dash'])} แถวติดธงเกิน (ตัวอย่างใน cell ผู้สอน)
      - `astype(float)` ตรง ๆ โดยไม่จัดการ `"-"` → ValueError (**error แบบนี้ดีกว่าผิดเงียบ** เพราะเห็นทันที)
      - ใช้คอลัมน์ "พื้นที่ใช้สอยตาม อช./ขอจัดสรร" แทน "จริง": สองคอลัมน์ค่าต่างกัน {fmt(L['area_rows_differ'])} แถว แต่ไฟล์นี้{"บังเอิญได้ผลเท่ากัน" if L['other_area_diff'] == 0 else "ได้ผลต่างกัน " + fmt(L['other_area_diff']) + " รายการ"} ({fmt(L['other_area'])} แถว) → ตรวจแค่ผลลัพธ์ไม่พอ ต้องอ่านโค้ดว่าใช้คอลัมน์ไหน
      - ใช้ `<=` / `>=` แทน `<` / `>` ที่ขอบเขต · `reset_index()` ทำให้เลขแถวไม่ตรงกับ Excel → cell ตรวจจะฟ้องว่าต่าง
    - **ไม่มีอินเทอร์เน็ต:** ฉาย cell "ตัวอย่างคำตอบแบบที่ AI มักให้" ให้ผู้เรียนหาจุดผิดก่อน แล้วรัน cell ตรวจ (ตัวอย่างนี้แต่งขึ้นเพื่อการสอน อย่าบอกว่ามาจาก AI ตัวใด)
    - **เตรียมล่วงหน้า:** Wi-Fi · ผู้เรียนล็อกอินแชต AI แบบฟรีไว้ก่อน · โปรเจกเตอร์ · ย้ำว่าห้ามแนบไฟล์ Excel จริงใน AI
    """,
    extra_no="",
)
n.md("""
### ราคาต่อตารางเมตร
ราคาต่อ ตร.ม. = ราคาขายต่ำสุด ÷ พื้นที่ใช้สอยจริงต่ำสุด · นอกช่วง 10,000–600,000 บาท → P06 (review)
ช่วงนี้ตั้งกว้างไว้ก่อน (อยู่ใน `qc.REAL_SETTINGS`) ทีมปรับได้ภายหลัง ไม่รวมที่ดินเปล่า (ไม่มีพื้นที่ใช้สอย)
""")
n.source(qc.real_price_per_sqm,
         note="จาก qc_pipeline.py (ส่วนข้อมูลจริง)\nfrom qc_pipeline import REAL_SETTINGS, real_website_std   # เกณฑ์และตัวช่วยที่ฟังก์ชันใช้")
n.code("""
real_raw = qc.load_real(DATA, OUT)
real = qc.real_price_per_sqm(qc.prepare_real(real_raw))
SET = qc.REAL_SETTINGS
display(real.groupby(qc.REAL_TYPE)["ราคาต่อตรม"].describe(percentiles=[0.01, 0.5, 0.99])[["count", "min", "1%", "50%", "99%", "max"]].round(0))

p06 = real[real["chk_P06"] == 1]
side = np.where(p06["ราคาต่อตรม"] < SET["PPSM_MIN"], "ต่ำกว่า 10,000", "สูงกว่า 600,000")
pd.crosstab(p06[qc.REAL_TYPE], side, margins=True, margins_name="รวม", colnames=["ราคาต่อ ตร.ม."])
""")
n.code("""
# กรณีเดียวกันอยู่ซ้ำทุกไตรมาส → ดูเป็นกรณีไม่ซ้ำ พร้อมเหตุผลที่น่าจะเป็น
cases = (p06.drop_duplicates(["q_key", qc.REAL_TYPE, "ราคาขาย/ยูนิต (ต่ำสุด)", "พื้นที่ใช้สอยจริง-ต่ำสุด (ตรม.)"])
            [[qc.REAL_NAME, qc.REAL_TYPE, "ราคาขาย/ยูนิต (ต่ำสุด)", "ราคาขาย/ยูนิต (สูงสุด)",
              "พื้นที่ใช้สอยจริง-ต่ำสุด (ตรม.)", "พื้นที่ใช้สอยจริง-สูงสุด (ตรม.)", "ราคาต่อตรม", "P06_reason"]]
            .sort_values("ราคาต่อตรม"))
cases = cases.astype({c: "Int64" for c in ["ราคาขาย/ยูนิต (ต่ำสุด)", "ราคาขาย/ยูนิต (สูงสุด)", "ราคาต่อตรม"]})   # แสดงเป็นจำนวนเต็ม
print(len(p06), "แถว =", len(cases), "กรณีไม่ซ้ำ |", cases["P06_reason"].str.split(":").str[0].value_counts().to_dict())
cases
""")
n.md("""
อ่านผล:
- **ต่ำกว่าเกณฑ์** ส่วนใหญ่ถ้าคิดด้วย *ราคาสูงสุด ÷ พื้นที่สูงสุด* จะเข้าช่วง → ราคาต่ำสุดกับพื้นที่ต่ำสุดอาจมาจากคนละแบบบ้าน (หรือเป็นราคาโปรโมชัน) ไม่ใช่ตัวเลขผิด
- **สูงกว่าเกณฑ์** เป็นห้องชุด/บ้านระดับหรู ราคาหลายสิบถึงหลายร้อยล้าน → เป็นไปได้จริง ตรวจกับโบรชัวร์
- กฎนี้จึงเป็น **review** เสมอ: โค้ดเสนอพร้อมเหตุผล คนตัดสิน

### ชื่อบริษัทและเว็บไซต์
- ชื่อบริษัท: `clean_text` (ช่องว่างแปลก เช่น non-breaking space) แล้วใช้ `company_core` (ตัดช่องว่างทั้งหมด) เป็นคีย์ · ชื่อที่คีย์เดียวกัน → เสนอการสะกดที่ใช้บ่อยที่สุด
- เว็บไซต์: ไฟล์จริงส่วนใหญ่เขียนแบบ `www.โดเมน` จึงใช้แบบนั้นเป็นมาตรฐาน (ตัวเล็ก ไม่มี `http://` ไม่มี `/` ท้าย)
""")
n.source(qc.real_website_issue, qc.real_standardise)
n.code("""
real = qc.real_standardise(real)
co = real["ชื่อบริษัท"]
print("ชื่อบริษัทไม่ซ้ำ: ดิบ", co.nunique(), "| ตัดช่องว่างทั้งหมด (company_core)", co.map(qc.company_core).nunique(),
      "| แถวที่มี non-breaking space", co.str.contains("\\u00a0").sum(), "| มีช่องว่างหัว/ท้าย", (co != co.str.strip()).sum())
tidy = qc.clean_text(co)
groups = tidy.groupby(tidy.map(qc.company_core)).agg(lambda s: sorted(s.unique()))
display(groups[groups.map(len) > 1].rename("สะกดต่างกันแค่ช่องว่าง").to_frame())

# ชื่อคล้ายกัน (fuzzy) ระหว่างบริษัท: เทียบทุกคู่ด้วย process.cdist (เร็วมาก)
cores = sorted(set(real["Company_std"].dropna().map(qc.company_core)))
score = process.cdist(cores, cores, scorer=fuzz.ratio, score_cutoff=90)
i, j = np.nonzero(np.triu(score, 1))
company_pairs = pd.DataFrame({"ชื่อ A": np.array(cores)[i], "ชื่อ B": np.array(cores)[j], "คะแนน": score[i, j].astype(float).round(1)})
company_pairs = company_pairs.sort_values("คะแนน", ascending=False).reset_index(drop=True)
company_pairs["Decision"] = ""
digits_only = [re.sub(r"\\d", "", a) == re.sub(r"\\d", "", b) for a, b in zip(company_pairs["ชื่อ A"], company_pairs["ชื่อ B"])]
print("คู่ชื่อบริษัทที่คล้ายกัน ≥ 90:", len(company_pairs), "| ≥ 95:", (company_pairs["คะแนน"] >= 95).sum(),
      "| ต่างกันแค่ตัวเลข (บริษัทลูกคนละบริษัท เช่น ...1 / ...4):", sum(digits_only))
company_pairs[~np.array(digits_only)].head(12)
""")
n.code("""
w = real_raw["Website"]
print("เว็บไซต์ไม่ซ้ำ (ไม่นับ '-'): ดิบ", w[w != "-"].nunique(), "| หลังปรับมาตรฐาน", real.loc[w != "-", "Website_std"].nunique(),
      "| แถวที่ไม่เป็นมาตรฐาน", real["chk_F06"].sum(), "| แถวที่เว้นว่าง '-'", (w == "-").sum())
web = real[real["Website_issue"] != ""]
web.groupby("Website_issue").agg(แถว=("Website", "size"), ค่าไม่ซ้ำ=("Website", "nunique"),
                                 ตัวอย่าง=("Website", lambda s: " | ".join(s.drop_duplicates().head(3)))).sort_values("แถว", ascending=False)
""")
n.md("""
คู่ชื่อบริษัทที่คล้ายกันมี **ทั้งที่น่าจะเป็นบริษัทเดียวกันแต่สะกดต่างกัน** (อิสเทิร์น/อีสเทิร์น · พี.เอ็ม.ซี/พีเอ็มซี มีจุด/ไม่มีจุด) **และคนละบริษัทที่ชื่อคล้ายกัน** (ที/วี พร็อพเพอร์ตี้ · เนสท์/เบสท์ · บริษัทลูกที่ต่างกันแค่ตัวเลข 87 คู่) → ห้ามรวมอัตโนมัติ ใส่ช่อง Decision ให้คนตัดสิน
เพจ Facebook ไม่ใช่เว็บไซต์ ทีมต้องตกลงว่าจะเก็บในช่องนี้หรือแยกช่อง

### เทียบไตรมาส: ก่อนเทียบ ต้องได้คีย์ที่จับคู่ถูก
เลขแบบสอบถามขึ้นต้นด้วยไตรมาส (`69Q2-4C-11-0098`) ตัด 5 ตัวแรกออกจะได้ `q_key` ที่ใช้ได้ทุกไตรมาส
คีย์รายแถว = `q_key` + ประเภทบ้าน + ระดับราคา + ชื่ออาคาร · ลองนับว่าแต่ละช่วงจับคู่ได้กี่คีย์
""")
n.code("""
Q = sorted(real[qc.REAL_QUARTER].unique())

def matched(cols):
    keys = {q: set(map(tuple, g[cols].drop_duplicates().values)) for q, g in real.groupby(qc.REAL_QUARTER)}
    return {f"{a[-2:]}→{b[-2:]}": f"{len(keys[a] & keys[b]):,} / {len(keys[a]):,}" for a, b in zip(Q[:-1], Q[1:])}

row_key_raw = ["q_key", qc.REAL_TYPE, qc.REAL_BAND, qc.REAL_BUILDING]
pd.DataFrame({"คีย์รายแถว (ชื่ออาคารตามไฟล์)": matched(row_key_raw), "เลขแบบสอบถามอย่างเดียว": matched(["q_key"])}).T.rename_axis("จับคู่ได้ / คีย์ในไตรมาสก่อน")
""")
n.md("""
คีย์รายแถวจับคู่ Q2→Q3 ได้น้อยลงมาก ดูเหมือนเลขแบบสอบถามถูกเปลี่ยนใหม่ แต่ **เลขแบบสอบถามอย่างเดียวจับคู่ได้ปกติทั้งสองช่วง** → เลขไม่ได้เปลี่ยน ปัญหาอยู่ที่คอลัมน์อื่นในคีย์
ลองดูว่าแต่ละไตรมาสกรอกช่องที่ไม่มีข้อมูลอย่างไร (`qc.real_blank_codes` นับ % ของ `"-"` และ `"0"` ต่อคอลัมน์ต่อไตรมาส):
""")
n.code("""
blank = qc.real_blank_codes(real_raw)
blank
""")
n.md("""
**ไฟล์ Q3 เปลี่ยนวิธีกรอกช่องว่างจาก `"-"` เป็น `0`** ในหลายคอลัมน์ (ส่วนแถวแรกที่ช่อง "-" ลดลงตั้งแต่ Q2 คือกรอกข้อมูลครบขึ้น ไม่ใช่ 0)
- `ชื่ออาคาร` = "0" → คีย์ไม่ตรงกับ "-" ของไตรมาสก่อน = ต้นเหตุที่จับคู่ไม่ได้
- `เนื้อที่ดิน` = 0 ตร.ว. ของห้องชุด → ถ้ามีใครหาค่าเฉลี่ยเนื้อที่ดิน ค่าจะต่ำผิดโดยไม่มีใครเห็น
- สิ่งที่ต้องทำ: แจ้งผู้ผลิตข้อมูลให้ใช้รหัสช่องว่างแบบเดียวทุกไตรมาส · ระหว่างนี้ปรับคีย์ให้ "-" และ "0" ในชื่ออาคาร = ไม่มีอาคาร (`building_key` ใน `prepare_real`)

แล้วตรวจไขว้ด้วยคีย์อิสระอีกตัว: **ชื่อโครงการ (ทำความสะอาดแล้ว) + ตำบล**
""")
n.code("""
row_key = ["q_key", qc.REAL_TYPE, qc.REAL_BAND, "building_key"]
display(pd.DataFrame({"คีย์รายแถว (ชื่ออาคารตามไฟล์)": matched(row_key_raw), "คีย์รายแถว (ปรับช่องว่างแล้ว)": matched(row_key),
                      "เลขแบบสอบถาม": matched(["q_key"]), "ชื่อโครงการ + ตำบล": matched(["name_key", "ตำบล"])}).T.rename_axis("จับคู่ได้ / คีย์ในไตรมาสก่อน"))

# เลขแบบสอบถามเดิม แต่ชื่อโครงการเปลี่ยน (R07): สองคีย์ไม่ตรงกัน → คนตรวจว่าเลขถูกใช้ซ้ำกับโครงการอื่นหรือแค่เปลี่ยนชื่อ
proj = qc.real_compare_quarters(qc.real_projects(real))
proj.loc[proj["chk_R07"] == 1, [qc.REAL_QUARTER, qc.REAL_QNO, "ชื่อโครงการ_ก่อน", qc.REAL_NAME, "ตำบล", "หน่วยในผัง_ก่อน", "หน่วยในผัง"]]
""")
n.md("""
### ยอดขายสะสมลดลง และหน่วยในผังเปลี่ยน (R02 · R06)
ยอดขายสะสมไม่ควรลดลง (ยกเว้นยกเลิกสัญญา: ค้างจากช่วงที่ 3) เทียบสองระดับ: **รายแถว** (คีย์ที่ปรับแล้ว) กับ **ทั้งโครงการ** (`qc.real_compare_quarters`)
""")
n.code("""
def changes(t):
    out = {}
    for a, b in zip(Q[:-1], Q[1:]):
        m = t.loc[a].merge(t.loc[b], left_index=True, right_index=True, suffixes=("", "_b"))
        down = m["ขายได้_b"] < m["ขายได้"]
        proj_down = set(proj.loc[(proj[qc.REAL_QUARTER] == b) & (proj["chk_R02"] == 1), "q_key"])
        out[f"{a[-2:]}→{b[-2:]}"] = {"ขายได้ลดลง": int(down.sum()),
                                      "ลดลง แต่ยอดทั้งโครงการไม่ลด": int((down & ~m.index.get_level_values("q_key").isin(proj_down)).sum()),
                                      "หน่วยในผังเปลี่ยน": int((m["หน่วยในผัง_b"] != m["หน่วยในผัง"]).sum())}
    return pd.DataFrame(out)

by_row = changes(real.groupby([qc.REAL_QUARTER] + row_key)[["ขายได้", "หน่วยในผัง"]].sum())
by_proj = proj.groupby(qc.REAL_QUARTER)[["chk_R02", "chk_R06"]].sum().T.loc[:, Q[1:]]
by_proj.index, by_proj.columns = ["ขายได้ลดลง", "หน่วยในผังเปลี่ยน"], by_row.columns
display(pd.concat({"รายแถว": by_row, "ทั้งโครงการ": by_proj}))

proj["ขายได้เปลี่ยน"] = proj["ขายได้"] - proj["ขายได้_ก่อน"]
r02 = proj[proj["chk_R02"] == 1].sort_values("ขายได้เปลี่ยน")
r02[[qc.REAL_QUARTER, qc.REAL_QNO, qc.REAL_NAME, qc.REAL_STATUS, "ขายได้_ก่อน", "ขายได้", "ขายได้เปลี่ยน", "หน่วยในผัง_ก่อน", "หน่วยในผัง"]].head(8)
""")
n.md("""
อ่านผล:
- **รายแถวลดลงมากกว่าทั้งโครงการ** และราว 4 ใน 10 ของแถวที่ลดลง (76 และ 58 แถว) อยู่ในโครงการที่ยอดรวมไม่ได้ลด → ยอดขาย "ย้ายแถว" ภายในโครงการเดียวกัน (เช่น ปรับราคาจนย้ายระดับราคา หรือแบ่งแถวใหม่) ไม่ได้หายจริง → ตัดสินที่ระดับโครงการ
- ระดับโครงการที่ยังลดลง (75 และ 61 โครงการ) → review: ยกเลิกสัญญาจริง หรือกรอกผิด ถ้าหน่วยในผังเปลี่ยนด้วย อาจเป็นการปรับผังโครงการ
- ทุกรายการเป็น **review** ส่งให้ทีมสำรวจพร้อมตัวเลขสองไตรมาส
""")
n.code("""
with pd.ExcelWriter(OUT / "real_day3_review.xlsx") as xw:
    cases.to_excel(xw, sheet_name="Price_per_Sqm", index=False)
    groups[groups.map(len) > 1].map(" | ".join).rename("สะกดต่างกันแค่ช่องว่าง").reset_index(drop=True).to_frame().to_excel(xw, sheet_name="Company_Spacing", index=False)
    company_pairs.to_excel(xw, sheet_name="Company_Similar", index=False)
    (web.groupby(["Website_issue", "Website", "Website_std"]).size().rename("แถว").reset_index()
        .to_excel(xw, sheet_name="Website_Issues", index=False))
    blank.reset_index().to_excel(xw, sheet_name="Blank_Codes", index=False)
    keep = [qc.REAL_QUARTER, qc.REAL_QNO, qc.REAL_NAME, "ตำบล", qc.REAL_STATUS, "ชื่อโครงการ_ก่อน",
            "หน่วยในผัง_ก่อน", "หน่วยในผัง", "ขายได้_ก่อน", "ขายได้", "chk_R02", "chk_R06", "chk_R07"]
    proj.loc[proj[["chk_R02", "chk_R06", "chk_R07"]].sum(axis=1) > 0, keep].to_excel(xw, sheet_name="Quarter_Changes", index=False)
print("บันทึก: real_day3_review.xlsx")
""")

n.md("### สำหรับวิทยากร: เทียบกับเฉลย")
n.code("""
KEY = Path("answer_keys/answer_key.xlsx")
codes = ["D01", "D02", "D03", "P01", "P02", "F01", "P04", "P05", "A01", "A02", "A03", "F03", "Q01"]
display(qc.compare_with_answer_key(housing_qc, KEY, "housing", codes))
display(qc.compare_with_answer_key(condo_qc, KEY, "condo", ["D01", "D02", "P02", "P04", "A03"]))

rk = pd.read_excel(KEY, sheet_name="Round_and_DB_Errors")
found = {(p, c[4:]) for c in housing_qc.filter(regex="chk_(R0[2-5]|NL0[1-3])").columns for p in housing_qc.loc[housing_qc[c] == 1, "Project_ID"]}
found |= {(p, "R01") for p in gone["Project_ID"]}
expected = {(r.Project_ID, r.Rule) for r in rk[(rk.Dataset == "housing")].itertuples()}
print("ระดับโครงการ (บ้านจัดสรร) เจอครบ:", expected <= found, "| เกิน:", found - expected, "| พลาด:", expected - found)
print("อาคารชุด R01:", set(condo_gone["Project_ID"]), "เฉลย:", set(rk[(rk.Dataset == "condo")]["Project_ID"]))
""")
n.save("Day3_Cleaning_and_round_comparison.ipynb")
print("day3 ok")
