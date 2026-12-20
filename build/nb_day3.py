import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "notebooks"))
import qc_pipeline as qc
from nb_common import NB, SETUP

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
| 14.30–16.30 | ฝึกปฏิบัติทำความสะอาด ปรับมาตรฐาน ตรวจจับข้อผิดพลาด · Cleaning Notebook | ช่วงที่ 4 | รวมทั้งหมด |

**ผลผลิต (ตามเอกสาร):** ชุดข้อมูลที่ตรวจและทำความสะอาดแล้ว · รายงานโครงการซ้ำ/ผิดปกติ/ต้องตรวจเพิ่ม · รายงานเปรียบเทียบระหว่างรอบ · Cleaning Notebook ที่ใช้ซ้ำได้
""")
n.code(SETUP + """
sys.path.insert(0, ".")
import qc_pipeline as qc
import re, datetime as dt
import numpy as np
from rapidfuzz import fuzz, process
from qc_pipeline import S_SELL, S_SOLDOUT, S_PAUSE, S_FUTURE, OPENED, VACANT, UNIT_COLS, RULES, clean, clean_text, to_date

ref = qc.load_reference(DATA)
SURVEY_START, SURVEY_END = ref["SURVEY_START"], ref["SURVEY_END"]

raw = pd.read_excel(DATA / "housing_round_current_2569H1.xlsx")
prev = pd.read_excel(DATA / "housing_round_previous_2568H2.xlsx")
condo_raw = pd.read_excel(DATA / "condo_round_current_2569H1.xlsx")
condo_prev = pd.read_excel(DATA / "condo_round_previous_2568H2.xlsx")
new_launch = pd.read_excel(DATA / "new_launch_db_2569H1.xlsx")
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
## ช่วงที่ 4 (14.30–16.30) · Cleaning Notebook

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
n.md("### สำหรับวิทยากร: เทียบกับเฉลย")
n.code("""
KEY = Path("../trainer/answer_key.xlsx")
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
