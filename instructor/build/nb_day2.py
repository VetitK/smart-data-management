import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import qc_pipeline as qc
from nb_common import NB, SETUP

n = NB()
n.md("""
# วันที่ 2 · หมวดวิชาที่ 2
## การพัฒนากฎตรวจสอบคุณภาพข้อมูลผลการสำรวจอสังหาริมทรัพย์ด้วย Python

> **Notebook อ้างอิงสำหรับวิทยากร** · ทุกกฎในวันนี้มาจากรายการ QC ในเอกสารหลักสูตร (หมวดวิชาที่ 2)

| เวลา | หัวข้อ (ตามเอกสารหลักสูตร) | ส่วนใน notebook | กฎ |
|---|---|---|---|
| 08.00–08.30 | ลงทะเบียน | – | |
| 08.30–10.30 | สถานะโครงการและข้อมูลวันที่ · สถานะในอนาคต · วันเปิดขาย · เกณฑ์หน่วยเหลือขาย | ช่วงที่ 1 | S01–S06 |
| 10.30–12.00 | ยอดขายสะสม ยอดขายใหม่ จำนวนหน่วยทั้งหมด หน่วยเหลือขาย | ช่วงที่ 2 | N01–N02, U01–U03 |
| 13.00–14.30 | สถานะการก่อสร้างและการโอนกรรมสิทธิ์ · เงื่อนไขเฉพาะบ้านจัดสรรและอาคารชุด | ช่วงที่ 3 | T01–T02, B01–B04, H01–H02, X01 |
| 14.30–16.30 | ฝึกปฏิบัติ QC Notebook · รายงานรายการที่ไม่ผ่านพร้อมเหตุผล | ช่วงที่ 4 | รวมทุกกฎ + รายงาน |

**ผลผลิต (ตามเอกสาร):** ชุดกฎตรวจด้วย Python · QC Notebook · รายงานโครงการที่ไม่ผ่านพร้อมสาเหตุ · ฟังก์ชันที่นำกลับมาใช้ซ้ำได้

**รูปแบบการทำงานวันนี้:** ทำงานเป็นคู่ คนหนึ่งพิมพ์ อีกคนทายผลก่อนรัน แล้วสลับทุกช่วง
**กติกาเดิมจากวันที่ 1:** 1 = มีปัญหา, 0 = ผ่าน · ชื่อคอลัมน์กฎขึ้นต้นด้วย `chk_` · เกณฑ์ตัวเลขอยู่ที่เดียว (Settings)
""")
n.code(SETUP + """
sys.path.insert(0, ".")
import qc_pipeline as qc       # ไฟล์เครื่องมือของหลักสูตร (สร้างจากโค้ดใน notebook วันที่ 2–3)
import re, datetime as dt
import numpy as np
from qc_pipeline import S_SELL, S_SOLDOUT, S_PAUSE, S_FUTURE, OPENED, VACANT, UNIT_COLS, RULES   # ค่าคงที่ที่ฟังก์ชันใช้
""")
n.md("""
### Settings: ตัวเลขเกณฑ์อยู่ที่เดียว
เหมือนชีต Settings ในวันที่ 1 เปลี่ยนตัวเลขที่เดียว ไม่ต้องแก้สูตรสิบที่ (อ่านจาก `reference_tables.xlsx` ชีต Settings)
""")
n.code("""
ref = qc.load_reference(DATA / "practice")
SURVEY_START, SURVEY_END = ref["SURVEY_START"], ref["SURVEY_END"]
SOLD_OUT_LIMIT = ref["SOLD_OUT_LIMIT"]
print("ช่วงสำรวจ:", SURVEY_START.date(), "ถึง", SURVEY_END.date(), "| เกณฑ์เหลือขาย:", SOLD_OUT_LIMIT)
pd.read_excel(DATA / "practice" / "reference_tables.xlsx", sheet_name="Settings")
""")
n.md("""
### ทวนวันที่ 1 (15–20 นาที): โหลดไฟล์และทำความสะอาดโดยไม่ทับข้อมูลดิบ

- เก็บคอลัมน์ดิบไว้เสมอ เขียนผลลงคอลัมน์ใหม่ (`Price_clean`, `Open_Date_clean`)
- ข้อความ → ตัวเลข: `pd.to_numeric(..., errors="coerce")` (แปลงไม่ได้ = ว่าง `NaN`)
- วันที่: ปี พ.ศ. ต้องแปลงเป็น ค.ศ. ก่อน (ลบ 543) · วันที่ที่ไม่มีจริง เช่น 31/02 = ว่าง `NaT`

ด้านล่างคือฟังก์ชันทำความสะอาดที่ใช้ทั้งหลักสูตร (โค้ดจริงจาก `qc_pipeline.py`) อธิบายทีละบรรทัดได้ แต่ไม่ต้องให้ผู้เรียนพิมพ์เอง
""")
n.source(qc.to_date, qc.bad_date_format, qc.clean_text, qc.clean, note="จาก qc_pipeline.py")
n.code("""
raw = pd.read_excel(DATA / "practice" / "housing_round_current_2569H1.xlsx")
condo_raw = pd.read_excel(DATA / "practice" / "condo_round_current_2569H1.xlsx")
df = clean(raw)
condo = clean(condo_raw)
print("บ้านจัดสรร", df.shape, "| อาคารชุด", condo.shape)
df[["Row_No", "Price", "Price_clean", "Open_Date", "Open_Date_clean"]][df["Open_Date_bad_format"] | df["Price_raw_is_text"]]
""")
n.md("""
### ตรรกะบนทั้งคอลัมน์
- Excel `AND / OR / NOT` → pandas `&  |  ~`
- **ทุกเงื่อนไขต้องมีวงเล็บของตัวเอง**
- `.astype(int)` เปลี่ยน True/False เป็น 1/0

> วิทยากร: จะมีคนพิมพ์ `and` ระหว่างสองคอลัมน์ แล้วเจอ error *"The truth value of a Series is ambiguous"* ให้ฉลองเลย แล้วค่อยอธิบายว่า `and` ใช้กับค่าเดียว ส่วน `&` ใช้กับทั้งคอลัมน์
""")
n.code("""
a = df["Status"] == "ขายหมด"
b = df["Remaining"] >= SOLD_OUT_LIMIT
print("ขายหมด:", a.sum(), "| เหลือ ≥ 6:", b.sum(), "| ทั้งสองอย่าง (&):", (a & b).sum(), "| อย่างใดอย่างหนึ่ง (|):", (a | b).sum())
""")

# ---------------------------------------------------------------- block 1
n.md("""
---
## ช่วงที่ 1 (08.30–10.30) · สถานะโครงการและข้อมูลวันที่

ความหมายสถานะ (ชีต `Status_List`):

| สถานะ | เงื่อนไข |
|---|---|
| เปิดขาย | วันเปิดขายไม่เกินสิ้นช่วงสำรวจ · เหลือขาย **ตั้งแต่ 6** หน่วย |
| ขายหมด | เหลือขาย **น้อยกว่า 6** หน่วย |
| ชะลอการขาย | หยุดขายชั่วคราว |
| ยังไม่เปิดขาย (โครงการในอนาคต) | วันเปิดขายอยู่ **หลัง** ช่วงสำรวจ · **ต้องยังไม่มียอดขาย** |
""")
n.md("#### S01 · โครงการในอนาคตต้องยังไม่มียอดขาย")
n.code("""
df["chk_S01"] = ((df["Status"] == "ยังไม่เปิดขาย") & ((df["Sold_Total"] > 0) | (df["Sold_New"] > 0))).astype(int)
df.loc[df["chk_S01"] == 1, ["Row_No", "Project_Name", "Status", "Open_Date_clean", "Sold_Total", "Sold_New"]]
""")
n.md("""
#### S02 · สถานะต้องสอดคล้องกับวันเปิดขายและช่วงสำรวจ
- วันเปิดขาย **หลัง** สิ้นช่วงสำรวจ → สถานะต้องเป็น "ยังไม่เปิดขาย"
- สถานะ "ยังไม่เปิดขาย" → วันเปิดขายต้องอยู่หลังสิ้นช่วงสำรวจ
""")
n.code("""
opened = df["Status"].isin(["เปิดขาย", "ขายหมด", "ชะลอการขาย"])
od = df["Open_Date_clean"]
df["chk_S02"] = (((od > SURVEY_END) & opened) | ((df["Status"] == "ยังไม่เปิดขาย") & (od <= SURVEY_END))).astype(int)
df.loc[df["chk_S02"] == 1, ["Row_No", "Project_Name", "Status", "Open_Date_clean"]]
""")
n.md("""
#### S03 · สถานะต้องไม่ขัดกับหมายเหตุ
ตัวอย่างจาก QC: ระบุว่า "เปิดขาย" แต่หมายเหตุเขียนว่า "ชะลอการขาย" → ค้นคำในข้อความด้วย `.str.contains()`
""")
n.code("""
df["chk_S03"] = ((df["Status"] == "เปิดขาย") & df["Remark"].astype("string").str.contains("ชะลอ", na=False)).astype(int)
df.loc[df["chk_S03"] == 1, ["Row_No", "Project_Name", "Status", "Remark"]]
""")
n.md("""
#### S04 · โครงการที่แบ่งเฟส: ใช้วันเปิดขายครั้งแรกของเฟสนั้น
ทุกแถวของ **โครงการ + เฟส เดียวกัน** (หลายประเภทบ้าน) ต้องมีวันเปิดขายเดียวกัน = วันเปิดขายครั้งแรกของเฟส
ถ้าในกลุ่มมีวันเปิดขายมากกว่า 1 ค่า → ติดธงทั้งกลุ่ม ให้คนตรวจว่าวันไหนคือวันแรกจริง

ใช้ `groupby(...).transform(...)` = คำนวณต่อกลุ่ม แล้วเอาผลกลับมาวางทุกแถวของกลุ่ม (คล้าย COUNTIFS ที่ลากทั้งคอลัมน์)
""")
n.code("""
df["chk_S04"] = (df.groupby(["Project_ID", "Phase"])["Open_Date_clean"].transform("nunique") > 1).astype(int)
df.loc[df["chk_S04"] == 1, ["Row_No", "Project_ID", "Phase", "House_Type", "Open_Date_clean"]].sort_values(["Project_ID", "Phase"])
""")
n.code("""
# ตัวอย่างโครงการที่มีหลายเฟส (ปกติ): แต่ละเฟสมีวันเปิดขายของตัวเอง
multi_phase = df.groupby("Project_ID")["Phase"].nunique()
example = multi_phase[multi_phase > 1].index[0]
df.loc[df["Project_ID"] == example, ["Project_ID", "Phase", "House_Type", "Status", "Open_Date_clean"]]
""")
n.md("#### S05 · S06 · สถานะกับจำนวนหน่วยเหลือขาย (เกณฑ์ 6 หน่วย)")
n.code("""
df["chk_S05"] = ((df["Status"] == "ขายหมด") & (df["Remaining"] >= SOLD_OUT_LIMIT)).astype(int)
df["chk_S06"] = ((df["Status"] == "เปิดขาย") & (df["Remaining"] < SOLD_OUT_LIMIT)).astype(int)
df.loc[(df["chk_S05"] == 1) | (df["chk_S06"] == 1), ["Row_No", "Project_Name", "Status", "Remaining", "chk_S05", "chk_S06"]]
""")
n.md("**รวมเป็นฟังก์ชัน** (โค้ดจริงใน `qc_pipeline.py`) แล้วเช็กว่าผลเท่ากับที่ทำทีละข้อ")
n.source(qc.rules_status)
n.code("""
check = rules_status(clean(raw), ref)
cols = ["chk_S01", "chk_S02", "chk_S03", "chk_S04", "chk_S05", "chk_S06"]
assert check[cols].equals(df[cols]), "ผลไม่ตรงกัน"
df[cols].sum().to_frame("แถวที่ไม่ผ่าน")
""")

# ---------------------------------------------------------------- block 2
n.md("""
---
## ช่วงที่ 2 (10.30–12.00) · ยอดขายและจำนวนหน่วยที่อยู่อาศัย

| กฎ | ประโยคจาก QC |
|---|---|
| U01 | หน่วยทั้งหมด = หน่วยที่ยังไม่สร้าง + หน่วยกำลังก่อสร้าง + หน่วยก่อสร้างแล้วเสร็จ |
| U02 | หน่วยทั้งหมด = หน่วยขายได้ทั้งหมด + หน่วยเหลือขาย |
| U03 | หน่วยในผังต้องเท่ากับผลรวมของหน่วยที่อยู่อาศัยทุกประเภท |
| N01 | เปิดขายใหม่ในช่วงสำรวจ: ยอดขายสะสม = ยอดขายใหม่ |
| N02 | โครงการเก่า: ยอดขายสะสม > ยอดขายใหม่ |
""")
n.code("""
df["chk_U01"] = (df["Total_Units"] != df["Unbuilt"] + df["Under_Construction"] + df["Finished"]).astype(int)
df["chk_U02"] = (df["Total_Units"] != df["Sold_Total"] + df["Remaining"]).astype(int)
df.loc[(df["chk_U01"] == 1) | (df["chk_U02"] == 1),
       ["Row_No", "Project_Name", "Total_Units", "Unbuilt", "Under_Construction", "Finished", "Sold_Total", "Remaining", "chk_U01", "chk_U02"]]
""")
n.md("""
#### U03 · หน่วยในผัง = ผลรวมทุกประเภทของโครงการ/เฟส
ขั้นตอน: รวม `Total_Units` ต่อ (โครงการ, เฟส) → เอากลับมาวางทุกแถว → เทียบกับ `Plan_Units`
ถ้ามีแถวซ้ำ (ประเภทเดียวกันกรอกสองครั้ง) ให้นับครั้งเดียว ไม่งั้นผลรวมจะเกินและติดธงผิดตัว (แถวซ้ำจะไปจับในวันที่ 3)
""")
n.code("""
sums = (df.drop_duplicates(["Project_ID", "Phase", "House_Type"])
          .groupby(["Project_ID", "Phase"])["Total_Units"].sum().rename("Units_Sum"))
tmp = df.merge(sums, left_on=["Project_ID", "Phase"], right_index=True, how="left")
df["chk_U03"] = (tmp["Plan_Units"] != tmp["Units_Sum"]).astype(int).values
tmp.loc[df["chk_U03"].values == 1, ["Row_No", "Project_ID", "Phase", "House_Type", "Plan_Units", "Total_Units", "Units_Sum"]]
""")
n.md("#### N01 · N02 · ยอดขายสะสมกับยอดขายใหม่")
n.code("""
new_in_round = (od >= SURVEY_START) & (od <= SURVEY_END) & opened
old_project = (od < SURVEY_START) & opened
df["chk_N01"] = (new_in_round & (df["Sold_Total"] != df["Sold_New"])).astype(int)
df["chk_N02"] = (old_project & (df["Sold_Total"] <= df["Sold_New"])).astype(int)
df.loc[(df["chk_N01"] == 1) | (df["chk_N02"] == 1), ["Row_No", "Project_Name", "Open_Date_clean", "Sold_Total", "Sold_New", "chk_N01", "chk_N02"]]
""")
n.md("""
> คำถามชวนคิด: โครงการเก่าที่เปิดมานาน ยอดขายสะสมเท่ากับยอดขายใหม่ได้ไหม? (ไม่ได้ เพราะแปลว่ารอบก่อน ๆ ขายไม่ได้เลย ซึ่งขัดกับข้อมูลรอบที่แล้ว วันที่ 3 จะเทียบกับรอบที่แล้วจริง)
""")
n.source(qc.rules_units_sales)
n.code("""
check = rules_units_sales(clean(raw), ref)
cols = ["chk_U01", "chk_U02", "chk_U03", "chk_N01", "chk_N02"]
assert check[cols].equals(df[cols]), "ผลไม่ตรงกัน"
df[cols].sum().to_frame("แถวที่ไม่ผ่าน")
""")

# ---------------------------------------------------------------- block 3
n.md("""
---
## ช่วงที่ 3 (13.00–14.30) · สถานะการก่อสร้าง การโอนกรรมสิทธิ์ และเงื่อนไขเฉพาะประเภท

| กฎ | ประโยคจาก QC |
|---|---|
| T01 | หน่วยโอนต้องไม่เกินหน่วยก่อสร้างแล้วเสร็จ (**ยกเว้นที่ดินเปล่า**) · อาคารชุดตรวจ **รายอาคาร** |
| T02 | หน่วยโอนต้องไม่เกินยอดขายสะสม |
| B01–B02 | วันเริ่มก่อสร้าง / วันก่อสร้างแล้วเสร็จ ต้องไม่อยู่หลังช่วงสำรวจ |
| B03–B04 | เริ่มสร้างใหม่ ≤ หน่วยที่เริ่มสร้างแล้วทั้งหมด · สร้างเสร็จใหม่ ≤ หน่วยสร้างเสร็จ |
| H01 | ที่ดินเปล่าต้องมีสถานะยังไม่ก่อสร้างเท่านั้น |
| H02 | เนื้อที่ดิน: บ้านเดี่ยว **มากกว่า** 50 ตร.ว. · บ้านแฝด **ตั้งแต่** 35 · ทาวน์เฮาส์ **ตั้งแต่** 16 |
| X01 | จำนวนหน่วยต้องเป็นจำนวนเต็ม |
""")
n.code("""
not_vacant = df["House_Type"] != "ที่ดินเปล่า"
df["chk_T01"] = (not_vacant & (df["Transferred"] > df["Finished"])).astype(int)
df["chk_T02"] = (df["Transferred"] > df["Sold_Total"]).astype(int)
df.loc[(df["chk_T01"] == 1) | (df["chk_T02"] == 1), ["Row_No", "Project_Name", "House_Type", "Finished", "Sold_Total", "Transferred", "chk_T01", "chk_T02"]]
""")
n.code("""
df["chk_B01"] = (df["Build_Start_clean"] > SURVEY_END).astype(int)
df["chk_B02"] = (df["Build_Finish_clean"] > SURVEY_END).astype(int)
df["chk_B03"] = (df["New_Start"] > df["Under_Construction"] + df["Finished"]).astype(int)
df["chk_B04"] = (df["New_Finish"] > df["Finished"]).astype(int)
df.loc[df[["chk_B01", "chk_B02", "chk_B03", "chk_B04"]].sum(axis=1) > 0,
       ["Row_No", "Project_Name", "Build_Start_clean", "Build_Finish_clean", "Under_Construction", "Finished", "New_Start", "New_Finish"]]
""")
n.md("""
#### H02 · กับดัก "มากกว่า" กับ "ตั้งแต่"
ตัวเลขเดียวกัน สูตรต่างกัน: บ้านเดี่ยว 50 ตร.ว. **ไม่ผ่าน** (ต้องมากกว่า 50) · บ้านแฝด 35 ตร.ว. **ผ่าน** (ตั้งแต่ 35)
เก็บเกณฑ์ใน dictionary แล้วใช้ `.map()` หาเกณฑ์ของแต่ละแถว (เหมือน XLOOKUP)
""")
n.code("""
LAND_MIN = {"บ้านเดี่ยว": 50, "บ้านแฝด": 35, "ทาวน์เฮาส์": 16}          # จากรายการ QC
df["land_min"] = df["House_Type"].map(LAND_MIN)
too_small_detached = (df["House_Type"] == "บ้านเดี่ยว") & (df["Land_Sqwah"] <= df["land_min"])   # ต้องมากกว่า 50
too_small_others = df["House_Type"].isin(["บ้านแฝด", "ทาวน์เฮาส์"]) & (df["Land_Sqwah"] < df["land_min"])
df["chk_H02"] = (too_small_detached | too_small_others).astype(int)

df["chk_H01"] = ((df["House_Type"] == "ที่ดินเปล่า") & (df["Under_Construction"] + df["Finished"] > 0)).astype(int)
df.loc[(df["chk_H01"] == 1) | (df["chk_H02"] == 1), ["Row_No", "Project_Name", "House_Type", "Land_Sqwah", "Under_Construction", "Finished", "chk_H01", "chk_H02"]]
""")
n.code("""
unit_cols = ["Plan_Units", "Total_Units", "Unbuilt", "Under_Construction", "Finished", "Sold_Total",
             "Sold_New", "Remaining", "Transferred", "New_Start", "New_Finish"]
df["chk_X01"] = (df[unit_cols].fillna(0) % 1 != 0).any(axis=1).astype(int)       # % 1 = เศษหลังหารด้วย 1
df.loc[df["chk_X01"] == 1, ["Row_No", "Project_Name"] + unit_cols]
""")
n.md("""
#### อาคารชุด: ตรวจการโอนเป็นรายอาคาร
ไฟล์อาคารชุดเก็บ **หนึ่งแถว = หนึ่งอาคาร** กฎ T01 จึงตรวจรายอาคารได้ทันที (ถ้ารวมทั้งโครงการก่อน อาคารที่โอนเกินจะถูกอาคารอื่นกลบ)
""")
n.code("""
condo["chk_T01"] = (condo["Transferred"] > condo["Finished"]).astype(int)
bad = condo.loc[condo["chk_T01"] == 1, "Project_ID"]
condo.loc[condo["Project_ID"].isin(bad), ["Row_No", "Project_ID", "Building_Name", "Finished", "Transferred", "chk_T01"]]
""")
n.code("""
# ถ้ารวมทั้งโครงการก่อน จะเห็นปัญหาไหม?
whole = condo[condo["Project_ID"].isin(bad)].groupby("Project_ID")[["Finished", "Transferred"]].sum()
whole["โอนเกินทั้งโครงการ?"] = whole["Transferred"] > whole["Finished"]
whole
""")
n.source(qc.rules_construction, qc.rules_house_type)
n.code("""
check = rules_house_type(rules_construction(clean(raw), ref), ref)
cols = ["chk_T01", "chk_T02", "chk_B01", "chk_B02", "chk_B03", "chk_B04", "chk_H01", "chk_H02", "chk_X01"]
assert check[cols].equals(df[cols]), "ผลไม่ตรงกัน"
df[cols].sum().to_frame("แถวที่ไม่ผ่าน")
""")

# ---------------------------------------------------------------- block 4
n.md("""
---
## ช่วงที่ 4 (14.30–16.30) · QC Notebook และรายงานรายการที่ไม่ผ่านพร้อมเหตุผล

**รหัสข้อผิดพลาด:** ทุกกฎมีรหัส (เช่น S05) หมวด ระดับ และคำอธิบายภาษาไทย อยู่ใน `qc.RULES`
- **error** = ผิดแน่นอน ต้องแก้
- **review** = ต้องให้คนตรวจหลักฐานก่อนตัดสิน (เช่น หมายเหตุขัดกับสถานะ)
""")
n.code("""
rules_table = pd.DataFrame([(k, *v) for k, v in qc.RULES.items()], columns=["code", "family", "severity", "description"])
rules_table[rules_table["code"].str[0].isin(list("CFSUNTBHX"))]
""")
n.md("""
### ใครไม่ผ่าน และเพราะอะไร
1. รวมคอลัมน์ `chk_` ของแต่ละแถว = จำนวนปัญหา
2. คอลัมน์ `codes` = รหัสที่ไม่ผ่าน · `reasons` = คำอธิบาย
3. `qc_result`: มี error → **ไม่ผ่าน** · มีแต่ review → **ต้องตรวจสอบเพิ่ม** · ไม่มีเลย → **ผ่าน**

สูตรสร้างคอลัมน์ reasons ให้ผู้เรียนคัดลอกไปใช้ได้เลย ไม่ต้องเข้าใจทุกส่วนวันนี้
""")
n.source(qc.add_reasons, qc.summary_table)
n.md("""
### รวมทุกกฎของวันที่ 1–2 เป็นฟังก์ชันเดียว แล้วรันได้ทั้งบ้านจัดสรรและอาคารชุด
> วิทยากร: นี่คือจังหวะที่ผู้เรียนเห็นว่าสิ่งที่ทำใน Excel ทั้งบ่ายเมื่อวาน ตอนนี้ใช้คลิกเดียว
""")
n.source(qc.rules_completeness_format)
n.code("""
def run_qc_day2(raw, kind):
    d = clean(raw)
    d = rules_completeness_format(d, ref)
    d = rules_status(d, ref)
    d = rules_units_sales(d, ref)
    d = rules_construction(d, ref)
    if kind == "housing":
        d = rules_house_type(d, ref)
    return add_reasons(d)

housing_qc = run_qc_day2(raw, "housing")
condo_qc = run_qc_day2(condo_raw, "condo")
housing_qc["qc_result"].value_counts().to_frame("บ้านจัดสรร").join(condo_qc["qc_result"].value_counts().to_frame("อาคารชุด"), how="outer")
""")
n.code("""
housing_qc.loc[housing_qc["n_problems"] > 0, ["Row_No", "Project_Name", "qc_result", "codes", "reasons"]].head(15)
""")
n.md("### รายงาน Excel: ชีต Issues · Summary · Checked")
n.source(qc.write_report)
n.code("""
issues_h = write_report(housing_qc, OUT / "day2_qc_report_housing.xlsx")
issues_c = write_report(condo_qc, OUT / "day2_qc_report_condo.xlsx")
print("บ้านจัดสรร: แถวที่มีปัญหา", len(issues_h), "| อาคารชุด:", len(issues_c))
summary_table(housing_qc).query("problems > 0")
""")
n.md("""
**ความสะอาดของ notebook:** Kernel → Restart & Run All เพื่อพิสูจน์ว่ารันได้ตั้งแต่ต้นจนจบ · ใส่ cell ข้อความสั้น ๆ บอกว่าแต่ละส่วนทำอะไร

**แบบฝึก (ปิดวัน):** เลือกประโยคจากรายการ QC ที่ยังไม่มีใน notebook 2 ข้อ แล้วเขียนเป็นกฎใหม่ เช่น
- หน่วยขายได้ใหม่ต้องไม่เกินหน่วยขายได้สะสม
- หน่วยเหลือขายต้องไม่ติดลบ
""")
n.code("""
# เฉลยแบบฝึก (ข้อมูลชุดนี้ไม่ได้ฝังข้อผิดพลาดสองข้อนี้ไว้ จึงควรได้ 0)
housing_qc["chk_new_gt_total"] = (housing_qc["Sold_New"] > housing_qc["Sold_Total"]).astype(int)
housing_qc["chk_negative"] = (housing_qc[["Remaining", "Sold_Total", "Total_Units"]] < 0).any(axis=1).astype(int)
housing_qc[["chk_new_gt_total", "chk_negative"]].sum()
""")
# ---------------------------------------------------------------- real data (2569 Q1–Q3)
n.md("""
---
## ข้อมูลจริง (ปี 2569 Q1–Q3)

ถึงตรงนี้ทุกกฎรันบนข้อมูลฝึกที่ฝังข้อผิดพลาดไว้ (รู้คำตอบล่วงหน้า) ส่วนนี้ลองกฎชุดเดียวกันกับ **ไฟล์สำรวจจริง** `data/real/ตัวอย่าง data ข้อมูลสำรวจQ1-Q369.xlsx`
ข้อมูลจริงไม่มีเฉลย ผลที่ได้จึงเป็น **รายการให้คนตรวจ** ไม่ใช่คะแนน

| | ข้อมูลฝึก | ข้อมูลจริง |
|---|---|---|
| ชื่อคอลัมน์ | อังกฤษ (`Total_Units`) | ไทย (`หน่วยในผัง`) |
| 1 แถว = | 1 ประเภทบ้านของโครงการ/เฟส | 1 ประเภทบ้าน **และระดับราคา** ในโครงการ (แบบสอบถาม 1 ใบมีหลายแถว) |
| รอบสำรวจ | แยกไฟล์ | 3 ไตรมาสอยู่ในชีตเดียว (คอลัมน์ `ปีสำรวจ`) |
| ช่องว่าง | ว่างจริง | ขีด `"-"` |
| วันที่ | วันที่ Excel หรือข้อความ | ข้อความ `d/m/2565` (พ.ศ.) และมีคอลัมน์เดือน/ปีแยกไว้ |
| เนื้อที่โครงการ | ตัวเลข | ข้อความ `ไร่-งาน-วา` เช่น `3-1-18` |

ตัวช่วยใหม่ใน `qc_pipeline.py` (เพิ่มต่อท้าย ไม่แก้ฟังก์ชันเดิม):
- `load_real` อ่าน xlsx ครั้งแรก (ไฟล์ใหญ่ ใช้เวลาราว 10 วินาที) แล้วเก็บสำเนา `.pkl` ไว้ใน `outputs/` ครั้งต่อไปอ่านสำเนาไม่ถึงวินาที
- `to_num` ข้อความ → ตัวเลข โดยถือว่า `"-"` = ว่าง · `be_date` วันที่ พ.ศ. → วันที่จริง · `rai_ngan_wa_to_sqwah` ไร่-งาน-วา → ตารางวา (1 ไร่ = 400 ตร.ว., 1 งาน = 100 ตร.ว.)
""")
n.source(qc.to_num, qc.be_date, qc.rai_ngan_wa_to_sqwah,
         note="จาก qc_pipeline.py (ส่วนข้อมูลจริง)\nfrom qc_pipeline import REAL_QUARTER, REAL_QNO, REAL_NAME, REAL_STATUS, REAL_SETTINGS   # ชื่อคอลัมน์/เกณฑ์ที่ฟังก์ชันใช้")
n.code("""
import time
t0 = time.perf_counter()
real_raw = qc.load_real(DATA, OUT)      # ทุกช่องเป็นข้อความ เหมือนที่เห็นใน Excel
real = qc.prepare_real(real_raw)        # สำเนาที่แปลงตัวเลข/วันที่แล้ว (real_raw ไม่ถูกแก้)
print(f"อ่านและเตรียมข้อมูล {time.perf_counter() - t0:.1f} วินาที · {len(real):,} แถว × {real_raw.shape[1]} คอลัมน์")

print(qc.to_num(pd.Series(["1,990,000", "-", "35"])).tolist(),
      qc.be_date(pd.Series(["1/11/2565", "31/2/2565", "-"])).dt.date.tolist(),
      qc.rai_ngan_wa_to_sqwah(pd.Series(["3-1-18", "10-0-0"])).tolist())

# ตรวจตัวช่วยกับคอลัมน์ที่ไฟล์แยกไว้ให้แล้ว: วันที่ต้องตรงกับเดือน/ปี · ไร่-งาน-วา ต้องตรงกับ 3 คอลัมน์
od = real["วันเปิดขาย_date"]
date_mismatch = (od.dt.month != qc.to_num(real["เปิดขาย-เดือน"])) | (od.dt.year + 543 != qc.to_num(real["เปิดขาย-ปี"]))
area3 = real["พื้นที่โครงการ (ไร่)"] * 400 + real["พื้นที่โครงการ (งาน)"] * 100 + real["พื้นที่โครงการ (ตารางวา)"]
print("วันเปิดขายแปลงไม่ได้:", od.isna().sum(), "| ไม่ตรงกับเดือน/ปี:", date_mismatch.sum(),
      "| เนื้อที่โครงการไม่ตรงกับ 3 คอลัมน์:", ((real["พื้นที่โครงการ_ตรว"] - area3).abs() > 0.01).sum())

per_q = real.groupby(qc.REAL_QUARTER).agg(แถว=(qc.REAL_QNO, "size"), แบบสอบถาม=(qc.REAL_QNO, "nunique"))
per_q["แถวต่อแบบสอบถาม (สูงสุด)"] = real.groupby([qc.REAL_QUARTER, qc.REAL_QNO]).size().groupby(level=0).max()
per_q
""")
n.md("""
### กฎเลขคณิตบนข้อมูลจริง
กฎเดียวกับช่วงที่ 2–3 และเพิ่มอีกเล็กน้อย เพราะไฟล์จริงแยกยอดขาย/เหลือขายตามสถานะก่อสร้างไว้ด้วย (โค้ดอยู่ใน `qc.real_rules_rows` เขียนแบบเดียวกับ `rules_units_sales`)

| กฎ | ตรวจอะไร |
|---|---|
| U01 | หน่วยในผัง = ยังไม่สร้าง + อยู่ระหว่างสร้าง + สร้างเสร็จ |
| U02 | หน่วยในผัง = ขายได้ + เหลือขาย |
| U04 · U05 | เหลือขาย / ขายได้ = ผลรวม 3 ช่องตามสถานะก่อสร้าง |
| N03 | ขายได้ใหม่ ≤ ขายได้ (แบบฝึกปิดวันของช่วงที่ 4) |
| T02 · T03 | โอนทั้งหมด ≤ ขายได้ · โอนใหม่ ≤ โอนทั้งหมด |
| X01 · X03 | จำนวนหน่วยไม่เป็นทศนิยม ไม่ติดลบ |
| X02 | ค่าต่ำสุด ≤ ค่าสูงสุด (ราคาขาย พื้นที่ใช้สอย เนื้อที่ดิน) |
""")
n.code("""
real = qc.real_rules_rows(real)
identities = ["chk_U01", "chk_U02", "chk_U04", "chk_U05", "chk_N03", "chk_T02", "chk_T03", "chk_X01", "chk_X02", "chk_X03"]
ident = real[identities].sum().rename("แถวที่ไม่ผ่าน").to_frame()
ident["กฎ"] = [qc.REAL_RULES[c[4:]][2] for c in identities]
display(ident)

# ได้ 0 หมด: โค้ดทำงานจริงไหม? ทดสอบด้วยการทำให้ผิดเองในสำเนา 1 แถว แล้วรันใหม่ ต้องเจอ
test = real.head(3).copy()
test.loc[test.index[0], "ขายได้"] += 1
qc.real_rules_rows(test)[["ขายได้", "เหลือขาย", "หน่วยในผัง", "chk_U02", "chk_U05"]]
""")
n.md("""
**ได้ 0 ทุกข้อ และนั่นคือผลที่ใช้ได้** ผู้ผลิตข้อมูลตรวจเลขคณิตเหล่านี้ก่อนส่งมาแล้ว (การทดสอบด้านบนยืนยันว่ากฎยังจับได้ถ้ามีผิด)
- รายงานว่า "ตรวจแล้ว ผ่านทั้งหมด" ได้เลย ไม่ต้องพยายามหาอะไรมาให้ติดธง
- ยังต้องรันทุกไตรมาส เหมือนสัญญาณกันไฟ: ไฟล์รอบหน้าอาจไม่ได้ผ่านการตรวจแบบเดียวกัน

### T01 · โอนกรรมสิทธิ์มากกว่าหน่วยสร้างเสร็จ
ลองแบบตรงไปตรงมาก่อน (ยังไม่ใส่ข้อยกเว้นที่ดินเปล่า)
""")
n.code("""
over = real["โอนกรรมสิทธิ์ทั้งหมด"] > real["สร้างเสร็จ"]          # ยังไม่ยกเว้นที่ดินเปล่า
print("โอน > สร้างเสร็จ:", over.sum(), "แถว")
display(real.loc[over].groupby([qc.REAL_QUARTER, qc.REAL_TYPE]).size().unstack(fill_value=0))
print("กฎ T01 ตามรายการ QC (ยกเว้นที่ดินเปล่า):", real["chk_T01"].sum(), "แถว",
      "| H01 ที่ดินเปล่าที่มีหน่วยกำลังสร้าง/สร้างเสร็จ:", real["chk_H01"].sum(), "แถว")
t01_vacant = real.loc[over, [qc.REAL_QUARTER, qc.REAL_QNO, qc.REAL_NAME, qc.REAL_TYPE, "หน่วยในผัง", "สร้างเสร็จ", "ขายได้", "โอนกรรมสิทธิ์ทั้งหมด"]]
t01_vacant.head(6)
""")
n.md("""
ทั้ง 84 แถวเป็น **ที่ดินเปล่า** ซึ่งโอนได้โดยไม่ต้องสร้างบ้าน = ข้อยกเว้นที่เขียนไว้ในรายการ QC พอใช้กฎ T01 ตามเอกสาร เหลือ 0
**บทเรียน:** ก่อนสรุปว่า "ผิด" ให้ดูก่อนว่าเงื่อนไขยกเว้นครบหรือยัง ข้อมูลจริงช่วยยืนยันว่าข้อยกเว้นนี้จำเป็น

### สถานะโครงการกับหน่วยเหลือขาย · ตรวจรายแถวก่อน
สถานะในไฟล์จริงมี 8 ค่า (ไม่เหมือนข้อมูลฝึก) ที่พบมากคือ "อยู่ระหว่างขาย" และ "ปิดการขาย"
ลองแบบตรงไปตรงมา: ปิดการขายต้องไม่เหลือขาย · อยู่ระหว่างขายต้องยังเหลือขาย
""")
n.code("""
st = real[qc.REAL_STATUS]
closed_left = (st == "ปิดการขาย") & (real["เหลือขาย"] > 0)
selling_none = (st == "อยู่ระหว่างขาย") & (real["เหลือขาย"] == 0)
print(f"รายแถว: ปิดการขายแต่ยังเหลือขาย {closed_left.sum():,} แถว | อยู่ระหว่างขายแต่เหลือขาย 0 {selling_none.sum():,} แถว")
pd.crosstab(st, np.where(real["เหลือขาย"] > 0, "เหลือขาย > 0", "เหลือขาย = 0"), margins=True, margins_name="รวม", colnames=["จำนวนแถว"])
""")
n.md("""
หลายพันแถวตรวจด้วยมือไม่ไหว และส่วนใหญ่ **ไม่ใช่ข้อผิดพลาด**: สถานะเป็นของ **ทั้งโครงการ** แต่แถวเป็น **รายประเภท/ระดับราคา**
ระดับราคาที่ขายหมดแล้วในโครงการที่ยังขายอยู่ เหลือขาย 0 ได้ตามปกติ

วิธีที่ถูก: รวมเป็น **1 แถวต่อโครงการต่อไตรมาส** (= แบบสอบถาม 1 ใบ) ก่อน แล้วค่อยตัดสิน (ความคิดเดียวกับ U03 ที่รวมต่อโครงการ/เฟส)
""")
n.source(qc.real_projects, qc.real_status_rules)
n.code("""
proj = qc.real_projects(real)
print("แบบสอบถามที่มีสถานะมากกว่า 1 ค่า:", (real.groupby([qc.REAL_QUARTER, qc.REAL_QNO])[qc.REAL_STATUS].nunique() > 1).sum(),
      "| โครงการ-ไตรมาสทั้งหมด:", f"{len(proj):,}")
pst = proj[qc.REAL_STATUS]
p_closed_left = (pst == "ปิดการขาย") & (proj["เหลือขาย"] > 0)
p_selling_none = (pst == "อยู่ระหว่างขาย") & (proj["เหลือขาย"] == 0)
display(pd.DataFrame({"รายแถว": [closed_left.sum(), selling_none.sum()],
                      "รวมต่อโครงการต่อไตรมาส": [p_closed_left.sum(), p_selling_none.sum()]},
                     index=["ปิดการขาย แต่เหลือขาย > 0", "อยู่ระหว่างขาย แต่เหลือขาย = 0"]))
print("โครงการที่ปิดการขายแต่ยังเหลือ: เหลือกี่หน่วย")
proj.loc[p_closed_left, "เหลือขาย"].value_counts().sort_index().rename("โครงการ-ไตรมาส").to_frame().T
""")
n.md("""
- "อยู่ระหว่างขาย แต่เหลือ 0" หายไปหมดเมื่อดูทั้งโครงการ
- "ปิดการขาย แต่ยังเหลือ" ทุกโครงการเหลือ **1–5 หน่วย** = เกณฑ์ 6 หน่วยแบบเดียวกับกฎ S05/S06 ในช่วงที่ 1 → ผู้ผลิตใช้เกณฑ์เดียวกัน

ใช้กฎ S01 · S05 · S06 ระดับโครงการ (เกณฑ์ 6 หน่วยอยู่ใน `qc.REAL_SETTINGS`):
""")
n.code("""
proj = qc.real_status_rules(proj)
display(proj[["chk_S01", "chk_S05", "chk_S06"]].sum().rename("โครงการ-ไตรมาส").to_frame().T)
s06 = proj[proj["chk_S06"] == 1]
display(s06.groupby(qc.REAL_QUARTER).size().rename("S06").to_frame().T)
s06.sort_values(["เหลือขาย", qc.REAL_QUARTER])[[qc.REAL_QUARTER, qc.REAL_QNO, qc.REAL_NAME, "ประเภท", qc.REAL_STATUS,
                                                 "หน่วยในผัง", "ขายได้", "เหลือขาย", "แถว"]].head(8)
""")
n.md("""
**สรุปการตรวจสถานะ:** หลายพันแถว (รายแถว) → 139 โครงการ-ไตรมาส ที่ยังเขียนว่า "อยู่ระหว่างขาย" ทั้งที่เหลือไม่ถึง 6 หน่วย (S06)
ตั้งเป็น **review** ไม่ใช่ error: บางโครงการอาจยังขายจริง (เช่น เหลือแปลงมุม หรือรอขายต่อเฟสใหม่) ทีมสำรวจตัดสินว่าควรเปลี่ยนเป็น "ปิดการขาย" หรือไม่

บันทึกผลวันนี้เป็นไฟล์เดียว ส่งต่อให้ทีมตรวจ:
""")
n.code("""
status_rows = pd.DataFrame({"รายแถว": [closed_left.sum(), selling_none.sum()],
                            "รวมต่อโครงการต่อไตรมาส": [p_closed_left.sum(), p_selling_none.sum()]},
                           index=["ปิดการขาย แต่เหลือขาย > 0", "อยู่ระหว่างขาย แต่เหลือขาย = 0"]).reset_index(names="ตรวจ")
status_hits = proj[proj[["chk_S01", "chk_S05", "chk_S06"]].sum(axis=1) > 0].drop(columns=["q_key", "name_key"])
with pd.ExcelWriter(OUT / "real_day2_issues.xlsx") as xw:
    ident.reset_index(names="rule").to_excel(xw, sheet_name="Identities", index=False)
    t01_vacant.to_excel(xw, sheet_name="T01_Vacant_Land", index=False)
    status_rows.to_excel(xw, sheet_name="Status_Rows_vs_Projects", index=False)
    status_hits.to_excel(xw, sheet_name="Status_Projects", index=False)
print("บันทึก: real_day2_issues.xlsx | เลขคณิต", int(ident["แถวที่ไม่ผ่าน"].sum()), "แถว · โอนเกิน (ที่ดินเปล่า)", len(t01_vacant),
      "แถว · สถานะที่ต้องตรวจ", len(status_hits), "โครงการ-ไตรมาส")
""")

n.md("""
---
### สำหรับวิทยากร: เทียบกับเฉลยข้อผิดพลาดที่ฝังไว้ (`instructor/answer_keys/answer_key.xlsx`)
ทุกกฎควรเจอครบ (missed ว่าง) และไม่เกิน (extra ว่าง)
""")
n.code("""
codes = ["C01", "F02", "F04", "S01", "S02", "S03", "S04", "S05", "S06", "U01", "U02", "U03", "N01", "N02",
         "T01", "T02", "B01", "B02", "B03", "B04", "H01", "H02", "X01"]
KEY = Path("answer_keys/answer_key.xlsx")
display(qc.compare_with_answer_key(housing_qc, KEY, "housing", codes))
qc.compare_with_answer_key(condo_qc, KEY, "condo", [c for c in codes if c[0] != "H"])
""")
n.save("Day2_QC_rules_in_Python.ipynb")
print("day2 ok")
