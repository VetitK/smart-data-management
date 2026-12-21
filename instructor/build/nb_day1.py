from nb_common import NB, SETUP

n = NB()
n.md("""
# วันที่ 1 · หมวดวิชาที่ 1
## การจัดโครงสร้างข้อมูลอสังหาริมทรัพย์และการตรวจสอบคุณภาพข้อมูลเบื้องต้นด้วย Excel และ Python

> **Notebook อ้างอิงสำหรับวิทยากร** (ทำเผื่อไว้ เพราะวันที่ 1 อาจมีวิทยากรอีกท่านสอน)
> ใช้ดูว่าวันนี้ต้องครอบคลุมอะไรบ้างตามเอกสารหลักสูตร 13 หน้า และใช้ปิดช่องว่างถ้าวันที่ 1 จบไม่ถึงจุดที่วันที่ 2 ต้องใช้

**ข้อมูลทั้งหมดเป็นข้อมูลสมมติ** สร้างให้หน้าตาเหมือนผลสำรวจจริง และฝังข้อผิดพลาดไว้ตามรายการ QC ของหน่วยงาน

| เวลา | หัวข้อ (ตามเอกสารหลักสูตร) | ส่วนใน notebook |
|---|---|---|
| 08.30–09.00 | พิธีเปิด | – |
| 09.00–10.30 | โครงสร้างข้อมูล หลัก Atomic Data และพจนานุกรมข้อมูล | ช่วงที่ 1 |
| 10.30–12.00 | ตรวจคุณภาพด้วย Excel: ความครบถ้วน รูปแบบราคา หน่วยพื้นที่ ความสมดุลของจำนวนหน่วย | ช่วงที่ 2 + ไฟล์ `instructor/answer_keys/Day1_Excel_QC_reference.xlsx` |
| 13.00–14.30 | พื้นฐาน Python: Jupyter ตัวแปร และเงื่อนไข | ช่วงที่ 3 |
| 14.30–16.30 | นำเข้า Excel สร้างคอลัมน์ QC ส่งออกรายงานข้อผิดพลาด | ช่วงที่ 4 |

**ผลผลิตของวัน (ตามเอกสาร):** พจนานุกรมข้อมูล · ชุดข้อมูลที่จัดโครงสร้างแล้ว · ไฟล์ Excel ที่มีกฎตรวจ · Jupyter Notebook ตรวจคุณภาพเบื้องต้น

**แนวคิดหลักของทั้งหลักสูตร:** กฎ QC หนึ่งข้อ = คำถามใช่/ไม่ใช่ หนึ่งข้อต่อหนึ่งแถว → ผลเป็น 1 (มีปัญหา) หรือ 0 (ผ่าน)
""")
n.md("""
### ไฟล์ข้อมูลกลาง (โฟลเดอร์ `data/`)

| ไฟล์ | คืออะไร |
|---|---|
| `housing_round_current_2569H1.xlsx` | ผลสำรวจบ้านจัดสรร รอบนี้ (ครึ่งปีแรก 2569) หนึ่งแถว = หนึ่งประเภทบ้านของโครงการ/เฟส |
| `housing_round_previous_2568H2.xlsx` | บ้านจัดสรร รอบที่แล้ว (ครึ่งปีหลัง 2568) ใช้วันที่ 3 |
| `condo_round_current_2569H1.xlsx` / `condo_round_previous_2568H2.xlsx` | อาคารชุด หนึ่งแถว = หนึ่งอาคาร |
| `new_launch_db_2569H1.xlsx` | ฐานข้อมูลโครงการเปิดขายใหม่ (ใช้วันที่ 3) |
| `reference_tables.xlsx` | Settings (ช่วงสำรวจ เกณฑ์ 6 หน่วย), ช่วงราคา/พื้นที่ตามประเภท, รายชื่อบริษัท, จังหวัด, รายการสถานะ, ตารางชื่อถนน |
| `data_dictionary.xlsx` | พจนานุกรมข้อมูลฉบับเต็ม (ผลผลิตวันนี้) |
| `day1_messy_example.xlsx` | ตารางตัวอย่างที่ไม่เป็น atomic สำหรับช่วงที่ 1 |
| `ocr_forms/` | ภาพแบบสอบถาม สำหรับวันที่ 4 |
""")
n.code(SETUP)

# ---------------------------------------------------------------- block 1
n.md("""
---
## ช่วงที่ 1 (09.00–10.30) · Atomic Data, โครงสร้างตาราง และพจนานุกรมข้อมูล

**ประเด็นที่ต้องพูด**
- **Atomic data:** หนึ่งช่องเก็บข้อเท็จจริงเดียว · หนึ่งแถว = หนึ่งรายการ · หนึ่งคอลัมน์ = ความหมายเดียว
- ตัวอย่างช่องที่เสีย: `"ขายได้ 45 / เหลือ 30"` มีสองข้อเท็จจริงในช่องเดียว จึงนับหรือรวมไม่ได้
- **ตารางที่ดี:** หัวตารางแถวเดียว ไม่มีเซลล์ผสาน ไม่มีแถวว่าง ไม่มีแถว "รวม" ปนในข้อมูล
- **ความสม่ำเสมอของโครงสร้าง:** ชื่อคอลัมน์ ลำดับ และชนิดข้อมูลเหมือนกันทุกรอบสำรวจ ทุกไฟล์
- ทำไมสำคัญ: สูตร Excel, PivotTable, XLOOKUP และ Python ต้องการรูปแบบนี้ทั้งหมด

**กิจกรรม (10–15 นาที):** เปิด `day1_messy_example.xlsx` ให้จับคู่หาว่าตารางนี้ผิดหลักตรงไหนบ้าง (ให้เขาเจอเซลล์ผสานเอง)
""")
n.code("""
messy = pd.read_excel(DATA / "practice" / "day1_messy_example.xlsx", header=2)   # หัวตารางอยู่แถวที่ 3
messy
""")
n.md("""
**สิ่งที่ผิดในตารางนี้ (เฉลยกิจกรรม)**
1. แถวชื่อเรื่องที่ผสานเซลล์อยู่เหนือหัวตาราง และแถว "รวม" ที่ผสานเซลล์อยู่ท้ายตาราง
2. ชื่อโครงการกับบริษัทอยู่ช่องเดียวกัน (`ชื่อ / บริษัท`)
3. ที่ตั้งสามระดับ (ตำบล, อำเภอ, จังหวัด) อยู่ช่องเดียว
4. ประเภทบ้านหลายประเภทในช่องเดียว (`บ้านเดี่ยว, ทาวน์เฮาส์`)
5. ยอดขายกับเหลือขายอยู่ช่องเดียว และบางแถวเป็นคำว่า "ขายหมด"
6. ราคามีหน่วยปนเป็นข้อความ: `4.5 ล้าน`, `2,350,000 บาท`, `6.2 ลบ.`
7. วันที่หลายรูปแบบ: `15/03/2567` (พ.ศ.), `1 ก.พ. 2566`, `2568-11-20`, และข้อความ `รอเปิดขาย`

ด้านล่างคือการแก้ทั้งหมดด้วยโค้ด ในวันที่ 1 ให้ดูเป็นตัวอย่างพอ ผู้เรียนจะเขียนเองได้ในวันที่ 2–3
""")
n.code("""
import re
import datetime as dt

t = messy[messy["ลำดับ"].notna() & (messy["ชื่อโครงการ / บริษัท"] != "รวม")].copy()   # ตัดแถวรวมออก

# 2. แยกชื่อโครงการกับบริษัท
t[["Project_Name", "Company"]] = t["ชื่อโครงการ / บริษัท"].str.split("/", n=1, expand=True)
t["Project_Name"] = t["Project_Name"].str.strip()
t["Company"] = t["Company"].str.strip()

# 3. แยกที่ตั้งเป็นสามคอลัมน์
t[["Subdistrict", "District", "Province"]] = t["ที่ตั้ง"].str.split(",", expand=True).apply(lambda c: c.str.strip())

# 5. แยกยอดขายกับเหลือขาย
nums = t["ยอดขาย"].str.extract(r"ขายได้\\s*(\\d+)\\s*/\\s*เหลือ\\s*(\\d+)")
t["Sold_Total"] = pd.to_numeric(nums[0])
t["Remaining"] = pd.to_numeric(nums[1])
t["Status"] = t["ยอดขาย"].where(t["ยอดขาย"] == "ขายหมด", "เปิดขาย")

# 6. ราคาให้เป็นบาท
def price_to_baht(text):
    s = str(text).replace(",", "").replace("บาท", "").strip()
    million = ("ล้าน" in s) or ("ลบ." in s)
    s = s.replace("ล้าน", "").replace("ลบ.", "").strip()
    value = float(s)
    return value * 1_000_000 if million else value

t["Price"] = t["ราคา"].apply(price_to_baht)

# 7. วันที่หลายรูปแบบ -> วันที่ ค.ศ.
TH_MONTH = {"ม.ค.": 1, "ก.พ.": 2, "มี.ค.": 3, "เม.ย.": 4, "พ.ค.": 5, "มิ.ย.": 6,
            "ก.ค.": 7, "ส.ค.": 8, "ก.ย.": 9, "ต.ค.": 10, "พ.ย.": 11, "ธ.ค.": 12}

def thai_date(text):
    s = str(text).strip()
    if m := re.match(r"(\\d{1,2})/(\\d{1,2})/(\\d{4})$", s):
        d, mo, y = map(int, m.groups())
    elif m := re.match(r"(\\d{4})-(\\d{1,2})-(\\d{1,2})$", s):
        y, mo, d = map(int, m.groups())
    elif m := re.match(r"(\\d{1,2})\\s*(\\S+)\\s*(\\d{4})$", s):
        d, mo, y = int(m.group(1)), TH_MONTH.get(m.group(2)), int(m.group(3))
    else:
        return pd.NaT                        # เช่น "รอเปิดขาย" -> ไม่ใช่วันที่
    if y > 2400:
        y -= 543                             # พ.ศ. -> ค.ศ.
    return pd.Timestamp(dt.date(y, mo, d))

t["Open_Date"] = t["วันเปิดขาย"].apply(thai_date)
t.loc[t["Open_Date"].isna(), "Status"] = "ยังไม่เปิดขาย"

# 4. หลายประเภทในช่องเดียว -> หนึ่งแถวต่อหนึ่งประเภท (ตารางยาว)
t["House_Type"] = t["ประเภทบ้าน"].str.split(",")
tidy = t.explode("House_Type")
tidy["House_Type"] = tidy["House_Type"].str.strip()

tidy = tidy[["Project_Name", "Company", "Subdistrict", "District", "Province", "House_Type",
             "Status", "Sold_Total", "Remaining", "Price", "Open_Date"]]
tidy
""")
n.md("""
> ⚠️ หมายเหตุสำหรับวิทยากร: หลัง explode ยอดขายของโครงการถูกคัดลอกไปทุกประเภท ในงานจริงต้องเก็บยอดขาย **แยกตามประเภท** ตั้งแต่แบบสอบถาม ซึ่งคือเหตุผลที่ไฟล์สำรวจกลางเก็บ **หนึ่งแถว = หนึ่งประเภทบ้านของโครงการ/เฟส**
""")
n.md("""
### พจนานุกรมข้อมูล (Data Dictionary)

หนึ่งแถวต่อหนึ่งคอลัมน์ บอก: ชื่อคอลัมน์ · ความหมาย · ชนิดข้อมูล · หน่วย · ค่าที่อนุญาต · บังคับกรอกหรือไม่ · ตัวอย่าง

**กติกาการตั้งชื่อ:** ใช้ภาษาเดียวกันทั้งหัวตาราง · ไม่มีช่องว่าง (ใช้ `_`) · ชื่อไม่เปลี่ยนระหว่างรอบ · รูปแบบวันที่ตกลงครั้งเดียวแล้วเขียนไว้ · บันทึกวิธีสร้างรหัสพิเศษ เช่น เลขแบบสอบถาม 2 หลักแรก = รหัสจังหวัด
""")
n.code("""
dictionary = pd.read_excel(DATA / "practice" / "data_dictionary.xlsx")
dictionary
""")
n.md("ให้ Python ช่วยร่างโครงพจนานุกรมจากไฟล์จริง แล้วดูว่าคอลัมน์ไหนยังไม่ได้อธิบาย")
n.code("""
housing = pd.read_excel(DATA / "practice" / "housing_round_current_2569H1.xlsx")

skeleton = pd.DataFrame({
    "Column": housing.columns,
    "Python_type": [str(housing[c].dtype) for c in housing.columns],
    "Missing": housing.isna().sum().values,
    "Example": [housing[c].dropna().iloc[0] if housing[c].notna().any() else None for c in housing.columns],
})
skeleton = skeleton.merge(dictionary[["Column", "Thai_Name", "Unit", "Required"]], on="Column", how="left")
skeleton
""")
n.md("""
### รายการรหัส (Code lists) และตารางแปลงค่าเดิม → ค่ามาตรฐาน

- ค่าที่อนุญาตเก็บในชีตเดียว (เช่น ชีต `Status_List` ใน `reference_tables.xlsx`) แล้วให้ drop-down ของ Excel ชี้ไปที่ชีตนั้น
- คำที่สะกดหลายแบบ ให้ทำตารางแปลง: ค่าเดิม → ค่ามาตรฐาน แล้วแปลงด้วย XLOOKUP (Excel) หรือ `.map()` (Python)
- ค่าที่แปลงไม่ได้ ต้อง **ติดธง** ให้คนดู ไม่แก้ข้อมูลดิบด้วยมือ
""")
n.code("""
status_list = pd.read_excel(DATA / "practice" / "reference_tables.xlsx", sheet_name="Status_List")
display(status_list)

house_map = {"บ้านเดี่ยว": "บ้านเดี่ยว", "บ้านเดียว": "บ้านเดี่ยว", "ทาวน์โฮม": "ทาวน์เฮาส์",
             "ทาวน์เฮาส์": "ทาวน์เฮาส์", "ตึกแถว": "อาคารพาณิชย์", "อาคารพาณิชย์": "อาคารพาณิชย์"}
raw = pd.Series(["บ้านเดียว", "ทาวน์โฮม", "ตึกแถว", "บ้านแฝด 2 ชั้น"])
std = raw.map(house_map)
pd.DataFrame({"raw": raw, "standard": std, "unmapped": std.isna().astype(int)})
""")

# ---------------------------------------------------------------- block 2
n.md("""
---
## ช่วงที่ 2 (10.30–12.00) · ตรวจคุณภาพด้วย Excel

ไฟล์สาธิต: **`instructor/answer_keys/Day1_Excel_QC_reference.xlsx`** (ชีต Data มีคอลัมน์ตรวจสีแดงต่อท้าย, ชีต Summary สรุป, ชีต Settings มีชื่อช่วง SURVEY_START / SURVEY_END / SOLD_OUT_LIMIT)

**กติกาของเรา:** หนึ่งกฎ = หนึ่งคอลัมน์ = ผล 1 (มีปัญหา) หรือ 0 (ผ่าน) · ตัวเลขเกณฑ์เก็บในชีต Settings ไม่ฝังในสูตร · ใช้ `$` ล็อกอ้างอิงเมื่อลากสูตร

**สามขั้นเขียนกฎใดก็ได้:** ใช้คอลัมน์ไหน → อะไรต้องเป็นจริง → เขียนสูตรจับกรณีที่ผิด

| เรื่อง (ตามเอกสาร) | คอลัมน์ตรวจ | สูตรตัวอย่าง (แถว 2) |
|---|---|---|
| ความครบถ้วน | `chk_blank` | `=IF((B2="")+(C2="")+...>0,1,0)` หรือ `=IF(COUNTBLANK(B2:G2)>0,1,0)` |
| ตัวเลขเก็บเป็นข้อความ | `chk_text_number` | `=IF(ISTEXT(AI2),1,0)` → แก้ด้วย `=VALUE(SUBSTITUTE(AI2,",",""))` |
| ราคาต้องเป็น "บาท" | `chk_million_baht` | `=IF(AND(ISNUMBER(AI2),AI2>0,AI2<1000),1,0)` |
| รูปแบบวันที่ | `chk_date` | `=IF(ISNUMBER(Q2),IF(YEAR(Q2)>2400,1,0),1)` (ข้อความ หรือปี พ.ศ.) |
| หน่วยพื้นที่ ตร.ว. vs ตร.ม. | `chk_land_unit` | เกินเพดานของประเภท แต่หาร 4 แล้วเข้าช่วง → น่าจะกรอกเป็น ตร.ม. (1 ตร.ว. = 4 ตร.ม.) |
| ความสมดุลของจำนวนหน่วย | `chk_sum_parts` | `=IF(S2<>T2+U2+V2,1,0)` หน่วยทั้งหมด = ยังไม่สร้าง + กำลังสร้าง + เสร็จ |
| | `chk_sum_sold` | `=IF(S2<>W2+Y2,1,0)` หน่วยทั้งหมด = ขายได้สะสม + เหลือขาย |
| สถานะกับเหลือขาย | `chk_soldout`, `chk_selling` | `=IF(AND(O2="ขายหมด",Y2>=SOLD_OUT_LIMIT),1,0)` |
| โครงการในอนาคต | `chk_future_sales` | `=IF(AND(O2="ยังไม่เปิดขาย",W2>0),1,0)` |
| เนื้อที่ดินตามประเภท (กับดัก "มากกว่า" vs "ตั้งแต่") | `chk_land_min` | `=IFS(N2="บ้านเดี่ยว",--(AE2<=50),N2="บ้านแฝด",--(AE2<35),N2="ทาวน์เฮาส์",--(AE2<16),TRUE,0)` |
| ข้อมูลซ้ำ | `chk_dup` | `=IF(COUNTIFS(H:H,H2,F:F,F2,N:N,N2)>1,1,0)` (ชื่อ + ตำบล + ประเภท) |

**ทำให้ข้อผิดพลาดมองเห็นได้**
- **Conditional Formatting:** เลือกช่วงข้อมูล → New Rule → Use a formula → `=$<คอลัมน์ total>2>0` → ระบายทั้งแถว (มีในไฟล์สาธิตแล้ว)
- **Data Validation:** drop-down ของ Status และ House_Type ชี้ไปที่ชีต Lookups · จำนวนหน่วยต้องเป็นจำนวนเต็ม ≥ 0 · ใช้ *Circle Invalid Data* หาข้อมูลเก่าที่ผิด
- **PivotTable:** Rows = จังหวัด (หรือประเภทบ้าน), Values = Sum ของคอลัมน์ตรวจแต่ละคอลัมน์ (ชีต Summary ใช้ COUNTIFS ทำแทนให้ดูไว้ก่อน)
- **ข้อมูลซ้ำ:** ติดธงก่อน ลบทีหลัง · ปุ่ม Remove Duplicates ย้อนกลับไม่ได้

> 💡 สูตร `XLOOKUP` และ `IFS` ต้องใช้ Excel รุ่นใหม่ (Microsoft 365 / 2021) ให้เช็กเครื่องที่ใช้อบรมก่อน
""")
n.md("ด้านล่างคือผลที่ไฟล์ Excel ควรได้ คำนวณด้วย Python ไว้ให้วิทยากรเทียบ (นับจำนวนแถวที่ไม่ผ่านแต่ละข้อ)")
n.code("""
h = housing.copy()
price_num = pd.to_numeric(h["Price"], errors="coerce")
expected_excel = pd.Series({
    "chk_blank": h[["Project_Name", "House_Type", "Status", "Open_Date", "Total_Units", "Price"]].isna().any(axis=1).sum(),
    "chk_text_number": h["Price"].apply(lambda v: isinstance(v, str)).sum(),
    "chk_million_baht": ((price_num > 0) & (price_num < 1000)).sum(),
    "chk_sum_parts": (h["Total_Units"] != h["Unbuilt"] + h["Under_Construction"] + h["Finished"]).sum(),
    "chk_sum_sold": (h["Total_Units"] != h["Sold_Total"] + h["Remaining"]).sum(),
    "chk_soldout": ((h["Status"] == "ขายหมด") & (h["Remaining"] >= 6)).sum(),
    "chk_selling": ((h["Status"] == "เปิดขาย") & (h["Remaining"] < 6)).sum(),
    "chk_future_sales": ((h["Status"] == "ยังไม่เปิดขาย") & (h["Sold_Total"] > 0)).sum(),
})
expected_excel.rename("แถวที่ไม่ผ่าน").to_frame()
""")

# ---------------------------------------------------------------- block 3
n.md("""
---
## ช่วงที่ 3 (13.00–14.30) · พื้นฐาน Python สำหรับตรวจข้อมูล

**เปิดด้วยประโยคนี้:** แนวคิดเหมือนเมื่อเช้าทุกอย่าง กฎคือคำถามใช่/ไม่ใช่ ต่างกันแค่โค้ดทำกับทุกแถวของทุกไฟล์ได้ด้วยการกดครั้งเดียว
ชีต = ตาราง (DataFrame) · สูตร = นิพจน์ (expression)

**Jupyter:** cell โค้ด กับ cell ข้อความ · รัน cell ด้วย `Shift+Enter` · บันทึกบ่อย ๆ · อ่าน error ให้ดู **บรรทัดสุดท้าย** ก่อน
> วิทยากร: จะมีเครื่องที่เปิดไม่ได้ในครั้งแรกแน่นอน ให้ผู้ช่วยเตรียมแก้ระหว่างที่อธิบายส่วนนี้
""")
n.code("""
# เครื่องหมาย # คือคอมเมนต์ Python ไม่รันบรรทัดนี้
print("สวัสดีทีมสำรวจ!")

# ตัวแปร: ตั้งชื่อให้ค่า (ตัวเลขสมมติ ไม่ใช่ข้อมูลจริง)
total_units = 120
unbuilt = 30
under_construction = 40
finished = 50

print(total_units == unbuilt + under_construction + finished)   # True หรือ False
print(type(total_units), type("บ้านเดี่ยว"), type(True), type(4.5))
""")
n.md("""
| Excel | Python | ความหมาย |
|---|---|---|
| `=` (ในการเทียบ) | `==` | เท่ากับ |
| `<>` | `!=` | ไม่เท่ากับ |
| `>=`, `<=` | `>=`, `<=` | |
| `AND(a,b)` | `a and b` | |
| `OR(a,b)` | `a or b` | |
| `NOT(a)` | `not a` | |
| `IF(test,1,0)` | `1 if test else 0` | |
| `TRIM(A2)` | `text.strip()` | ตัดช่องว่างหัวท้าย |
| `SUBSTITUTE(A2,",","")` | `text.replace(",", "")` | |
| `VALUE(A2)` | `float(text)` | ข้อความ → ตัวเลข |
| `XLOOKUP` จากตาราง | `dict` และ `.map()` | |
""")
n.code("""
status = "ขายหมด"
remaining = 8
SOLD_OUT_LIMIT = 6

problem = status == "ขายหมด" and remaining >= SOLD_OUT_LIMIT     # กฎเดียวกับ chk_soldout เมื่อเช้า
print("มีปัญหา?", problem)
print("ผลแบบ 1/0:", 1 if problem else 0)

if problem:
    print(f"สถานะ {status} แต่ยังเหลือขาย {remaining} หน่วย")      # f-string ใส่ค่าตัวแปรในข้อความ
else:
    print("ผ่าน")
""")
n.code("""
# ข้อความ: ทำความสะอาดแบบเดียวกับ TRIM / SUBSTITUTE / VALUE
raw_price = "  3,250,000 "
clean_price = float(raw_price.strip().replace(",", ""))
print(clean_price, type(clean_price))

name = " ชวนชม  วิลล์ บางนา "
print("[" + name.strip() + "]")
""")
n.code("""
# list = รายการ, dict = ตารางค้นหา (คล้าย XLOOKUP)
house_types = ["บ้านเดี่ยว", "บ้านแฝด", "ทาวน์เฮาส์"]
land_min = {"บ้านเดี่ยว": 50, "บ้านแฝด": 35, "ทาวน์เฮาส์": 16}

for t in house_types:
    print(t, "ต้องมีเนื้อที่ดินอย่างน้อย", land_min[t], "ตร.ว.")
""")
n.code("""
# function = สูตรที่ตั้งชื่อเองแล้วเรียกใช้ซ้ำได้
def check_land(house_type, land_sqwah):
    \"\"\"1 = เนื้อที่ดินต่ำกว่าเกณฑ์ (บ้านเดี่ยวต้อง 'มากกว่า' 50, ที่เหลือ 'ตั้งแต่')\"\"\"
    if house_type == "บ้านเดี่ยว":
        return 1 if land_sqwah <= 50 else 0
    return 1 if land_sqwah < land_min[house_type] else 0

print(check_land("บ้านเดี่ยว", 50), check_land("บ้านเดี่ยว", 51), check_land("บ้านแฝด", 35), check_land("ทาวน์เฮาส์", 15))
""")
n.md("""
**แบบฝึก (20 นาที):** เขียนการทดสอบ 3 ข้อด้วยค่าสมมติ และ **ทายผลก่อนรัน** (การทายคือหัวใจ ไม่ใช่การรัน)
1. โครงการ "เปิดขาย" เหลือขาย 4 หน่วย → มีปัญหาไหม?
2. โครงการ "ยังไม่เปิดขาย" มียอดขายสะสม 5 → มีปัญหาไหม?
3. หน่วยทั้งหมด 80 ขายได้ 50 เหลือขาย 25 → ผ่านไหม?
""")
n.code("""
# เฉลย
print(1, ("เปิดขาย" == "เปิดขาย") and (4 < 6))             # True -> มีปัญหา
print(2, ("ยังไม่เปิดขาย" == "ยังไม่เปิดขาย") and (5 > 0))  # True -> มีปัญหา
print(3, 80 != 50 + 25)                                      # True -> มีปัญหา (50 + 25 = 75)
""")

# ---------------------------------------------------------------- block 4
n.md("""
---
## ช่วงที่ 4 (14.30–16.30) · นำเข้า Excel สร้างคอลัมน์ QC และส่งออกรายงานข้อผิดพลาด

**เป้าหมายขั้นต่ำก่อนเข้าวันที่ 2:** ผู้เรียนทุกคนต้อง (1) โหลดไฟล์ Excel เป็นตารางได้ (2) เลือกคอลัมน์และกรองแถวได้ (3) สร้างคอลัมน์ `chk_` จากกฎได้ (4) บันทึกผลกลับเป็น Excel ได้
""")
n.code("""
housing = pd.read_excel(DATA / "practice" / "housing_round_current_2569H1.xlsx")
print(housing.shape)          # (จำนวนแถว, จำนวนคอลัมน์)
housing.head()
""")
n.code("""
housing.dtypes.to_frame("ชนิดข้อมูล").T
""")
n.md("""
สังเกต: `Price` เป็น `object` ไม่ใช่ตัวเลข เพราะมีบางช่องเป็นข้อความ (ปัญหาเดียวกับเมื่อเช้าที่เห็นสามเหลี่ยมเขียวใน Excel)
`Open_Date` ก็เป็น `object` เพราะมีช่องที่ไม่ใช่วันที่
""")
n.code("""
text_prices = housing[housing["Price"].apply(lambda v: isinstance(v, str))]
text_prices[["Row_No", "Project_Name", "Price"]]
""")
n.code("""
not_dates = housing[housing["Open_Date"].apply(lambda v: isinstance(v, str) or (hasattr(v, "year") and v.year > 2400))]
not_dates[["Row_No", "Project_Name", "Open_Date"]]
""")
n.code("""
# ความครบถ้วน: ช่องว่างต่อคอลัมน์
housing.isna().sum().to_frame("ช่องว่าง").query("ช่องว่าง > 0")
""")
n.code("""
# เลือกคอลัมน์ / กรองแถว
housing[["Project_ID", "Status", "Remaining"]].head()
""")
n.code("""
housing[(housing["Status"] == "เปิดขาย") & (housing["Remaining"] < 6)][["Row_No", "Project_Name", "Status", "Remaining"]]
""")
n.md("""
### คอลัมน์ QC ชุดแรก (ทั้งตารางในบรรทัดเดียว)
`(เงื่อนไข).astype(int)` เปลี่ยน True/False เป็น 1/0 · ใน pandas ใช้ `&` (และ) `|` (หรือ) `~` (ไม่) และต้องใส่วงเล็บทุกเงื่อนไข
""")
n.code("""
qc = housing.copy()
qc["Price_clean"] = pd.to_numeric(qc["Price"].astype(str).str.replace(",", ""), errors="coerce")   # ข้อความ -> ตัวเลข

required = ["Project_Name", "House_Type", "Status", "Open_Date", "Total_Units", "Price"]
qc["chk_blank"] = qc[required].isna().any(axis=1).astype(int)
qc["chk_text_number"] = qc["Price"].apply(lambda v: isinstance(v, str)).astype(int)
qc["chk_million_baht"] = ((qc["Price_clean"] > 0) & (qc["Price_clean"] < 1000)).astype(int)
qc["chk_sum_parts"] = (qc["Total_Units"] != qc["Unbuilt"] + qc["Under_Construction"] + qc["Finished"]).astype(int)
qc["chk_sum_sold"] = (qc["Total_Units"] != qc["Sold_Total"] + qc["Remaining"]).astype(int)

qc.filter(like="chk_").sum().to_frame("แถวที่ไม่ผ่าน")
""")
n.code("""
qc["n_problems"] = qc.filter(like="chk_").sum(axis=1)
issues = qc[qc["n_problems"] > 0]
summary = qc.filter(like="chk_").sum().reset_index()
summary.columns = ["rule", "problems"]

with pd.ExcelWriter(OUT / "day1_first_qc_report.xlsx") as writer:
    issues.to_excel(writer, sheet_name="Issues", index=False)
    summary.to_excel(writer, sheet_name="Summary", index=False)
    qc.to_excel(writer, sheet_name="Checked", index=False)

print("บันทึกแล้ว:", OUT / "day1_first_qc_report.xlsx", "| แถวที่มีปัญหา:", len(issues))
""")
n.md("""
---
### ปิดวันที่ 1 · สิ่งที่ส่งต่อให้วันที่ 2

- [ ] รู้ว่า atomic data คืออะไร และแก้ตารางที่ไม่ atomic ได้ (อย่างน้อยรู้ว่าต้องแก้อะไร)
- [ ] มีพจนานุกรมข้อมูล (`data/practice/data_dictionary.xlsx`)
- [ ] เขียนกฎใน Excel ที่ให้ผล 1/0 ได้ และใช้ Conditional Formatting / Data Validation เป็น
- [ ] ใน Python: `read_excel` · `head/shape/dtypes` · เลือกคอลัมน์ · กรองแถว · สร้าง `chk_` · `to_excel`

ถ้าวันที่ 1 จบไม่ถึงช่วงที่ 4 ให้ใช้ 20–30 นาทีแรกของวันที่ 2 ทวนช่วงที่ 4 นี้ก่อน
""")
n.save("Day1_Excel_and_Python_basics.ipynb")
print("day1 ok")
