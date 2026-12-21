"""qc_toolkit.py · เครื่องมือตรวจคุณภาพข้อมูลของหลักสูตร Smart Data Management (รวมทุกฟังก์ชันของวันที่ 3–4)

ใช้งาน:
    from qc_toolkit import *
    settings = load_settings("qc_settings.xlsx")
    checked = run_qc(df, settings)
    write_report(checked, "outputs/qc_report.xlsx")
ไฟล์นี้สร้างจาก instructor/build/nb_day4_easy.py
"""
import pandas as pd


def clean_website(s):
    return (s.astype(str).str.strip().str.lower()
            .str.replace(r"^https?://", "", regex=True)
            .str.replace(r"^www\.", "", regex=True)
            .str.rstrip("/"))


import re
from rapidfuzz import fuzz


def project_table(data):
    # 1 แถวต่อโครงการ (เลขที่แบบสอบถาม): ชื่อ ที่ตั้ง ผู้ประกอบการ + คีย์ที่ทำความสะอาดแล้ว
    p = data.groupby("เลขที่แบบสอบถาม").agg(
        name=("ชื่อโครงการ", "first"), province=("จังหวัด", "first"), district=("อำเภอ", "first"),
        tambon=("ตำบล", "first"), company=("ชื่อบริษัท", "first")).reset_index()
    p["name_key"] = p["name"].astype(str).str.strip().str.replace(" ", "").str.lower()        # ตัดช่องว่างทั้งหมด
    p["company_key"] = p["company"].astype(str).str.strip().str.replace(" ", "").str.lower()
    return p


def exact_duplicate_projects(data):
    # D02 · ชื่อ + ที่ตั้ง + ผู้ประกอบการ ตรงกัน (หลังทำความสะอาด) แต่คนละเลขที่แบบสอบถาม
    p = project_table(data)
    key = ["name_key", "province", "district", "tambon", "company_key"]
    n_numbers = p.groupby(key)["เลขที่แบบสอบถาม"].transform("nunique")
    return p[n_numbers > 1].sort_values(key)


def remove_phase(name):
    # ตัด เฟส / อาคาร / ตัวเลข / อักษรอังกฤษ / วงเล็บ ออก เพื่อดูว่า 2 ชื่อต่างกันแค่เฟสหรือไม่
    return re.sub(r"(เฟส|phase|อาคาร|ตึก)\s*\S*|\(.*?\)|[0-9a-zA-Z]+|[-–]", "", str(name)).replace(" ", "")


def similar_projects(data, threshold=90, ignore_phase=False):
    # D03 · ชื่อคล้ายกัน (คะแนน >= threshold) ในตำบลเดียวกัน · ignore_phase=True ไม่เอาคู่ที่ต่างกันแค่เฟส/อาคาร
    p = project_table(data)
    pairs = []
    for _, group in p.groupby(["province", "district", "tambon"]):
        rows = group.to_dict("records")
        for i in range(len(rows)):
            for j in range(i + 1, len(rows)):
                a, b = rows[i], rows[j]
                if a["name_key"] == b["name_key"]:
                    continue                                   # ชื่อตรงกันทุกตัว = แบบ exact (อีกฟังก์ชัน)
                score = fuzz.ratio(a["name_key"], b["name_key"])
                if score < threshold:
                    continue
                if ignore_phase and remove_phase(a["name"]) == remove_phase(b["name"]):
                    continue
                pairs.append({"qno_a": a["เลขที่แบบสอบถาม"], "name_a": a["name"], "qno_b": b["เลขที่แบบสอบถาม"],
                              "name_b": b["name"], "tambon": a["tambon"], "same_company": a["company_key"] == b["company_key"],
                              "score": round(score), "decision": ""})
    return pd.DataFrame(pairs, columns=["qno_a", "name_a", "qno_b", "name_b", "tambon", "same_company", "score", "decision"])


AREA_RANGE = {                   # พื้นที่ใช้สอย (ตร.ม.) ที่ยอมรับได้ต่อประเภท · ปรับได้ตามความรู้ตลาด
    "อาคารชุด": (20, 300),
    "ทาวน์เฮ้าส์": (40, 400),
    "บ้านแฝด": (60, 500),
    "บ้านเดี่ยว": (80, 1000),
    "อาคารพาณิชย์": (60, 800),
}


def area_outside_range(data):
    area = pd.to_numeric(data["พื้นที่ใช้สอยจริง-ต่ำสุด (ตรม.)"], errors="coerce")
    house_type = data["ประเภทบ้าน/ห้องชุด"]
    low = pd.to_numeric(house_type.map(lambda t: AREA_RANGE.get(t, (None, None))[0]))
    high = pd.to_numeric(house_type.map(lambda t: AREA_RANGE.get(t, (None, None))[1]))
    return (area < low) | (area > high)         # ประเภทที่ไม่มีในตาราง (เช่น ที่ดินเปล่า) ไม่ถูกตรวจ


PROVINCE_CODE = {"10": "กรุงเทพมหานคร", "11": "สมุทรปราการ", "12": "นนทบุรี", "13": "ปทุมธานี", "20": "ชลบุรี",
                 "21": "ระยอง", "24": "ฉะเชิงเทรา", "73": "นครปฐม", "74": "สมุทรสาคร"}


def check_questionnaire(data):
    # เลขที่แบบสอบถาม เช่น 69Q3-3H-13-0001 = ปี 69 · ไตรมาส 3 · โซน 3 · H บ้าน / C อาคารชุด / V วิลล่า · รหัสจังหวัด 13 · ลำดับ 0001
    qno = data["เลขที่แบบสอบถาม"].astype(str)
    out = pd.DataFrame(index=data.index)
    out["chk_qno_format"] = (~qno.str.match(r"^\d{2}Q[1-4]-\d[HCV]-\d{2}-\d{4}$")).astype(int)
    expected = data["ปีสำรวจ"].str[2:4] + "Q" + data["ปีสำรวจ"].str[-1]          # '2569-Q3' -> '69Q3'
    out["chk_qno_quarter"] = (qno.str[:4] != expected).astype(int)
    is_condo = data["ประเภทบ้าน/ห้องชุด"] == "อาคารชุด"
    out["chk_qno_type"] = ((qno.str[6] == "C") != is_condo).astype(int)
    out["chk_qno_province"] = (qno.str[8:10].map(PROVINCE_CODE) != data["จังหวัด"]).astype(int)
    return out


def check_gps(data):
    lat = pd.to_numeric(data["Lat"], errors="coerce")
    lon = pd.to_numeric(data["Long"], errors="coerce")
    out = pd.DataFrame(index=data.index)
    in_thailand = lat.between(5.5, 20.5) & lon.between(97.3, 105.7)               # กรอบประเทศไทยโดยประมาณ
    out["chk_gps_outside"] = (~in_thailand).astype(int)
    out["chk_gps_swapped"] = (lat.between(97.3, 105.7) & lon.between(5.5, 20.5)).astype(int)   # Lat กับ Long สลับกัน
    return out


def distance_km(lat1, lon1, lat2, lon2):
    # ระยะทางโดยประมาณ: 1 องศาละติจูด ≈ 111 กม. · 1 องศาลองจิจูด ≈ 108 กม. (แถวประเทศไทย)
    return (((lat1 - lat2) * 111) ** 2 + ((lon1 - lon2) * 108) ** 2) ** 0.5


def compare_quarters(data, before="2569-Q2", after="2569-Q3"):
    data = data.drop_duplicates()
    data = data.assign(q_key=data["เลขที่แบบสอบถาม"].str[5:])
    p = data.groupby(["ปีสำรวจ", "q_key"]).agg(
        name=("ชื่อโครงการ", "first"), status=("สถานะโครงการ", "first"),
        sold=("ขายได้", "sum"), left=("เหลือขาย", "sum"),
        lat=("Lat", "first"), lon=("Long", "first")).reset_index()
    m = p[p["ปีสำรวจ"] == before].merge(p[p["ปีสำรวจ"] == after], on="q_key", how="outer",
                                         suffixes=("_q2", "_q3"), indicator=True)
    m["moved_km"] = distance_km(m["lat_q2"], m["lon_q2"], m["lat_q3"], m["lon_q3"])
    return m


CLOSED = ["ปิดการขาย", "ยกเลิกการพัฒนา", "เปิดและปิดการขายในช่วงสำรวจ"]


def round_status(m):
    def label(row):
        if row["_merge"] == "right_only":
            return "ใหม่"
        if row["_merge"] == "left_only":
            return "หายไป (ปิด/ยกเลิกแล้ว)" if row["status_q2"] in CLOSED else "อาจตกหล่น"
        if row["left_q2"] > 0 and row["left_q3"] == 0:
            return "ขายหมด"
        return "ต่อเนื่อง"
    return m.apply(label, axis=1)


import re
from rapidfuzz import fuzz, process

THAI_DIGITS = str.maketrans("๐๑๒๓๔๕๖๗๘๙", "0123456789")
FORM_FIELDS = ["เลขที่แบบสอบถาม", "ชื่อโครงการ", "ประเภท", "สถานะโครงการ", "หน่วยในผัง", "ขายได้",
               "เหลือขาย", "ราคาขายต่ำสุด", "พื้นที่ใช้สอย", "ละติจูด", "ลองจิจูด"]


def to_number(text):
    # '4,590,000 บาท' -> 4590000 · '๑๒๐ ตร.ม.' -> 120 · '1.99 ล้านบาท' -> 1990000 · อ่านไม่ได้ -> None
    t = str(text).translate(THAI_DIGITS).replace(",", "")
    found = re.search(r"\d+(\.\d+)?", t)
    if not found:
        return None
    value = float(found.group())
    if re.search(r"ล้?านบาท", t):             # 'ล้านบาท' (OCR บางครั้งอ่านเป็น 'ลานบาท')
        value *= 1_000_000
    return value


def parse_form(ocr_text, min_score=70):
    # แปลงข้อความ OCR ของแบบสอบถามเป็นฟิลด์ · แต่ละบรรทัดคือ 'ชื่อช่อง: ค่า'
    # จับคู่ชื่อช่องแบบ fuzzy เพราะ OCR อ่านชื่อช่องผิดได้ (เช่น 'ซือโครงการ')
    fields = {}
    for line in str(ocr_text).splitlines():
        if ":" not in line:
            continue
        label, value = line.split(":", 1)
        match = process.extractOne(label.strip(), FORM_FIELDS, scorer=fuzz.ratio, score_cutoff=min_score)
        if match and match[0] not in fields:
            fields[match[0]] = value.strip()
    return fields


FORM_TO_FILE = {"หน่วยในผัง": "หน่วยในผัง", "ขายได้": "ขายได้", "เหลือขาย": "เหลือขาย",
                "ราคาขายต่ำสุด": "ราคาขาย/ยูนิต (ต่ำสุด)", "พื้นที่ใช้สอย": "พื้นที่ใช้สอยจริง-ต่ำสุด (ตรม.)",
                "ละติจูด": "Lat", "ลองจิจูด": "Long"}


def find_in_file(qno, electronic, min_score=90):
    # หาแถวในไฟล์อิเล็กทรอนิกส์จากเลขแบบสอบถาม · ถ้าไม่ตรงทุกตัว ลองแบบ fuzzy (OCR อ่านเลขผิด 1–2 ตัว)
    qno = str(qno).translate(THAI_DIGITS).replace(" ", "")
    numbers = electronic["เลขที่แบบสอบถาม"].drop_duplicates().tolist()
    if qno in numbers:
        return qno, "ตรงทุกตัว"
    match = process.extractOne(qno, numbers, scorer=fuzz.ratio, score_cutoff=min_score)
    if match:
        return match[0], f"fuzzy {match[1]:.0f}"
    return None, "หาไม่เจอ → คนเปิดภาพ"


def compare_form(fields, electronic, source):
    # เทียบค่าบนกระดาษกับไฟล์ ทีละช่อง · ตัวเลขยอมให้ต่างได้นิดเดียว (พิกัด 0.01 องศา)
    qno, how = find_in_file(fields.get("เลขที่แบบสอบถาม", ""), electronic)
    rows = []
    for form_field, file_col in FORM_TO_FILE.items():
        on_paper = to_number(fields.get(form_field))
        in_file = None
        if qno is not None:
            in_file = pd.to_numeric(electronic.loc[electronic["เลขที่แบบสอบถาม"] == qno, file_col], errors="coerce").iloc[0]
        tolerance = 0.01 if form_field in ("ละติจูด", "ลองจิจูด") else 0.5
        same = on_paper is not None and in_file is not None and abs(on_paper - in_file) <= tolerance
        rows.append({"source": source, "qno_found": qno, "match_by": how, "field": form_field,
                     "on_paper": on_paper, "in_file": in_file, "same": same})
    return pd.DataFrame(rows)


def prices_in_text(text):
    # ราคาทั้งหมดในเอกสาร: '1,490,000' และ '1.99 ล้านบาท'
    t = str(text).translate(THAI_DIGITS)
    values = [float(x.replace(",", "")) for x in re.findall(r"\d{1,3}(?:,\d{3})+", t)]
    values += [float(x) * 1_000_000 for x in re.findall(r"(\d+(?:\.\d+)?)\s*ล้?านบาท", t)]
    return sorted(values)


def map_link(lat, lon):
    return f"https://www.google.com/maps?q={lat},{lon}"


from pathlib import Path
from PIL import Image


def photo_info(path):
    # อ่านข้อมูลที่กล้องฝังในไฟล์ภาพ (EXIF): พิกัด GPS และวันเวลาที่ถ่าย
    exif = Image.open(path).getexif()
    gps = exif.get_ifd(0x8825)
    taken = exif.get_ifd(0x8769).get(0x9003) or exif.get(0x0132)
    to_degree = lambda v: float(v[0]) + float(v[1]) / 60 + float(v[2]) / 3600
    return {"file": Path(path).name,
            "lat": to_degree(gps[2]) if 2 in gps else None,
            "lon": to_degree(gps[4]) if 4 in gps else None,
            "taken": pd.to_datetime(taken, format="%Y:%m:%d %H:%M:%S") if taken else None}


from openpyxl import load_workbook
from openpyxl.styles import PatternFill

REASONS = {
    "U1": "หน่วยในผัง ≠ ขายได้ + เหลือขาย",
    "T1": "โอนกรรมสิทธิ์มากกว่าสร้างเสร็จ (ไม่นับที่ดินเปล่า)",
    "F1": "สถานะอนาคต แต่มียอดขาย",
    "S1": "ปิดการขาย แต่ทั้งโครงการยังเหลือขายตั้งแต่เกณฑ์",
    "P1": "ราคาต่อ ตร.ม. นอกช่วง",
    "A1": "พื้นที่ใช้สอยนอกช่วงของประเภท",
    "Q1": "รูปแบบเลขแบบสอบถามผิด",
    "Q2": "เลขแบบสอบถามไม่ตรงกับไตรมาส",
    "Q3": "ตัวอักษรประเภทในเลขไม่ตรงกับประเภท",
    "Q4": "รหัสจังหวัดในเลขไม่ตรงกับจังหวัด",
    "G1": "พิกัดอยู่นอกประเทศไทย",
    "G2": "Lat/Long สลับกัน",
}


def load_settings(path):
    # อ่านไฟล์ Excel ที่ทีมแก้ได้เอง: ชีต rules (เปิด/ปิดกฎ) · settings (เกณฑ์ตัวเลข) · area_range (ช่วงพื้นที่ต่อประเภท)
    rules = pd.read_excel(path, sheet_name="rules")
    values = pd.read_excel(path, sheet_name="settings").set_index("name")["value"].to_dict()
    area = pd.read_excel(path, sheet_name="area_range")
    return {"rules": rules.loc[rules["use"] == 1, "rule"].tolist(), **values,
            "area_range": {r["type"]: (r["min"], r["max"]) for _, r in area.iterrows()}}


def run_qc(data, settings):
    # ตรวจทุกกฎที่เปิดใน settings · ได้คอลัมน์ chk_<กฎ> (1 = มีปัญหา) + n_problems + reasons + map_link
    d = data.drop_duplicates().copy()
    num = lambda col: pd.to_numeric(d[col], errors="coerce")
    checks = {}
    checks["U1"] = num("หน่วยในผัง") != num("ขายได้") + num("เหลือขาย")
    if {"โอนกรรมสิทธิ์ทั้งหมด", "สร้างเสร็จ"} <= set(d.columns):
        checks["T1"] = (num("โอนกรรมสิทธิ์ทั้งหมด") > num("สร้างเสร็จ")) & (d["ประเภทบ้าน/ห้องชุด"] != "ที่ดินเปล่า")
    checks["F1"] = (d["สถานะโครงการ"] == "อนาคต") & (num("ขายได้") > 0)
    left_in_project = num("เหลือขาย").groupby([d["ปีสำรวจ"], d["เลขที่แบบสอบถาม"]]).transform("sum")
    checks["S1"] = (d["สถานะโครงการ"] == "ปิดการขาย") & (left_in_project >= settings["sold_out_limit"])
    ppsm = num("ราคาขาย/ยูนิต (ต่ำสุด)") / num("พื้นที่ใช้สอยจริง-ต่ำสุด (ตรม.)")
    checks["P1"] = (ppsm < settings["ppsm_min"]) | (ppsm > settings["ppsm_max"])
    low = pd.to_numeric(d["ประเภทบ้าน/ห้องชุด"].map(lambda t: settings["area_range"].get(t, (None, None))[0]))
    high = pd.to_numeric(d["ประเภทบ้าน/ห้องชุด"].map(lambda t: settings["area_range"].get(t, (None, None))[1]))
    area = num("พื้นที่ใช้สอยจริง-ต่ำสุด (ตรม.)")
    checks["A1"] = (area < low) | (area > high)
    qc = check_questionnaire(d)
    gps = check_gps(d)
    checks.update({"Q1": qc["chk_qno_format"], "Q2": qc["chk_qno_quarter"], "Q3": qc["chk_qno_type"],
                   "Q4": qc["chk_qno_province"], "G1": gps["chk_gps_outside"], "G2": gps["chk_gps_swapped"]})
    used = [r for r in REASONS if r in settings["rules"] and r in checks]
    for r in used:
        d[f"chk_{r}"] = checks[r].astype(bool).astype(int)
    chk = [f"chk_{r}" for r in used]
    d["n_problems"] = d[chk].sum(axis=1)
    d["reasons"] = d[chk].apply(lambda row: " · ".join(REASONS[c[4:]] for c in chk if row[c] == 1), axis=1)
    d["map_link"] = [map_link(a, b) for a, b in zip(d["Lat"], d["Long"])]
    return d


def write_report(checked, path, extra_sheets=None):
    # รายงาน Excel: summary · issues (ช่องที่มีปัญหาเป็นสีแดง + ลิงก์แผนที่) · ชีตเพิ่มเติม
    chk = [c for c in checked.columns if c.startswith("chk_")]
    summary = pd.DataFrame({"rule": [c[4:] for c in chk], "meaning": [REASONS[c[4:]] for c in chk],
                            "rows": [int(checked[c].sum()) for c in chk]})
    keep = ["ปีสำรวจ", "เลขที่แบบสอบถาม", "ชื่อโครงการ", "ประเภทบ้าน/ห้องชุด", "สถานะโครงการ", "จังหวัด",
            "หน่วยในผัง", "ขายได้", "เหลือขาย", "ราคาขาย/ยูนิต (ต่ำสุด)", "พื้นที่ใช้สอยจริง-ต่ำสุด (ตรม.)", "Lat", "Long"]
    issues = checked.loc[checked["n_problems"] > 0, [c for c in keep if c in checked.columns] + chk + ["n_problems", "reasons", "map_link"]]
    with pd.ExcelWriter(path) as xw:
        summary.to_excel(xw, sheet_name="summary", index=False)
        issues.to_excel(xw, sheet_name="issues", index=False)
        for name, table in (extra_sheets or {}).items():
            table.to_excel(xw, sheet_name=name[:31], index=False)
    wb = load_workbook(path)                                   # ทาสีแดงช่องที่เป็น 1 และทำลิงก์แผนที่ให้คลิกได้
    ws = wb["issues"]
    red = PatternFill("solid", fgColor="F8CBAD")
    header = [c.value for c in ws[1]]
    for row in ws.iter_rows(min_row=2):
        for cell, name in zip(row, header):
            if name in chk and cell.value == 1:
                cell.fill = red
            if name == "map_link" and cell.value:
                cell.hyperlink, cell.style = cell.value, "Hyperlink"
    wb.save(path)
    return summary, issues
