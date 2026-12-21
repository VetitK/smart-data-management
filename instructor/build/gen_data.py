"""Generate the shared practice dataset for the Smart Data Management course.

Made-up survey data (housing estates + condominiums, two survey rounds) with
mistakes planted on purpose, following the QC checklist in the course outline.
Every planted mistake is written to instructor/answer_keys/answer_key.xlsx so the notebooks can
be checked: each notebook must find exactly the planted rows, and no clean row.

Run: python gen_data.py   (deterministic, seed 2569)
"""
import datetime as dt
import random
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

ROOT = Path(__file__).resolve().parent.parent.parent   # repo root
DATA = ROOT / "data"
TRAINER = ROOT / "instructor" / "answer_keys"
DATA.mkdir(exist_ok=True)
TRAINER.mkdir(exist_ok=True)

R = random.Random(2569)
D = dt.date
SURVEY_START, SURVEY_END = D(2026, 1, 1), D(2026, 6, 30)      # current round: H1 2569
PREV_START, PREV_END = D(2025, 7, 1), D(2025, 12, 31)          # previous round: H2 2568

# --------------------------------------------------------------------------- places
PROVINCES = {
    "10": ("กรุงเทพมหานคร", {
        "บางนา": ["บางนาเหนือ", "บางนาใต้"], "ประเวศ": ["ประเวศ", "หนองบอน"],
        "มีนบุรี": ["มีนบุรี", "แสนแสบ"], "บางแค": ["บางแค", "หลักสอง"],
        "ลาดกระบัง": ["ลาดกระบัง", "ทับยาว"], "สายไหม": ["สายไหม", "ออเงิน"]},
        ["ถนนบางนา-ตราด", "ถนนกาญจนาภิเษก", "ถนนรามคำแหง", "ถนนสุวินทวงศ์", "ถนนเพชรเกษม", "ถนนสายไหม"],
        (13.66, 13.90, 100.40, 100.80)),
    "11": ("สมุทรปราการ", {
        "บางพลี": ["บางพลีใหญ่", "บางแก้ว"], "เมืองสมุทรปราการ": ["แพรกษา", "บางเมือง"],
        "บางเสาธง": ["บางเสาธง", "ศีรษะจรเข้ใหญ่"]},
        ["ถนนเทพารักษ์", "ถนนกิ่งแก้ว", "ถนนศรีนครินทร์", "ถนนบางนา-ตราด"],
        (13.52, 13.66, 100.58, 100.85)),
    "12": ("นนทบุรี", {
        "บางใหญ่": ["บางม่วง", "เสาธงหิน"], "บางบัวทอง": ["บางรักพัฒนา", "พิมลราช"],
        "ปากเกร็ด": ["บางตลาด", "คลองพระอุดม"]},
        ["ถนนรัตนาธิเบศร์", "ถนนกาญจนาภิเษก", "ถนนแจ้งวัฒนะ", "ถนนบางกรวย-ไทรน้อย"],
        (13.84, 13.95, 100.35, 100.52)),
    "13": ("ปทุมธานี", {
        "ลำลูกกา": ["คูคต", "ลาดสวาย"], "คลองหลวง": ["คลองหนึ่ง", "คลองสอง"],
        "ธัญบุรี": ["ประชาธิปัตย์", "รังสิต"]},
        ["ถนนลำลูกกา", "ถนนพหลโยธิน", "ถนนรังสิต-นครนายก", "ถนนคลองหลวง"],
        (13.96, 14.10, 100.55, 100.75)),
}
SURVEY_BOX = (13.45, 14.15, 100.25, 100.95)   # lat_min, lat_max, lon_min, lon_max

COMPANIES = [  # official name, website (all made up)
    ("บริษัท ชวนชม แลนด์ จำกัด (มหาชน)", "chuanchomland.co.th"),
    ("บริษัท ร่มรื่น เรียลเอสเตท จำกัด", "romruen-realestate.com"),
    ("บริษัท ภูมิใจ พร็อพเพอร์ตี้ จำกัด", "phumjai-property.com"),
    ("บริษัท สิริพิมาน โฮม จำกัด", "siripimanhome.co.th"),
    ("บริษัท ณ ริมน้ำ ดีเวลลอปเม้นท์ จำกัด", "narimnam-dev.com"),
    ("บริษัท กรีนเฮเว่น เอสเตท จำกัด (มหาชน)", "greenhaven-estate.co.th"),
    ("บริษัท บ้านดี คอนสตรัคชั่น จำกัด", "baandee-construction.com"),
    ("บริษัท ฟ้าคราม โฮลดิ้ง จำกัด", "fahkramholding.com"),
    ("บริษัท ทองพูน เคหะ จำกัด", "thongpoon-kheha.co.th"),
    ("บริษัท อรุณรุ่ง แอสเซ็ท จำกัด (มหาชน)", "arunrung-asset.co.th"),
    ("บริษัท บุญมา ที่ดิน จำกัด", "boonma-land.com"),
    ("บริษัท ลดาวัลย์ เรสซิเดนซ์ จำกัด", "ladawan-residence.com"),
]
BRAND = {
    0: "ชวนชม", 1: "ร่มรื่น", 2: "ภูมิใจ", 3: "สิริพิมาน", 4: "ณ ริมน้ำ", 5: "กรีนเฮเว่น",
    6: "บ้านดี", 7: "ฟ้าคราม", 8: "ทองพูน", 9: "อรุณรุ่ง", 10: "บุญมา", 11: "ลดาวัลย์",
}
HOUSE_SUFFIX = ["วิลล์", "พาร์ค", "โฮม", "การ์เด้น", "เลค", "ซิตี้", "เพลส", "วิลเลจ", "ไพรด์", "เนเจอร์", "ทาวน์", "เอเวนิว"]
CONDO_SUFFIX = ["คอนโด", "เรสซิเดนซ์", "สเตชั่น", "สกาย", "ลอฟท์", "ไฮทส์"]

# --------------------------------------------------------------------------- type specs
# gen_* = what clean data looks like; the reference table holds the wider accepted ranges
TYPES = {
    "บ้านเดี่ยว":   dict(units=(20, 150), land=(52, 100), area=(150, 300), front=(12, 20), floors=(1, 3), ppsm=(28000, 45000)),
    "บ้านแฝด":     dict(units=(20, 100), land=(36, 48), area=(120, 170), front=(9, 12), floors=(2, 2), ppsm=(24000, 38000)),
    "ทาวน์เฮาส์":   dict(units=(30, 250), land=(17, 28), area=(90, 150), front=(5, 6.5), floors=(2, 3), ppsm=(20000, 32000)),
    "อาคารพาณิชย์": dict(units=(10, 60), land=(16, 24), area=(160, 240), front=(4, 5), floors=(3, 4), ppsm=(22000, 35000)),
    "ที่ดินเปล่า":   dict(units=(5, 40), land=(60, 200), ppsw=(15000, 45000)),
}
TYPE_RANGES = pd.DataFrame([
    # House_Type, Price_Min, Price_Max, Area_Min, Area_Max, Frontage_Min, Frontage_Max, Floors_Min, Floors_Max, Land_Min, Land_Rule, Land_Max, Land_Price_Sqwah_Min, Land_Price_Sqwah_Max
    ["บ้านเดี่ยว",   3_000_000, 25_000_000, 120, 400, 10, 30, 1, 3, 50, "มากกว่า", 150, None, None],
    ["บ้านแฝด",     2_000_000, 9_000_000, 100, 220, 8, 15, 1, 3, 35, "ตั้งแต่", 70, None, None],
    ["ทาวน์เฮาส์",   1_000_000, 6_000_000, 70, 200, 4, 8, 2, 4, 16, "ตั้งแต่", 40, None, None],
    ["อาคารพาณิชย์", 2_500_000, 12_000_000, 120, 320, 4, 6, 3, 5, None, None, 35, None, None],
    ["ที่ดินเปล่า",   None, None, None, None, None, None, None, None, None, None, None, 8_000, 80_000],
], columns=["House_Type", "Price_Min", "Price_Max", "Area_Min", "Area_Max", "Frontage_Min", "Frontage_Max",
            "Floors_Min", "Floors_Max", "Land_Min", "Land_Rule", "Land_Max", "Land_Price_Sqwah_Min", "Land_Price_Sqwah_Max"])
CONDO_RANGES = pd.DataFrame([["ห้องชุด", 1_000_000, 20_000_000, 40_000, 250_000, 22, 150, 4, 60, 2.6, 4.5]],
                            columns=["Unit_Type", "Price_Min", "Price_Max", "Price_Sqm_Min", "Price_Sqm_Max",
                                     "Size_Min", "Size_Max", "Floors_Min", "Floors_Max", "Height_per_Floor_Min", "Height_per_Floor_Max"])

S_SELL, S_SOLDOUT, S_PAUSE, S_FUTURE = "เปิดขาย", "ขายหมด", "ชะลอการขาย", "ยังไม่เปิดขาย"
SELL_REMARKS = ["", "", "", "มีโปรโมชันส่วนลดเงินสด", "เพิ่มแบบบ้านใหม่", "ฟรีค่าธรรมเนียมการโอน"]


def rdate(a, b):
    return a + dt.timedelta(days=R.randint(0, (b - a).days))


def rint(a, b):
    return R.randint(a, b)


# --------------------------------------------------------------------------- project skeletons
used_names = set()


def make_name(brand, suffixes, place):
    for _ in range(200):
        n = f"{brand} {R.choice(suffixes)} {place}"
        if n not in used_names:
            used_names.add(n)
            return n
    raise RuntimeError("name space exhausted")


def place_pick():
    prov = R.choice(list(PROVINCES))
    pname, districts, roads, box = PROVINCES[prov]
    dist = R.choice(list(districts))
    sub = R.choice(districts[dist])
    return prov, pname, dist, sub, R.choice(roads), box


q_seq = {p: 0 for p in PROVINCES}


def next_q(prov):
    q_seq[prov] += 1
    return f"{prov}-{q_seq[prov]:04d}"


def numbers(status, total, kind):
    """Sales + construction numbers that pass every rule. kind: old/new/future."""
    T = total
    if status == S_FUTURE:
        S = SN = 0
    elif status == S_SOLDOUT:
        S = rint(max(1, T - 5), T)
    elif status == S_PAUSE:
        S = rint(max(1, T // 4), max(1, T - 6))
    else:
        S = rint(1, T - 6)
    if status != S_FUTURE:
        SN = S if kind == "new" else rint(0, min(S - 1, 30))
    rem = T - S
    if status == S_FUTURE:
        F = UC = 0
    elif kind == "new":
        F, UC = 0, rint(0, T)
    else:
        F = rint(max(S // 2, 0), T) if status != S_SOLDOUT else rint(max(T - 10, 0), T)
        UC = rint(0, T - F)
    UB = T - F - UC
    TR = rint(0, min(F, S))
    NS = rint(0, min(15, UC + F))
    NF = rint(0, min(10, F))
    return dict(Total_Units=T, Unbuilt=UB, Under_Construction=UC, Finished=F, Sold_Total=S, Sold_New=SN,
                Remaining=rem, Transferred=TR, New_Start=NS, New_Finish=NF)


def build_dates(open_date, n, kind):
    bs = bf = None
    if n["Under_Construction"] + n["Finished"] > 0:
        lo = open_date - dt.timedelta(days=200 if kind == "old" else 120)
        hi = min(open_date + dt.timedelta(days=250), SURVEY_END - dt.timedelta(days=200 if n["Finished"] else 1))
        if hi < lo:
            hi = lo
        bs = rdate(lo, hi)
        if n["Finished"]:
            bf = rdate(bs + dt.timedelta(days=180), SURVEY_END)
    return bs, bf


def housing_projects(n_projects):
    rows, projects = [], []
    for i in range(n_projects):
        prov, pname, dist, sub, road, box = place_pick()
        c = R.randrange(len(COMPANIES))
        roll = R.random()
        if roll < 0.12:
            status, kind = S_FUTURE, "future"
        elif roll < 0.27:
            status, kind = S_SELL, "new"
        elif roll < 0.42:
            status, kind = S_SOLDOUT, "old"
        elif roll < 0.50:
            status, kind = S_PAUSE, "old"
        else:
            status, kind = S_SELL, "old"
        vacant_only = R.random() < 0.05
        name = make_name(BRAND[c], HOUSE_SUFFIX, dist if R.random() < 0.6 else road.replace("ถนน", ""))
        pid = f"H-{prov}-{i + 1:03d}"
        proj = dict(Project_ID=pid, Project_Name=name, Province_Code=prov, Province=pname, District=dist,
                    Subdistrict=sub, Company=COMPANIES[c][0], Website=f"https://www.{COMPANIES[c][1]}/{pid.lower()}",
                    Road=road, Soi=f"ซอย {rint(1, 80)}" if R.random() < 0.7 else "", box=box,
                    Questionnaire_No=next_q(prov), status=status, kind=kind)
        projects.append(proj)
        phases = [(1, status, kind)]
        if kind == "old" and status == S_SELL and R.random() < 0.3:
            phases.append((2, S_SELL, R.choice(["old", "new"])))
        for ph, st, kd in phases:
            if kd == "future":
                od = rdate(SURVEY_END + dt.timedelta(days=15), SURVEY_END + dt.timedelta(days=170))
            elif kd == "new":
                od = rdate(SURVEY_START, SURVEY_END - dt.timedelta(days=10))
            else:
                od = rdate(D(2019, 1, 1), D(2025, 12, 20))
            if vacant_only:
                types = ["ที่ดินเปล่า"]
            else:
                types = R.sample(["บ้านเดี่ยว", "บ้านแฝด", "ทาวน์เฮาส์", "อาคารพาณิชย์"], k=R.choice([1, 1, 2, 2, 3]))
                if R.random() < 0.06:
                    types.append("ที่ดินเปล่า")
            lat = round(R.uniform(box[0], box[1]), 6)
            lon = round(R.uniform(box[2], box[3]), 6)
            for t in types:
                spec = TYPES[t]
                total = rint(*spec["units"])
                if st == S_SELL and total < 12:
                    total = 12
                n = numbers(st, total, kd)
                if t == "ที่ดินเปล่า":
                    n.update(Unbuilt=total, Under_Construction=0, Finished=0, New_Start=0, New_Finish=0,
                             Transferred=rint(0, n["Sold_Total"]))
                    land = rint(*spec["land"])
                    price = round(land * rint(*spec["ppsw"]), -4)
                    extra = dict(Land_Sqwah=land, Usable_Area_Sqm=None, Frontage_m=None, Floors=None,
                                 Price=price, Price_per_Sqm=None)
                    bs = bf = None
                else:
                    land = rint(*spec["land"])
                    area = rint(*spec["area"])
                    price = round(area * rint(*spec["ppsm"]), -4)
                    extra = dict(Land_Sqwah=land, Usable_Area_Sqm=area,
                                 Frontage_m=round(R.uniform(*spec["front"]), 1), Floors=rint(*spec["floors"]),
                                 Price=price, Price_per_Sqm=round(price / area))
                    bs, bf = build_dates(od, n, kd)
                remark = ""
                if st == S_PAUSE:
                    remark = R.choice(["ชะลอการขายชั่วคราว", "ชะลอการขายรอปรับแบบบ้าน", "ชะลอการขายเนื่องจากสภาพตลาด"])
                elif st == S_SELL:
                    remark = R.choice(SELL_REMARKS)
                elif st == S_FUTURE:
                    remark = "เตรียมเปิดขายครึ่งปีหลัง"
                if t == "ที่ดินเปล่า" and st != S_PAUSE:
                    remark = "ขายที่ดินเปล่า สร้างบ้านตามแบบ"
                rows.append(dict(
                    Questionnaire_No=proj["Questionnaire_No"], Province_Code=prov, Province=pname, District=dist,
                    Subdistrict=sub, Project_ID=pid, Project_Name=name, Phase=ph, Company=proj["Company"],
                    Road=road, Soi=proj["Soi"], Website=proj["Website"], House_Type=t, Status=st, Remark=remark,
                    Open_Date=od, Plan_Units=None, **n, Build_Start=bs, Build_Finish=bf, **extra,
                    Latitude=lat, Longitude=lon, _kind=kd))
    df = pd.DataFrame(rows)
    df["Plan_Units"] = df.groupby(["Project_ID", "Phase"])["Total_Units"].transform("sum")
    return df, projects


def condo_projects(n_projects):
    rows = []
    for i in range(n_projects):
        prov, pname, dist, sub, road, box = place_pick()
        c = R.randrange(len(COMPANIES))
        roll = R.random()
        if roll < 0.12:
            st, kd = S_FUTURE, "future"
        elif roll < 0.27:
            st, kd = S_SELL, "new"
        elif roll < 0.42:
            st, kd = S_SOLDOUT, "old"
        else:
            st, kd = S_SELL, "old"
        name = make_name(BRAND[c], CONDO_SUFFIX, dist)
        pid = f"C-{prov}-{i + 1:03d}"
        q = next_q(prov)
        if kd == "future":
            od = rdate(SURVEY_END + dt.timedelta(days=15), SURVEY_END + dt.timedelta(days=170))
        elif kd == "new":
            od = rdate(SURVEY_START, SURVEY_END - dt.timedelta(days=10))
        else:
            od = rdate(D(2019, 1, 1), D(2025, 12, 20))
        lat, lon = round(R.uniform(box[0], box[1]), 6), round(R.uniform(box[2], box[3]), 6)
        size = rint(24, 80)
        ppsm = rint(55000, 160000)
        price = round(size * ppsm, -4)
        for b in range(R.choice([1, 1, 2, 3])):
            total = rint(80, 600)
            n = numbers(st, total, kd)
            bs, bf = build_dates(od, n, kd)
            floors = rint(8, 40)
            rows.append(dict(
                Questionnaire_No=q, Province_Code=prov, Province=pname, District=dist, Subdistrict=sub,
                Project_ID=pid, Project_Name=name, Building_Name=f"อาคาร {'ABC'[b]}", Company=COMPANIES[c][0],
                Road=road, Website=f"https://www.{COMPANIES[c][1]}/{pid.lower()}", Status=st,
                Remark=("เตรียมเปิดขายครึ่งปีหลัง" if st == S_FUTURE else R.choice(SELL_REMARKS)),
                Open_Date=od, Plan_Units=None, **n, Build_Start=bs, Build_Finish=bf, Floors=floors,
                Height_m=round(floors * R.uniform(2.9, 3.4), 1), Unit_Size_Sqm=size, Price=price,
                Price_per_Sqm=round(price / size), Latitude=lat, Longitude=lon, _kind=kd))
    df = pd.DataFrame(rows)
    df["Plan_Units"] = df.groupby("Project_ID")["Total_Units"].transform("sum")
    return df


H, HPROJ = housing_projects(95)
C = condo_projects(30)
H = H.astype(object)
C = C.astype(object)
H0 = H.copy(deep=True)   # clean snapshot: previous round + launch DB are built from it

# --------------------------------------------------------------------------- planting
KEY = []          # (dataset, Row_No or Project_ID, rule, note)
taken_h, taken_c = set(), set()


def pick(df, taken, cond, n=1, single_row_group=False):
    """Pick n untouched row indexes matching cond (a function of the row)."""
    cand = [i for i, r in df.iterrows() if i not in taken and cond(r)]
    if single_row_group:
        sizes = df.groupby(["Project_ID"] + (["Phase"] if "Phase" in df else []))["Project_ID"].transform("size")
        cand = [i for i in cand if sizes[i] == 1]
    R.shuffle(cand)
    if len(cand) < n:
        raise RuntimeError(f"not enough candidates: {len(cand)} < {n}")
    out = cand[:n]
    taken.update(out)
    return out


def plant(df, taken, ds, rule, n, cond, fn, note, single=False, extra_rules=()):
    for i in pick(df, taken, cond, n, single):
        fn(i)
        KEY.append((ds, i, rule, note))
        for er in extra_rules:
            KEY.append((ds, i, er, note + " (ผลพ่วง)"))


h = H  # alias
isT = lambda t: (lambda r: r["House_Type"] == t)
built = lambda r: r["House_Type"] != "ที่ดินเปล่า"
old_open = lambda r: r["_kind"] == "old"

# keep rows that the round-comparison plants use out of the row-level plants
prev_only_candidates = None

# --- Day 1 / completeness + format
plant(h, taken_h, "housing", "C01", 1, lambda r: built(r) and r["_kind"] == "old", lambda i: h.at.__setitem__((i, "Project_Name"), None), "ชื่อโครงการว่าง")
plant(h, taken_h, "housing", "C01", 1, built, lambda i: (h.at.__setitem__((i, "Price"), None), h.at.__setitem__((i, "Price_per_Sqm"), None)), "ราคาว่าง")
plant(h, taken_h, "housing", "C01", 1, lambda r: built(r) and r["Status"] == S_SELL and r["_kind"] == "old", lambda i: h.at.__setitem__((i, "Status"), None), "สถานะว่าง")
plant(h, taken_h, "housing", "F01", 2, lambda r: built(r), lambda i: h.at.__setitem__((i, "Price"), round(h.at[i, "Price"] / 1e6, 2)), "กรอกราคาเป็นล้านบาท", extra_rules=("P04",))
plant(h, taken_h, "housing", "F02", 1, old_open, lambda i: h.at.__setitem__((i, "Open_Date"), "31/02/2568"), "วันที่เป็นข้อความและเป็นวันที่ที่ไม่มีจริง", single=True)
plant(h, taken_h, "housing", "F02", 1, old_open, lambda i: h.at.__setitem__((i, "Open_Date"), dt.datetime(h.at[i, "Open_Date"].year + 543, h.at[i, "Open_Date"].month, min(h.at[i, "Open_Date"].day, 28))), "ปีเป็น พ.ศ. ในช่องวันที่", single=True)
plant(h, taken_h, "housing", "F03", 1, isT("ทาวน์เฮาส์"), lambda i: h.at.__setitem__((i, "Land_Sqwah"), h.at[i, "Land_Sqwah"] * 4), "กรอกเนื้อที่ดินเป็นตารางเมตร (×4)")
plant(h, taken_h, "housing", "F03", 1, isT("บ้านแฝด"), lambda i: h.at.__setitem__((i, "Land_Sqwah"), h.at[i, "Land_Sqwah"] * 4), "กรอกเนื้อที่ดินเป็นตารางเมตร (×4)")
plant(h, taken_h, "housing", "F04", 3, built, lambda i: h.at.__setitem__((i, "Price"), f"{int(h.at[i, 'Price']):,}"), "ราคาเป็นข้อความมีจุลภาค")

# --- Day 2 / status + dates
plant(h, taken_h, "housing", "S01", 2, lambda r: r["Status"] == S_FUTURE and built(r),
      lambda i: (h.at.__setitem__((i, "Sold_Total"), 5), h.at.__setitem__((i, "Sold_New"), 5),
                 h.at.__setitem__((i, "Remaining"), h.at[i, "Total_Units"] - 5)), "โครงการในอนาคตมียอดขาย", single=True)
plant(h, taken_h, "housing", "S02", 1, lambda r: r["Status"] == S_SELL and r["_kind"] == "old",
      lambda i: h.at.__setitem__((i, "Open_Date"), D(2026, 8, 15)), "สถานะเปิดขาย แต่วันเปิดขายอยู่หลังช่วงสำรวจ", single=True)
plant(h, taken_h, "housing", "S02", 1, lambda r: r["Status"] == S_FUTURE,
      lambda i: h.at.__setitem__((i, "Open_Date"), D(2025, 3, 1)), "สถานะยังไม่เปิดขาย แต่วันเปิดขายผ่านมาแล้ว", single=True)
plant(h, taken_h, "housing", "S03", 2, lambda r: r["Status"] == S_SELL and built(r),
      lambda i: h.at.__setitem__((i, "Remark"), "ชะลอการขายชั่วคราว รอปรับราคา"), "สถานะเปิดขาย แต่หมายเหตุว่าชะลอการขาย")
multi = h.groupby(["Project_ID", "Phase"])["Project_ID"].transform("size") > 1
for i in pick(h, taken_h, lambda r: multi[r.name] and r["_kind"] == "old", 2):
    h.at[i, "Open_Date"] = h.at[i, "Open_Date"] - dt.timedelta(days=95)
    grp = h[(h["Project_ID"] == h.at[i, "Project_ID"]) & (h["Phase"] == h.at[i, "Phase"])].index
    for j in grp:
        KEY.append(("housing", j, "S04", "วันเปิดขายในเฟสเดียวกันไม่ตรงกัน (ต้องใช้วันเปิดขายครั้งแรกของเฟส)"))
plant(h, taken_h, "housing", "S05", 2, lambda r: r["Status"] == S_SOLDOUT and built(r) and r["Total_Units"] >= 30 and r["Sold_Total"] - 10 > r["Sold_New"] and r["Transferred"] <= r["Sold_Total"] - 10,
      lambda i: (h.at.__setitem__((i, "Sold_Total"), h.at[i, "Total_Units"] - 10), h.at.__setitem__((i, "Remaining"), 10)), "ขายหมดแต่เหลือขาย 10 หน่วย")
plant(h, taken_h, "housing", "S06", 2, lambda r: r["Status"] == S_SELL and r["_kind"] == "old" and built(r) and r["Sold_New"] < r["Total_Units"] - 3,
      lambda i: (h.at.__setitem__((i, "Sold_Total"), h.at[i, "Total_Units"] - 3), h.at.__setitem__((i, "Remaining"), 3)), "เปิดขายแต่เหลือขายแค่ 3 หน่วย")

# --- Day 2 / units + sales
plant(h, taken_h, "housing", "U01", 2, built, lambda i: h.at.__setitem__((i, "Unbuilt"), h.at[i, "Unbuilt"] + 5), "หน่วยทั้งหมดไม่เท่ากับผลรวมสถานะก่อสร้าง")
plant(h, taken_h, "housing", "U02", 2, lambda r: built(r) and r["Status"] in (S_SELL, S_PAUSE),
      lambda i: h.at.__setitem__((i, "Remaining"), h.at[i, "Remaining"] + 4), "หน่วยทั้งหมดไม่เท่ากับขายได้+เหลือขาย")
plant(h, taken_h, "housing", "U03", 2, built, lambda i: h.at.__setitem__((i, "Plan_Units"), h.at[i, "Plan_Units"] + 10), "หน่วยในผังไม่เท่ากับผลรวมทุกประเภท", single=True)
plant(h, taken_h, "housing", "N01", 2, lambda r: r["_kind"] == "new" and r["Sold_Total"] > 3,
      lambda i: h.at.__setitem__((i, "Sold_New"), h.at[i, "Sold_Total"] - 3), "เปิดขายใหม่ แต่ยอดขายสะสมไม่เท่ากับยอดขายใหม่")
plant(h, taken_h, "housing", "N02", 2, lambda r: r["_kind"] == "old" and r["Status"] == S_SELL and r["Sold_Total"] > 0,
      lambda i: h.at.__setitem__((i, "Sold_New"), h.at[i, "Sold_Total"]), "โครงการเก่า ยอดขายสะสมเท่ากับยอดขายใหม่")

# --- Day 2 / construction + transfer + type rules
plant(h, taken_h, "housing", "T01", 2, lambda r: built(r) and r["Finished"] + 5 <= r["Sold_Total"],
      lambda i: h.at.__setitem__((i, "Transferred"), h.at[i, "Finished"] + 5), "โอนมากกว่าหน่วยสร้างเสร็จ")
plant(h, taken_h, "housing", "T02", 1, lambda r: r["House_Type"] == "ที่ดินเปล่า" and r["Sold_Total"] + 3 <= r["Total_Units"],
      lambda i: h.at.__setitem__((i, "Transferred"), h.at[i, "Sold_Total"] + 3), "โอนมากกว่ายอดขาย")
plant(h, taken_h, "housing", "B01", 2, lambda r: r["Build_Start"] is not None and r["Build_Finish"] is None and not pd.isna(r["Build_Start"]),
      lambda i: h.at.__setitem__((i, "Build_Start"), D(2026, 9, 1)), "วันเริ่มก่อสร้างอยู่หลังช่วงสำรวจ")
plant(h, taken_h, "housing", "B02", 1, lambda r: r["Build_Finish"] is not None and not pd.isna(r["Build_Finish"]),
      lambda i: h.at.__setitem__((i, "Build_Finish"), D(2026, 10, 30)), "วันสร้างเสร็จอยู่หลังช่วงสำรวจ")
plant(h, taken_h, "housing", "B03", 1, lambda r: built(r) and r["Under_Construction"] + r["Finished"] < r["Total_Units"],
      lambda i: h.at.__setitem__((i, "New_Start"), h.at[i, "Under_Construction"] + h.at[i, "Finished"] + 4), "เริ่มสร้างใหม่มากกว่าหน่วยที่สร้างแล้ว")
plant(h, taken_h, "housing", "B04", 1, lambda r: built(r) and r["Finished"] < r["Total_Units"],
      lambda i: h.at.__setitem__((i, "New_Finish"), h.at[i, "Finished"] + 3), "สร้างเสร็จใหม่มากกว่าหน่วยสร้างเสร็จ")
plant(h, taken_h, "housing", "H01", 2, lambda r: r["House_Type"] == "ที่ดินเปล่า" and r["Total_Units"] >= 6,
      lambda i: (h.at.__setitem__((i, "Unbuilt"), h.at[i, "Unbuilt"] - 3), h.at.__setitem__((i, "Finished"), 3)), "ที่ดินเปล่ามีหน่วยสร้างเสร็จ")
plant(h, taken_h, "housing", "H02", 1, isT("บ้านเดี่ยว"), lambda i: h.at.__setitem__((i, "Land_Sqwah"), 50), "บ้านเดี่ยว 50 ตร.ว. (ต้องมากกว่า 50)")
plant(h, taken_h, "housing", "H02", 1, isT("บ้านแฝด"), lambda i: h.at.__setitem__((i, "Land_Sqwah"), 34), "บ้านแฝด 34 ตร.ว. (ต้องตั้งแต่ 35)")
plant(h, taken_h, "housing", "H02", 1, isT("ทาวน์เฮาส์"), lambda i: h.at.__setitem__((i, "Land_Sqwah"), 15), "ทาวน์เฮาส์ 15 ตร.ว. (ต้องตั้งแต่ 16)")
plant(h, taken_h, "housing", "X01", 2, lambda r: built(r) and r["Transferred"] >= 2,
      lambda i: h.at.__setitem__((i, "Transferred"), h.at[i, "Transferred"] - 0.5), "จำนวนหน่วยเป็นทศนิยม")

# --- Day 3 / price + area plausibility
def set_price(i, p):
    h.at[i, "Price"] = p
    h.at[i, "Price_per_Sqm"] = round(p / h.at[i, "Usable_Area_Sqm"])


plant(h, taken_h, "housing", "P01", 1, isT("บ้านเดี่ยว"), lambda i: set_price(i, 28_000_000), "ราคาบ้านเดี่ยวสูงเกินช่วง")
plant(h, taken_h, "housing", "P01", 1, isT("ทาวน์เฮาส์"), lambda i: set_price(i, 900_000), "ราคาทาวน์เฮาส์ต่ำกว่าช่วง")
plant(h, taken_h, "housing", "P02", 2, built, lambda i: h.at.__setitem__((i, "Price"), h.at[i, "Price"] * 10), "พิมพ์ 0 เกินมาหนึ่งตัว", extra_rules=("P04",))
plant(h, taken_h, "housing", "P04", 1, built, lambda i: h.at.__setitem__((i, "Price_per_Sqm"), h.at[i, "Price_per_Sqm"] * 2), "ราคาต่อ ตร.ม. ไม่ตรงกับราคา/พื้นที่")
plant(h, taken_h, "housing", "P05", 1, lambda r: r["House_Type"] == "ที่ดินเปล่า",
      lambda i: h.at.__setitem__((i, "Price"), h.at[i, "Land_Sqwah"] * 120_000), "ราคาที่ดินต่อ ตร.ว. สูงเกินช่วง")


def set_area(i, a):
    h.at[i, "Usable_Area_Sqm"] = a
    if not isinstance(h.at[i, "Price"], str) and not pd.isna(h.at[i, "Price"]):
        h.at[i, "Price_per_Sqm"] = round(h.at[i, "Price"] / a)


plant(h, taken_h, "housing", "A01", 1, isT("ทาวน์เฮาส์"), lambda i: set_area(i, 450), "พื้นที่ใช้สอยทาวน์เฮาส์ 450 ตร.ม.")
plant(h, taken_h, "housing", "A01", 1, isT("บ้านเดี่ยว"), lambda i: set_area(i, 60), "พื้นที่ใช้สอยบ้านเดี่ยว 60 ตร.ม.")
plant(h, taken_h, "housing", "A02", 1, isT("ทาวน์เฮาส์"), lambda i: h.at.__setitem__((i, "Frontage_m"), 15.0), "หน้ากว้างทาวน์เฮาส์ 15 ม.")
plant(h, taken_h, "housing", "A03", 1, isT("บ้านเดี่ยว"), lambda i: h.at.__setitem__((i, "Floors"), 6), "บ้านเดี่ยว 6 ชั้น")

# --- Day 3 / questionnaire number
plant(h, taken_h, "housing", "Q01", 2, lambda r: r["_kind"] in ("new", "future"), lambda i: h.at.__setitem__((i, "Questionnaire_No"), ("13" if h.at[i, "Province_Code"] != "13" else "10") + h.at[i, "Questionnaire_No"][2:]),
      "เลขแบบสอบถามขึ้นต้นไม่ตรงกับรหัสจังหวัด", single=True)

# --- Day 4 / GPS (optional topic)
plant(h, taken_h, "housing", "G01", 2, lambda r: True, lambda i: (h.at.__setitem__((i, "Latitude"), None), h.at.__setitem__((i, "Longitude"), None)), "ไม่มีพิกัด GPS", single=True)
plant(h, taken_h, "housing", "G02", 1, lambda r: True, lambda i: (h.at.__setitem__((i, "Latitude"), 14.62), h.at.__setitem__((i, "Longitude"), 100.45)), "พิกัดอยู่นอกพื้นที่สำรวจ", single=True)
plant(h, taken_h, "housing", "G03", 1, lambda r: True,
      lambda i: h.loc.__setitem__((i, ["Latitude", "Longitude"]), [h.at[i, "Longitude"], h.at[i, "Latitude"]]), "สลับละติจูดกับลองจิจูด", single=True, extra_rules=("G02",))

# --- spelling variants (standardisation, not errors): company + road
VAR_CO = {}
for i in pick(h, set(), lambda r: True, 14):
    off = h.at[i, "Company"]
    core = off.replace("บริษัท ", "").replace(" จำกัด (มหาชน)", "").replace(" จำกัด", "")
    v = R.choice([f"บจก. {core}", f"บริษัท {core.replace(' ', '')} จำกัด", off.replace(" ", "  ", 1),
                  off + " ", f"{core} จำกัด"])
    h.at[i, "Company"] = v
    VAR_CO[i] = off
for i in pick(h, set(), lambda r: r["Road"].startswith("ถนน"), 10):
    h.at[i, "Road"] = h.at[i, "Road"].replace("ถนน", R.choice(["ถ.", "ถ. ", "ถนน "]), 1)

# --- Day 3 / duplicates (append copies)
h["Row_No"] = range(1, len(h) + 1)
dups = []
src = pick(h, taken_h, lambda r: built(r) and r["Status"] == S_SELL and r["_kind"] == "old", 2, single_row_group=True)
for s in src:
    cp = h.loc[s].copy()
    cp["Project_Name"] = cp["Project_Name"] + " "      # trailing space: exact after cleaning
    dups.append(("D01", s, cp))
s = pick(h, taken_h, lambda r: built(r) and r["Status"] == S_SELL and r["_kind"] == "old", 1, single_row_group=True)[0]
cp = h.loc[s].copy()
cp["Project_Name"] = make_name(BRAND[(list(BRAND.values()).index(cp["Project_Name"].split(" ")[0]) + 3) % 12], HOUSE_SUFFIX, cp["District"])
cp["Project_ID"] = f"H-{cp['Province_Code']}-9{len(dups) + 1:02d}"
dups.append(("D02", s, cp))
s = pick(h, taken_h, lambda r: built(r) and r["Status"] == S_SELL and r["_kind"] == "old" and r["Remaining"] > 10, 1, single_row_group=True)[0]
cp = h.loc[s].copy()
nm = cp["Project_Name"]
cp["Project_Name"] = nm.replace("วิลล์", "วิล").replace("พาร์ค", "ปาร์ค").replace("โฮม", "โฮมส์").replace("การ์เด้น", "การ์เดน").replace("เลค", "เลก").replace("ซิตี้", "ซิตี").replace("เพลส", "เพลซ").replace("วิลเลจ", "วิลเลท").replace("ไพรด์", "ไพร์ด").replace("เนเจอร์", "เนเจอ").replace("ทาวน์", "ทาว").replace("เอเวนิว", "อเวนิว")
assert cp["Project_Name"] != nm
cp["Project_ID"] = f"H-{cp['Province_Code']}-9{len(dups) + 1:02d}"
cp["Sold_Total"] += 2
cp["Remaining"] -= 2
cp["Transferred"] = min(cp["Transferred"], cp["Finished"])
dups.append(("D03", s, cp))
for rule, s, cp in dups:
    cp["Row_No"] = None
    h.loc[len(h) + 1000] = cp
    new_i = h.index[-1]
    taken_h.add(new_i)
    if rule == "D01":
        for i in (s, new_i):
            KEY.append(("housing", i, "D01", "โครงการซ้ำ (ชื่อต่างกันแค่ช่องว่าง)"))
            KEY.append(("housing", i, "D02", "โครงการซ้ำ (ตัวเลขชุดเดียวกัน)"))
    elif rule == "D02":
        for i in (s, new_i):
            KEY.append(("housing", i, "D02", "ชื่อต่างกันแต่ตัวเลขเหมือนกันทุกตัว"))
    else:
        for i in list(h[h["Project_ID"] == h.at[s, "Project_ID"]].index) + [new_i]:
            KEY.append(("housing", i, "D03", "ชื่อคล้ายกัน (สะกดต่าง) ในตำบลเดียวกัน (ทุกแถวของสองโครงการ)"))
# the duplicate projects should not be counted as "new to the database" in round comparison
DUP_IDS = {cp["Project_ID"] for rule, s, cp in dups if rule != "D01"}

# shuffle rows a little so planted rows are not in blocks, then number them
h = h.sample(frac=1, random_state=7)
h["Row_No"] = range(1, len(h) + 1)

# --------------------------------------------------------------------------- previous round
cont = h[h.index.isin(H0.index) & (h["_kind"] == "old")]
prev_rows = []
for idx, r in cont.iterrows():
    base = H0.loc[idx].copy()
    sold = int(r["Sold_Total"]) - int(r["Sold_New"])          # last round = this round minus this round's new sales
    base["Sold_Total"] = sold
    base["Sold_New"] = rint(0, max(0, min(sold - 1, 20))) if sold > 0 else 0
    base["Remaining"] = base["Total_Units"] - sold
    base["Transferred"] = min(int(H0.at[idx, "Transferred"]), sold)
    prev_rows.append(base)
prev = pd.DataFrame(prev_rows)

ROUND_KEY = []
# R05: old projects missing from previous round
r05 = [p for p in prev["Project_ID"].unique() if (h[h["Project_ID"] == p].index.isin(taken_h)).sum() == 0
       and h[h["Project_ID"] == p]["Phase"].nunique() == 1]
R.shuffle(r05)
for p in r05[:2]:
    prev = prev[prev["Project_ID"] != p]
    ROUND_KEY.append(("housing", p, "R05", "โครงการเก่าแต่ไม่มีในรอบที่แล้ว (อาจตกหล่นรอบที่แล้ว)"))
    taken_h.update(h[h["Project_ID"] == p].index)
# R04: questionnaire number changed between rounds
r04 = [p for p in prev["Project_ID"].unique() if (h[h["Project_ID"] == p].index.isin(taken_h)).sum() == 0]
R.shuffle(r04)
for p in r04[:2]:
    prov = p.split("-")[1]
    newq = next_q(prov)
    h.loc[h["Project_ID"] == p, "Questionnaire_No"] = newq
    ROUND_KEY.append(("housing", p, "R04", "เลขแบบสอบถามรอบนี้ไม่ตรงกับรอบที่แล้ว"))
    taken_h.update(h[h["Project_ID"] == p].index)
# R02: cumulative sales went down
r02 = [i for i in prev.index if prev.at[i, "Project_ID"] not in {k[1] for k in ROUND_KEY}
       and not h[(h["Project_ID"] == prev.at[i, "Project_ID"])].index.isin(taken_h).any()
       and prev.at[i, "Status"] == S_SELL and prev.at[i, "Remaining"] > 20]
R.shuffle(r02)
for i in r02[:2]:
    prev.at[i, "Sold_Total"] += 15
    prev.at[i, "Remaining"] -= 15
    ROUND_KEY.append(("housing", prev.at[i, "Project_ID"], "R02", "ยอดขายสะสมลดลงจากรอบที่แล้ว"))
    taken_h.update(h[h["Project_ID"] == prev.at[i, "Project_ID"]].index)
# R03: sold out last round, selling this round
r03 = [i for i in prev.index if prev.at[i, "Project_ID"] not in {k[1] for k in ROUND_KEY}
       and not h[(h["Project_ID"] == prev.at[i, "Project_ID"])].index.isin(taken_h).any()
       and prev.at[i, "Status"] == S_SELL and prev.at[i, "Phase"] == 1
       and len(prev[prev["Project_ID"] == prev.at[i, "Project_ID"]]) == 1]
R.shuffle(r03)
i = r03[0]
prev.at[i, "Status"] = S_SOLDOUT
ROUND_KEY.append(("housing", prev.at[i, "Project_ID"], "R03", "รอบที่แล้วขายหมด แต่รอบนี้กลับมาเปิดขาย"))
taken_h.update(h[h["Project_ID"] == prev.at[i, "Project_ID"]].index)
# previous-round projects that are gone now: 2 closed (sold out, fine) + 2 missing (R01)
gone = []
for k, st in enumerate([S_SOLDOUT, S_SOLDOUT, S_SELL, S_SELL]):
    prov, pname, dist, sub, road, box = place_pick()
    c = R.randrange(len(COMPANIES))
    t = R.choice(["บ้านเดี่ยว", "ทาวน์เฮาส์"])
    total = rint(40, 120)
    sold = total - rint(0, 4) if st == S_SOLDOUT else rint(10, total - 20)
    spec = TYPES[t]
    area = rint(*spec["area"])
    price = round(area * rint(*spec["ppsm"]), -4)
    pid = f"H-{prov}-8{k:02d}"
    gone.append(dict(Questionnaire_No=next_q(prov), Province_Code=prov, Province=pname, District=dist, Subdistrict=sub,
                     Project_ID=pid, Project_Name=make_name(BRAND[c], HOUSE_SUFFIX, dist), Phase=1,
                     Company=COMPANIES[c][0], Road=road, Soi="", Website=f"https://www.{COMPANIES[c][1]}/{pid.lower()}",
                     House_Type=t, Status=st, Remark="", Open_Date=rdate(D(2019, 1, 1), D(2024, 6, 30)),
                     Plan_Units=total, Total_Units=total, Unbuilt=0, Under_Construction=0, Finished=total,
                     Sold_Total=sold, Sold_New=rint(0, 5), Remaining=total - sold, Transferred=min(sold, total - 2),
                     New_Start=0, New_Finish=0, Build_Start=D(2019, 6, 1), Build_Finish=D(2021, 3, 1),
                     Land_Sqwah=rint(*spec["land"]), Usable_Area_Sqm=area, Frontage_m=round(R.uniform(*spec["front"]), 1),
                     Floors=rint(*spec["floors"]), Price=price, Price_per_Sqm=round(price / area),
                     Latitude=round(R.uniform(box[0], box[1]), 6), Longitude=round(R.uniform(box[2], box[3]), 6)))
    if st == S_SELL:
        ROUND_KEY.append(("housing", pid, "R01", "มีในรอบที่แล้ว (ยังเปิดขาย) แต่หายไปในรอบนี้"))
prev = pd.concat([prev, pd.DataFrame(gone)], ignore_index=True)
prev = prev.sample(frac=1, random_state=3).reset_index(drop=True)
prev["Row_No"] = range(1, len(prev) + 1)

for p in sorted(DUP_IDS):
    ROUND_KEY.append(("housing", p, "R05", "ผลพ่วงจากโครงการซ้ำ: รหัสใหม่ที่ไม่มีในรอบที่แล้ว"))

# --------------------------------------------------------------------------- new-launch database
new_rows = H0[H0["_kind"] == "new"]
nl = (new_rows.groupby(["Project_ID", "Phase"])
      .agg(Project_Name=("Project_Name", "first"), Subdistrict=("Subdistrict", "first"), District=("District", "first"),
           Company=("Company", "first"), Open_Date=("Open_Date", "first"), Total_Units=("Total_Units", "sum"))
      .reset_index())
nl_ids = list(nl["Project_ID"].unique())
free = [p for p in nl_ids if not h[h["Project_ID"] == p].index.isin(taken_h).any()]
R.shuffle(free)
p_missing, p_units, p_date, p_spell = free[:4]
nl = nl[nl["Project_ID"] != p_missing]
ROUND_KEY.append(("housing", p_missing, "NL01", "เปิดขายใหม่ แต่ไม่มีในฐานข้อมูลโครงการเปิดใหม่"))
nl.loc[nl["Project_ID"] == p_units, "Total_Units"] += 20
ROUND_KEY.append(("housing", p_units, "NL02", "จำนวนหน่วยไม่ตรงกับฐานข้อมูลโครงการเปิดใหม่"))
nl.loc[nl["Project_ID"] == p_date, "Open_Date"] = nl.loc[nl["Project_ID"] == p_date, "Open_Date"].apply(lambda d: d + dt.timedelta(days=31))
ROUND_KEY.append(("housing", p_date, "NL03", "วันเปิดขายไม่ตรงกับฐานข้อมูลโครงการเปิดใหม่"))
nl.loc[nl["Project_ID"] == p_spell, "Project_Name"] = nl.loc[nl["Project_ID"] == p_spell, "Project_Name"].str.replace(" ", "", n=1)
for p in (p_missing, p_units, p_date, p_spell):
    taken_h.update(h[h["Project_ID"] == p].index)
nl.insert(0, "Launch_ID", [f"NL-2569-{k + 1:03d}" for k in range(len(nl))])
nl = nl.drop(columns=["Project_ID"])   # the launch database has its own IDs: match on name + sub-district + phase

# --------------------------------------------------------------------------- condo plants
c = C
cb = lambda r: True
plant(c, taken_c, "condo", "S05", 1, lambda r: r["Status"] == S_SOLDOUT and r["Total_Units"] >= 30 and r["Sold_Total"] - 10 > r["Sold_New"] and r["Transferred"] <= r["Sold_Total"] - 10,
      lambda i: (c.at.__setitem__((i, "Sold_Total"), c.at[i, "Total_Units"] - 10), c.at.__setitem__((i, "Remaining"), 10)), "ขายหมดแต่เหลือขาย 10 ห้อง")
plant(c, taken_c, "condo", "S01", 1, lambda r: r["Status"] == S_FUTURE,
      lambda i: (c.at.__setitem__((i, "Sold_Total"), 12), c.at.__setitem__((i, "Sold_New"), 12), c.at.__setitem__((i, "Remaining"), c.at[i, "Total_Units"] - 12)), "โครงการในอนาคตมียอดขาย")
plant(c, taken_c, "condo", "U01", 1, cb, lambda i: c.at.__setitem__((i, "Under_Construction"), c.at[i, "Under_Construction"] + 20), "หน่วยทั้งหมดไม่เท่ากับผลรวมสถานะก่อสร้าง")
plant(c, taken_c, "condo", "U03", 1, cb, lambda i: c.at.__setitem__((i, "Plan_Units"), c.at[i, "Plan_Units"] - 40), "หน่วยในผังไม่เท่ากับผลรวมทุกอาคาร", single=True)
plant(c, taken_c, "condo", "T01", 1, lambda r: r["Finished"] + 30 <= r["Sold_Total"],
      lambda i: c.at.__setitem__((i, "Transferred"), c.at[i, "Finished"] + 30), "โอนมากกว่าห้องที่สร้างเสร็จในอาคารนั้น")
plant(c, taken_c, "condo", "N02", 1, lambda r: r["_kind"] == "old" and r["Status"] == S_SELL,
      lambda i: c.at.__setitem__((i, "Sold_New"), c.at[i, "Sold_Total"]), "โครงการเก่า ยอดขายสะสมเท่ากับยอดขายใหม่")
plant(c, taken_c, "condo", "A03", 1, cb, lambda i: c.at.__setitem__((i, "Height_m"), round(c.at[i, "Floors"] * 9.5, 1)), "ความสูงต่อชั้นผิดปกติ (~9.5 ม./ชั้น)")
plant(c, taken_c, "condo", "P02", 1, cb, lambda i: c.at.__setitem__((i, "Price"), c.at[i, "Price"] * 10), "ราคาห้องชุดพิมพ์ 0 เกิน", single=True, extra_rules=("P04",))
src = pick(c, taken_c, lambda r: r["Status"] == S_SELL, 1, single_row_group=True)[0]
cp = c.loc[src].copy()
c.loc[len(c) + 1000] = cp
taken_c.add(c.index[-1])
for i in (src, c.index[-1]):
    KEY.append(("condo", i, "D01", "อาคารซ้ำ"))
    KEY.append(("condo", i, "D02", "อาคารซ้ำ (ตัวเลขชุดเดียวกัน)"))
c = c.sample(frac=1, random_state=11)
c["Row_No"] = range(1, len(c) + 1)
cprev = c[(c["_kind"] == "old")].drop_duplicates(subset=["Project_ID", "Building_Name"]).copy()
cprev["Sold_Total"] = cprev["Sold_Total"] - cprev["Sold_New"]
cprev["Sold_New"] = 0
cprev["Remaining"] = cprev["Total_Units"] - cprev["Sold_Total"]
cprev["Status"] = cprev["Remaining"].apply(lambda x: S_SOLDOUT if x < 6 else S_SELL)
cprev["Transferred"] = cprev[["Transferred", "Sold_Total"]].min(axis=1)
gone_c = cprev.iloc[[0]].copy()
gone_c["Project_ID"], gone_c["Project_Name"] = "C-12-801", make_name("ทองพูน", CONDO_SUFFIX, "ปากเกร็ด")
gone_c["Questionnaire_No"] = next_q("12")
gone_c["Status"] = S_SELL
cprev = pd.concat([cprev, gone_c], ignore_index=True).sample(frac=1, random_state=5).reset_index(drop=True)
cprev["Row_No"] = range(1, len(cprev) + 1)
ROUND_KEY.append(("condo", "C-12-801", "R01", "มีในรอบที่แล้ว (ยังเปิดขาย) แต่หายไปในรอบนี้"))

# --------------------------------------------------------------------------- OCR form set (truth = what is on paper)
one_phase = h.groupby("Project_ID")["Phase"].transform("nunique") == 1
ocr_rows = h[(h["_kind"] == "old") & (h["Status"] == S_SELL) & ~h.index.isin(taken_h) & one_phase
             & ~h["Project_ID"].isin(DUP_IDS) & ~h["Project_ID"].isin({k[1] for k in ROUND_KEY})
             & h["Price"].apply(lambda v: isinstance(v, (int, float)) and not pd.isna(v))].drop_duplicates("Project_ID")
ocr_ids = list(ocr_rows["Project_ID"][:6])
OCR = []
for k, p in enumerate(ocr_ids):
    r = ocr_rows[ocr_rows["Project_ID"] == p].iloc[0]
    paper_sold = int(r["Sold_Total"]) + (7 if k in (1, 4) else 0)   # 2 forms disagree with the electronic file
    OCR.append(dict(Form_File=f"form_{k + 1:03d}.png", Questionnaire_No=r["Questionnaire_No"], Project_ID=p, Row_No=None, Phase=r["Phase"],
                    Project_Name=r["Project_Name"], House_Type=r["House_Type"], Total_Units=int(r["Total_Units"]),
                    Sold_Total=paper_sold, Remaining=int(r["Total_Units"]) - paper_sold, Price=int(r["Price"])))
    if k in (1, 4):
        ROUND_KEY.append(("ocr", p, "O01", "ยอดขายสะสมในแบบสอบถามกระดาษไม่ตรงกับไฟล์"))

# --------------------------------------------------------------------------- write files
H_COLS = ["Row_No", "Questionnaire_No", "Province_Code", "Province", "District", "Subdistrict", "Project_ID",
          "Project_Name", "Phase", "Company", "Road", "Soi", "Website", "House_Type", "Status", "Remark",
          "Open_Date", "Plan_Units", "Total_Units", "Unbuilt", "Under_Construction", "Finished", "Sold_Total",
          "Sold_New", "Remaining", "Transferred", "New_Start", "New_Finish", "Build_Start", "Build_Finish",
          "Land_Sqwah", "Usable_Area_Sqm", "Frontage_m", "Floors", "Price", "Price_per_Sqm", "Latitude", "Longitude"]
C_COLS = ["Row_No", "Questionnaire_No", "Province_Code", "Province", "District", "Subdistrict", "Project_ID",
          "Project_Name", "Building_Name", "Company", "Road", "Website", "Status", "Remark", "Open_Date",
          "Plan_Units", "Total_Units", "Unbuilt", "Under_Construction", "Finished", "Sold_Total", "Sold_New",
          "Remaining", "Transferred", "New_Start", "New_Finish", "Build_Start", "Build_Finish", "Floors", "Height_m",
          "Unit_Size_Sqm", "Price", "Price_per_Sqm", "Latitude", "Longitude"]
DATE_COLS = {"Open_Date", "Build_Start", "Build_Finish"}


def write(df, cols, path, sheet):
    out = df[cols].copy()
    for col in out.columns:
        out[col] = out[col].astype(object).where(out[col].notna(), None)
    out.to_excel(path, sheet_name=sheet, index=False)
    wb = load_workbook(path)
    ws = wb[sheet]
    head = {c.value: c.column for c in ws[1]}
    for name in DATE_COLS & set(head):
        for row in ws.iter_rows(min_row=2, min_col=head[name], max_col=head[name]):
            for cell in row:
                if isinstance(cell.value, (dt.date, dt.datetime)):
                    cell.number_format = "dd/mm/yyyy"
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(horizontal="center")
    ws.freeze_panes = "A2"
    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = max(10, min(32, max(len(str(c.value or "")) for c in col[:60]) + 2))
    wb.save(path)


write(h, H_COLS, DATA / "practice" / "housing_round_current_2569H1.xlsx", "Housing")
write(prev, H_COLS, DATA / "practice" / "housing_round_previous_2568H2.xlsx", "Housing")
write(c, C_COLS, DATA / "practice" / "condo_round_current_2569H1.xlsx", "Condo")
write(cprev, C_COLS, DATA / "practice" / "condo_round_previous_2568H2.xlsx", "Condo")

companies = pd.DataFrame(COMPANIES, columns=["Company", "Website_Domain"])
settings = pd.DataFrame([
    ["SURVEY_START", SURVEY_START, "วันเริ่มช่วงสำรวจรอบนี้ (ครึ่งปีแรก 2569)"],
    ["SURVEY_END", SURVEY_END, "วันสิ้นสุดช่วงสำรวจรอบนี้"],
    ["PREV_START", PREV_START, "วันเริ่มช่วงสำรวจรอบที่แล้ว (ครึ่งปีหลัง 2568)"],
    ["PREV_END", PREV_END, "วันสิ้นสุดช่วงสำรวจรอบที่แล้ว"],
    ["SOLD_OUT_LIMIT", 6, "ขายหมด = เหลือขายน้อยกว่า 6 หน่วย / เปิดขาย = เหลือขายตั้งแต่ 6 หน่วย"],
    ["PPSM_TOLERANCE", 0.05, "ราคาต่อ ตร.ม. ที่บันทึก ต่างจาก ราคา/พื้นที่ ได้ไม่เกิน 5%"],
    ["LAT_MIN", SURVEY_BOX[0], "กรอบพื้นที่สำรวจ (ละติจูดต่ำสุด)"],
    ["LAT_MAX", SURVEY_BOX[1], "กรอบพื้นที่สำรวจ (ละติจูดสูงสุด)"],
    ["LON_MIN", SURVEY_BOX[2], "กรอบพื้นที่สำรวจ (ลองจิจูดต่ำสุด)"],
    ["LON_MAX", SURVEY_BOX[3], "กรอบพื้นที่สำรวจ (ลองจิจูดสูงสุด)"],
], columns=["Name", "Value", "Note"])
provinces = pd.DataFrame([(k, v[0]) for k, v in PROVINCES.items()], columns=["Province_Code", "Province"])
status_list = pd.DataFrame([[S_SELL, "ขายอยู่ เหลือขายตั้งแต่ 6 หน่วย"], [S_SOLDOUT, "เหลือขายน้อยกว่า 6 หน่วย"],
                            [S_PAUSE, "หยุดขายชั่วคราว"], [S_FUTURE, "วันเปิดขายอยู่หลังช่วงสำรวจ ต้องยังไม่มียอดขาย"]],
                           columns=["Status", "Meaning"])
road_map = pd.DataFrame([[v, v.replace("ถ. ", "ถนน").replace("ถ.", "ถนน").replace("ถนน ", "ถนน")]
                         for v in sorted(set(h["Road"]) | set(prev["Road"]))], columns=["Road_Raw", "Road_Std"])
with pd.ExcelWriter(DATA / "practice" / "reference_tables.xlsx") as xw:
    settings.to_excel(xw, sheet_name="Settings", index=False)
    TYPE_RANGES.to_excel(xw, sheet_name="Type_Ranges", index=False)
    CONDO_RANGES.to_excel(xw, sheet_name="Condo_Ranges", index=False)
    companies.to_excel(xw, sheet_name="Companies", index=False)
    provinces.to_excel(xw, sheet_name="Provinces", index=False)
    status_list.to_excel(xw, sheet_name="Status_List", index=False)
    road_map.to_excel(xw, sheet_name="Road_Map", index=False)
nl.to_excel(DATA / "practice" / "new_launch_db_2569H1.xlsx", sheet_name="New_Launch", index=False)

# answer key (trainer only) -- translate index -> Row_No
rows_key = []
for ds, i, rule, note in KEY:
    df = h if ds == "housing" else c
    rows_key.append(dict(Dataset=ds, Row_No=int(df.at[i, "Row_No"]), Project_ID=df.at[i, "Project_ID"], Rule=rule, Note=note))
key_df = pd.DataFrame(rows_key).sort_values(["Dataset", "Rule", "Row_No"])
round_df = pd.DataFrame(ROUND_KEY, columns=["Dataset", "Project_ID", "Rule", "Note"])
ocr_df = pd.DataFrame(OCR)
with pd.ExcelWriter(TRAINER / "answer_key.xlsx") as xw:
    key_df.to_excel(xw, sheet_name="Row_Errors", index=False)
    round_df.to_excel(xw, sheet_name="Round_and_DB_Errors", index=False)
    ocr_df.to_excel(xw, sheet_name="OCR_Forms_Truth", index=False)
    pd.DataFrame([(k, VAR_CO[k]) for k in VAR_CO], columns=["idx", "Company_Official"]).assign(
        Row_No=lambda d: d["idx"].map(lambda i: int(h.at[i, "Row_No"])), Company_Raw=lambda d: d["idx"].map(lambda i: h.at[i, "Company"])
    ).drop(columns="idx").to_excel(xw, sheet_name="Company_Variants", index=False)
ocr_df.to_csv(TRAINER / "ocr_forms_truth.csv", index=False)

print("housing current", len(h), "rows,", h["Project_ID"].nunique(), "projects")
print("housing previous", len(prev), "rows")
print("condo current", len(c), "rows; previous", len(cprev))
print("new launch db", len(nl))
print("planted row errors", len(key_df), "| round/db errors", len(round_df))
print(key_df["Rule"].value_counts().sort_index().to_dict())
