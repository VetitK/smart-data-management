"""qc_pipeline.py: the reusable QC toolkit built during the course.

Every QC rule is a yes/no test on one row. Each rule makes one column named
chk_<code>: 1 = problem found, 0 = OK. The Day 2 and Day 3 notebooks build these
functions step by step; Day 4 imports this file and runs everything in one go.

Usage:
    import qc_pipeline as qc
    ref = qc.load_reference("../data/practice")
    housing = qc.run_qc(pd.read_excel("../data/practice/housing_round_current_2569H1.xlsx"), "housing", ref)
"""
import datetime as dt
import re
from pathlib import Path

import numpy as np
import pandas as pd
from rapidfuzz import fuzz, process

S_SELL, S_SOLDOUT, S_PAUSE, S_FUTURE = "เปิดขาย", "ขายหมด", "ชะลอการขาย", "ยังไม่เปิดขาย"
OPENED = [S_SELL, S_SOLDOUT, S_PAUSE]          # statuses of a project that has opened for sale
VACANT = "ที่ดินเปล่า"
UNIT_COLS = ["Plan_Units", "Total_Units", "Unbuilt", "Under_Construction", "Finished", "Sold_Total",
             "Sold_New", "Remaining", "Transferred", "New_Start", "New_Finish"]

# code: (family, severity, description in Thai)
# severity "error" = definitely wrong; "review" = a person checks the evidence before deciding
RULES = {
    "C01": ("ความครบถ้วน", "error", "ข้อมูลสำคัญว่าง (ชื่อโครงการ ประเภท สถานะ วันเปิดขาย จำนวนหน่วย ราคา)"),
    "F01": ("รูปแบบข้อมูล", "error", "ราคากรอกเป็นล้านบาท (ต้องเป็นบาท)"),
    "F02": ("รูปแบบข้อมูล", "error", "วันที่ไม่ใช่วันที่จริง หรือใช้ปี พ.ศ."),
    "F03": ("รูปแบบข้อมูล", "review", "เนื้อที่ดินน่าจะกรอกเป็นตารางเมตร (หาร 4 แล้วเข้าช่วง)"),
    "F04": ("รูปแบบข้อมูล", "error", "ตัวเลขถูกเก็บเป็นข้อความ"),
    "S01": ("สถานะและวันที่", "error", "โครงการยังไม่เปิดขาย แต่มียอดขาย"),
    "S02": ("สถานะและวันที่", "error", "สถานะไม่สอดคล้องกับวันเปิดขายและช่วงสำรวจ"),
    "S03": ("สถานะและวันที่", "review", "สถานะเปิดขาย แต่หมายเหตุบอกว่าชะลอการขาย"),
    "S04": ("สถานะและวันที่", "error", "วันเปิดขายในเฟสเดียวกันไม่ตรงกัน (ใช้วันเปิดขายครั้งแรกของเฟส)"),
    "S05": ("สถานะและวันที่", "error", "ขายหมด แต่เหลือขายตั้งแต่ 6 หน่วย"),
    "S06": ("สถานะและวันที่", "error", "เปิดขาย แต่เหลือขายน้อยกว่า 6 หน่วย"),
    "U01": ("จำนวนหน่วย", "error", "หน่วยทั้งหมด ≠ ยังไม่สร้าง + กำลังสร้าง + สร้างเสร็จ"),
    "U02": ("จำนวนหน่วย", "error", "หน่วยทั้งหมด ≠ ขายได้สะสม + เหลือขาย"),
    "U03": ("จำนวนหน่วย", "error", "หน่วยในผัง ≠ ผลรวมหน่วยทุกประเภท/ทุกอาคาร"),
    "N01": ("ยอดขาย", "error", "เปิดขายใหม่ในรอบนี้ แต่ยอดขายสะสม ≠ ยอดขายใหม่"),
    "N02": ("ยอดขาย", "error", "โครงการเก่า แต่ยอดขายสะสมไม่มากกว่ายอดขายใหม่"),
    "T01": ("ก่อสร้างและโอน", "error", "โอนกรรมสิทธิ์มากกว่าหน่วยสร้างเสร็จ (ยกเว้นที่ดินเปล่า)"),
    "T02": ("ก่อสร้างและโอน", "error", "โอนกรรมสิทธิ์มากกว่ายอดขาย"),
    "B01": ("ก่อสร้างและโอน", "error", "วันเริ่มก่อสร้างอยู่หลังช่วงสำรวจ"),
    "B02": ("ก่อสร้างและโอน", "error", "วันสร้างเสร็จอยู่หลังช่วงสำรวจ"),
    "B03": ("ก่อสร้างและโอน", "error", "เริ่มสร้างใหม่มากกว่าหน่วยที่เริ่มสร้างแล้วทั้งหมด"),
    "B04": ("ก่อสร้างและโอน", "error", "สร้างเสร็จใหม่มากกว่าหน่วยสร้างเสร็จทั้งหมด"),
    "H01": ("เงื่อนไขประเภทบ้าน", "error", "ที่ดินเปล่าต้องเป็นสถานะยังไม่ก่อสร้างทั้งหมด"),
    "H02": ("เงื่อนไขประเภทบ้าน", "error", "เนื้อที่ดินต่ำกว่าเกณฑ์ของประเภทบ้าน"),
    "X01": ("ค่าผิดปกติ", "error", "จำนวนหน่วยเป็นทศนิยม"),
    "P01": ("ราคาและพื้นที่", "review", "ราคาอยู่นอกช่วงของประเภท"),
    "P02": ("ราคาและพื้นที่", "error", "ราคาน่าจะพิมพ์ 0 เกิน (หาร 10 แล้วเข้าช่วง)"),
    "P04": ("ราคาและพื้นที่", "error", "ราคาต่อ ตร.ม. ไม่ตรงกับ ราคา ÷ พื้นที่"),
    "P05": ("ราคาและพื้นที่", "review", "ราคาที่ดินต่อ ตร.ว. อยู่นอกช่วง"),
    "A01": ("ราคาและพื้นที่", "review", "พื้นที่ใช้สอย/ขนาดห้องอยู่นอกช่วงของประเภท"),
    "A02": ("ราคาและพื้นที่", "review", "หน้ากว้างอยู่นอกช่วงของประเภท"),
    "A03": ("ราคาและพื้นที่", "review", "จำนวนชั้นหรือความสูงไม่สมเหตุสมผล"),
    "D01": ("ข้อมูลซ้ำ", "error", "โครงการซ้ำ (ชื่อ ตำบล เฟส ประเภท/อาคาร เดียวกัน)"),
    "D02": ("ข้อมูลซ้ำ", "review", "ตัวเลขชุดเดียวกันทุกตัวในตำบลเดียวกัน"),
    "D03": ("ข้อมูลซ้ำ", "review", "ชื่อโครงการคล้ายกันมากในตำบลเดียวกัน"),
    "Q01": ("รหัสและที่ตั้ง", "error", "เลขแบบสอบถามขึ้นต้นไม่ตรงกับรหัสจังหวัด"),
    "G01": ("รหัสและที่ตั้ง", "review", "ไม่มีพิกัด GPS"),
    "G02": ("รหัสและที่ตั้ง", "review", "พิกัดอยู่นอกพื้นที่สำรวจ"),
    "G03": ("รหัสและที่ตั้ง", "error", "น่าจะสลับละติจูดกับลองจิจูด"),
    "R01": ("เทียบรอบสำรวจ", "review", "รอบที่แล้วยังเปิดขาย แต่รอบนี้หายไป"),
    "R02": ("เทียบรอบสำรวจ", "review", "ยอดขายสะสมลดลงจากรอบที่แล้ว"),
    "R03": ("เทียบรอบสำรวจ", "review", "รอบที่แล้วขายหมด แต่รอบนี้กลับมาเปิดขาย"),
    "R04": ("เทียบรอบสำรวจ", "error", "เลขแบบสอบถามไม่ตรงกับรอบที่แล้ว"),
    "R05": ("เทียบรอบสำรวจ", "review", "โครงการเก่าแต่ไม่มีในรอบที่แล้ว (อาจตกหล่น)"),
    "NL01": ("โครงการเปิดใหม่", "review", "เปิดขายใหม่ แต่ไม่พบในฐานข้อมูลโครงการเปิดใหม่"),
    "NL02": ("โครงการเปิดใหม่", "review", "จำนวนหน่วยไม่ตรงกับฐานข้อมูลโครงการเปิดใหม่"),
    "NL03": ("โครงการเปิดใหม่", "review", "วันเปิดขายไม่ตรงกับฐานข้อมูลโครงการเปิดใหม่"),
    "O01": ("OCR", "review", "ตัวเลขในแบบสอบถามกระดาษไม่ตรงกับไฟล์"),
}


# ----------------------------------------------------------------------------- reference tables
def load_reference(data_dir):
    """Read the Settings sheet and the reference tables into one dict."""
    path = Path(data_dir) / "reference_tables.xlsx"
    s = pd.read_excel(path, sheet_name="Settings").set_index("Name")["Value"]
    ref = {
        "SURVEY_START": pd.Timestamp(s["SURVEY_START"]), "SURVEY_END": pd.Timestamp(s["SURVEY_END"]),
        "PREV_START": pd.Timestamp(s["PREV_START"]), "PREV_END": pd.Timestamp(s["PREV_END"]),
        "SOLD_OUT_LIMIT": int(s["SOLD_OUT_LIMIT"]), "PPSM_TOLERANCE": float(s["PPSM_TOLERANCE"]),
        "BOX": tuple(float(s[k]) for k in ("LAT_MIN", "LAT_MAX", "LON_MIN", "LON_MAX")),
    }
    for sheet in ("Type_Ranges", "Condo_Ranges", "Companies", "Provinces", "Status_List", "Road_Map"):
        ref[sheet] = pd.read_excel(path, sheet_name=sheet, dtype={"Province_Code": str})
    return ref


# ----------------------------------------------------------------------------- cleaning
def to_date(v):
    """Any cell -> Timestamp (or NaT). Buddhist-Era years (> 2400) become Gregorian."""
    if v is None or v is pd.NaT or (isinstance(v, float) and np.isnan(v)):
        return pd.NaT
    if isinstance(v, (pd.Timestamp, dt.datetime, dt.date)):
        y, m, d = v.year, v.month, v.day
    elif isinstance(v, str):
        hit = re.match(r"^\s*(\d{1,2})/(\d{1,2})/(\d{4})\s*$", v)
        if not hit:
            return pd.NaT
        d, m, y = map(int, hit.groups())
    else:
        return pd.NaT
    if y > 2400:
        y -= 543
    try:
        return pd.Timestamp(dt.date(y, m, d))
    except ValueError:                      # e.g. 31 February
        return pd.NaT


def bad_date_format(v):
    """True if the cell is text instead of a date, or uses a Buddhist-Era year."""
    if isinstance(v, str):
        return True
    if isinstance(v, (pd.Timestamp, dt.datetime, dt.date)):
        return v.year > 2400
    return False


def clean_text(s):
    """Trim, remove non-breaking spaces, collapse repeated spaces."""
    return (s.astype("string").str.replace(" ", " ", regex=False)
            .str.replace(r"\s+", " ", regex=True).str.strip())


def clean(df):
    """Make _clean columns next to the raw ones. Raw columns are never changed."""
    df = df.copy()
    df["Project_Name_clean"] = clean_text(df["Project_Name"])
    df["name_key"] = df["Project_Name_clean"].str.replace(" ", "", regex=False).str.lower()
    df["Price_raw_is_text"] = df["Price"].apply(lambda v: isinstance(v, str))
    df["Price_clean"] = pd.to_numeric(df["Price"].astype("string").str.replace(",", "", regex=False), errors="coerce")
    for col in ("Open_Date", "Build_Start", "Build_Finish"):
        df[col + "_clean"] = df[col].apply(to_date)
    df["Open_Date_bad_format"] = df["Open_Date"].apply(bad_date_format)
    for col in UNIT_COLS + ["Land_Sqwah", "Usable_Area_Sqm", "Frontage_m", "Floors", "Height_m",
                            "Unit_Size_Sqm", "Price_per_Sqm", "Latitude", "Longitude"]:
        if col in df:
            df[col] = pd.to_numeric(df[col], errors="coerce")
    df["Province_Code"] = df["Province_Code"].astype("string").str.zfill(2)
    return df


# ----------------------------------------------------------------------------- Day 1: completeness + format
def rules_completeness_format(df, ref):
    required = ["Project_Name", "Status", "Open_Date", "Total_Units", "Price"] + (["House_Type"] if "House_Type" in df else [])
    df["chk_C01"] = df[required].isna().any(axis=1).astype(int)
    df["chk_F02"] = df["Open_Date_bad_format"].astype(int)
    df["chk_F04"] = df["Price_raw_is_text"].astype(int)
    return df


# ----------------------------------------------------------------------------- Day 2: status + dates
def rules_status(df, ref):
    end, limit = ref["SURVEY_END"], ref["SOLD_OUT_LIMIT"]
    od = df["Open_Date_clean"]
    df["chk_S01"] = ((df["Status"] == S_FUTURE) & ((df["Sold_Total"] > 0) | (df["Sold_New"] > 0))).astype(int)
    df["chk_S02"] = (((od > end) & df["Status"].isin(OPENED)) | ((df["Status"] == S_FUTURE) & (od <= end))).astype(int)
    df["chk_S03"] = ((df["Status"] == S_SELL) & df["Remark"].astype("string").str.contains("ชะลอ", na=False)).astype(int)
    group = ["Project_ID", "Phase"] if "Phase" in df else ["Project_ID"]
    df["chk_S04"] = (df.groupby(group)["Open_Date_clean"].transform("nunique") > 1).astype(int)
    df["chk_S05"] = ((df["Status"] == S_SOLDOUT) & (df["Remaining"] >= limit)).astype(int)
    df["chk_S06"] = ((df["Status"] == S_SELL) & (df["Remaining"] < limit)).astype(int)
    return df


# ----------------------------------------------------------------------------- Day 2: units + sales
def rules_units_sales(df, ref):
    start, end = ref["SURVEY_START"], ref["SURVEY_END"]
    od = df["Open_Date_clean"]
    df["chk_U01"] = (df["Total_Units"] != df["Unbuilt"] + df["Under_Construction"] + df["Finished"]).astype(int)
    df["chk_U02"] = (df["Total_Units"] != df["Sold_Total"] + df["Remaining"]).astype(int)
    # plan units = sum over the house types (or buildings) of the project; a repeated row is counted once
    if "Phase" in df:
        group, part = ["Project_ID", "Phase"], "House_Type"
    else:
        group, part = ["Project_ID"], "Building_Name"
    sums = df.drop_duplicates(group + [part]).groupby(group)["Total_Units"].sum().rename("Units_Sum")
    units_sum = df[group].merge(sums, left_on=group, right_index=True, how="left")["Units_Sum"].values
    df["chk_U03"] = (df["Plan_Units"] != units_sum).astype(int)
    new_in_round = (od >= start) & (od <= end) & df["Status"].isin(OPENED)
    old_project = (od < start) & df["Status"].isin(OPENED)
    df["chk_N01"] = (new_in_round & (df["Sold_Total"] != df["Sold_New"])).astype(int)
    df["chk_N02"] = (old_project & (df["Sold_Total"] <= df["Sold_New"])).astype(int)
    return df


# ----------------------------------------------------------------------------- Day 2: construction + transfer + type rules
def rules_construction(df, ref):
    end = ref["SURVEY_END"]
    not_vacant = df["House_Type"] != VACANT if "House_Type" in df else True
    df["chk_T01"] = (not_vacant & (df["Transferred"] > df["Finished"])).astype(int)
    df["chk_T02"] = (df["Transferred"] > df["Sold_Total"]).astype(int)
    df["chk_B01"] = (df["Build_Start_clean"] > end).astype(int)
    df["chk_B02"] = (df["Build_Finish_clean"] > end).astype(int)
    df["chk_B03"] = (df["New_Start"] > df["Under_Construction"] + df["Finished"]).astype(int)
    df["chk_B04"] = (df["New_Finish"] > df["Finished"]).astype(int)
    df["chk_X01"] = (df[[c for c in UNIT_COLS if c in df]].fillna(0) % 1 != 0).any(axis=1).astype(int)
    return df


def rules_house_type(df, ref):
    """Housing only: vacant land, and land size by house type ("more than" vs "at least")."""
    t = ref["Type_Ranges"].set_index("House_Type")
    vacant = df["House_Type"] == VACANT
    df["chk_H01"] = (vacant & (df["Under_Construction"] + df["Finished"] > 0)).astype(int)
    land_min = df["House_Type"].map(t["Land_Min"])
    strict = df["House_Type"].map(t["Land_Rule"]) == "มากกว่า"
    too_small = (strict & (df["Land_Sqwah"] <= land_min)) | (~strict & (df["Land_Sqwah"] < land_min))
    df["chk_H02"] = (too_small & land_min.notna()).astype(int)
    land_max = df["House_Type"].map(t["Land_Max"])
    lo = land_min.fillna(0)
    df["chk_F03"] = ((df["Land_Sqwah"] > land_max) & (df["Land_Sqwah"] / 4 >= lo) & (df["Land_Sqwah"] / 4 <= land_max)).astype(int)
    return df


# ----------------------------------------------------------------------------- Day 3: price + area
def rules_price_area(df, ref):
    tol = ref["PPSM_TOLERANCE"]
    p = df["Price_clean"]
    if "House_Type" in df:
        t = ref["Type_Ranges"].set_index("House_Type")
        lo, hi = df["House_Type"].map(t["Price_Min"]), df["House_Type"].map(t["Price_Max"])
        area = df["Usable_Area_Sqm"]
        fits = lambda x: (x >= lo) & (x <= hi)
        built = df["House_Type"] != VACANT
        out = built & p.notna() & ~fits(p)
        million = out & fits(p * 1_000_000)
        extra_zero = out & fits(p / 10)
        df["chk_F01"] = million.astype(int)
        df["chk_P02"] = extra_zero.astype(int)
        df["chk_P01"] = (out & ~million & ~extra_zero).astype(int)
        ppsw = p / df["Land_Sqwah"]
        vac = df["House_Type"] == VACANT
        df["chk_P05"] = (vac & p.notna() & ((ppsw < t.at[VACANT, "Land_Price_Sqwah_Min"]) | (ppsw > t.at[VACANT, "Land_Price_Sqwah_Max"]))).astype(int)

        def outside(col, a, b):
            v = df[col]
            return v.notna() & ((v < df["House_Type"].map(t[a])) | (v > df["House_Type"].map(t[b])))

        df["chk_A01"] = (built & outside("Usable_Area_Sqm", "Area_Min", "Area_Max")).astype(int)
        df["chk_A02"] = (built & outside("Frontage_m", "Frontage_Min", "Frontage_Max")).astype(int)
        df["chk_A03"] = (built & outside("Floors", "Floors_Min", "Floors_Max")).astype(int)
    else:   # condominium: judge the price per square metre, because unit sizes differ a lot
        r = ref["Condo_Ranges"].iloc[0]
        area = df["Unit_Size_Sqm"]
        ppsm = p / area
        fits = lambda x: (x >= r["Price_Sqm_Min"]) & (x <= r["Price_Sqm_Max"])
        out = p.notna() & (~fits(ppsm) | (p < r["Price_Min"]) | (p > r["Price_Max"]))
        extra_zero = out & fits(ppsm / 10)
        million = out & fits(ppsm * 1_000_000)
        df["chk_F01"] = million.astype(int)
        df["chk_P02"] = extra_zero.astype(int)
        df["chk_P01"] = (out & ~million & ~extra_zero).astype(int)
        df["chk_A01"] = (area.notna() & ((area < r["Size_Min"]) | (area > r["Size_Max"]))).astype(int)
        per_floor = df["Height_m"] / df["Floors"]
        df["chk_A03"] = ((df["Floors"] < r["Floors_Min"]) | (df["Floors"] > r["Floors_Max"])
                         | (per_floor < r["Height_per_Floor_Min"]) | (per_floor > r["Height_per_Floor_Max"])).astype(int)
    calc = p / area
    df["chk_P04"] = (calc.notna() & df["Price_per_Sqm"].notna() & ((df["Price_per_Sqm"] - calc).abs() / calc > tol)).astype(int)
    return df


# ----------------------------------------------------------------------------- Day 3: duplicates
def rules_duplicates(df, ref, cutoff=90):
    part = ["Phase", "House_Type"] if "House_Type" in df else ["Building_Name"]
    df["chk_D01"] = df.duplicated(subset=["name_key", "Subdistrict"] + part, keep=False).astype(int)
    same_numbers = ["Subdistrict"] + part[-1:] + ["Total_Units", "Sold_Total", "Remaining"]
    df["chk_D02"] = df.duplicated(subset=same_numbers, keep=False).astype(int)
    pairs = fuzzy_pairs(df, cutoff)
    flagged = set(pairs["Row_No_A"]) | set(pairs["Row_No_B"])
    df["chk_D03"] = df["Row_No"].isin(flagged).astype(int)
    return df


def fuzzy_pairs(df, cutoff=90):
    """Name pairs that look alike inside the same sub-district (different Project_ID)."""
    out = []
    names = df.dropna(subset=["Project_Name_clean"])
    for sub, g in names.groupby("Subdistrict"):
        rows = g[["Row_No", "Project_ID", "Project_Name_clean"]].drop_duplicates("Project_ID").values.tolist()
        for i in range(len(rows)):
            for j in range(i + 1, len(rows)):
                score = fuzz.ratio(rows[i][2], rows[j][2])
                if score >= cutoff:
                    out.append((sub, rows[i][0], rows[i][1], rows[i][2], rows[j][0], rows[j][1], rows[j][2], round(score, 1)))
    cols = ["Subdistrict", "Row_No_A", "Project_ID_A", "Name_A", "Row_No_B", "Project_ID_B", "Name_B", "Score"]
    pairs = pd.DataFrame(out, columns=cols)
    # flag every row of both projects, not only the first row of each
    if len(pairs):
        ids = set(pairs["Project_ID_A"]) | set(pairs["Project_ID_B"])
        rows_of = df[df["Project_ID"].isin(ids)][["Project_ID", "Row_No"]]
        extra = rows_of.groupby("Project_ID")["Row_No"].apply(list).to_dict()
        pairs["Row_No_A"] = pairs["Project_ID_A"].map(extra)
        pairs["Row_No_B"] = pairs["Project_ID_B"].map(extra)
        pairs = pairs.explode("Row_No_A").explode("Row_No_B")
    pairs["Decision"] = ""
    return pairs.reset_index(drop=True)


# ----------------------------------------------------------------------------- Day 3: spelling standardisation (suggestions only)
def company_core(name):
    """Company name without the legal words and spaces: 'บจก. ร่มรื่น เรียลเอสเตท' -> 'ร่มรื่นเรียลเอสเตท'."""
    s = str(name).replace("\u00a0", " ")
    for word in ("(มหาชน)", "บริษัท", "บจก.", "บมจ.", "จำกัด"):
        s = s.replace(word, "")
    return re.sub(r"\s+", "", s)


def standardise_names(df, ref, cutoff=85):
    """Suggested standard company and road names. The raw columns stay as they are."""
    official = ref["Companies"]["Company"].tolist()
    cores = [company_core(o) for o in official]

    def best(name):
        if pd.isna(name):
            return pd.NA, np.nan
        hit = process.extractOne(company_core(name), cores, scorer=fuzz.ratio)
        return (official[hit[2]], hit[1]) if hit and hit[1] >= cutoff else (pd.NA, hit[1] if hit else np.nan)

    res = df["Company"].apply(best)
    df["Company_std"] = [r[0] for r in res]
    df["Company_score"] = [r[1] for r in res]
    df["Company_changed"] = (df["Company_std"].notna() & (df["Company_std"] != df["Company"])).astype(int)
    road_map = dict(zip(ref["Road_Map"]["Road_Raw"], ref["Road_Map"]["Road_Std"]))
    df["Road_std"] = df["Road"].map(road_map).fillna(df["Road"])
    df["Website_std"] = (df["Website"].astype("string").str.strip().str.lower()
                         .str.replace(r"^(https?://)?", "https://", regex=True).str.rstrip("/"))
    return df


# ----------------------------------------------------------------------------- Day 3: codes + location
def rules_location(df, ref):
    df["chk_Q01"] = (df["Questionnaire_No"].astype("string").str[:2] != df["Province_Code"]).astype(int)
    lat_min, lat_max, lon_min, lon_max = ref["BOX"]
    lat, lon = df["Latitude"], df["Longitude"]
    missing = lat.isna() | lon.isna()
    inside = lat.between(lat_min, lat_max) & lon.between(lon_min, lon_max)
    swapped = lon.between(lat_min, lat_max) & lat.between(lon_min, lon_max)
    df["chk_G01"] = missing.astype(int)
    df["chk_G02"] = (~missing & ~inside).astype(int)
    df["chk_G03"] = swapped.astype(int)
    return df


# ----------------------------------------------------------------------------- Day 3: compare survey rounds
def compare_rounds(cur, prev, ref):
    """Row-level comparison with last round. Returns (cur with chk_R columns, list of projects that went missing)."""
    part = ["Phase", "House_Type"] if "House_Type" in cur else ["Building_Name"]
    keys = ["Project_ID"] + part
    p = prev.copy()
    p["Open_Date_clean"] = p["Open_Date"].apply(to_date)
    p = p[keys + ["Questionnaire_No", "Status", "Sold_Total", "Project_Name", "Open_Date_clean"]].drop_duplicates(keys)
    both = cur.merge(p, on=keys, how="left", suffixes=("", "_prev"), indicator=True)
    in_prev = both["_merge"] == "both"
    cur["chk_R02"] = (in_prev & (both["Sold_Total"] < both["Sold_Total_prev"])).astype(int).values
    cur["chk_R03"] = (in_prev & (both["Status_prev"] == S_SOLDOUT) & (both["Status"] == S_SELL)).astype(int).values
    cur["chk_R04"] = (in_prev & (both["Questionnaire_No"] != both["Questionnaire_No_prev"])).astype(int).values
    cur["chk_R05"] = ((~in_prev) & (both["Open_Date_clean"] < ref["SURVEY_START"])
                      & (both["Status"] != S_FUTURE)).astype(int).values
    gone = p.merge(cur[keys].drop_duplicates(), on=keys, how="left", indicator=True)
    gone = gone[(gone["_merge"] == "left_only") & gone["Status"].isin([S_SELL, S_PAUSE])].drop(columns="_merge")
    gone["Rule"] = "R01"
    return cur, gone


def check_new_launch(cur, nl, ref):
    """Projects that opened in this round, against the new-launch database (matched on name + sub-district + phase)."""
    start, end = ref["SURVEY_START"], ref["SURVEY_END"]
    is_new = (cur["Open_Date_clean"] >= start) & (cur["Open_Date_clean"] <= end) & cur["Status"].isin(OPENED)
    new = (cur[is_new].drop_duplicates(["Project_ID", "Phase", "House_Type"])
           .groupby(["Project_ID", "Phase"])
           .agg(name_key=("name_key", "first"), Subdistrict=("Subdistrict", "first"),
                Open_Date=("Open_Date_clean", "first"), Total_Units=("Total_Units", "sum")).reset_index())
    db = nl.copy()
    db["name_key"] = clean_text(db["Project_Name"]).str.replace(" ", "", regex=False).str.lower()
    db["Open_Date"] = db["Open_Date"].apply(to_date)
    m = new.merge(db[["Launch_ID", "name_key", "Subdistrict", "Phase", "Open_Date", "Total_Units"]],
                  on=["name_key", "Subdistrict", "Phase"], how="left", suffixes=("", "_db"))
    m["chk_NL01"] = m["Launch_ID"].isna().astype(int)
    m["chk_NL02"] = (m["Launch_ID"].notna() & (m["Total_Units"] != m["Total_Units_db"])).astype(int)
    m["chk_NL03"] = (m["Launch_ID"].notna() & (m["Open_Date"] != m["Open_Date_db"])).astype(int)
    for code in ("NL01", "NL02", "NL03"):
        ids = set(m.loc[m["chk_" + code] == 1, "Project_ID"])
        cur["chk_" + code] = cur["Project_ID"].isin(ids).astype(int) * is_new.astype(int)
    return cur, m


# ----------------------------------------------------------------------------- report
def add_reasons(df):
    chk = df.filter(like="chk_")
    df["n_problems"] = chk.sum(axis=1)
    df["codes"] = chk.apply(lambda row: ", ".join(c[4:] for c in row.index[row == 1]), axis=1)
    df["reasons"] = df["codes"].apply(lambda s: "; ".join(f"{c}: {RULES[c][2]}" for c in s.split(", ") if c) if s else "")
    sev = chk.apply(lambda row: [RULES[c[4:]][1] for c in row.index[row == 1]], axis=1)
    df["qc_result"] = sev.apply(lambda s: "ไม่ผ่าน" if "error" in s else ("ต้องตรวจสอบเพิ่ม" if s else "ผ่าน"))
    return df


def summary_table(df):
    chk = df.filter(like="chk_")
    s = chk.sum().rename("problems").reset_index().rename(columns={"index": "rule"})
    s["rule"] = s["rule"].str[4:]
    s["family"] = s["rule"].map(lambda c: RULES[c][0])
    s["severity"] = s["rule"].map(lambda c: RULES[c][1])
    s["description"] = s["rule"].map(lambda c: RULES[c][2])
    return s[["rule", "family", "severity", "description", "problems"]]


def run_qc(raw, kind, ref, prev=None, new_launch=None, with_location=True):
    """All row-level rules for one file. kind = 'housing' or 'condo'."""
    df = clean(raw)
    df = rules_completeness_format(df, ref)
    df = rules_status(df, ref)
    df = rules_units_sales(df, ref)
    df = rules_construction(df, ref)
    if kind == "housing":
        df = rules_house_type(df, ref)
    df = rules_price_area(df, ref)
    df = rules_duplicates(df, ref)
    df = rules_location(df, ref) if with_location else df
    if prev is not None:
        df, _ = compare_rounds(df, prev, ref)
    if new_launch is not None and kind == "housing":
        df, _ = check_new_launch(df, new_launch, ref)
    return add_reasons(df)


def write_report(df, path, extra_sheets=None):
    """One Excel file: Issues, Summary, Checked (+ any extra sheets, e.g. duplicate pairs for review)."""
    front = ["Row_No", "Project_ID", "Project_Name", "qc_result", "n_problems", "codes", "reasons"]
    issues = df[df["n_problems"] > 0][front + [c for c in df.columns if c not in front and not c.startswith("chk_")]]
    with pd.ExcelWriter(path) as xw:
        issues.to_excel(xw, sheet_name="Issues", index=False)
        summary_table(df).to_excel(xw, sheet_name="Summary", index=False)
        df.to_excel(xw, sheet_name="Checked", index=False)
        for name, extra in (extra_sheets or {}).items():
            extra.to_excel(xw, sheet_name=name, index=False)
    return issues


# ----------------------------------------------------------------------------- trainer only
def compare_with_answer_key(df, key_path, kind, codes):
    """Planted mistakes (answer key) vs what the rules found, for the given rule codes."""
    key = pd.read_excel(key_path, sheet_name="Row_Errors")
    key = key[(key["Dataset"] == kind) & key["Rule"].isin(codes)]
    rows = []
    for code in codes:
        col = "chk_" + code
        found = set(df.loc[df[col] == 1, "Row_No"].astype(int)) if col in df else set()
        planted = set(key.loc[key["Rule"] == code, "Row_No"].astype(int))
        rows.append(dict(rule=code, planted=len(planted), found=len(found), matched=len(found & planted),
                         missed=sorted(planted - found), extra=sorted(found - planted)))
    return pd.DataFrame(rows)


# ============================================================================= real survey data (2569 Q1–Q3)
# The real file is different from the training files: Thai column names, one row = one house type /
# price band inside a project (questionnaire), several quarters in one sheet, "-" = blank everywhere.
# Everything below is new and separate, so the rules and codes above (synthetic data) stay as they are.
REAL_FILE = Path("real") / "ตัวอย่าง data ข้อมูลสำรวจQ1-Q369.xlsx"
REAL_QUARTER, REAL_QNO, REAL_NAME, REAL_STATUS = "ปีสำรวจ", "เลขที่แบบสอบถาม", "ชื่อโครงการ", "สถานะโครงการ"
REAL_TYPE, REAL_BAND, REAL_BUILDING = "ประเภทบ้าน/ห้องชุด", "ระดับราคา (ประมวลผล)", "ชื่ออาคาร"
REAL_UNIT_COLS = ["หน่วยในผัง", "ขายได้", "เหลือขาย", "ขายได้ใหม่", "โอนกรรมสิทธิ์ทั้งหมด", "โอนกรรมสิทธิ์ใหม่",
                  "ยังไม่สร้าง", "อยู่ระหว่างสร้าง", "สร้างเสร็จ", "เริ่มสร้างใหม่", "สร้างเสร็จใหม่",
                  "เหลือขายยังไม่สร้าง", "เหลือขายอยู่ระหว่างสร้าง", "เหลือขายสร้างเสร็จ",
                  "ขายได้ยังไม่สร้าง", "ขายได้อยู่ระหว่างสร้าง", "ขายได้สร้างเสร็จ"]
REAL_MIN_MAX = [("ราคาขาย/ยูนิต (ต่ำสุด)", "ราคาขาย/ยูนิต (สูงสุด)"),
                ("พื้นที่ใช้สอยจริง-ต่ำสุด (ตรม.)", "พื้นที่ใช้สอยจริง-สูงสุด (ตรม.)"),
                ("เนื้อที่ดิน-ต่ำสุด (ตรว.)", "เนื้อที่ดิน-สูงสุด (ตรว.)")]
REAL_NUM_COLS = (REAL_UNIT_COLS + [c for pair in REAL_MIN_MAX for c in pair]
                 + ["หน้ากว้าง (เมตร)", "ความสูง (ชั้น)", "ห้องนอน", "ห้องน้ำ", "Lat", "Long",
                    "พื้นที่โครงการ (ไร่)", "พื้นที่โครงการ (งาน)", "พื้นที่โครงการ (ตารางวา)"])
REAL_DATE_COLS = ["วันเปิดขาย", "วันเริ่มสร้าง", "วันที่คาดว่าจะสร้างเสร็จ"]
# thresholds for the real file in one place (like the Settings sheet)
REAL_SETTINGS = {"SOLD_OUT_LIMIT": 6, "PPSM_MIN": 10_000, "PPSM_MAX": 600_000}

REAL_RULES = {
    "U01": ("จำนวนหน่วย", "error", "หน่วยในผัง ≠ ยังไม่สร้าง + อยู่ระหว่างสร้าง + สร้างเสร็จ"),
    "U02": ("จำนวนหน่วย", "error", "หน่วยในผัง ≠ ขายได้ + เหลือขาย"),
    "U04": ("จำนวนหน่วย", "error", "เหลือขาย ≠ ผลรวมเหลือขายตามสถานะก่อสร้าง"),
    "U05": ("จำนวนหน่วย", "error", "ขายได้ ≠ ผลรวมขายได้ตามสถานะก่อสร้าง"),
    "N03": ("ยอดขาย", "error", "ขายได้ใหม่มากกว่าขายได้สะสม"),
    "T01": ("ก่อสร้างและโอน", "error", "โอนกรรมสิทธิ์มากกว่าหน่วยสร้างเสร็จ (ยกเว้นที่ดินเปล่า)"),
    "T02": ("ก่อสร้างและโอน", "error", "โอนกรรมสิทธิ์มากกว่ายอดขาย"),
    "T03": ("ก่อสร้างและโอน", "error", "โอนกรรมสิทธิ์ใหม่มากกว่าโอนกรรมสิทธิ์ทั้งหมด"),
    "H01": ("เงื่อนไขประเภทบ้าน", "error", "ที่ดินเปล่า แต่มีหน่วยอยู่ระหว่างสร้างหรือสร้างเสร็จ"),
    "X01": ("ค่าผิดปกติ", "error", "จำนวนหน่วยเป็นทศนิยม"),
    "X02": ("ค่าผิดปกติ", "error", "ค่าต่ำสุดมากกว่าค่าสูงสุด (ราคา พื้นที่ใช้สอย เนื้อที่ดิน)"),
    "X03": ("ค่าผิดปกติ", "error", "จำนวนหน่วยติดลบ"),
    "S01": ("สถานะ (ทั้งโครงการ)", "error", "สถานะอนาคต แต่มียอดขาย"),
    "S05": ("สถานะ (ทั้งโครงการ)", "error", "ปิดการขาย แต่เหลือขายทั้งโครงการตั้งแต่ 6 หน่วย"),
    "S06": ("สถานะ (ทั้งโครงการ)", "review", "อยู่ระหว่างขาย แต่เหลือขายทั้งโครงการน้อยกว่า 6 หน่วย"),
    "P06": ("ราคาและพื้นที่", "review", "ราคาต่อ ตร.ม. (ราคาต่ำสุด ÷ พื้นที่ใช้สอยต่ำสุด) นอกช่วง 10,000–600,000 บาท"),
    "F05": ("รูปแบบและการสะกด", "review", "ชื่อบริษัทมีช่องว่างผิดรูป หรือสะกดต่างจากชื่อเดียวกันแค่ช่องว่าง"),
    "F06": ("รูปแบบและการสะกด", "review", "เว็บไซต์ไม่อยู่ในรูปแบบมาตรฐาน"),
    "R02": ("เทียบไตรมาส", "review", "ยอดขายสะสมทั้งโครงการลดลงจากไตรมาสก่อน"),
    "R06": ("เทียบไตรมาส", "review", "หน่วยในผังทั้งโครงการเปลี่ยนจากไตรมาสก่อน"),
    "R07": ("เทียบไตรมาส", "review", "เลขแบบสอบถามเดียวกับไตรมาสก่อน แต่ชื่อโครงการต่างกัน"),
}


def to_num(s):
    """Text -> number. "-" (blank in the survey file), "" and anything that is not a number become NaN."""
    s = pd.Series(s, dtype="object").astype(str).str.strip().str.replace(",", "", regex=False)
    return pd.to_numeric(s.where(~s.isin(["-", "", "nan", "None", "<NA>"])), errors="coerce").astype(float)


def be_date(s):
    """Survey dates written 'd/m/2565' (Buddhist Era) -> Timestamp. "-" or a date that does not exist -> NaT."""
    return pd.to_datetime(pd.Series(s).map(to_date))


def rai_ngan_wa_to_sqwah(s):
    """Land area text 'ไร่-งาน-วา' (e.g. '3-1-18') -> square wah. 1 ไร่ = 4 งาน = 400 ตร.ว., 1 งาน = 100 ตร.ว."""
    n = r"\s*(\d+(?:\.\d+)?)\s*"
    parts = pd.Series(s).astype("string").str.extract(f"^{n}-{n}-{n}$").astype(float)
    return parts[0] * 400 + parts[1] * 100 + parts[2]


def quarter_range(q):
    """'2569-Q3' -> (first day, last day) of that quarter, Gregorian."""
    year, k = int(q[:4]) - 543, int(q[-1])
    start = pd.Timestamp(year, 3 * k - 2, 1)
    return start, start + pd.offsets.QuarterEnd(0)


def load_real(data_dir, cache_dir=None, file=REAL_FILE):
    """Read the real survey file with every cell as text ("-" kept as it is).
    Reading the xlsx takes ~12 s, so a pickle copy is saved in cache_dir and reused until the xlsx changes."""
    src = Path(data_dir) / file
    cache = Path(cache_dir) / (Path(file).stem + ".pkl") if cache_dir else None
    if cache is not None and cache.exists() and cache.stat().st_mtime >= src.stat().st_mtime:
        return pd.read_pickle(cache)
    raw = pd.read_excel(src, dtype=str).fillna("-")
    if cache is not None:
        raw.to_pickle(cache)
    return raw


def prepare_real(raw):
    """Typed copy of the real file: numbers as numbers, dates as dates, plus keys for matching. `raw` is not changed."""
    df = raw.copy()
    for col in REAL_NUM_COLS:
        if col in df:
            df[col] = to_num(df[col])
    for col in REAL_DATE_COLS:
        df[col + "_date"] = be_date(df[col])
    df["พื้นที่โครงการ_ตรว"] = rai_ngan_wa_to_sqwah(df["พื้นที่โครงการ"])
    df["q_key"] = df[REAL_QNO].str[5:]                                   # '69Q3-4C-11-0098' -> '4C-11-0098'
    df["building_key"] = df[REAL_BUILDING].replace({"-": "", "0": ""})   # blank building is "-" in Q1–Q2 but "0" in Q3
    df["name_key"] = clean_text(df[REAL_NAME]).str.replace(" ", "", regex=False).str.lower()
    return df


def real_rules_rows(df, settings=REAL_SETTINGS):
    """Row-level arithmetic rules on the real file (after prepare_real)."""
    built, sold, unsold, tr = df["สร้างเสร็จ"], df["ขายได้"], df["เหลือขาย"], df["โอนกรรมสิทธิ์ทั้งหมด"]
    vacant = df[REAL_TYPE] == VACANT
    df["chk_U01"] = (df["หน่วยในผัง"] != df["ยังไม่สร้าง"] + df["อยู่ระหว่างสร้าง"] + built).astype(int)
    df["chk_U02"] = (df["หน่วยในผัง"] != sold + unsold).astype(int)
    df["chk_U04"] = (unsold != df["เหลือขายยังไม่สร้าง"] + df["เหลือขายอยู่ระหว่างสร้าง"] + df["เหลือขายสร้างเสร็จ"]).astype(int)
    df["chk_U05"] = (sold != df["ขายได้ยังไม่สร้าง"] + df["ขายได้อยู่ระหว่างสร้าง"] + df["ขายได้สร้างเสร็จ"]).astype(int)
    df["chk_N03"] = (df["ขายได้ใหม่"] > sold).astype(int)
    df["chk_T01"] = (~vacant & (tr > built)).astype(int)
    df["chk_T02"] = (tr > sold).astype(int)
    df["chk_T03"] = (df["โอนกรรมสิทธิ์ใหม่"] > tr).astype(int)
    df["chk_H01"] = (vacant & (df["อยู่ระหว่างสร้าง"] + built > 0)).astype(int)
    units = df[REAL_UNIT_COLS]
    df["chk_X01"] = (units.fillna(0) % 1 != 0).any(axis=1).astype(int)
    df["chk_X02"] = pd.concat([df[lo] > df[hi] for lo, hi in REAL_MIN_MAX], axis=1).any(axis=1).astype(int)
    df["chk_X03"] = (units < 0).any(axis=1).astype(int)
    return df


def real_price_per_sqm(df, settings=REAL_SETTINGS):
    """Price per m2 = lowest price / smallest usable area. Outside the range -> P06 with a likely reason."""
    lo, hi = settings["PPSM_MIN"], settings["PPSM_MAX"]
    ppsm = df["ราคาขาย/ยูนิต (ต่ำสุด)"] / df["พื้นที่ใช้สอยจริง-ต่ำสุด (ตรม.)"]
    alt = df["ราคาขาย/ยูนิต (สูงสุด)"] / df["พื้นที่ใช้สอยจริง-สูงสุด (ตรม.)"]
    fits = lambda x: (x >= lo) & (x <= hi)
    out = ppsm.notna() & ~fits(ppsm)
    df["ราคาต่อตรม"] = ppsm.round()
    df["chk_P06"] = out.astype(int)
    df["P06_reason"] = np.select(
        [~out, fits(alt), ppsm < lo, ppsm > hi],
        ["",
         "ราคาสูงสุด ÷ พื้นที่สูงสุด อยู่ในช่วง: ราคาต่ำสุดอาจไม่ได้คู่กับพื้นที่ต่ำสุด (ราคาโปรโมชัน หรือคนละแบบบ้าน)",
         "ถูกมากต่อ ตร.ม.: ตรวจว่าพื้นที่ใช้สอยรวมส่วนอื่นหรือไม่ หรือราคาขาด 0",
         "แพงมากต่อ ตร.ม.: โครงการระดับหรู ตรวจกับโบรชัวร์ว่าราคา/พื้นที่ถูกต้อง"], "")
    return df


def real_website_std(s):
    """Website in the style most rows already use: lower case, no http(s)://, no '/' at the end."""
    return (pd.Series(s).astype("string").str.strip().str.lower()
            .str.replace(r"^https?://", "", regex=True).str.rstrip("/"))


def real_website_issue(s):
    """Why a website is not standard ("" = standard or blank)."""
    v = pd.Series(s).astype("string").str.strip()
    std = real_website_std(v)
    conditions = [v == "-",
                  v.str.contains(r"facebook|^fb\s*[:/ ]", case=False, regex=True),
                  v.str.contains(r"\s", regex=True),
                  ~std.str.match(r"^[a-z0-9.-]+\.[a-z]{2,}(/.*)?$"),
                  std.str.contains("/", regex=False),
                  v != std]
    labels = ["", "เพจ Facebook ไม่ใช่เว็บไซต์", "มีช่องว่าง", "ไม่ใช่รูปแบบที่อยู่เว็บ",
              "มี path ต่อท้าย (ควรเป็นโดเมนหลัก)", "ตัวพิมพ์ใหญ่ หรือมี http:// หรือ / ท้าย"]
    return pd.Series(np.select(conditions, labels, ""), index=v.index)


def real_standardise(df):
    """Suggested company name and website (raw columns kept) + F05/F06 flags."""
    company = df["ชื่อบริษัท"].astype("string")
    tidy = clean_text(company)
    key = tidy.map(company_core)                            # without spaces: 'ทีพี โฮม' and 'ทีพีโฮม' -> same key
    most_common = tidy.groupby(key).agg(lambda x: x.value_counts().index[0])
    df["Company_std"] = key.map(most_common)
    df["chk_F05"] = ((company != tidy) | (tidy != df["Company_std"])).astype(int)
    df["Website_std"] = real_website_std(df["Website"])
    df["Website_issue"] = real_website_issue(df["Website"])
    df["chk_F06"] = (df["Website_issue"] != "").astype(int)
    return df


def real_blank_codes(raw, min_change=0.10):
    """File-level check (not per row): % of cells written "-" and "0" in each column, per quarter.
    A column whose share of "-" moves by more than min_change between quarters was filled in a different way."""
    q = raw[REAL_QUARTER]
    out = []
    for col in raw.columns.drop(REAL_QUARTER):
        dash = raw[col].eq("-").groupby(q).mean()
        if dash.max() - dash.min() > min_change:
            zero = raw[col].eq("0").groupby(q).mean()
            out.append(pd.concat([(100 * dash).round(1).add_prefix('"-" % '),
                                  (100 * zero).round(1).add_prefix('"0" % ')]).rename(col))
    return pd.DataFrame(out).rename_axis("คอลัมน์")


def real_projects(df):
    """One row per project per quarter (= one questionnaire). Status is given per project, so judge it on project totals."""
    g = df.groupby([REAL_QUARTER, REAL_QNO])
    first = g[["q_key", "name_key", REAL_NAME, "ตำบล", "ประเภท", REAL_STATUS]].first()
    totals = g[["หน่วยในผัง", "ขายได้", "เหลือขาย", "ขายได้ใหม่"]].sum()
    return first.join(totals).join(g.size().rename("แถว")).reset_index()


def real_status_rules(p, settings=REAL_SETTINGS):
    """Status against project totals (one row per project per quarter)."""
    limit, st = settings["SOLD_OUT_LIMIT"], p[REAL_STATUS]
    p["chk_S01"] = ((st == "อนาคต") & (p["ขายได้"] > 0)).astype(int)
    p["chk_S05"] = ((st == "ปิดการขาย") & (p["เหลือขาย"] >= limit)).astype(int)
    p["chk_S06"] = ((st == "อยู่ระหว่างขาย") & (p["เหลือขาย"] < limit)).astype(int)
    return p


def real_compare_quarters(p):
    """Each project against the same questionnaire (number without the quarter prefix) in the previous quarter."""
    quarters = sorted(p[REAL_QUARTER].unique())
    next_q = dict(zip(quarters[:-1], quarters[1:]))
    prev = p[[REAL_QUARTER, "q_key", REAL_NAME, "name_key", "หน่วยในผัง", "ขายได้"]].copy()
    prev[REAL_QUARTER] = prev[REAL_QUARTER].map(next_q)      # a Q1 row becomes "previous quarter" of Q2
    prev = prev.dropna(subset=[REAL_QUARTER])
    m = p.merge(prev, on=[REAL_QUARTER, "q_key"], how="left", suffixes=("", "_ก่อน"))
    has_prev = m["ขายได้_ก่อน"].notna()
    m["chk_R02"] = (has_prev & (m["ขายได้"] < m["ขายได้_ก่อน"])).astype(int)
    m["chk_R06"] = (has_prev & (m["หน่วยในผัง"] != m["หน่วยในผัง_ก่อน"])).astype(int)
    m["chk_R07"] = (has_prev & (m["name_key"] != m["name_key_ก่อน"])).astype(int)
    return m


def real_reasons(df, rules=REAL_RULES):
    """Same idea as add_reasons, written column by column so it stays fast on 39k rows."""
    chk = df.filter(like="chk_")
    hit = chk.eq(1).to_numpy()
    codes = np.array([c[4:] for c in chk.columns])
    df["n_problems"] = hit.sum(axis=1)
    df["codes"] = [", ".join(codes[r]) for r in hit]
    df["reasons"] = [("; ".join(f"{c}: {rules[c][2]}" for c in s.split(", ")) if s else "") for s in df["codes"]]
    is_error = np.array([rules[c][1] == "error" for c in codes])
    df["qc_result"] = np.where(hit[:, is_error].any(axis=1), "ไม่ผ่าน",
                               np.where(df["n_problems"] > 0, "ต้องตรวจสอบเพิ่ม", "ผ่าน"))
    return df


def run_real_qc(raw, settings=REAL_SETTINGS):
    """All real-file rules in one go. Returns (every row with chk_ columns and reasons, one row per project per quarter)."""
    df = prepare_real(raw)
    df = real_rules_rows(df, settings)
    df = real_price_per_sqm(df, settings)
    df = real_standardise(df)
    proj = real_compare_quarters(real_status_rules(real_projects(df), settings))
    pchk = [c for c in proj.columns if c.startswith("chk_")]
    df = df.merge(proj[[REAL_QUARTER, REAL_QNO] + pchk], on=[REAL_QUARTER, REAL_QNO], how="left")
    return real_reasons(df), proj


def real_summary(df, rules=REAL_RULES):
    """Hits per rule: rows, projects (questionnaire per quarter) and rows per quarter."""
    chk = df.filter(like="chk_")
    s = pd.DataFrame({"rule": [c[4:] for c in chk.columns]})
    s["family"] = s["rule"].map(lambda c: rules[c][0])
    s["severity"] = s["rule"].map(lambda c: rules[c][1])
    s["description"] = s["rule"].map(lambda c: rules[c][2])
    s["rows"] = chk.sum().values
    s["projects"] = [len(df.loc[chk[c] == 1, [REAL_QUARTER, REAL_QNO]].drop_duplicates()) for c in chk.columns]
    per_q = chk.groupby(df[REAL_QUARTER]).sum().T.reset_index(drop=True)
    return pd.concat([s, per_q], axis=1)


REAL_REPORT_COLS = [REAL_QUARTER, REAL_QNO, REAL_NAME, "qc_result", "n_problems", "codes", "reasons",
                    "ประเภท", REAL_TYPE, REAL_BAND, REAL_BUILDING, REAL_STATUS, "จังหวัด", "ตำบล",
                    "หน่วยในผัง", "ขายได้", "เหลือขาย", "ขายได้ใหม่", "โอนกรรมสิทธิ์ทั้งหมด", "สร้างเสร็จ",
                    "ราคาขาย/ยูนิต (ต่ำสุด)", "พื้นที่ใช้สอยจริง-ต่ำสุด (ตรม.)", "ราคาต่อตรม", "P06_reason",
                    "ชื่อบริษัท", "Company_std", "Website", "Website_std", "Website_issue"]


def write_real_report(df, path, extra_sheets=None):
    """Issues (rows with a problem, key columns only) + Summary + extra sheets.
    The full 39k-row table is not written: it is too big to review in Excel and the source file already has it."""
    issues = df.loc[df["n_problems"] > 0, [c for c in REAL_REPORT_COLS if c in df]]
    with pd.ExcelWriter(path) as xw:
        issues.to_excel(xw, sheet_name="Issues", index=False)
        real_summary(df).to_excel(xw, sheet_name="Summary", index=False)
        for name, extra in (extra_sheets or {}).items():
            extra.to_excel(xw, sheet_name=name, index=False)
    return issues
