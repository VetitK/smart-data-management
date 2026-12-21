"""Helpers for the "AI vs เขียนเอง" labs (Days 2–4).

make_prompt   prints a ready-to-copy prompt: task, column names and data notes only (never data rows).
check_answer  compares an answer (hand-written or from AI) with the trusted answer and prints Thai feedback.
compare       the same comparison without printing (used by the notebook builders to quote numbers).

check_answer never raises: anything it cannot read becomes a Thai hint, so a learner's cell does not crash.
"""
import re

import numpy as np
import pandas as pd

MAX_EXAMPLES = 5
LINE = "─" * 70
_ASCII_NUMBER = re.compile(r"-?\d+(\.\d+)?", re.ASCII)


# ----------------------------------------------------------------------------- prompt
def make_prompt(task, columns, notes=(), output="", examples=None, df=None):
    """Print a prompt to copy into a public chat AI. Only column names, notes and made-up examples go in."""
    lines = ["ช่วยเขียนโค้ด Python (pandas) ให้หน่อย", "", f"โจทย์: {task}", "",
             "มีตาราง pandas ชื่อ df โหลดไว้แล้ว คอลัมน์ที่เกี่ยวข้อง (ชื่อคอลัมน์ตรงตามนี้ทุกตัวอักษร):"]
    lines += [f"- {c}" for c in columns]
    if notes:
        lines += ["", "สิ่งที่ควรรู้เกี่ยวกับข้อมูลนี้:"] + [f"- {x}" for x in notes]
    if examples:
        lines += ["", "ตัวอย่างหน้าตาข้อมูล (ข้อมูลสมมติ ไม่ใช่ข้อมูลจริง):", str(examples).strip("\n")]
    lines += ["", "ข้อกำหนดของคำตอบ:",
              "- ตอบเป็นโค้ด pandas อย่างเดียว",
              "- ตัวแปร df โหลดไว้แล้ว ไม่ต้องอ่านไฟล์ และไม่ต้องสร้างข้อมูลตัวอย่าง",
              "- เก็บคำตอบสุดท้ายไว้ในตัวแปรชื่อ result" + (f" ({output})" if output else "")]
    if df is not None:
        missing = [c for c in columns if c not in getattr(df, "columns", [])]
        if missing:
            print("⚠️ ไม่พบคอลัมน์เหล่านี้ใน df:", missing, "→ ตรวจการสะกดก่อนส่งให้ AI\n")
    print("📋 คัดลอกข้อความระหว่างเส้นทั้งหมด ไปวางในหน้าแชต AI\n" + LINE + "\n" + "\n".join(lines) + "\n" + LINE)


# ----------------------------------------------------------------------------- normalising answers
def _norm(v):
    """One ID or cell value in a comparable form: blanks -> None, 63.0 -> 63, ' 69Q1-x ' -> '69Q1-x'.
    Text is only turned into a number when it uses ASCII digits, so '๑๒๑' or '4,680,000' stay text (= not converted)."""
    if v is None or v is pd.NA or v is pd.NaT:
        return None
    if isinstance(v, (float, np.floating)):
        if np.isnan(v):
            return None
        return int(v) if float(v).is_integer() else round(float(v), 2)
    if isinstance(v, (bool, np.bool_)):
        return bool(v)
    if isinstance(v, (int, np.integer)):
        return int(v)
    if isinstance(v, str):
        s = v.strip()
        if s == "" or s.lower() in ("nan", "none", "<na>"):
            return None
        if _ASCII_NUMBER.fullmatch(s):
            return _norm(float(s))
        return s
    try:
        hash(v)
        return v
    except TypeError:
        return str(v)


def _show(v):
    if v is None:
        return "ว่าง"
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return f"{v:,}"
    return str(v)


def _map_rows(labels, id_col, data):
    """Row labels (index) -> IDs, using data[id_col] when we know the table the rows came from."""
    if id_col and data is not None and id_col in getattr(data, "columns", []):
        lookup = data[id_col]
        return [lookup.get(x, x) if not isinstance(x, tuple) else x for x in labels]
    return list(labels)


NO_ANSWER = "ยังไม่มีคำตอบ (ค่าเป็น None) → รัน cell คำตอบให้ผ่านก่อน และเก็บผลไว้ในตัวแปรที่ถูกต้อง"


def _to_ids(result, id_col=None, data=None):
    """-> (ids as a list, count-only number, hint). Exactly one of ids / count is set unless there is a hint."""
    if result is None:
        return None, None, NO_ANSWER
    if isinstance(result, (bool, np.bool_)):
        return None, None, "คำตอบเป็น True/False ค่าเดียว → ต้องเป็นตาราง รายการ หรือจำนวนที่นับได้"
    if isinstance(result, (int, np.integer)):
        return None, int(result), None
    if isinstance(result, (float, np.floating)) and float(result).is_integer():
        return None, int(result), None
    if isinstance(result, pd.DataFrame):
        if id_col and id_col in result.columns:
            return list(result[id_col]), None, None
        if id_col and id_col in (result.index.names or []):
            return list(result.index.get_level_values(id_col)), None, None
        return _map_rows(result.index, id_col, data), None, None
    if isinstance(result, pd.Series):
        if result.dtype == bool:
            return _map_rows(result.index[result.to_numpy()], id_col, data), None, None
        if id_col and id_col in (result.index.names or []):
            return list(result.index.get_level_values(id_col)), None, None
        if (id_col and result.name == id_col) or not pd.api.types.is_numeric_dtype(result):
            return list(result), None, None
        return _map_rows(result.index, id_col, data), None, None
    if isinstance(result, str):
        return None, None, "คำตอบเป็นข้อความ → ต้องเป็นตาราง รายการ หรือจำนวนที่นับได้ (AI อาจตอบเป็นคำอธิบาย ไม่ใช่โค้ด)"
    if isinstance(result, np.ndarray):
        return list(result.ravel()), None, None
    if isinstance(result, (pd.Index, pd.api.extensions.ExtensionArray, list, tuple, set, frozenset, type({}.keys()))):
        return list(result), None, None
    return None, None, f"ยังตรวจคำตอบชนิด {type(result).__name__} ไม่ได้ → ให้คำตอบเป็นตาราง (DataFrame) รายการ หรือจำนวน"


def _cells(table, id_col, fields):
    """Wide table -> {(id, field): value}. Returns (cells, hint)."""
    if not isinstance(table, pd.DataFrame):
        return None, f"คำตอบควรเป็นตาราง (DataFrame) ที่มีคอลัมน์ {[id_col] + list(fields)} แต่ได้ {type(table).__name__}"
    t = table.reset_index() if id_col not in table.columns and id_col in (table.index.names or []) else table
    missing = [c for c in [id_col] + list(fields) if c not in t.columns]
    if missing:
        return None, f"ไม่พบคอลัมน์ {missing} ในคำตอบ (มีแค่ {list(t.columns)}) → ตั้งชื่อคอลัมน์ให้ตรงกับโจทย์"
    t = t.drop_duplicates(id_col)
    return {(_norm(r[id_col]), f): _norm(r[f]) for _, r in t.iterrows() for f in fields}, None


# ----------------------------------------------------------------------------- compare + check
def compare(result, expected, id_col=None, data=None, fields=None):
    """Compare without printing. Returns a dict with "kind":
    "hint"  -> {"hint"}                                    (answer cannot be read)
    "count" -> {"n_expected", "n_got"}                     (one side is only a number)
    "ids"   -> {"n_expected", "n_got", "n_rows", "extra", "missing"}
    "cells" -> {"n_cells", "n_fields", "wrong": [((id, field), got, expected), ...]}"""
    if fields:
        exp, hint = _cells(expected, id_col, fields)
        if hint:
            return {"kind": "hint", "hint": "คำตอบที่เชื่อถือได้ยังไม่พร้อม: " + hint}
        if result is None:
            return {"kind": "hint", "hint": NO_ANSWER}
        got, hint = _cells(result, id_col, fields)
        if hint:
            return {"kind": "hint", "hint": hint}
        wrong = [(k, got.get(k, "ไม่มีแถวนี้"), v) for k, v in exp.items() if got.get(k, "ไม่มีแถวนี้") != v]
        return {"kind": "cells", "n_cells": len(exp), "n_fields": len(fields), "wrong": wrong}
    exp_ids, exp_count, hint = _to_ids(expected, id_col, data)
    if hint:
        return {"kind": "hint", "hint": "คำตอบที่เชื่อถือได้ยังไม่พร้อม: " + hint}
    got_ids, got_count, hint = _to_ids(result, id_col, data)
    if hint:
        return {"kind": "hint", "hint": hint}
    exp_set = None if exp_ids is None else {_norm(x) for x in exp_ids}
    got_set = None if got_ids is None else {_norm(x) for x in got_ids}
    n_exp = exp_count if exp_set is None else len(exp_set)
    n_got = got_count if got_set is None else len(got_set)
    if exp_set is None or got_set is None:
        return {"kind": "count", "n_expected": n_exp, "n_got": n_got}
    return {"kind": "ids", "n_expected": n_exp, "n_got": n_got, "n_rows": len(got_ids),
            "extra": got_set - exp_set, "missing": exp_set - got_set}


def check_answer(result, expected, label="คำตอบ", id_col=None, data=None, fields=None, id_name=None):
    """Compare `result` with the trusted `expected` and print friendly Thai feedback.

    result / expected: DataFrame, Series (values, or True/False per row), list/set of IDs, or an int count.
    id_col : column that identifies an item (e.g. "เลขที่แบบสอบถาม"); without it the row index is the ID.
    data   : the table the rows came from, to turn row labels into id_col values.
    fields : compare cell by cell instead (one row per id_col, these columns) – used for the OCR lab.
    id_name: word shown before each example ID (e.g. "แถว Excel").
    """
    print(f"🔎 {label}")
    try:
        _print(compare(result, expected, id_col, data, fields), id_name)
    except Exception as e:                                      # never crash a learner's cell
        print(f"   ⚠️ ตรวจไม่ได้ ({type(e).__name__}: {e}) → ตรวจว่าคำตอบเป็นตารางหรือรายการ แล้วรันใหม่ หรือเรียกผู้สอน")
    print()


def _print(r, id_name):
    if r["kind"] == "hint":
        print("   ⚠️", r["hint"])
    elif r["kind"] == "count":
        print(f"   คำตอบที่เชื่อถือได้: {r['n_expected']:,} รายการ · คำตอบนี้: {r['n_got']:,} รายการ (เทียบได้แค่จำนวน)")
        diff = abs(r["n_got"] - r["n_expected"])
        print("   ✅ จำนวนตรงกัน" if diff == 0 else f"   ❌ จำนวนต่างกัน {diff:,} รายการ")
    elif r["kind"] == "ids":
        rows = f" (จาก {r['n_rows']:,} แถว: บางรายการซ้ำหลายแถว)" if r["n_rows"] != r["n_got"] else ""
        print(f"   คำตอบที่เชื่อถือได้: {r['n_expected']:,} รายการ · คำตอบนี้: {r['n_got']:,} รายการ{rows}")
        if not r["extra"] and not r["missing"]:
            print("   ✅ ตรงกันทุกรายการ")
            return
        print(f"   ❌ ต่างกัน {len(r['extra']) + len(r['missing']):,} รายการ")
        prefix = f"{id_name} " if id_name else ""
        for name, items in [("เกินมา (มีในคำตอบนี้ แต่ไม่ควรมี)", r["extra"]), ("ขาดไป (ควรมี แต่ไม่มีในคำตอบนี้)", r["missing"])]:
            if items:
                sample = sorted(items, key=lambda x: (str(type(x)), x if isinstance(x, (int, float)) else str(x)))
                more = " …" if len(items) > MAX_EXAMPLES else ""
                print(f"      {name} {len(items):,} รายการ เช่น " + ", ".join(prefix + str(x) for x in sample[:MAX_EXAMPLES]) + more)
    else:
        n, wrong = r["n_cells"], r["wrong"]
        print(f"   เทียบ {n} ช่อง ({n // r['n_fields']} ใบ × {r['n_fields']} ช่อง)")
        if not wrong:
            print("   ✅ ตรงกันทุกช่อง")
            return
        print(f"   ❌ ไม่ตรง {len(wrong)} จาก {n} ช่อง")
        for (key, field), got, exp in wrong[:MAX_EXAMPLES]:
            print(f"      {key} · {field}: ได้ {_show(got)} | ที่ถูก {_show(exp)}")
        if len(wrong) > MAX_EXAMPLES:
            print(f"      … และอีก {len(wrong) - MAX_EXAMPLES} ช่อง")
