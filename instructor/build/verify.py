"""Check that the QC pipeline finds exactly the planted mistakes (and nothing on clean rows)."""
import sys
from pathlib import Path
import pandas as pd
ROOT = Path(__file__).resolve().parent.parent.parent   # repo root
sys.path.insert(0, str(ROOT / "instructor"))
import qc_pipeline as qc

D = ROOT / "data" / "practice"
ref = qc.load_reference(D)
key = pd.read_excel(ROOT / "instructor/answer_keys/answer_key.xlsx", sheet_name="Row_Errors")
rkey = pd.read_excel(ROOT / "instructor/answer_keys/answer_key.xlsx", sheet_name="Round_and_DB_Errors")
ok = True
for kind, cur_f, prev_f in [("housing", "housing_round_current_2569H1.xlsx", "housing_round_previous_2568H2.xlsx"),
                            ("condo", "condo_round_current_2569H1.xlsx", "condo_round_previous_2568H2.xlsx")]:
    cur = pd.read_excel(D / cur_f, dtype={"Province_Code": str})
    prev = pd.read_excel(D / prev_f, dtype={"Province_Code": str})
    nl = pd.read_excel(D / "new_launch_db_2569H1.xlsx") if kind == "housing" else None
    df = qc.run_qc(cur, kind, ref, prev=prev, new_launch=nl)
    _, gone = qc.compare_rounds(qc.clean(cur), prev, ref)
    found = set()
    for c in df.filter(like="chk_").columns:
        for r in df.loc[df[c] == 1, "Row_No"]:
            found.add((int(r), c[4:]))
    row_rules = {c[4:] for c in df.filter(like="chk_").columns} - {"R02", "R03", "R04", "R05", "NL01", "NL02", "NL03"}
    exp = {(int(r.Row_No), r.Rule) for r in key[key.Dataset == kind].itertuples()}
    found_rows = {x for x in found if x[1] in row_rules}
    missed, extra = exp - found_rows, found_rows - exp
    # project-level rules
    exp_p = {(r.Project_ID, r.Rule) for r in rkey[(rkey.Dataset == kind) & (rkey.Rule != "R01")].itertuples()}
    found_p = {(p, c[4:]) for c in df.filter(like="chk_").columns if c[4:] in {"R02","R03","R04","R05","NL01","NL02","NL03"}
               for p in df.loc[df[c] == 1, "Project_ID"]}
    exp_r01 = set(rkey[(rkey.Dataset == kind) & (rkey.Rule == "R01")].Project_ID)
    print(f"== {kind}: rows {len(df)} | row-rule hits {len(found_rows)} expected {len(exp)}")
    print("  missed:", sorted(missed, key=lambda x: (x[1], x[0])))
    print("  extra :", sorted(extra, key=lambda x: (x[1], x[0])))
    print("  project-level missed:", exp_p - found_p, " extra:", found_p - exp_p)
    print("  R01 expected", exp_r01, "found", set(gone.Project_ID))
    ok &= not missed and not extra and exp_p == found_p and exp_r01 == set(gone.Project_ID)
print("ALL OK" if ok else "MISMATCH")
