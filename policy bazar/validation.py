import pandas as pd
import numpy as np

# ---------------------------------------------------------------------------
# Validation report for the updated Policy Bazaar CV master.
#   OLD    : current master (before update)
#   NEW    : the new CV Excel (source of truth for CV segment)
#   FINAL  : the produced master  ("...CV asis.csv")
# ---------------------------------------------------------------------------
CURRENT_MASTER = "6549e32b59ec090027ee04f3 - 6549e32b59ec090027ee04f3.csv.csv"
NEW_EXCEL = "PB_Master_CV.xlsx"
FINAL_MASTER = "policy bazar master CV asis.csv"

results = []  # (label, passed, detail)


def check(label, passed, detail=""):
    results.append((label, passed, detail))
    mark = "PASS" if passed else "FAIL"
    print(f"[{mark}] {label}" + (f"  ->  {detail}" if detail else ""))


old = pd.read_csv(CURRENT_MASTER, encoding='latin-1', dtype=str, keep_default_na=False)
final = pd.read_csv(FINAL_MASTER, dtype=str, keep_default_na=False)
new_x = pd.read_excel(NEW_EXCEL, dtype=str)

print("--- Validation Report: Policy Bazaar CV master ---")
print(f"current master rows : {len(old)}")
print(f"final master rows   : {len(final)}")
print("-" * 55)

# id helpers
old_ids = set(old['_id'].str.strip())
final_ids = set(final['_id'].str.strip())
new_cv_ids = set("CV_" + new_x['PBVehicleId'].astype(str).str.strip())

fin_is_cv = final['_id'].str.strip().str.lower().str.startswith('cv_')

# ---------------------------------------------------------------------------
print("\n--- 1. Structure ---")
check("Column names & order identical to current master",
      old.columns.tolist() == final.columns.tolist(),
      f"{final.columns.tolist()}")

check("No duplicate _id in final master",
      final['_id'].duplicated().sum() == 0,
      f"duplicates={int(final['_id'].duplicated().sum())}")

check("No blank _id",
      (final['_id'].str.strip() == '').sum() == 0)

# ---------------------------------------------------------------------------
print("\n--- 2. Segment counts (CV_ vs non-CV_) ---")
n_cv = int(fin_is_cv.sum())
n_noncv = int((~fin_is_cv).sum())
print(f"    with CV_    : {n_cv}")
print(f"    without CV_ : {n_noncv}")
print(f"    total       : {len(final)}")

# ---------------------------------------------------------------------------
print("\n--- 3. Stale CV_ removal ---")
final_cv_ids = set(final.loc[fin_is_cv, '_id'].str.strip())
stale_left = final_cv_ids - new_cv_ids
check("Every CV_ id in final exists in the new Excel (no stale CV_)",
      len(stale_left) == 0,
      f"stale remaining={len(stale_left)}")

# ---------------------------------------------------------------------------
print("\n--- 4. Existing records preserved AS-IS ---")
old_indexed = old.set_index('_id')
final_indexed = final.set_index('_id')
common = [i for i in final_indexed.index if i in old_indexed.index]
# compare all columns for common ids
cmp_old = old_indexed.loc[common, final.columns.drop('_id')]
cmp_new = final_indexed.loc[common, final.columns.drop('_id')]
unchanged = (cmp_old.fillna('') == cmp_new.fillna('')).all(axis=1)
n_changed = int((~unchanged).sum())
check("All records already in current master are unchanged",
      n_changed == 0,
      f"common={len(common)}, changed={n_changed}")

# non-CV specifically
noncv_common = [i for i in common if not str(i).lower().startswith('cv_')]
check("All non-CV_ records unchanged vs current master",
      bool((cmp_old.loc[noncv_common].fillna('') ==
            cmp_new.loc[noncv_common].fillna('')).all(axis=1).all()),
      f"non-CV common={len(noncv_common)}")

# ---------------------------------------------------------------------------
print("\n--- 5. New records: gvw / vehicleType logic ---")
new_only_ids = final_cv_ids - old_ids
new_rows = final[final['_id'].str.strip().isin(new_only_ids)].copy()
print(f"    new records added: {len(new_rows)}")

# map className / wheels from Excel for the new ids
xref = new_x.copy()
xref['_id'] = "CV_" + xref['PBVehicleId'].astype(str).str.strip()
xref = xref.set_index('_id')
nr = new_rows.set_index('_id')
common_new = [i for i in nr.index if i in xref.index]
cls = xref.loc[common_new, 'className'].fillna('').str.upper().str.strip()
sub = xref.loc[common_new, 'subclassname'].fillna('').str.strip()
wheels = pd.to_numeric(xref.loc[common_new, 'NumberOfwheels'], errors='coerce')
vt = nr.loc[common_new, 'vehicleType'].fillna('')
gvw = nr.loc[common_new, 'gvw'].fillna('')

is_3w = wheels == 3
# 3-wheelers: gvw==1 and vehicleType blank
check("New 3-wheelers -> gvw==1",
      bool((gvw[is_3w] == '1').all()) if is_3w.any() else True,
      f"n={int(is_3w.sum())}")
check("New 3-wheelers -> vehicleType blank",
      bool((vt[is_3w].str.strip() == '').all()) if is_3w.any() else True)

# non-3-wheeler className rules
non3 = ~is_3w
pcv_bus = non3 & cls.isin(['PCV', 'BUS'])
check("New PCV/Bus (non-3w) -> vehicleType 'T' & gvw 0",
      bool(((vt[pcv_bus] == 'T') & (gvw[pcv_bus] == '0')).all()) if pcv_bus.any() else True,
      f"n={int(pcv_bus.sum())}")

misc = non3 & (cls == 'MISC')
check("New MISC (non-3w) -> vehicleType 'M' & gvw 2",
      bool(((vt[misc] == 'M') & (gvw[misc] == '2')).all()) if misc.any() else True,
      f"n={int(misc.sum())}")

gcv = non3 & (cls == 'GCV')
check("New GCV (non-3w) -> vehicleType == subclassname",
      bool((vt[gcv] == sub[gcv]).all()) if gcv.any() else True,
      f"n={int(gcv.sum())}")

# ---------------------------------------------------------------------------
print("\n--- 6. Numeric formatting (no '.0') ---")
for col in ['cc', 'gvw', 'seatingCapacity']:
    bad = final[col].str.contains(r'\.', na=False).sum()
    check(f"Column '{col}' has no decimal '.0' values", bad == 0, f"bad={int(bad)}")

# ---------------------------------------------------------------------------
print("\n" + "=" * 55)
passed = sum(1 for _, p, _ in results if p)
print(f"SUMMARY: {passed}/{len(results)} checks passed.")
if passed == len(results):
    print("VALIDATION SUCCESSFUL.")
else:
    print("VALIDATION FAILED:")
    for label, p, detail in results:
        if not p:
            print(f"   - {label}  ({detail})")
print("=" * 55)
