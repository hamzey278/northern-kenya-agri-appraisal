"""Write assumptions.csv from params.py (same list that feeds the Assumptions sheet)."""
import csv, os
from params import GENERAL, OPTION, VECTORS, PROFILES, ACCESS
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
with open(os.path.join(ROOT, "assumptions.csv"), "w", newline="") as fh:
    w = csv.writer(fh)
    w.writerow(["id", "parameter", "unit", "value_option_A", "value_option_B", "value_option_C", "label", "source_or_rationale", "url", "access_date"])
    for pid, key, name, unit, val, lab, why, url in GENERAL:
        v = "; ".join(str(x) for x in val) if isinstance(val, list) else val
        w.writerow([pid, name, unit, v, v, v, lab, why, url, ACCESS if url else ""])
    w.writerow(["I12", "Incremental net margin per irrigated ha (derived by formula from I04-I08)", "USD/ha/yr", "formula", "formula", "formula", "FORMULA", "(yield x price - cost) x cropping intensity - without-project margin", "", ""])
    for pid, key, name, unit, vals, lab, why in OPTION:
        w.writerow([pid, name, unit, vals["A"], vals["B"], vals["C"], lab, why, "", ""])
    for pid, key, name, unit, vals, lab in VECTORS:
        w.writerow([pid, name + " (Y1-Y5)", unit] + ["; ".join(map(str, vals[o])) for o in "ABC"] + [lab, "Phasing", "", ""])
    for pid, key, name, vals in PROFILES:
        v = "; ".join(map(str, vals))
        w.writerow([pid, name + " (Y1-Y5)", "%", v, v, v, "ASSUMPTION", "Typical works and services profile", "", ""])
    w.writerow(["M01", "Monitoring 'actual' disbursements, KPIs and procurement status (Monitoring Data sheet)", "various", "", "", "", "SIMULATED",
                "Synthetic data for one simulated quarter (Q6). Generated from planned values x performance factors in build_model.py. Not real observations.", "", ""])
print("assumptions.csv written")
