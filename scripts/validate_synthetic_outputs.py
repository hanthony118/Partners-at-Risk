"""
Validates the synthetic Meridian Payments Ranked Partner List project before
it's considered safe/complete: no real-looking names, no personal paths, all
expected files/columns/row-count ranges are present, and the pipeline's
internal numbers hold together.

Run:
  python scripts/validate_synthetic_outputs.py

Exits 0 if every check passes, 1 otherwise (with a report either way).
"""

import re
import sys
from pathlib import Path

import pandas as pd

BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "data"
OUTPUT_DIR = BASE_DIR / "outputs"

results = []  # (ok: bool, message: str)


def check(ok, message):
    results.append((bool(ok), message))


# ---------------------------------------------------------------------------
# 1. Expected files exist
# ---------------------------------------------------------------------------

EXPECTED_FILES = [
    DATA_DIR / "synthetic_merchant_history.csv",
    DATA_DIR / "synthetic_merchant_extract_2026_06.xlsx",
    OUTPUT_DIR / "churn_scored_mids.csv",
    OUTPUT_DIR / "churn_scored_partners.csv",
    OUTPUT_DIR / "ranked_partner_list_2026-06.csv",
]

for f in EXPECTED_FILES:
    check(f.exists(), f"file exists: {f.relative_to(BASE_DIR)}")

if not all(f.exists() for f in EXPECTED_FILES):
    print("Missing required files -- stopping early.")
    for ok, msg in results:
        print(("PASS" if ok else "FAIL"), msg)
    sys.exit(1)

mids = pd.read_csv(OUTPUT_DIR / "churn_scored_mids.csv", low_memory=False)
partners = pd.read_csv(OUTPUT_DIR / "churn_scored_partners.csv", low_memory=False)
ranked = pd.read_csv(OUTPUT_DIR / "ranked_partner_list_2026-06.csv")

# ---------------------------------------------------------------------------
# 2. Expected columns present (exact schemas from the project spec)
# ---------------------------------------------------------------------------

MID_COLS = [
    "app_id", "ReportMonth", "Partner", "Channel", "Volume", "R12_volume", "pct_below_volume",
    "Net_Revenue", "R12_net_rev", "pct_below_net_rev", "bps", "R12_bps", "pct_below_bps",
    "consec_below_30pct", "tenure_months", "is_isv_internal", "prob_30d", "prob_60d",
    "prob_90d_cal", "risk_tier", "bps_compression", "status", "vol_mom_$", "vol_mom_%",
    "nr_mom_$", "nr_mom_%", "vol_yoy_$", "vol_yoy_%", "nr_yoy_$", "nr_yoy_%",
]
PARTNER_COLS = [
    "ReportMonth", "Partner", "active_mids", "r12_mid_count", "pct_below_mid",
    "vol_per_mid", "r12_vol_per_mid", "pct_below_vpm", "total_vol", "total_nr",
    "high_risk_mids", "flag_mid_ct", "flag_vol_per_mid", "flag_high_risk",
    "flags_raised", "partner_risk_tier", "vol_mom_$", "vol_mom_%", "nr_mom_$",
    "nr_mom_%", "vol_yoy_$", "vol_yoy_%", "nr_yoy_$", "nr_yoy_%",
]
RANKED_COLS = [
    "Partner", "Report Month", "Quadrant (Model)", "Display Label",
    "Negative Revenue Flag", "Rank in Quadrant", "Net Revenue", "NR MoM %",
    "NR YoY %", "Volume", "Merchant Count", "Risk Tier", "Risk Reason",
]

check(list(mids.columns) == MID_COLS, "churn_scored_mids.csv has the exact expected column list")
check(list(partners.columns) == PARTNER_COLS, "churn_scored_partners.csv has the exact expected column list")
check(list(ranked.columns) == RANKED_COLS, "ranked_partner_list_2026-06.csv has the exact expected column list")

# ---------------------------------------------------------------------------
# 3. Row counts within target ranges
# ---------------------------------------------------------------------------

check(130_000 <= len(mids) <= 170_000, f"churn_scored_mids.csv row count in [130k,170k]: {len(mids):,}")
check(4_000 <= len(partners) <= 5_500, f"churn_scored_partners.csv row count in [4k,5.5k]: {len(partners):,}")
check(180 <= len(ranked) <= 220, f"ranked_partner_list_2026-06.csv row count in [180,220]: {len(ranked):,}")

history = pd.read_csv(DATA_DIR / "synthetic_merchant_history.csv")
n_merchants = history["app_id"].nunique()
n_partners = history["Partner"].nunique()
check(8_000 <= n_merchants <= 12_000, f"distinct app_id count in [8k,12k]: {n_merchants:,}")
check(180 <= n_partners <= 250, f"distinct Partner count in [180,250]: {n_partners:,}")

# ---------------------------------------------------------------------------
# 4. Data integrity
# ---------------------------------------------------------------------------

check(
    not mids.duplicated(subset=["app_id", "ReportMonth"]).any(),
    "no duplicate app_id + ReportMonth rows in churn_scored_mids.csv",
)
for col in ["prob_30d", "prob_60d", "prob_90d_cal"]:
    in_range = mids[col].between(0, 1).all()
    check(in_range, f"{col} values all within [0,1]")

expected_mid_tiers = {"Low", "Medium", "High", "Compression"}
check(
    expected_mid_tiers.issubset(set(mids["risk_tier"].unique())),
    f"churn_scored_mids risk_tier includes all of {sorted(expected_mid_tiers)}",
)
expected_partner_tiers = {"Low", "Medium", "High"}
check(
    expected_partner_tiers.issubset(set(partners["partner_risk_tier"].unique())),
    f"churn_scored_partners partner_risk_tier includes all of {sorted(expected_partner_tiers)}",
)
expected_quadrants = {
    "Protect", "Watch", "Anchor", "Monitor", "Low Priority - Some Risk", "Low Priority",
}
check(
    expected_quadrants.issubset(set(ranked["Quadrant (Model)"].unique())),
    f"ranked list Quadrant (Model) includes all 6 quadrants",
)
check(
    ranked["Negative Revenue Flag"].astype(str).isin(["True", "False"]).all()
    and ranked["Negative Revenue Flag"].astype(str).eq("True").any(),
    "at least one loss-making (negative revenue) partner override exists",
)
check(
    (ranked["Display Label"] == "Low Priority - Loss-Making Partner").any(),
    "at least one partner shows the 'Low Priority - Loss-Making Partner' display label",
)

# ---------------------------------------------------------------------------
# 5. Reconciliation: partner rollup totals should match an independent
# recomputation from the raw extract for the last reporting month. (Note:
# churn_scored_mids.csv only contains merchants with a full 12-month R12
# baseline, so it under-counts vs. the rollup's true active-merchant total
# by design -- the rollup counts all real activity, the model only scores
# merchants old enough to have a baseline. That's not a reconciliation gap.)
# ---------------------------------------------------------------------------

extract = pd.read_excel(DATA_DIR / "synthetic_merchant_extract_2026_06.xlsx", sheet_name="ISV")
extract["Volume"] = extract["Volume"] + extract["Volume_SubA"] + extract["Volume_SubB"]
extract["Net_Revenue"] = extract["Net_Revenue"] + extract["NetRevenue_SubA"] + extract["NetRevenue_SubB"]
extract_active = extract[extract["Volume"] > 0]
recomputed = extract_active.groupby("Partner").agg(
    active_mids_check=("app_id", "nunique"),
    total_vol_check=("Volume", "sum"),
    total_nr_check=("Net_Revenue", "sum"),
).reset_index()

last_month_partners = partners[partners["ReportMonth"] == "2026-06-01"]
merged = last_month_partners.merge(recomputed, on="Partner", how="inner")
mid_ct_mismatches = (merged["active_mids"] != merged["active_mids_check"]).sum()
vol_mismatches = (~merged["total_vol"].round(2).eq(merged["total_vol_check"].round(2))).sum()
check(
    len(merged) > 0 and mid_ct_mismatches == 0,
    f"partner rollup active_mids (last month) matches independent recompute from the raw extract ({mid_ct_mismatches} mismatches)",
)
check(
    len(merged) > 0 and vol_mismatches == 0,
    f"partner rollup total_vol (last month) matches independent recompute from the raw extract ({vol_mismatches} mismatches)",
)

# ---------------------------------------------------------------------------
# 6. No real-looking partner names / no sensitive strings anywhere in the repo
# ---------------------------------------------------------------------------

check(
    ranked["Partner"].str.match(r"^Partner [A-Za-z]+$").all(),
    "every Partner name in the ranked list matches the synthetic 'Partner <Word>' pattern",
)

# Deliberately no hardcoded real-company/employee/product denylist here: a
# list like that would itself be exactly the sensitive content a public repo
# must not contain. That scrubbing is a one-time manual/audit-agent pass
# before publishing, not something this repo's own checked-in code should
# carry a copy of. This check only catches a generic, structural leak class:
# a literal personal file path.
PATH_PATTERN = re.compile(r"C:\\Users\\[^\\\"'\s]+", re.IGNORECASE)

scan_dirs = [BASE_DIR / "scripts", BASE_DIR / "docs", BASE_DIR]
scan_exts = {".py", ".md", ".txt"}
offending_paths = []
for d in scan_dirs:
    for f in d.glob("*"):
        if f.is_file() and f.suffix in scan_exts:
            text = f.read_text(encoding="utf-8", errors="ignore")
            for m in PATH_PATTERN.finditer(text):
                offending_paths.append((f.name, m.group(0)))

check(not offending_paths, f"no hardcoded personal C:\\Users paths found in scripts/docs: {offending_paths}")

# ---------------------------------------------------------------------------
# Report
# ---------------------------------------------------------------------------

n_fail = sum(1 for ok, _ in results if not ok)
print(f"\n{'='*70}\nValidation results: {len(results) - n_fail}/{len(results)} passed\n{'='*70}")
for ok, msg in results:
    print(("PASS" if ok else "FAIL"), "-", msg)

sys.exit(1 if n_fail else 0)
