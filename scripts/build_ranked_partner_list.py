"""
Rebuilds the Meridian Payments "Ranked Partner List" pipeline on top of the
synthetic data produced by generate_synthetic_ranked_partner_data.py.

This is a portfolio-scale reimplementation of a real 5-phase production
pipeline (data load -> R12 baseline -> churn model -> partner rollup ->
ranked partner list). The business logic (thresholds, formulas, quadrant
model) is preserved; the section headers below mirror the real project's
phase structure even though this demo keeps everything in one script.

Run:
  python scripts/build_ranked_partner_list.py
"""

from pathlib import Path

import numpy as np
import pandas as pd
from sklearn.calibration import CalibratedClassifierCV
from sklearn.linear_model import LogisticRegression
from sklearn.metrics import roc_curve
from sklearn.preprocessing import StandardScaler

BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "data"
OUTPUT_DIR = BASE_DIR / "outputs"

HISTORY_CSV = DATA_DIR / "synthetic_merchant_history.csv"
EXTRACT_XLSX = DATA_DIR / "synthetic_merchant_extract_2026_06.xlsx"

CLOSE_SENTINEL = pd.Timestamp("9999-12-31")
CHANNELS = ["ISV Internal", "ISV External"]

# Reporting window + train/test split for the churn model (Phase 4).
WINDOW_START = pd.Timestamp("2024-06-01")
LAST_MONTH = pd.Timestamp("2026-06-01")
TRAIN_END = pd.Timestamp("2025-06-01")
TEST_START = pd.Timestamp("2025-07-01")
TEST_END = pd.Timestamp("2025-12-01")

MOM_LAG = 1
YOY_LAG = 12

# ---------------------------------------------------------------------------
# Phase 1 -- Data load: read the raw extract(s), fold the two upstream
# sub-brand revenue/volume streams into the base Volume/Net_Revenue columns.
# This is the correction the churn model actually sees.
# ---------------------------------------------------------------------------

def load_raw_data():
    history = pd.read_csv(HISTORY_CSV, parse_dates=["Onboard Date", "ReportMonth"])
    history["Close Date"] = pd.to_datetime(history["Close Date"], errors="coerce")
    history.loc[history["Close Date"].isna(), "Close Date"] = CLOSE_SENTINEL

    extract = pd.read_excel(EXTRACT_XLSX, sheet_name="ISV")
    extract["Onboard Date"] = pd.to_datetime(extract["Onboard Date"])
    extract["ReportMonth"] = pd.to_datetime(extract["ReportMonth"])
    extract["Close Date"] = pd.to_datetime(extract["Close Date"], errors="coerce")
    extract.loc[extract["Close Date"].isna(), "Close Date"] = CLOSE_SENTINEL

    raw = pd.concat([history, extract], ignore_index=True)
    raw = raw[raw["Channel"].isin(CHANNELS)].copy()
    raw = raw.dropna(subset=["app_id"])
    raw = raw.sort_values(["app_id", "ReportMonth"]).reset_index(drop=True)
    return raw, extract


def fold_upstream_streams(raw):
    """Upstream correction: 2 sub-brand streams folded into the base columns
    the model trains on. (Two more streams -- Ach + a 3rd sub-brand -- are
    intentionally NOT folded here; they're added only in the ranked-list
    reporting layer below. Two further streams, SubD/SubE, are immaterial
    and folded in nowhere, mirroring the real project's documented decision
    to exclude two structurally-separate revenue lines from any correction.)
    """
    df = raw.copy()
    df["Volume"] = df["Volume"] + df["Volume_SubA"] + df["Volume_SubB"]
    df["Net_Revenue"] = df["Net_Revenue"] + df["NetRevenue_SubA"] + df["NetRevenue_SubB"]
    return df


# ---------------------------------------------------------------------------
# Phase 2 -- R12 baseline: trailing-12-month baseline and deviation features.
# ---------------------------------------------------------------------------

CONSEC_THRESHOLD = 0.30  # calibrated via grid search on the real pipeline; reused as-is


def _consecutive_below(series, threshold):
    below = series.fillna(0) >= threshold
    streak = np.zeros(len(series), dtype=int)
    run = 0
    for i, val in enumerate(below.values):
        run = run + 1 if val else 0
        streak[i] = run
    return streak


def compute_r12_features(df):
    df = df.sort_values(["app_id", "ReportMonth"]).copy()
    grp = df.groupby("app_id")

    df["R12_volume"] = grp["Volume"].transform(
        lambda s: s.rolling(12, min_periods=12).mean().shift(1)
    )
    df["R12_net_rev"] = grp["Net_Revenue"].transform(
        lambda s: s.rolling(12, min_periods=12).mean().shift(1)
    )
    df["pct_below_volume"] = np.where(
        df["R12_volume"] > 0, (df["R12_volume"] - df["Volume"]) / df["R12_volume"], np.nan
    )
    df["pct_below_net_rev"] = np.where(
        df["R12_net_rev"] > 0,
        (df["R12_net_rev"] - df["Net_Revenue"]) / df["R12_net_rev"],
        np.nan,
    )

    df["bps"] = np.where(df["Volume"] > 0, df["Net_Revenue"] / df["Volume"] * 10000, np.nan)
    df["R12_bps"] = df.groupby("app_id")["bps"].transform(
        lambda s: s.rolling(12, min_periods=12).mean().shift(1)
    )
    df["pct_below_bps"] = np.where(
        df["R12_bps"] > 0, (df["R12_bps"] - df["bps"]) / df["R12_bps"], np.nan
    )

    df["consec_below_30pct"] = df.groupby("app_id")["pct_below_volume"].transform(
        lambda s: _consecutive_below(s, CONSEC_THRESHOLD)
    )
    df["is_isv_internal"] = (df["Channel"] == "ISV Internal").astype(int)
    df["tenure_months"] = (
        (df["ReportMonth"] - df["Onboard Date"]).dt.days / 30.44
    ).clip(lower=0)
    return df


# ---------------------------------------------------------------------------
# Phase 4 -- Churn model: 3 calibrated logistic regressions (30/60/90-day
# closure probability), risk tiers Low/Medium/High/Compression.
# ---------------------------------------------------------------------------

FEATURES = [
    "pct_below_volume", "pct_below_net_rev", "pct_below_bps",
    "consec_below_30pct", "is_isv_internal", "tenure_months",
]
MEDIUM_THR = 0.015
COMPRESSION_BPS_THRESHOLD = 0.30


def make_labeled(df, start, end):
    sub = df[(df["ReportMonth"] >= start) & (df["ReportMonth"] <= end)].copy()
    sub = sub.dropna(subset=FEATURES)
    days_to_close = (sub["Close Date"] - sub["ReportMonth"]).dt.days
    sub["label_30d"] = (days_to_close <= 30).astype(int)
    sub["label_60d"] = (days_to_close <= 60).astype(int)
    sub["label_90d"] = (days_to_close <= 90).astype(int)
    return sub


def train_models(df):
    train = make_labeled(df, WINDOW_START, TRAIN_END)
    test = make_labeled(df, TEST_START, TEST_END)

    scaler = StandardScaler().fit(train[FEATURES])
    X_train = scaler.transform(train[FEATURES])
    X_test = scaler.transform(test[FEATURES])

    cal_models = {}
    for window, label_col in [("30d", "label_30d"), ("60d", "label_60d"), ("90d", "label_90d")]:
        base = LogisticRegression(class_weight="balanced", max_iter=1000)
        model = CalibratedClassifierCV(base, method="sigmoid", cv=5)
        model.fit(X_train, train[label_col])
        cal_models[window] = model

    prob_90d_test = cal_models["90d"].predict_proba(X_test)[:, 1]
    fpr, tpr, thresholds = roc_curve(test["label_90d"], prob_90d_test)
    opt_thr = float(thresholds[np.argmax(tpr - fpr)])
    # High-risk must require more confidence than the fixed Medium floor, or
    # the High/Medium tier split degenerates (Medium becomes unreachable).
    # Youden's J is still what picks the value; this only guards the floor.
    opt_thr = max(opt_thr, MEDIUM_THR * 2)

    return cal_models, scaler, opt_thr, MEDIUM_THR


SEVERE_COMPRESSION_BPS_THRESHOLD = 0.35  # margin erosion this severe is flagged regardless of the model's closure probability


def assign_tier(prob_90d, pct_below_volume, pct_below_bps, opt_thr, medium_thr):
    is_margin_pattern = pct_below_volume <= CONSEC_THRESHOLD and pct_below_bps > CONSEC_THRESHOLD
    if prob_90d > opt_thr:
        return "Compression" if is_margin_pattern else "High"
    if is_margin_pattern and pct_below_bps > SEVERE_COMPRESSION_BPS_THRESHOLD:
        return "Compression"
    if prob_90d > medium_thr:
        return "Medium"
    return "Low"


def score_month(df, month, cal_models, scaler, opt_thr, medium_thr, prev_high_ids):
    # "Active this month" = hasn't closed yet as of this ReportMonth (it may
    # still close in a later month -- that future knowledge is exactly what
    # the model is trying to predict). Close Date > ReportMonth covers both
    # future closures and the never-closes sentinel.
    active = df[
        (df["ReportMonth"] == month)
        & (df["Close Date"] > month)
        & df["R12_volume"].notna()
    ].dropna(subset=FEATURES).copy()
    if active.empty:
        return active, prev_high_ids

    X = scaler.transform(active[FEATURES])
    active["prob_30d"] = cal_models["30d"].predict_proba(X)[:, 1]
    active["prob_60d"] = cal_models["60d"].predict_proba(X)[:, 1]
    active["prob_90d_cal"] = cal_models["90d"].predict_proba(X)[:, 1]

    active["risk_tier"] = [
        assign_tier(p90, pbv, pbb, opt_thr, medium_thr)
        for p90, pbv, pbb in zip(active["prob_90d_cal"], active["pct_below_volume"], active["pct_below_bps"])
    ]
    active["bps_compression"] = (active["risk_tier"] == "Compression").astype(int)

    current_high_ids = set(active.loc[active["risk_tier"].isin(["High", "Compression"]), "app_id"])
    active["status"] = [
        "New" if aid in current_high_ids and aid not in prev_high_ids
        else "Persistent" if aid in current_high_ids and aid in prev_high_ids
        else ""
        for aid in active["app_id"]
    ]
    return active, current_high_ids


# ---------------------------------------------------------------------------
# MoM / YoY trend attachment -- same pattern at merchant and partner level.
# Prior-period values are looked up from the full corrected dataset (which
# includes the 12-month warm-up history), not from the scored subset, so
# even the first few reporting months get real MoM/YoY comparisons -- this
# mirrors the original pipeline's approach of always re-summing from the
# full raw dataset rather than the already-scored output.
# ---------------------------------------------------------------------------

def attach_trend(target_df, lookup_df, key_cols, col_map, month_col="ReportMonth"):
    """col_map: {target_value_col: lookup_value_col} pairs to diff."""
    df = target_df.copy()
    for lag, suffix in [(MOM_LAG, "mom"), (YOY_LAG, "yoy")]:
        prior = lookup_df[key_cols + [month_col] + list(col_map.values())].copy()
        prior[month_col] = prior[month_col] + pd.DateOffset(months=lag)
        prior = prior.rename(columns={lv: f"_prior_{tv}" for tv, lv in col_map.items()})
        df = df.merge(prior, on=key_cols + [month_col], how="left")
        for tv in col_map:
            prefix = "vol" if "vol" in tv.lower() else "nr"
            dollar_delta = df[tv] - df[f"_prior_{tv}"]
            pct_delta = np.where(
                df[f"_prior_{tv}"].fillna(0) != 0, dollar_delta / df[f"_prior_{tv}"], np.nan
            )
            df[f"{prefix}_{suffix}_$"] = dollar_delta
            df[f"{prefix}_{suffix}_%"] = pct_delta
            df = df.drop(columns=[f"_prior_{tv}"])
    return df


# ---------------------------------------------------------------------------
# Phase 5 -- Partner rollup: 3 boolean flags -> partner risk tier.
# ---------------------------------------------------------------------------

PARTNER_FLAG_THRESHOLD = 0.05  # flat threshold, no consecutive-month requirement (documented quirk, preserved as-is)


def build_partner_rollup(corrected_df, scored_df, month):
    active = corrected_df[(corrected_df["ReportMonth"] == month) & (corrected_df["Volume"] > 0)]
    current = active.groupby("Partner").agg(
        active_mids=("app_id", "nunique"),
        total_vol=("Volume", "sum"),
        total_nr=("Net_Revenue", "sum"),
    ).reset_index()
    current["vol_per_mid"] = current["total_vol"] / current["active_mids"]

    r12_window = corrected_df[
        (corrected_df["ReportMonth"] < month)
        & (corrected_df["ReportMonth"] >= month - pd.DateOffset(months=12))
        & (corrected_df["Volume"] > 0)
    ]
    if r12_window.empty:
        r12 = pd.DataFrame(columns=["Partner", "r12_mid_count", "r12_vol_per_mid"])
    else:
        per_month = r12_window.groupby(["Partner", "ReportMonth"]).agg(
            mid_count=("app_id", "nunique"), vol=("Volume", "sum")
        ).reset_index()
        per_month["vpm"] = per_month["vol"] / per_month["mid_count"]
        r12 = per_month.groupby("Partner").agg(
            r12_mid_count=("mid_count", "mean"), r12_vol_per_mid=("vpm", "mean")
        ).reset_index()

    high_risk = scored_df[
        (scored_df["ReportMonth"] == month) & scored_df["risk_tier"].isin(["High", "Compression"])
    ].groupby("Partner")["app_id"].nunique().rename("high_risk_mids").reset_index()

    out = current.merge(r12, on="Partner", how="left").merge(high_risk, on="Partner", how="left")
    out["high_risk_mids"] = out["high_risk_mids"].fillna(0).astype(int)
    out["ReportMonth"] = month

    out["pct_below_mid"] = np.where(
        out["r12_mid_count"] > 0, (out["r12_mid_count"] - out["active_mids"]) / out["r12_mid_count"], np.nan
    )
    out["pct_below_vpm"] = np.where(
        out["r12_vol_per_mid"] > 0, (out["r12_vol_per_mid"] - out["vol_per_mid"]) / out["r12_vol_per_mid"], np.nan
    )

    out["flag_mid_ct"] = (out["pct_below_mid"] > PARTNER_FLAG_THRESHOLD).astype(int)
    out["flag_vol_per_mid"] = (out["pct_below_vpm"] > PARTNER_FLAG_THRESHOLD).astype(int)
    out["flag_high_risk"] = (out["high_risk_mids"] > 0).astype(int)
    out["flags_raised"] = out["flag_mid_ct"] + out["flag_vol_per_mid"] + out["flag_high_risk"]
    out["partner_risk_tier"] = np.select(
        [out["flags_raised"] >= 2, out["flags_raised"] == 1],
        ["High", "Medium"],
        default="Low",
    )
    return out


# ---------------------------------------------------------------------------
# Ranked Partner List -- re-reads the raw extract independently, computes
# TRUE Net Revenue / TRUE Volume with the extra downstream-only streams
# folded in, assigns the 6 Value x Risk quadrants.
# ---------------------------------------------------------------------------

QUADRANT_MAP = {
    ("High", "High"): "Protect",
    ("High", "Medium"): "Watch",
    ("High", "Low"): "Anchor",
    ("Low", "High"): "Monitor",
    ("Low", "Medium"): "Low Priority - Some Risk",
    ("Low", "Low"): "Low Priority",
}
QUADRANT_ORDER = ["Protect", "Watch", "Anchor", "Monitor", "Low Priority - Some Risk", "Low Priority"]


def load_true_revenue(extract):
    df = extract.copy()
    df["TRUE Net Revenue"] = (
        df["Net_Revenue"] + df["NetRevenue_SubA"] + df["NetRevenue_SubB"]
        + df["Ach_NetRevenue"] + df["NetRevenue_SubC"]
    )
    df["TRUE Volume"] = df["Volume"] + df["Volume_SubA"] + df["Volume_SubB"] + df["Ach_Volume"]
    agg = df.groupby("Partner").agg(
        **{
            "TRUE Net Revenue": ("TRUE Net Revenue", "sum"),
            "TRUE Volume": ("TRUE Volume", "sum"),
            "Merchant Count": ("app_id", "nunique"),
        }
    ).reset_index()
    return agg


def build_risk_reason(row):
    reasons = []
    if row["flag_mid_ct"]:
        reasons.append("merchant count declining")
    if row["flag_vol_per_mid"]:
        reasons.append("volume per merchant declining")
    if row["flag_high_risk"]:
        reasons.append("elevated high-risk merchant count")
    reason = "; ".join(reasons) if reasons else "no active risk flags"
    if row["TRUE Net Revenue"] < 0:
        reason += "; negative net revenue"
    return reason


def build_ranked_partner_list(partners_month, extract, month):
    cube = load_true_revenue(extract)
    churn = partners_month[partners_month["ReportMonth"] == month]

    joined = churn.merge(cube, on="Partner", how="inner")

    cutoff = joined["TRUE Net Revenue"].quantile(0.75)
    joined["value_tier"] = np.where(joined["TRUE Net Revenue"] >= cutoff, "High", "Low")
    joined["Quadrant (Model)"] = [
        QUADRANT_MAP[(v, r)] for v, r in zip(joined["value_tier"], joined["partner_risk_tier"])
    ]
    joined["Negative Revenue Flag"] = joined["TRUE Net Revenue"] < 0
    joined["Display Label"] = np.where(
        joined["Negative Revenue Flag"], "Low Priority - Loss-Making Partner", joined["Quadrant (Model)"]
    )
    joined["Risk Reason"] = joined.apply(build_risk_reason, axis=1)
    joined["Rank in Quadrant"] = (
        joined.groupby("Quadrant (Model)")["TRUE Net Revenue"].rank(ascending=False, method="first").astype(int)
    )

    joined = joined.rename(columns={
        "TRUE Net Revenue": "Net Revenue",
        "TRUE Volume": "Volume",
        "partner_risk_tier": "Risk Tier",
        "nr_mom_%": "NR MoM %",
        "nr_yoy_%": "NR YoY %",
    })
    joined["Report Month"] = month.strftime("%Y-%m")

    out_cols = [
        "Partner", "Report Month", "Quadrant (Model)", "Display Label",
        "Negative Revenue Flag", "Rank in Quadrant", "Net Revenue", "NR MoM %",
        "NR YoY %", "Volume", "Merchant Count", "Risk Tier", "Risk Reason",
    ]
    joined["Quadrant (Model)"] = pd.Categorical(joined["Quadrant (Model)"], categories=QUADRANT_ORDER, ordered=True)
    joined = joined.sort_values(["Quadrant (Model)", "Rank in Quadrant"])
    joined["Quadrant (Model)"] = joined["Quadrant (Model)"].astype(str)
    return joined[out_cols], cutoff


def main():
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    raw, extract_raw = load_raw_data()
    corrected = fold_upstream_streams(raw)
    featured = compute_r12_features(corrected)

    cal_models, scaler, opt_thr, medium_thr = train_models(featured)
    print(f"Trained churn model. opt_thr={opt_thr:.4f} (Youden's J), medium_thr={medium_thr}")

    reporting_months = pd.date_range(WINDOW_START, LAST_MONTH, freq="MS")

    mid_frames = []
    partner_frames = []
    prev_high_ids = set()
    for month in reporting_months:
        scored, prev_high_ids = score_month(
            featured, month, cal_models, scaler, opt_thr, medium_thr, prev_high_ids
        )
        if scored.empty:
            continue
        mid_frames.append(scored)
        partner_frames.append(build_partner_rollup(corrected, scored, month))

    mid_lookup = corrected[["app_id", "ReportMonth", "Volume", "Net_Revenue"]]
    mids = pd.concat(mid_frames, ignore_index=True)
    mids = attach_trend(
        mids, mid_lookup, ["app_id"], {"Volume": "Volume", "Net_Revenue": "Net_Revenue"}
    )
    mid_keep_cols = [
        "app_id", "ReportMonth", "Partner", "Channel", "Volume", "R12_volume", "pct_below_volume",
        "Net_Revenue", "R12_net_rev", "pct_below_net_rev", "bps", "R12_bps", "pct_below_bps",
        "consec_below_30pct", "tenure_months", "is_isv_internal", "prob_30d", "prob_60d",
        "prob_90d_cal", "risk_tier", "bps_compression", "status",
        "vol_mom_$", "vol_mom_%", "nr_mom_$", "nr_mom_%", "vol_yoy_$", "vol_yoy_%", "nr_yoy_$", "nr_yoy_%",
    ]
    mids[mid_keep_cols].to_csv(OUTPUT_DIR / "churn_scored_mids.csv", index=False)

    active_corrected = corrected[corrected["Volume"] > 0]
    partner_lookup = active_corrected.groupby(["Partner", "ReportMonth"]).agg(
        total_vol=("Volume", "sum"), total_nr=("Net_Revenue", "sum")
    ).reset_index()
    partners_month = pd.concat(partner_frames, ignore_index=True)
    partners_month = attach_trend(
        partners_month, partner_lookup, ["Partner"],
        {"total_vol": "total_vol", "total_nr": "total_nr"},
    )
    partner_keep_cols = [
        "ReportMonth", "Partner", "active_mids", "r12_mid_count", "pct_below_mid",
        "vol_per_mid", "r12_vol_per_mid", "pct_below_vpm", "total_vol", "total_nr",
        "high_risk_mids", "flag_mid_ct", "flag_vol_per_mid", "flag_high_risk",
        "flags_raised", "partner_risk_tier",
        "vol_mom_$", "vol_mom_%", "nr_mom_$", "nr_mom_%", "vol_yoy_$", "vol_yoy_%", "nr_yoy_$", "nr_yoy_%",
    ]
    partners_month[partner_keep_cols].to_csv(OUTPUT_DIR / "churn_scored_partners.csv", index=False)

    ranked, cutoff = build_ranked_partner_list(partners_month, extract_raw, LAST_MONTH)
    ranked.to_csv(OUTPUT_DIR / "ranked_partner_list_2026-06.csv", index=False)

    print(f"churn_scored_mids.csv:     {len(mids):,} rows")
    print(f"churn_scored_partners.csv: {len(partners_month):,} rows")
    print(f"ranked_partner_list_2026-06.csv: {len(ranked):,} rows, value cutoff=${cutoff:,.0f}")
    print(ranked["Quadrant (Model)"].value_counts())


if __name__ == "__main__":
    main()
