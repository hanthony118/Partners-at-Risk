"""
Generates 100% synthetic raw merchant-activity data for the Meridian Payments
"Ranked Partner List" demo pipeline.

Nothing in this file reads, references, or is derived from any real company's
data. Every partner, merchant, and dollar figure below is randomly generated
from the parameters in CONFIG. Re-running with the same seed reproduces the
same output exactly.

Output:
  data/synthetic_merchant_history.csv        (all months except the last reporting month)
  data/synthetic_merchant_extract_2026_06.xlsx (the last reporting month only, sheet "ISV")

The "reporting window" reviewers care about is the 25 months 2024-06..2026-06
(matches the project's stated 24-25 monthly periods). An additional 12 months
of pre-window "warm-up" history (2023-06..2024-05) is also generated and
included in the history CSV, purely so trailing-12-month baselines are
computable starting on the *first* reporting month -- exactly mirroring why
the real project's history CSV spans years before its own reporting window.

Run:
  python scripts/generate_synthetic_ranked_partner_data.py
"""

from pathlib import Path

import numpy as np
import pandas as pd

BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "data"

SEED = 42
N_PARTNERS = 210
WARMUP_MONTHS = 12  # pre-window history, needed only to seed R12 baselines
WINDOW_MONTHS = 25  # 2024-06 .. 2026-06 inclusive -- the reporting window
WINDOW_START = pd.Timestamp("2024-06-01")
SIM_START = WINDOW_START - pd.DateOffset(months=WARMUP_MONTHS)
TOTAL_SIM_MONTHS = WARMUP_MONTHS + WINDOW_MONTHS
ALL_MONTHS = pd.date_range(SIM_START, periods=TOTAL_SIM_MONTHS, freq="MS")
REPORT_MONTHS = pd.date_range(WINDOW_START, periods=WINDOW_MONTHS, freq="MS")
LAST_MONTH = REPORT_MONTHS[-1]
CLOSE_SENTINEL = pd.Timestamp("9999-12-31")

SEASONALITY = {
    1: 0.90, 2: 0.88, 3: 0.95, 4: 1.00, 5: 1.02, 6: 1.03,
    7: 1.00, 8: 0.98, 9: 1.02, 10: 1.05, 11: 1.15, 12: 1.20,
}

GREEK = [
    "Alpha", "Beta", "Gamma", "Delta", "Epsilon", "Zeta", "Eta", "Theta",
    "Iota", "Kappa", "Lambda", "Mu", "Nu", "Xi", "Omicron", "Pi", "Rho",
    "Sigma", "Tau", "Upsilon", "Phi", "Chi", "Psi", "Omega",
]

CODENAMES = [
    "Atlas", "Cascade", "Harbor", "Summit", "Ridge", "Falcon", "Compass",
    "Vertex", "Orbit", "Beacon", "Pioneer", "Horizon", "Bridge", "Current",
    "Crest", "Grove", "Haven", "Ledger", "Meadow", "Nova", "Outpost",
    "Pinnacle", "Quarry", "Rally", "Slate", "Trailhead", "Vista", "Willow",
    "Zenith", "Junction", "Yonder", "Aurora", "Basin", "Bayview", "Bluff",
    "Brook", "Canyon", "Cedar", "Clearwater", "Cliffside", "Cobalt", "Coral",
    "Cove", "Crescent", "Crossroads", "Drift", "Eastfield", "Ember",
    "Everglade", "Fairview", "Fjord", "Foothill", "Frontier", "Glacier",
    "Glenwood", "Granite", "Greenfield", "Gulf", "Hearth", "Highland",
    "Hollow", "Homestead", "Ironwood", "Ivy", "Jasper", "Keystone", "Lagoon",
    "Lakeside", "Lantern", "Larkspur", "Laurel", "Lighthouse", "Limestone",
    "Longview", "Lookout", "Lumen", "Magnolia", "Mainstay", "Maple",
    "Marigold", "Marsh", "Mesa", "Millbrook", "Mirador", "Mistral",
    "Monarch", "Moraine", "Mosswood", "Nightingale", "Northbend", "Oakhaven",
    "Oceanview", "Onyx", "Opal", "Orchard", "Osprey", "Overlook", "Palisade",
    "Parkside", "Pathway", "Pearl", "Peregrine", "Pier", "Pinewood",
    "Plateau", "Plumeria", "Prairie", "Prescott", "Quill", "Ravine",
    "Redwood", "Reef", "Reservoir", "Riverbend", "Riviera", "Rockford",
    "Rosemount", "Sable", "Sagebrush", "Sandpiper", "Saltmarsh", "Sapphire",
    "Seabreeze", "Seaglass", "Shale", "Shoreline", "Silverpeak", "Skyline",
    "Southwind", "Sparrow", "Springdale", "Starling", "Sterling",
    "Stonebridge", "Stonecrest", "Streamside", "Sundial", "Sunfield",
    "Sunridge", "Sycamore", "Tanglewood", "Tarragon", "Terracove",
    "Thistle", "Thornbury", "Tidewater", "Timberline", "Torchwood",
    "Trailmark", "Tranquil", "Tundra", "Turnstone", "Underhill",
    "Valemount", "Valleyview", "Vantage", "Verdant", "Viewpoint",
    "Vinehaven", "Waterline", "Waverly", "Wellspring", "Westbrook",
    "Whitfield", "Wildwood", "Windermere", "Wintergreen", "Woodhaven",
    "Wrenfield", "Yarrow", "Zephyr", "Ashgrove", "Bramblewood", "Copperfield",
    "Driftwood", "Elmhurst", "Fernwood", "Goldcrest", "Hazelmoor",
    "Ironbridge", "Juniper", "Kingswood", "Larchmont", "Mapleridge",
    "Northgate", "Oldstone", "Pineglen", "Quicksilver", "Rosewood",
    "Silverbrook", "Thornfield", "Umberglen", "Violetdale", "Wexford",
]

MCC_CODES = [
    "5411", "5812", "5813", "5691", "5941", "5732", "7230", "7298",
    "8011", "8021", "8099", "7538", "7549", "8351", "5399", "5651",
    "7392", "8699",
]

STATES = [
    "CA", "TX", "FL", "NY", "PA", "IL", "OH", "GA", "NC", "MI",
    "AZ", "WA", "CO", "TN", "IN", "MO", "WI", "MN", "SC", "OR",
]


def build_partner_roster(rng):
    words = GREEK + CODENAMES
    rng.shuffle(words)
    names = [f"Partner {w}" for w in words[:N_PARTNERS]]

    size_tier = rng.choice(
        ["Large", "Mid", "Small"],
        size=N_PARTNERS,
        p=[0.048, 0.214, 0.738],
    )

    archetype = np.array(["Stable"] * N_PARTNERS, dtype=object)
    non_large_idx = np.arange(N_PARTNERS)
    rng.shuffle(non_large_idx)
    # Reserve small, explicit archetype cohorts first (guaranteed cases).
    loss_making_idx = non_large_idx[:4]
    elevated_risk_idx = non_large_idx[4:10]
    compression_idx = non_large_idx[10:16]
    remaining_idx = non_large_idx[16:]
    archetype[loss_making_idx] = "LossMaking"
    archetype[elevated_risk_idx] = "ElevatedHighRisk"
    archetype[compression_idx] = "CompressionHeavy"

    growing_n = int(0.21 * len(remaining_idx))
    declining_n = int(0.23 * len(remaining_idx))
    archetype[remaining_idx[:growing_n]] = "Growing"
    archetype[remaining_idx[growing_n:growing_n + declining_n]] = "Declining"
    # Everything else in `remaining_idx` stays "Stable" (already the default).

    channel_mix = rng.choice(
        ["ISV Internal", "ISV External", "Mixed"],
        size=N_PARTNERS,
        p=[0.30, 0.45, 0.25],
    )

    monthly_growth_rate = np.empty(N_PARTNERS)
    for i, arch in enumerate(archetype):
        if arch == "Growing":
            monthly_growth_rate[i] = rng.uniform(0.008, 0.015)
        elif arch == "Declining":
            monthly_growth_rate[i] = rng.normal(-0.015, 0.005)
        elif arch == "CompressionHeavy":
            monthly_growth_rate[i] = rng.uniform(-0.002, 0.002)
        else:
            monthly_growth_rate[i] = rng.uniform(-0.002, 0.003)

    partners = pd.DataFrame({
        "partner_id": [f"demo_partner_{i:04d}" for i in range(N_PARTNERS)],
        "Partner": names,
        "size_tier": size_tier,
        "archetype": archetype,
        "channel_mix": channel_mix,
        "monthly_growth_rate": monthly_growth_rate,
    })
    return partners


def merchant_count_for_tier(tier, rng):
    if tier == "Large":
        return int(rng.uniform(220, 480))
    if tier == "Mid":
        return int(rng.uniform(30, 150))
    return int(rng.uniform(3, 25))


def assign_risk_archetype(partner_archetype, rng, n):
    if partner_archetype == "ElevatedHighRisk":
        probs = [0.40, 0.50, 0.10, 0.00]  # stable, decline, compression, growing
    elif partner_archetype == "CompressionHeavy":
        probs = [0.50, 0.10, 0.40, 0.00]
    elif partner_archetype == "Declining":
        probs = [0.45, 0.35, 0.10, 0.10]
    elif partner_archetype == "Growing":
        probs = [0.60, 0.05, 0.05, 0.30]
    else:
        probs = [0.65, 0.12, 0.08, 0.15]
    return rng.choice(
        ["stable", "decline", "compression", "growing"], size=n, p=probs
    )


def build_merchant_roster(partners, rng):
    records = []
    app_id_counter = 9_000_000
    for _, p in partners.iterrows():
        n_merchants = merchant_count_for_tier(p["size_tier"], rng)
        risk_archetypes = assign_risk_archetype(p["archetype"], rng, n_merchants)

        if p["channel_mix"] == "ISV Internal":
            channels = np.array(["ISV Internal"] * n_merchants)
        elif p["channel_mix"] == "ISV External":
            channels = np.array(["ISV External"] * n_merchants)
        else:
            channels = rng.choice(
                ["ISV Internal", "ISV External"], size=n_merchants, p=[0.5, 0.5]
            )

        size_bucket = rng.choice(
            ["micro", "small_mid", "large"], size=n_merchants, p=[0.60, 0.30, 0.10]
        )

        for j in range(n_merchants):
            app_id_counter += 1
            bucket = size_bucket[j]
            if bucket == "micro":
                base_vol = rng.lognormal(np.log(15000), 0.6)
            elif bucket == "small_mid":
                base_vol = rng.lognormal(np.log(60000), 0.5)
            else:
                base_vol = rng.lognormal(np.log(250000), 0.5)

            if p["archetype"] == "LossMaking":
                base_bps = rng.normal(-60, 15)
            else:
                base_bps = float(np.clip(rng.normal(180, 40), 40, 400))

            records.append({
                "app_id": app_id_counter,
                "Merchant": f"Sample Business {app_id_counter}",
                "MCC_Code": rng.choice(MCC_CODES),
                "Channel": channels[j],
                "Partner": p["Partner"],
                "partner_archetype": p["archetype"],
                "partner_growth_rate": p["monthly_growth_rate"],
                "BusinessState": rng.choice(STATES),
                "risk_archetype": risk_archetypes[j],
                "base_monthly_volume": base_vol,
                "base_bps": base_bps,
                "avg_ticket": rng.uniform(25, 120),
                "ach_adopter": p["archetype"] != "LossMaking" and rng.random() < 0.20,
                "subc_adopter": p["archetype"] != "LossMaking" and rng.random() < 0.08,
                "suba_adopter": rng.random() < 0.70,
                "subb_adopter": rng.random() < 0.50,
                "subd_nonzero": rng.random() < 0.15,
                "sube_nonzero": rng.random() < 0.15,
            })
    return pd.DataFrame(records)


def assign_lifecycle(merchants, rng):
    """Assigns onboard/close dates per merchant, driving overall row count.

    All month indices here are absolute, relative to SIM_START (index 0 =
    SIM_START = 12 months before the reporting window begins).
    """
    n = len(merchants)
    is_legacy = rng.random(n) < 0.45

    onboard_month_idx = np.empty(n, dtype=int)
    # Legacy cohort: onboarded 6-60 months before SIM_START, so every legacy
    # merchant already has a full 12-month history by the first reporting month.
    legacy_lookback = rng.integers(6, 61, size=n)
    onboard_month_idx[is_legacy] = -legacy_lookback[is_legacy]

    # Growth cohort: onboards early in the reporting window (relative months
    # 0-9 -> absolute WARMUP_MONTHS..WARMUP_MONTHS+9), ramping up over that
    # span. Deliberately front-loaded: R12 baselines need 12 months of a
    # merchant's own history, so onboarding any later would leave too much
    # of the growth cohort permanently un-scoreable before the window ends.
    growth_span = 9
    growth_weights = np.array(
        [1 + 3 * (m / growth_span) for m in range(growth_span + 1)]
    )
    growth_weights = growth_weights / growth_weights.sum()
    relative_onboard = rng.choice(
        np.arange(growth_span + 1), size=int((~is_legacy).sum()), p=growth_weights
    )
    onboard_month_idx[~is_legacy] = relative_onboard + WARMUP_MONTHS

    merchants = merchants.copy()
    merchants["onboard_month_idx"] = onboard_month_idx
    merchants["is_legacy"] = is_legacy

    # Decline-archetype merchants churn out; everyone else stays open through window end.
    close_month_idx = np.full(n, TOTAL_SIM_MONTHS - 1)  # default: still open at the end
    decline_mask = merchants["risk_archetype"].values == "decline"

    for i in np.where(decline_mask)[0]:
        onboard_idx = max(onboard_month_idx[i], 0)
        min_trigger = onboard_idx + 6
        # Needs 3-6 decline months + at least 1 reporting month before the end.
        latest_close = TOTAL_SIM_MONTHS - 2
        if min_trigger + 3 >= latest_close:
            continue  # not enough runway left; treat as non-churning
        trigger = rng.integers(min_trigger, latest_close - 3)
        decline_len = rng.integers(3, 7)
        close_idx = min(trigger + decline_len, latest_close)
        close_month_idx[i] = close_idx
        merchants.loc[merchants.index[i], "decline_trigger_idx"] = trigger

    merchants["close_month_idx"] = close_month_idx
    if "decline_trigger_idx" not in merchants.columns:
        merchants["decline_trigger_idx"] = np.nan
    return merchants


def simulate_monthly_panel(merchants, rng):
    rows = []
    n_guaranteed_severe_decline = 0
    n_guaranteed_severe_compression = 0
    severe_decline_target = int(len(merchants) * 0.01) + 40
    severe_compression_target = int(len(merchants) * 0.006) + 25

    for idx, m in merchants.iterrows():
        onboard_idx = max(int(m["onboard_month_idx"]), 0)
        close_idx = int(m["close_month_idx"])
        if onboard_idx > TOTAL_SIM_MONTHS - 1:
            continue
        active_months = range(onboard_idx, min(close_idx, TOTAL_SIM_MONTHS - 1) + 1)

        is_decline = m["risk_archetype"] == "decline"
        is_compression = m["risk_archetype"] == "compression"
        trigger_idx = m["decline_trigger_idx"]
        has_severe_decline = False
        if is_decline and not np.isnan(trigger_idx) and n_guaranteed_severe_decline < severe_decline_target:
            has_severe_decline = True
            n_guaranteed_severe_decline += 1
        decline_rate = rng.uniform(0.30, 0.45) if has_severe_decline else rng.uniform(0.15, 0.30)

        has_severe_compression = False
        if is_compression and n_guaranteed_severe_compression < severe_compression_target:
            has_severe_compression = True
            n_guaranteed_severe_compression += 1
        compression_start = onboard_idx + rng.integers(3, 10) if is_compression else None
        compression_decay = (
            rng.uniform(3, 5) if has_severe_compression else rng.uniform(1, 3)
        )

        # Close Date is a merchant attribute, not a month-varying one: every
        # row for a churning merchant carries the SAME real closure date, so
        # days_to_close = Close Date - ReportMonth shrinks row over row and
        # gives the churn model a real early-warning signal to learn from.
        still_open = close_idx >= TOTAL_SIM_MONTHS - 1
        merchant_close_date = (
            CLOSE_SENTINEL
            if still_open
            else ALL_MONTHS[close_idx] + pd.Timedelta(days=int(rng.integers(5, 41)))
        )

        for t in active_months:
            months_since_onboard = t - onboard_idx
            report_month = ALL_MONTHS[t]
            season = SEASONALITY[report_month.month]
            growth_factor = (1 + m["partner_growth_rate"]) ** months_since_onboard
            noise = float(np.clip(rng.normal(1.0, 0.08), 0.5, 1.6))

            volume = m["base_monthly_volume"] * season * growth_factor * noise

            if is_decline and not np.isnan(trigger_idx) and t >= trigger_idx:
                months_declining = t - int(trigger_idx)
                volume *= (1 - decline_rate) ** (months_declining + 1)

            bps = m["base_bps"] + rng.normal(0, 5)
            if is_compression and compression_start is not None and t >= compression_start:
                months_compressing = t - compression_start
                bps -= compression_decay * months_compressing
            bps = float(np.clip(bps, -80, 500))

            volume = max(volume, 100.0)
            net_revenue = volume * bps / 10000.0

            vol_suba = volume * rng.uniform(0.05, 0.15) if m["suba_adopter"] else 0.0
            nr_suba = vol_suba * (rng.normal(150, 30) / 10000.0) if vol_suba else 0.0
            vol_subb = volume * rng.uniform(0.03, 0.10) if m["subb_adopter"] else 0.0
            nr_subb = vol_subb * (rng.normal(130, 25) / 10000.0) if vol_subb else 0.0

            ach_volume = volume * rng.uniform(0.02, 0.08) if m["ach_adopter"] else 0.0
            ach_nr = ach_volume * (rng.normal(90, 20) / 10000.0) if ach_volume else 0.0
            nr_subc = abs(net_revenue) * rng.uniform(0.01, 0.03) if m["subc_adopter"] else 0.0

            nr_subd = abs(net_revenue) * rng.uniform(0.001, 0.008) if m["subd_nonzero"] else 0.0
            nr_sube = abs(net_revenue) * rng.uniform(0.001, 0.008) if m["sube_nonzero"] else 0.0

            gross_revenue = net_revenue * rng.uniform(1.15, 1.35)
            transactions = max(int(volume / m["avg_ticket"]), 1)

            onboard_date = SIM_START + pd.DateOffset(months=int(m["onboard_month_idx"]))

            rows.append({
                "app_id": m["app_id"],
                "Merchant": m["Merchant"],
                "MCC_Code": m["MCC_Code"],
                "Channel": m["Channel"],
                "Partner": m["Partner"],
                "BusinessState": m["BusinessState"],
                "Onboard Date": onboard_date,
                "Close Date": merchant_close_date,
                "ReportMonth": report_month,
                "Volume": round(volume, 2),
                "Net_Revenue": round(net_revenue, 2),
                "Volume_SubA": round(vol_suba, 2),
                "NetRevenue_SubA": round(nr_suba, 2),
                "Volume_SubB": round(vol_subb, 2),
                "NetRevenue_SubB": round(nr_subb, 2),
                "Ach_Volume": round(ach_volume, 2),
                "Ach_NetRevenue": round(ach_nr, 2),
                "NetRevenue_SubC": round(nr_subc, 2),
                "NetRevenue_SubD": round(nr_subd, 2),
                "NetRevenue_SubE": round(nr_sube, 2),
                "Gross_Revenue": round(gross_revenue, 2),
                "Transactions": transactions,
            })
    return pd.DataFrame(rows)


def main():
    rng = np.random.default_rng(SEED)
    DATA_DIR.mkdir(parents=True, exist_ok=True)

    partners = build_partner_roster(rng)
    merchants = build_merchant_roster(partners, rng)
    merchants = assign_lifecycle(merchants, rng)
    panel = simulate_monthly_panel(merchants, rng)

    history = panel[panel["ReportMonth"] < LAST_MONTH].copy()
    extract = panel[panel["ReportMonth"] == LAST_MONTH].copy()

    history_path = DATA_DIR / "synthetic_merchant_history.csv"
    extract_path = DATA_DIR / "synthetic_merchant_extract_2026_06.xlsx"

    history.to_csv(history_path, index=False)
    with pd.ExcelWriter(extract_path, engine="openpyxl") as writer:
        extract.to_excel(writer, sheet_name="ISV", index=False)

    reporting_window_rows = panel[panel["ReportMonth"] >= WINDOW_START]

    print(f"Partners generated:            {len(partners):,}")
    print(f"Merchants generated:           {len(merchants):,}")
    print(f"Total merchant-month rows:      {len(panel):,} (incl. {WARMUP_MONTHS}mo warm-up)")
    print(f"Reporting-window rows:          {len(reporting_window_rows):,}")
    print(f"  -> history rows:              {len(history):,} -> {history_path}")
    print(f"  -> extract rows:               {len(extract):,} -> {extract_path}")
    print(f"Reporting window:                {REPORT_MONTHS[0].date()} .. {REPORT_MONTHS[-1].date()}")


if __name__ == "__main__":
    main()
