# Methodology

Formulas, thresholds, and modeling choices used by `scripts/build_ranked_partner_list.py`.
All thresholds below are business logic carried over from the pipeline this project is
modeled on — nothing here is fit to look good on synthetic data; the synthetic data was
built to exercise this logic realistically (see `synthetic_data_notes.md`).

## Phase 1 — Data load & upstream correction

Meridian's raw monthly extract carries several revenue/volume streams beyond the base
`Volume`/`Net_Revenue` columns — sub-brand processing rails that need to be folded into
the totals before any modeling happens, otherwise a merchant active only on a sub-brand
rail would look like it did $0 in business that month.

Two streams (`Volume_SubA`/`NetRevenue_SubA` and `Volume_SubB`/`NetRevenue_SubB`) are
folded into the base columns here, upstream, before the churn model ever sees the data:

```
Volume      = Volume + Volume_SubA + Volume_SubB
Net_Revenue = Net_Revenue + NetRevenue_SubA + NetRevenue_SubB
```

Two more streams (`Ach_*`, `NetRevenue_SubC`) are deliberately **not** folded in here —
they're added only in the final Ranked Partner List reporting layer (see below), because
that correction was scoped later and never retrofitted into the model's training data.
Two further streams (`NetRevenue_SubD`, `NetRevenue_SubE`) are immaterial and are folded
into neither correction — they exist in the raw extract but were judged not worth the
complexity of including.

## Phase 2 — Trailing-12-month (R12) baseline

For each merchant, independently:

```
R12_volume  = rolling 12-month mean of Volume,  shifted 1 month (never includes the current month)
R12_net_rev = rolling 12-month mean of Net_Revenue, shifted 1 month
bps         = Net_Revenue / Volume * 10,000        (margin, in basis points)
R12_bps     = rolling 12-month mean of bps, shifted 1 month

pct_below_volume  = (R12_volume  - Volume)  / R12_volume
pct_below_net_rev = (R12_net_rev - Net_Revenue) / R12_net_rev
pct_below_bps     = (R12_bps     - bps)     / R12_bps
```

A merchant needs 12 months of its *own* history before any of this is defined — there's
no way around that with a trailing-12-month baseline, so a brand-new merchant simply
doesn't appear in `churn_scored_mids.csv` until it's a year old.

`consec_below_30pct` counts how many consecutive months `pct_below_volume` has been at
or above 30% — the streak resets to 0 the moment a merchant recovers even one month.

## Phase 3 — Threshold calibration (not re-run in this demo)

In the original pipeline, the 30%-below-baseline / 3-consecutive-month threshold used
above wasn't picked arbitrarily — it came from a grid search over threshold-% ×
consecutive-month-count combinations, scored by F1 against actual historical merchant
closures, separately for 30/60/90-day prediction windows. That calibration step is a
one-time, manually-run exercise, not part of the automated monthly pipeline, so it isn't
reproduced as a script here — the winning combination (30%, 3 months) is simply reused
as a fixed constant, exactly as it is in production.

## Phase 4 — Churn model

Three separate calibrated logistic regressions predict the probability a merchant closes
within 30, 60, and 90 days, using 6 features:
`pct_below_volume, pct_below_net_rev, pct_below_bps, consec_below_30pct, is_isv_internal, tenure_months`.

- `class_weight="balanced"` — the closure rate is a small minority class.
- `CalibratedClassifierCV(..., method="sigmoid", cv=5)` — Platt-scaled probability
  calibration, so `prob_90d_cal` is an actual probability, not just a ranking score.
- The **High-risk cutoff** (`opt_thr`) is chosen fresh every training run via **Youden's
  J statistic** (`argmax(tpr - fpr)`) on a held-out test period — it moves with the data,
  it isn't hand-picked.
- The **Medium-risk floor** (`MEDIUM_THR = 0.015`) is a fixed constant.

```
risk_tier:
  prob_90d > opt_thr                                                → High
    ...unless volume is stable but margin has collapsed (see below) → Compression
  prob_90d > MEDIUM_THR                                              → Medium
  otherwise                                                          → Low
```

**Compression** is a High-risk sub-case: the merchant's volume isn't declining
(`pct_below_volume <= 30%`) but its margin is (`pct_below_bps > 30%`) — a merchant that's
still doing plenty of business, just at a much worse rate. A small guardrail also flags
Compression directly when margin erosion is severe (`pct_below_bps > 35%`) even if the
model's overall closure probability hasn't crossed the High threshold yet — margin
collapse this steep is worth a human's attention regardless of whether the model thinks
the merchant is about to fully close.

`status` (`New` / `Persistent` / blank) is computed by diffing the current month's
High+Compression merchant set against the prior month's — chained forward month over
month.

## Phase 5 — Partner rollup

Per partner, per month, three independent boolean flags:

```
flag_mid_ct        = active-merchant-count deviation from its own R12 baseline > 5%
flag_vol_per_mid   = volume-per-merchant deviation from its own R12 baseline > 5%
flag_high_risk     = at least one High or Compression merchant in the partner's book

flags_raised       = flag_mid_ct + flag_vol_per_mid + flag_high_risk
partner_risk_tier  = High  if flags_raised >= 2
                    = Medium if flags_raised == 1
                    = Low  otherwise
```

**Note the flat 5% threshold has no consecutive-month requirement**, unlike the
merchant-level 30%/3-month rule in Phase 2. That's an intentional, preserved
inconsistency, not a bug — the original system's partner-level flag was simpler than the
merchant-level one, and this project keeps that exact quirk rather than "fixing" it,
since a fix would mean this synthetic project no longer accurately reflects the system it's
modeling.

## Ranked Partner List

Independently of the churn model, this final layer re-reads the raw monthly extract and
computes a more fully corrected revenue/volume figure for reporting purposes only:

```
TRUE Net Revenue = Net_Revenue + NetRevenue_SubA + NetRevenue_SubB + Ach_NetRevenue + NetRevenue_SubC
TRUE Volume      = Volume + Volume_SubA + Volume_SubB + Ach_Volume
```

Note `SubA`/`SubB` are folded in *again* here, redundantly with Phase 1 — this layer
was built to be self-contained and re-derives everything from the raw extract rather
than reusing Phase 1's already-corrected figures.

**Value tier**: `TRUE Net Revenue >= 75th percentile that month` → High, else Low
(recalculated fresh every run).

**Quadrant** = Value tier × Risk tier (from the Phase 5 partner rollup), via:

| | High Risk | Medium Risk | Low Risk |
|---|---|---|---|
| **High Value** | Protect | Watch | Anchor |
| **Low Value** | Monitor | Low Priority - Some Risk | Low Priority |

**Negative-revenue override**: if `TRUE Net Revenue < 0`, the partner's `Display Label`
is forced to `"Low Priority - Loss-Making Partner"` — the underlying `Quadrant (Model)`
and `Rank in Quadrant` are left untouched; this is a display-only override.

**Risk Reason** is built from whichever of the 3 partner-level flags are active, plus a
clause appended if revenue is negative.

Partners are ranked within their quadrant by `TRUE Net Revenue`, descending.
