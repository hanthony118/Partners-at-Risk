# Meridian Payments — Ranked Partner List

A portfolio project demonstrating an end-to-end partner-prioritization pipeline for a
payments company: **synthetic raw merchant data → churn-style risk scores → partner
rollup → a ranked partner action list → a polished Excel workbook.**

Every number in this repository is synthetic. There is no real company, partner,
merchant, or dollar figure anywhere in this project — see
[`docs/synthetic_data_notes.md`](docs/synthetic_data_notes.md) for exactly how the data
was generated and why it looks the way it does.

## The business problem

**Meridian Payments** (fictional) works with ISV (Independent Software Vendor) partners
who each bring a portfolio of merchants onto Meridian's payment processing platform.
Two questions matter every month:

1. **Which individual merchants are at risk of closing their account?** Catching this
   early lets an account manager intervene before the merchant churns.
2. **Which partners deserve the most attention — and why?** A partner might be worth
   protecting (large, profitable, currently stable), worth watching (large but wobbling),
   or barely worth the operational overhead (small and declining).

This pipeline answers both questions every month by combining a merchant-level churn
model with a partner-level rollup and a value × risk prioritization matrix.

## Pipeline overview

```
synthetic raw merchant-month data
        │
        ▼
Phase 1 — load + upstream revenue-stream correction
        ▼
Phase 2 — trailing-12-month (R12) baseline & deviation features
        ▼
Phase 4 — calibrated logistic regression churn model (30/60/90-day risk)
        ▼
Phase 5 — partner-level rollup (3 flags → partner risk tier)
        ▼
Ranked Partner List — value × risk quadrant, loss-making override, ranking
        ▼
Partner Workbook — formatted Excel deliverable (Exec Summary, Quadrant Breakdown, Methodology, Glossary)
```

(Phase 3 — a grid-search threshold calibration tool — is documented in
[`docs/methodology.md`](docs/methodology.md) but not re-run here; its output is the
fixed 30%-below-baseline-for-3-months threshold already built into Phase 2.)

See [`docs/methodology.md`](docs/methodology.md) for the full formulas and thresholds,
and [`docs/handoff_public.md`](docs/handoff_public.md) for a maintainer-style walkthrough
of the whole system.

## How the ranking works

Every partner is scored on two independent axes and crossed into 6 quadrants:

| | High Risk | Medium Risk | Low Risk |
|---|---|---|---|
| **High Value** | Protect | Watch | Anchor |
| **Low Value** | Monitor | Low Priority - Some Risk | Low Priority |

- **Value** = whether a partner's corrected Net Revenue is in the top quartile that month
  (recalculated every run — not a fixed dollar cutoff).
- **Risk** comes straight from the Phase 5 partner rollup (Low / Medium / High).
- A partner with **negative** corrected Net Revenue always displays as
  **"Low Priority - Loss-Making Partner"**, regardless of which quadrant it technically
  falls into — a display-only override, not a change to the underlying scoring.

## Repository layout

```
scripts/
  generate_synthetic_ranked_partner_data.py   generates the synthetic raw data
  build_ranked_partner_list.py                runs the full pipeline on that data
  build_partner_workbook.py                    builds the formatted Excel deliverable
  validate_synthetic_outputs.py                checks the outputs are sane and safe
data/
  synthetic_merchant_history.csv               synthetic monthly merchant activity (history)
  synthetic_merchant_extract_2026_06.xlsx      synthetic monthly extract (latest month)
outputs/
  churn_scored_mids.csv                        merchant-level churn scores
  churn_scored_partners.csv                    partner-level rollup
  ranked_partner_list_2026-06.csv              final ranked partner action list (raw data)
  partner_workbook_2026-06.xlsx                formatted Excel deliverable (the read-this-first file)
docs/
  methodology.md                               formulas, thresholds, model details
  synthetic_data_notes.md                      how/why the synthetic data was built
  handoff_public.md                            maintainer-style system walkthrough
```

## How to run it

```bash
pip install -r requirements.txt

python scripts/generate_synthetic_ranked_partner_data.py
python scripts/build_ranked_partner_list.py
python scripts/build_partner_workbook.py
python scripts/validate_synthetic_outputs.py
```

All scripts use paths relative to the repository root — no setup beyond
`pip install` is required, and nothing writes outside this folder.

Regenerating from scratch reproduces the exact same data and outputs: every random draw
is seeded (`SEED = 42` in the generator).

## What each output file means

- **`churn_scored_mids.csv`** — one row per merchant per scored month. Includes the
  merchant's trailing-12-month baseline, how far below that baseline it currently is,
  30/60/90-day closure probability, risk tier (Low/Medium/High/**Compression**), and
  month-over-month / year-over-year trend. A merchant only appears once it has 12 months
  of its own history to compute a baseline from — a brand-new merchant genuinely can't
  have a trailing-12-month baseline yet.
- **`churn_scored_partners.csv`** — one row per partner per scored month. Rolls up
  active merchant count, volume per merchant, high-risk merchant count, and 3 boolean
  flags (merchant-count decline, volume-per-merchant decline, any high-risk merchant)
  into a partner risk tier.
- **`ranked_partner_list_2026-06.csv`** — the final monthly output as raw data: every
  partner's quadrant, display label, rank within its quadrant, corrected revenue/volume,
  and a plain-English reason for its risk tier.
- **`partner_workbook_2026-06.xlsx`** — the polished, manager-ready version of the same
  ranked list, built by `scripts/build_partner_workbook.py`. This is the file to open
  first: a five-tab Excel workbook (Executive Summary, Ranked Partner List, Quadrant
  Breakdown, Methodology, Glossary) with a formatted, filterable table, quadrant
  color-coding, and enough context on each tab that no one needs to touch a CSV or run
  code to understand the ranking. No charts/graphs are included in the workbook by
  design — cell formatting only.
