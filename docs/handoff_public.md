# Handoff — Ranked Partner List Pipeline

A maintainer-oriented walkthrough of how this project fits together, written the way
you'd hand a project off to the next person who has to keep it running.

## What this does

Every month, this pipeline turns raw merchant activity data into two things a payments
company's partner team actually needs: a merchant-level early-warning list ("which
merchants are about to close?") and a partner-level action list ("which partners deserve
attention, and why?"). It runs end to end from a monthly data extract to a ranked CSV,
and from there to a formatted Excel workbook a manager can open cold, with no manual
steps in between.

## Data flow

```mermaid
flowchart LR
    H[History CSV] --> P1[Phase 1: Load + Correct]
    E[Monthly Extract] --> P1
    P1 --> P2[Phase 2: R12 Baseline]
    P2 --> P4[Phase 4: Churn Model]
    P4 --> P5[Phase 5: Partner Rollup]
    P5 --> RL[Ranked Partner List]
    E -.re-read independently.-> RL
    RL --> WB[Excel Workbook]
    P2 -.optional recalibration.-> P3[Phase 3: Grid Search]
```

Phase 3 is a side-branch, not part of the automatic monthly run — it's a manual
recalibration tool you'd run occasionally to re-check whether the 30%/3-month threshold
still holds up, not something that runs every month.

## File map

```
scripts/
  generate_synthetic_ranked_partner_data.py   (synthetic data only, not part of prod)
  build_ranked_partner_list.py                Phases 1/2/4/5 + Ranked Partner List
  build_partner_workbook.py                    formatted Excel deliverable (reporting layer only)
  validate_synthetic_outputs.py               (synthetic project sanity checks)
data/    synthetic raw inputs
outputs/ pipeline outputs
docs/    this file, methodology.md, synthetic_data_notes.md
```

In the original system this project is modeled on, each stage lived in its own module
and was wired together with a path-insertion trick so the whole project stayed a single
portable, zero-setup folder. This portfolio version consolidates that into
one `build_ranked_partner_list.py` with clearly labeled sections, since there's no
packaging constraint to work around here.

## Phase-by-phase

See `methodology.md` for the actual formulas. In short:

1. **Load + correct** — fold two upstream revenue streams into the base Volume/Net
   Revenue columns before anything else happens.
2. **R12 baseline** — trailing-12-month rolling average per merchant, and how far below
   it the current month is.
3. **Grid search (manual, occasional)** — re-validates the 30%-below-baseline /
   3-consecutive-month threshold against actual historical closures. The threshold this
   produced is what's hardcoded into Phase 2; it wasn't guessed.
4. **Churn model** — three calibrated logistic regressions (30/60/90-day closure
   probability), with a dynamically-recalculated High-risk cutoff and a fixed
   Medium-risk floor.
5. **Partner rollup** — three flags per partner (merchant-count decline,
   volume-per-merchant decline, any high-risk merchant) roll up into a partner risk
   tier. **Known quirk, preserved on purpose:** this flag uses a flat 5% single-month
   threshold with no consecutive-month requirement, unlike the merchant-level 30%/3-month
   rule. That inconsistency was already in the system this project models before this
   project existed, and "fixing" it here would make this a poor demonstration of the
   real thing.

## Ranked Partner List — why it re-reads the raw extract

This layer doesn't reuse Phase 1's already-corrected numbers. It goes back to the raw
monthly extract and computes its own, more complete revenue correction — two additional
streams beyond what Phase 1 folds in — because that correction was scoped later, for
reporting purposes specifically, and was never retrofitted into the churn model's
training data. This is intentional layering, not duplicated work: the model and the
report are allowed to see slightly different "corrected" numbers because they're
answering different questions (closure risk vs. how much revenue a partner is really
worth).

One practical gotcha worth knowing: when reading an Excel extract, this layer looks for
a sheet literally named `ISV` and falls back to the first sheet if that name isn't found
— worth checking first if a monthly run ever silently pulls the wrong tab.

## Columns each phase actually needs

| Phase | Reads |
|---|---|
| Load + correct | `app_id`, `Partner`, `Channel`, `ReportMonth`, `Onboard Date`, `Close Date`, `Volume`, `Net_Revenue`, and the sub-stream columns being folded in |
| R12 baseline | `app_id`, `ReportMonth`, `Volume`, `Net_Revenue`, `Onboard Date`, `Channel` |
| Churn model | the 6 engineered features + `Close Date` (for training labels only) |
| Partner rollup | `Partner`, `ReportMonth`, `Volume`, `app_id`, plus the churn model's `risk_tier` |
| Ranked Partner List | raw extract (all stream columns), `churn_scored_partners.csv` |

## How to run it

```bash
python scripts/generate_synthetic_ranked_partner_data.py
python scripts/build_ranked_partner_list.py
python scripts/build_partner_workbook.py
python scripts/validate_synthetic_outputs.py
```

## How to extend this safely

- **Adding a new revenue stream:** decide up front whether it belongs in the *upstream*
  correction (Phase 1 — affects the model) or the *downstream* one (Ranked Partner List
  only — affects reporting but not scoring). Those are different decisions with
  different consequences; don't assume every new stream belongs in both.
- **Changing the partner flag threshold:** `PARTNER_FLAG_THRESHOLD` in the partner
  rollup section. Changing it changes every partner's risk tier and therefore every
  quadrant assignment downstream — re-run validation after any change.
- **Extending the scoring date range:** the reporting window is defined by a handful of
  constants near the top of `build_ranked_partner_list.py` — nothing else needs to
  change to score more months, as long as the underlying data covers them.
- **Changing the "High Value" percentile cutoff:** it's a single `.quantile(0.75)` call
  in the Ranked Partner List section — changing it reshuffles which partners land in
  High vs. Low value, which reshuffles every quadrant.

## How to know if a change broke something

Rerun `scripts/validate_synthetic_outputs.py` after any change — it checks row counts,
column lists, duplicate keys, probability ranges, that every risk tier and quadrant
label still appears, that the loss-making override still fires, and that partner rollup
totals still reconcile against an independent recomputation from the raw extract. If any
of those checks fail after a change that was supposed to be cosmetic, something upstream
moved that shouldn't have.

## Scope notes

- This pipeline is file-based — there's no live data-warehouse connection. Extracts are
  read from disk each run.
- The core pipeline (`build_ranked_partner_list.py`) outputs CSV only. A separate
  reporting-layer script, `build_partner_workbook.py`, reads
  `ranked_partner_list_2026-06.csv` and renders it as a formatted, five-tab Excel
  workbook (`outputs/partner_workbook_2026-06.xlsx`) — Executive Summary, Ranked Partner
  List, Quadrant Breakdown, Methodology, and Glossary tabs, with a frozen header,
  autofilter, currency/percent number formats, and quadrant color-coding. It does not
  re-run any part of the churn model or partner rollup, and it does not add any charts,
  graphs, or plots — formatting only. This is the file to hand to someone who wants the
  answer without opening a CSV or running code.
- This project covers merchant churn risk and partner prioritization only. Broader
  merchant-lifecycle or product-line analysis is out of scope here by design.
