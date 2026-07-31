"""
Builds the polished Excel deliverable on top of outputs/ranked_partner_list_2026-06.csv.

This is a reporting-layer script only -- it does not re-run any part of the churn
model or partner rollup. It reads the already-computed ranked list and renders it
as a five-tab workbook a manager could open cold and understand without touching
a CSV or running code:

  1. Executive Summary   -- headline KPIs and quadrant mix
  2. Ranked Partner List -- the full table, formatted (frozen header, autofilter,
                             currency/percent number formats, quadrant color-coding)
  3. Quadrant Breakdown  -- each quadrant's definition/criteria + its partners
  4. Methodology         -- condensed version of docs/methodology.md
  5. Glossary            -- one row per column in the ranked list

No charts, plots, or embedded chart images are created anywhere in this workbook --
only cell formatting (fills, fonts, number formats). That's a hard requirement, not
an oversight.

Run:
  python scripts/build_partner_workbook.py
"""

from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parent.parent
OUTPUT_DIR = BASE_DIR / "outputs"
RANKED_CSV = OUTPUT_DIR / "ranked_partner_list_2026-06.csv"
WORKBOOK_OUT = OUTPUT_DIR / "partner_workbook_2026-06.xlsx"

REPORT_MONTH = "2026-06"

# ---------------------------------------------------------------------------
# Shared style constants
# ---------------------------------------------------------------------------

NAVY = "1F4E78"
WHITE = "FFFFFF"
LIGHT_GRAY = "F2F2F2"
MED_GRAY = "D9D9D9"

HEADER_FONT = Font(name="Calibri", size=11, bold=True, color=WHITE)
HEADER_FILL = PatternFill("solid", fgColor=NAVY)
TITLE_FONT = Font(name="Calibri", size=18, bold=True, color=NAVY)
SUBTITLE_FONT = Font(name="Calibri", size=11, italic=True, color="595959")
SECTION_FONT = Font(name="Calibri", size=13, bold=True, color=NAVY)
KPI_LABEL_FONT = Font(name="Calibri", size=10, bold=True, color="595959")
KPI_VALUE_FONT = Font(name="Calibri", size=16, bold=True, color=NAVY)
BODY_FONT = Font(name="Calibri", size=10)
MONO_FONT = Font(name="Consolas", size=10, color="333333")
THIN_BORDER = Border(
    left=Side(style="thin", color=MED_GRAY),
    right=Side(style="thin", color=MED_GRAY),
    top=Side(style="thin", color=MED_GRAY),
    bottom=Side(style="thin", color=MED_GRAY),
)

# Quadrant order matches QUADRANT_ORDER in build_ranked_partner_list.py
QUADRANT_ORDER = [
    "Protect", "Watch", "Anchor", "Monitor",
    "Low Priority - Some Risk", "Low Priority",
]
HIGH_VALUE_QUADRANTS = {"Protect", "Watch", "Anchor"}

QUADRANT_COLORS = {
    "Protect": "FFC7CE",                    # soft red -- high value, high risk
    "Watch": "FFEB9C",                       # soft amber -- high value, medium risk
    "Anchor": "C6EFCE",                      # soft green -- high value, low risk (stable)
    "Monitor": "FCD5B4",                     # soft orange -- low value, high risk
    "Low Priority - Some Risk": "FCE4D6",    # pale peach -- low value, medium risk
    "Low Priority": "F2F2F2",                # neutral gray -- low value, low risk
}
LOSS_MAKING_FONT_COLOR = "C00000"

QUADRANT_DEFINITIONS = {
    "Protect": (
        "High Value × High Risk",
        "Top-quartile Net Revenue this month, and Partner Risk Tier = High "
        "(2 or more of the 3 partner-level risk flags raised). Large, profitable "
        "partners showing real risk signals -- the partners with the most to lose "
        "if they aren't actively managed.",
    ),
    "Watch": (
        "High Value × Medium Risk",
        "Top-quartile Net Revenue, Partner Risk Tier = Medium (exactly 1 of 3 flags "
        "raised). Valuable partners with an early warning sign worth tracking before "
        "it becomes two.",
    ),
    "Anchor": (
        "High Value × Low Risk",
        "Top-quartile Net Revenue, Partner Risk Tier = Low (no flags raised). Large, "
        "stable, profitable partners -- the book's anchor accounts.",
    ),
    "Monitor": (
        "Low Value × High Risk",
        "Below the top quartile on Net Revenue, but Partner Risk Tier = High. Small "
        "today, but flashing the same risk signals as a Protect partner -- worth a "
        "light-touch check before it grows into a bigger problem.",
    ),
    "Low Priority - Some Risk": (
        "Low Value × Medium Risk",
        "Below the top quartile on Net Revenue, Partner Risk Tier = Medium. Smaller "
        "partners with one active risk flag; low operational priority.",
    ),
    "Low Priority": (
        "Low Value × Low Risk",
        "Below the top quartile on Net Revenue, Partner Risk Tier = Low. The book's "
        "smallest and most stable segment -- lowest priority for account-management "
        "attention.",
    ),
}

RANKED_COLUMN_FORMATS = {
    "Rank in Quadrant": "#,##0",
    "Net Revenue": '$#,##0.00;[Red]-$#,##0.00',
    "NR MoM %": '0.0%;[Red]-0.0%',
    "NR YoY %": '0.0%;[Red]-0.0%',
    "Volume": '$#,##0.00;[Red]-$#,##0.00',
    "Merchant Count": "#,##0",
}

GLOSSARY = [
    ("Partner", "Name of the ISV (Independent Software Vendor) partner. Synthetic "
     "in this project -- no real company names appear anywhere in this repository."),
    ("Report Month", "The month this ranking reflects, as YYYY-MM. This workbook "
     f"covers a single reporting month: {REPORT_MONTH}."),
    ("Quadrant (Model)", "The Value × Risk quadrant assigned by the model: "
     "Protect, Watch, Anchor, Monitor, Low Priority - Some Risk, or Low Priority. "
     "See the Quadrant Breakdown tab for the full definitions."),
    ("Display Label", "Normally identical to Quadrant (Model). Overridden to "
     "\"Low Priority - Loss-Making Partner\" when Negative Revenue Flag is TRUE -- "
     "a display-only override that does not change the underlying quadrant or rank."),
    ("Negative Revenue Flag", "TRUE if the partner's corrected Net Revenue is "
     "negative this month. Drives the Display Label override above."),
    ("Rank in Quadrant", "The partner's rank (1 = highest) by Net Revenue among "
     "all partners in the same Quadrant (Model) this month."),
    ("Net Revenue", "\"TRUE Net Revenue\" -- the partner's corrected net revenue "
     "for the month, including base Net Revenue plus two sub-brand streams and two "
     "ACH-related streams folded in at the reporting layer. See the Methodology tab."),
    ("NR MoM %", "Percent change in Net Revenue vs. the prior month, for this partner."),
    ("NR YoY %", "Percent change in Net Revenue vs. the same month one year earlier, "
     "for this partner."),
    ("Volume", "\"TRUE Volume\" -- the partner's corrected processing volume for "
     "the month, including two sub-brand streams and an ACH stream folded in at the "
     "reporting layer. See the Methodology tab."),
    ("Merchant Count", "Count of distinct active merchants (app_ids) under this "
     "partner this month."),
    ("Risk Tier", "The partner-level risk tier (High / Medium / Low) from the Phase "
     "5 partner rollup -- driven by 3 boolean flags, not by any single merchant."),
    ("Risk Reason", "Plain-English explanation of which of the 3 partner-level risk "
     "flags are active this month, plus a note if Net Revenue is negative."),
]


def load_data():
    df = pd.read_csv(RANKED_CSV)
    df["Quadrant (Model)"] = pd.Categorical(
        df["Quadrant (Model)"], categories=QUADRANT_ORDER, ordered=True
    )
    df = df.sort_values(["Quadrant (Model)", "Rank in Quadrant"]).reset_index(drop=True)
    df["Quadrant (Model)"] = df["Quadrant (Model)"].astype(str)
    return df


def compute_summary_stats(df):
    total = len(df)
    quadrant_counts = df["Quadrant (Model)"].value_counts().reindex(QUADRANT_ORDER, fill_value=0)
    risk_counts = df["Risk Tier"].value_counts().reindex(["High", "Medium", "Low"], fill_value=0)
    loss_making = int(df["Negative Revenue Flag"].sum())
    high_value_mask = df["Quadrant (Model)"].isin(HIGH_VALUE_QUADRANTS)

    return {
        "total_partners": total,
        "report_month": df["Report Month"].iloc[0] if total else REPORT_MONTH,
        "quadrant_counts": quadrant_counts,
        "risk_counts": risk_counts,
        "loss_making": loss_making,
        "total_net_revenue": df["Net Revenue"].sum(),
        "total_volume": df["Volume"].sum(),
        "total_merchants": int(df["Merchant Count"].sum()),
        "high_value_count": int(high_value_mask.sum()),
        "high_value_revenue_share": (
            df.loc[high_value_mask, "Net Revenue"].sum() / df["Net Revenue"].sum()
            if df["Net Revenue"].sum() else 0
        ),
    }


# ---------------------------------------------------------------------------
# Formatting helpers
# ---------------------------------------------------------------------------

def autosize_columns(ws, min_width=10, max_width=60):
    widths = {}
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is None:
                continue
            length = len(str(cell.value))
            col = cell.column_letter
            widths[col] = max(widths.get(col, 0), length)
    for col, width in widths.items():
        ws.column_dimensions[col].width = max(min_width, min(max_width, width + 2))


def style_header_row(ws, row_idx, ncols):
    for col_idx in range(1, ncols + 1):
        cell = ws.cell(row=row_idx, column=col_idx)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER


# ---------------------------------------------------------------------------
# Tab 1 -- Executive Summary
# ---------------------------------------------------------------------------

def build_executive_summary(wb, df, stats):
    ws = wb.active
    ws.title = "Executive Summary"

    ws["B2"] = "Meridian Payments -- Ranked Partner List"
    ws["B2"].font = TITLE_FONT
    ws["B3"] = f"Executive Summary — Report Month: {stats['report_month']}"
    ws["B3"].font = SUBTITLE_FONT
    ws["B4"] = "All figures below are synthetic (see docs/synthetic_data_notes.md)."
    ws["B4"].font = SUBTITLE_FONT

    def kpi(cell_row, col, label, value, number_format=None):
        label_cell = ws.cell(row=cell_row, column=col, value=label)
        label_cell.font = KPI_LABEL_FONT
        value_cell = ws.cell(row=cell_row + 1, column=col, value=value)
        value_cell.font = KPI_VALUE_FONT
        if number_format:
            value_cell.number_format = number_format

    row = 6
    ws.cell(row=row, column=2, value="Headline Numbers").font = SECTION_FONT
    row += 2
    kpi(row, 2, "Total Partners Ranked", stats["total_partners"], "#,##0")
    kpi(row, 4, "Total Net Revenue", stats["total_net_revenue"], '$#,##0')
    kpi(row, 6, "Total Volume", stats["total_volume"], '$#,##0')
    row += 3
    kpi(row, 2, "Total Active Merchants", stats["total_merchants"], "#,##0")
    kpi(row, 4, "High-Value Partners (top quartile)", stats["high_value_count"], "#,##0")
    kpi(row, 6, "Net Revenue Held by High-Value Partners", stats["high_value_revenue_share"], "0.0%")
    row += 3
    kpi(row, 2, "Loss-Making Partners (negative Net Revenue)", stats["loss_making"], "#,##0")
    kpi(row, 4, "% of Book Loss-Making", stats["loss_making"] / stats["total_partners"], "0.0%")

    row += 4
    ws.cell(row=row, column=2, value="Quadrant Mix").font = SECTION_FONT
    row += 1
    header_row = row + 1
    headers = ["Quadrant", "Definition", "Partner Count", "% of Total"]
    for i, h in enumerate(headers):
        ws.cell(row=header_row, column=2 + i, value=h)
    style_header_row(ws, header_row, 0)
    for i in range(len(headers)):
        c = ws.cell(row=header_row, column=2 + i)
        c.font = HEADER_FONT
        c.fill = HEADER_FILL
        c.border = THIN_BORDER

    data_row = header_row + 1
    for quadrant in QUADRANT_ORDER:
        count = int(stats["quadrant_counts"][quadrant])
        pct = count / stats["total_partners"] if stats["total_partners"] else 0
        fill = PatternFill("solid", fgColor=QUADRANT_COLORS[quadrant])
        cells = [
            ws.cell(row=data_row, column=2, value=quadrant),
            ws.cell(row=data_row, column=3, value=QUADRANT_DEFINITIONS[quadrant][0]),
            ws.cell(row=data_row, column=4, value=count),
            ws.cell(row=data_row, column=5, value=pct),
        ]
        for c in cells:
            c.fill = fill
            c.font = BODY_FONT
            c.border = THIN_BORDER
        cells[2].number_format = "#,##0"
        cells[3].number_format = "0.0%"
        data_row += 1

    row = data_row + 2
    ws.cell(row=row, column=2, value="Risk Tier Mix").font = SECTION_FONT
    row += 1
    header_row = row + 1
    for i, h in enumerate(["Risk Tier", "Partner Count", "% of Total"]):
        c = ws.cell(row=header_row, column=2 + i, value=h)
        c.font = HEADER_FONT
        c.fill = HEADER_FILL
        c.border = THIN_BORDER
    data_row = header_row + 1
    for tier in ["High", "Medium", "Low"]:
        count = int(stats["risk_counts"][tier])
        pct = count / stats["total_partners"] if stats["total_partners"] else 0
        cells = [
            ws.cell(row=data_row, column=2, value=tier),
            ws.cell(row=data_row, column=3, value=count),
            ws.cell(row=data_row, column=4, value=pct),
        ]
        for c in cells:
            c.font = BODY_FONT
            c.border = THIN_BORDER
        cells[1].number_format = "#,##0"
        cells[2].number_format = "0.0%"
        data_row += 1

    row = data_row + 2
    note = (
        "Note: \"Value\" is a partner's corrected Net Revenue vs. the top quartile "
        "that month (recalculated every run, not a fixed dollar cutoff). \"Risk\" comes "
        "from the Phase 5 partner rollup. See the Methodology tab for full formulas, "
        "and the Quadrant Breakdown tab for a full partner list per quadrant."
    )
    ws.cell(row=row, column=2, value=note).font = Font(name="Calibri", size=9, italic=True, color="595959")
    ws.cell(row=row, column=2).alignment = Alignment(wrap_text=True)
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=7)
    ws.row_dimensions[row].height = 30

    ws.column_dimensions["A"].width = 3
    for col in ["B", "C", "D", "E", "F", "G"]:
        ws.column_dimensions[col].width = 22
    ws.sheet_view.showGridLines = False


# ---------------------------------------------------------------------------
# Tab 2 -- Ranked Partner List
# ---------------------------------------------------------------------------

def build_ranked_list(wb, df):
    ws = wb.create_sheet("Ranked Partner List")
    columns = list(df.columns)

    for col_idx, col_name in enumerate(columns, start=1):
        ws.cell(row=1, column=col_idx, value=col_name)
    style_header_row(ws, 1, len(columns))
    ws.freeze_panes = "A2"

    quadrant_col = columns.index("Quadrant (Model)")
    loss_making_col = columns.index("Negative Revenue Flag")

    for row_idx, record in enumerate(df.itertuples(index=False, name=None), start=2):
        quadrant = record[quadrant_col]
        is_loss_making = bool(record[loss_making_col])
        fill = PatternFill("solid", fgColor=QUADRANT_COLORS.get(quadrant, LIGHT_GRAY))
        for col_idx, col_name in enumerate(columns, start=1):
            value = record[col_idx - 1]
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.fill = fill
            cell.border = THIN_BORDER
            cell.font = BODY_FONT
            if col_name in RANKED_COLUMN_FORMATS:
                cell.number_format = RANKED_COLUMN_FORMATS[col_name]
            if col_name == "Partner" and is_loss_making:
                cell.font = Font(name="Calibri", size=10, bold=True, color=LOSS_MAKING_FONT_COLOR)
            if col_name == "Risk Reason":
                cell.alignment = Alignment(wrap_text=True, vertical="top")

    last_col_letter = get_column_letter(len(columns))
    ws.auto_filter.ref = f"A1:{last_col_letter}{len(df) + 1}"
    autosize_columns(ws, min_width=10, max_width=45)
    ws.column_dimensions[get_column_letter(columns.index("Risk Reason") + 1)].width = 45
    ws.sheet_view.showGridLines = False


# ---------------------------------------------------------------------------
# Tab 3 -- Quadrant Breakdown
# ---------------------------------------------------------------------------

def build_quadrant_breakdown(wb, df, stats):
    ws = wb.create_sheet("Quadrant Breakdown")
    ws["B2"] = "Quadrant Breakdown"
    ws["B2"].font = TITLE_FONT
    ws["B3"] = "Definition, criteria, and full partner list for each of the 6 quadrants."
    ws["B3"].font = SUBTITLE_FONT

    row = 5
    for quadrant in QUADRANT_ORDER:
        criteria, description = QUADRANT_DEFINITIONS[quadrant]
        count = int(stats["quadrant_counts"][quadrant])
        pct = count / stats["total_partners"] if stats["total_partners"] else 0
        fill = PatternFill("solid", fgColor=QUADRANT_COLORS[quadrant])

        title_cell = ws.cell(row=row, column=2, value=f"{quadrant}  —  {count} partners ({pct:.1%})")
        title_cell.font = Font(name="Calibri", size=13, bold=True, color=NAVY)
        title_cell.fill = fill
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=6)
        for c in range(2, 7):
            ws.cell(row=row, column=c).fill = fill
        row += 1

        crit_cell = ws.cell(row=row, column=2, value=f"Criteria: {criteria}")
        crit_cell.font = Font(name="Calibri", size=10, bold=True, italic=True)
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=6)
        row += 1

        desc_cell = ws.cell(row=row, column=2, value=description)
        desc_cell.font = BODY_FONT
        desc_cell.alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=6)
        ws.row_dimensions[row].height = 30
        row += 2

        headers = ["Rank", "Partner", "Net Revenue", "Merchant Count", "Risk Tier"]
        for i, h in enumerate(headers):
            c = ws.cell(row=row, column=2 + i, value=h)
            c.font = HEADER_FONT
            c.fill = HEADER_FILL
            c.border = THIN_BORDER
        row += 1

        subset = df[df["Quadrant (Model)"] == quadrant].sort_values("Rank in Quadrant")
        for _, partner_row in subset.iterrows():
            is_loss_making = bool(partner_row["Negative Revenue Flag"])
            values = [
                partner_row["Rank in Quadrant"],
                partner_row["Partner"],
                partner_row["Net Revenue"],
                partner_row["Merchant Count"],
                partner_row["Risk Tier"],
            ]
            for i, v in enumerate(values):
                c = ws.cell(row=row, column=2 + i, value=v)
                c.font = BODY_FONT
                c.border = THIN_BORDER
                if i == 1 and is_loss_making:
                    c.font = Font(name="Calibri", size=10, bold=True, color=LOSS_MAKING_FONT_COLOR)
            ws.cell(row=row, column=4).number_format = '$#,##0.00;[Red]-$#,##0.00'
            ws.cell(row=row, column=5).number_format = "#,##0"
            row += 1

        row += 2

    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 26
    ws.column_dimensions["D"].width = 16
    ws.column_dimensions["E"].width = 16
    ws.column_dimensions["F"].width = 14
    ws.sheet_view.showGridLines = False


# ---------------------------------------------------------------------------
# Tab 4 -- Methodology
# ---------------------------------------------------------------------------

def build_methodology(wb):
    ws = wb.create_sheet("Methodology")
    ws["B2"] = "Methodology"
    ws["B2"].font = TITLE_FONT
    ws["B3"] = "Condensed formulas and logic. Full detail: docs/methodology.md"
    ws["B3"].font = SUBTITLE_FONT

    sections = [
        ("1. Revenue & Volume Correction (reporting layer)",
         None,
         [
             "TRUE Net Revenue = Net_Revenue + NetRevenue_SubA + NetRevenue_SubB"
             " + Ach_NetRevenue + NetRevenue_SubC",
             "TRUE Volume      = Volume + Volume_SubA + Volume_SubB + Ach_Volume",
         ],
         "Sub-brand and ACH revenue/volume streams are folded into the base figures "
         "so a partner active only on a secondary rail doesn't look like it did no "
         "business that month. This report-layer correction is broader than the one "
         "the churn model itself trains on (see docs/methodology.md, Phase 1)."),
        ("2. Value Tier",
         None,
         [
             "value_tier = High  if TRUE Net Revenue >= 75th percentile (this month)",
             "           = Low   otherwise",
         ],
         "The cutoff is recalculated fresh every run from that month's data -- it is "
         "not a fixed dollar amount."),
        ("3. Partner Risk Tier (Phase 5 rollup)",
         None,
         [
             "flag_mid_ct      = active merchant count > 5% below its own R12 baseline",
             "flag_vol_per_mid = volume-per-merchant   > 5% below its own R12 baseline",
             "flag_high_risk   = at least one High- or Compression-risk merchant in the book",
             "flags_raised     = flag_mid_ct + flag_vol_per_mid + flag_high_risk",
             "partner_risk_tier = High    if flags_raised >= 2",
             "                  = Medium  if flags_raised == 1",
             "                  = Low     otherwise",
         ],
         "Each merchant's own risk tier (Low/Medium/High/Compression) comes from 3 "
         "calibrated logistic regressions predicting 30/60/90-day closure probability, "
         "trained on trailing-12-month baseline deviations. Note the partner-level 5% "
         "flag threshold has no consecutive-month requirement -- a documented, "
         "intentionally-preserved quirk (see docs/methodology.md)."),
        ("4. Quadrant Assignment",
         [["", "High Risk", "Medium Risk", "Low Risk"],
          ["High Value", "Protect", "Watch", "Anchor"],
          ["Low Value", "Monitor", "Low Priority - Some Risk", "Low Priority"]],
         [],
         "Quadrant = Value Tier × Partner Risk Tier, via the table above."),
        ("5. Negative-Revenue Override",
         None,
         [
             'if TRUE Net Revenue < 0: Display Label = "Low Priority - Loss-Making Partner"',
         ],
         "Display-only. The underlying Quadrant (Model) and Rank in Quadrant are left "
         "untouched by this override."),
        ("6. Rank in Quadrant",
         None,
         [
             "Rank = partner's position by TRUE Net Revenue, descending, within its own quadrant",
         ],
         None),
    ]

    row = 5
    for title, table, formulas, note in sections:
        c = ws.cell(row=row, column=2, value=title)
        c.font = SECTION_FONT
        row += 1

        if table:
            for r_i, table_row in enumerate(table):
                for c_i, val in enumerate(table_row):
                    cell = ws.cell(row=row + r_i, column=2 + c_i, value=val)
                    cell.border = THIN_BORDER
                    if r_i == 0 or c_i == 0:
                        cell.font = Font(name="Calibri", size=10, bold=True)
                        cell.fill = PatternFill("solid", fgColor=MED_GRAY)
                    else:
                        cell.font = BODY_FONT
                        cell.fill = PatternFill("solid", fgColor=QUADRANT_COLORS.get(val, WHITE))
            row += len(table) + 1

        for formula in formulas:
            cell = ws.cell(row=row, column=2, value=formula)
            cell.font = MONO_FONT
            ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=7)
            row += 1

        if note:
            cell = ws.cell(row=row, column=2, value=note)
            cell.font = Font(name="Calibri", size=9, italic=True, color="595959")
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=7)
            ws.row_dimensions[row].height = 30
            row += 1

        row += 2

    ws.column_dimensions["A"].width = 3
    for col in ["B", "C", "D", "E", "F", "G"]:
        ws.column_dimensions[col].width = 22
    ws.sheet_view.showGridLines = False


# ---------------------------------------------------------------------------
# Tab 5 -- Glossary / Field Reference
# ---------------------------------------------------------------------------

def build_glossary(wb):
    ws = wb.create_sheet("Glossary")
    ws["B2"] = "Glossary / Field Reference"
    ws["B2"].font = TITLE_FONT
    ws["B3"] = "One row per column in the Ranked Partner List tab."
    ws["B3"].font = SUBTITLE_FONT

    header_row = 5
    ws.cell(row=header_row, column=2, value="Field")
    ws.cell(row=header_row, column=3, value="Meaning")
    style_header_row(ws, header_row, 0)
    for c in [2, 3]:
        cell = ws.cell(row=header_row, column=c)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.border = THIN_BORDER

    row = header_row + 1
    for field, meaning in GLOSSARY:
        fcell = ws.cell(row=row, column=2, value=field)
        fcell.font = Font(name="Calibri", size=10, bold=True)
        fcell.border = THIN_BORDER
        fcell.alignment = Alignment(vertical="top")
        mcell = ws.cell(row=row, column=3, value=meaning)
        mcell.font = BODY_FONT
        mcell.alignment = Alignment(wrap_text=True, vertical="top")
        mcell.border = THIN_BORDER
        ws.row_dimensions[row].height = 45
        row += 1

    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 95
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = f"A{header_row + 1}"


# ---------------------------------------------------------------------------

def main():
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    df = load_data()
    stats = compute_summary_stats(df)

    wb = Workbook()
    build_executive_summary(wb, df, stats)
    build_ranked_list(wb, df)
    build_quadrant_breakdown(wb, df, stats)
    build_methodology(wb)
    build_glossary(wb)

    wb.save(WORKBOOK_OUT)
    print(f"Wrote {WORKBOOK_OUT}")
    print(f"Ranked Partner List rows: {len(df)} (source CSV: {RANKED_CSV.name})")


if __name__ == "__main__":
    main()
