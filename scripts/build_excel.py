"""Step 5 - build excel/AB_Test_Campaign_Analysis.xlsx with openpyxl.

Aggregated counts are written as static data (computed here from ab_clean.parquet);
every rate, lift, test statistic and ROI figure is a live Excel formula.
"""
from __future__ import annotations

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.comments import Comment
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

from common import (ADS_BUCKETS, ALPHA, ASSUMED_CPM_INR, ASSUMED_REVENUE_PER_CONV_INR, DAY_ORDER,
                    DAYPARTS, SENSITIVITY_CPM, SENSITIVITY_REVENUE, STATS_JSON, WORKBOOK, ensure_dirs,
                    load_clean, read_json)

# ---------------------------------------------------------------- styles
FONT = "Arial"
NAVY, BLUE_AD, ORANGE_PSA = "1F4E78", "257DE0", "F47230"
F_BASE = Font(name=FONT, size=10)
F_BOLD = Font(name=FONT, size=10, bold=True)
F_HEAD = Font(name=FONT, size=10, bold=True, color="FFFFFF")
F_TITLE = Font(name=FONT, size=15, bold=True, color=NAVY)
F_SUB = Font(name=FONT, size=10, italic=True, color="666666")
F_INPUT = Font(name=FONT, size=10, bold=True, color="0000FF")
F_LINK = Font(name=FONT, size=10, color="008000")
F_WARN = Font(name=FONT, size=10, bold=True, color="C00000")
FILL_HEAD = PatternFill("solid", fgColor=NAVY)
FILL_INPUT = PatternFill("solid", fgColor="FFFF00")
FILL_TOTAL = PatternFill("solid", fgColor="DDEBF7")
FILL_TILE = PatternFill("solid", fgColor="F2F6FB")
FILL_KEY = PatternFill("solid", fgColor="E2EFDA")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

PCT2, PCT3, PCT0, PCT1 = "0.00%", "0.000%", "0%", "0.0%"
INT = "#,##0"
INR = '"₹"#,##0'
INR2 = '"₹"#,##0.00'
PVAL = '[<0.0001]"< 0.0001";0.0000'


def title(ws, text: str, sub: str | None = None) -> None:
    ws["A1"] = text
    ws["A1"].font = F_TITLE
    if sub:
        ws["A2"] = sub
        ws["A2"].font = F_SUB
    ws.sheet_view.showGridLines = False


def header(ws, row: int, col: int, labels: list[str]) -> None:
    for j, lab in enumerate(labels):
        c = ws.cell(row=row, column=col + j, value=lab)
        c.font, c.fill, c.border = F_HEAD, FILL_HEAD, BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 30


def put(ws, ref: str, value, fmt: str | None = None, font: Font = F_BASE, fill=None, border=True):
    c = ws[ref]
    c.value = value
    c.font = font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if border:
        c.border = BORDER
    return c


def widths(ws, spec: dict[str, float]) -> None:
    for col, w in spec.items():
        ws.column_dimensions[col].width = w


def style_chart(ch, ytitle: str | None = None, yfmt: str = "0.0%") -> None:
    ch.roundedCorners = False
    ch.style = 2
    ch.height, ch.width = 7.5, 15.5
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ch.y_axis.number_format = yfmt
    ch.y_axis.majorGridlines = ch.y_axis.majorGridlines  # keep default gridlines
    if ytitle:
        ch.y_axis.title = ytitle
        ch.y_axis.title.overlay = False
    if ch.title is not None:
        ch.title.overlay = False
    if ch.legend is not None:
        ch.legend.position = "b"
        ch.legend.overlay = False


def color_series(s, hex_: str, line: bool = False) -> None:
    if line:
        s.graphicalProperties.line.solidFill = hex_
        s.graphicalProperties.line.width = 28575
        s.smooth = False
    else:
        s.graphicalProperties.solidFill = hex_
        s.graphicalProperties.line.solidFill = hex_


def group_counts(df: pd.DataFrame, by: str, order: list) -> pd.DataFrame:
    agg = df.groupby([by, "test_group"]).agg(users=("user_id", "size"), conv=("converted_int", "sum"),
                                             ads=("total_ads", "sum")).unstack("test_group")
    return agg.reindex(order)


# ---------------------------------------------------------------- sheets
def sheet_readme(wb, n_rows: int) -> None:
    ws = wb.active
    ws.title = "README"
    title(ws, "Marketing A/B Test - Campaign Analysis Workbook",
          "Did the ad campaign drive incremental conversions, when does it work best, and does it pay back?")
    rows = [
        ("About", None),
        ("Purpose", "Evaluate an online ad campaign tested against a public-service-announcement (PSA) control group: "
                    "conversion lift, statistical significance, timing patterns and a scenario ROI."),
        ("Data source", "Kaggle - 'Marketing A/B Testing' by faviovaz (faviovaz/marketing-ab-testing), file "
                        f"marketing_AB.csv, {n_rows:,} users, one row per user."),
        ("How built", "Generated by scripts/build_excel.py from data/processed/ab_clean.parquet. Aggregated counts are "
                      "pasted as data; every rate, lift, test statistic and ROI figure is a live formula."),
        ("Sheets", None),
        ("Assumptions", "Yellow input cells: cost per 1,000 impressions, revenue per conversion, audience size, alpha. "
                        "These are ASSUMPTIONS, not data - the dataset has no cost or revenue fields."),
        ("Data_Sample", "First 5,000 cleaned rows as an Excel Table (the full 588k rows are summarised elsewhere)."),
        ("Summary_by_Group", "Users, conversions and conversion rate by group; absolute and relative lift; two-proportion "
                             "z-test and 95% confidence intervals built from formulas."),
        ("By_Day / By_Hour", "Conversion by day / hour of peak ad exposure for both groups. By_Day has a day lookup "
                             "(XLOOKUP with a dropdown); By_Hour has a daypart summary (SUMIF)."),
        ("By_Ads_Bucket", "Conversion by exposure bucket, stratified lift and cumulative share of conversions."),
        ("ROI_Scenario", "Incremental conversions, revenue, ad cost, ROI, break-even and a CPM x revenue sensitivity grid."),
        ("Dashboard", "KPI tiles and charts."),
        ("Definitions", None),
        ("Conversion rate", "Conversions / users in the group."),
        ("Absolute lift", "Ad conversion rate - PSA conversion rate (shown in percentage points, pp)."),
        ("Relative lift", "Absolute lift / PSA conversion rate."),
        ("Incremental conversions", "Audience x absolute lift: conversions that would not have happened without the ad."),
        ("CPM", "Cost per 1,000 ad impressions (assumed)."),
        ("ROI", "(Incremental revenue - ad cost) / ad cost. Scenario-based, driven by the Assumptions sheet."),
        ("Break-even revenue", "Ad cost / incremental conversions: the revenue per conversion at which ROI = 0."),
        ("most_ads_day / hour", "The day / hour on which the user saw the most ads (not the time of conversion)."),
        ("Colour legend", None),
        ("Yellow fill, blue text", "Input you can change (assumptions, lookup choice, sensitivity levels)."),
        ("Black text", "Formula or label."),
        ("Green text", "Formula linking to another sheet."),
        ("Grey italic note", "Static values from the Python pipeline, shown for cross-checking."),
        ("Caveats", None),
        ("Causality", "Only the ad-vs-PSA comparison is causal (randomised). Day, hour and exposure patterns are "
                      "observational: heavier browsers see more ads and convert more."),
        ("Split", "96% ad / 4% PSA by design; the PSA group is small, so segment-level lifts are noisy."),
    ]
    r = 4
    for k, v in rows:
        if v is None:
            c = ws.cell(row=r, column=1, value=k)
            c.font, c.fill = F_HEAD, FILL_HEAD
            ws.cell(row=r, column=2).fill = FILL_HEAD
        else:
            ws.cell(row=r, column=1, value=k).font = F_BOLD
            c = ws.cell(row=r, column=2, value=v)
            c.font = F_BASE
            c.alignment = Alignment(wrap_text=True, vertical="top")
            ws.cell(row=r, column=1).alignment = Alignment(vertical="top")
        r += 1
    ws["A25"].fill = FILL_INPUT
    ws["A25"].font = F_INPUT
    ws["A27"].font = Font(name=FONT, size=10, bold=True, color="008000")
    ws["A28"].font = Font(name=FONT, size=10, bold=True, italic=True, color="666666")
    widths(ws, {"A": 26, "B": 110})


def sheet_assumptions(wb, n_ad: int) -> None:
    ws = wb.create_sheet("Assumptions")
    title(ws, "Assumptions - scenario inputs (NOT data)",
          "The dataset has no cost or revenue columns. Change the yellow cells; ROI_Scenario and the Dashboard update.")
    header(ws, 4, 1, ["Parameter", "Value", "Unit", "Status", "Note"])
    items = [
        ("Cost per 1,000 ad impressions (CPM)", ASSUMED_CPM_INR, INR, "₹ per 1,000 impressions", "ASSUMPTION",
         "Illustrative media cost; replace with the real CPM from the ad platform invoice.", "in_CPM"),
        ("Revenue per conversion", ASSUMED_REVENUE_PER_CONV_INR, INR, "₹ per conversion", "ASSUMPTION",
         "Illustrative average order value / margin per conversion; replace with finance's figure.", "in_RevPerConv"),
        ("Planned audience size", n_ad, INT, "users", "ASSUMPTION",
         f"Default = ad-group size in this test ({n_ad:,} users). Set to the audience of the next campaign.", "in_Audience"),
        ("Significance level (alpha)", ALPHA, "0.00", "probability", "SETTING",
         "Used for the z-test decision and confidence intervals.", "in_Alpha"),
    ]
    for i, (lab, val, fmt, unit, status, note, name) in enumerate(items, start=5):
        put(ws, f"A{i}", lab, font=F_BOLD)
        c = put(ws, f"B{i}", val, fmt, F_INPUT, FILL_INPUT)
        c.comment = Comment(f"{status}: {note}", "build_excel.py")
        put(ws, f"C{i}", unit)
        put(ws, f"D{i}", status, font=F_WARN)
        put(ws, f"E{i}", note)
        wb.defined_names[name] = DefinedName(name, attr_text=f"Assumptions!$B${i}")
    ws["A11"] = "Named ranges used in formulas: in_CPM, in_RevPerConv, in_Audience, in_Alpha."
    ws["A11"].font = F_SUB
    ws["A12"] = ("Nothing on this sheet is measured. All ROI outputs are scenarios that inherit these assumptions; "
                 "only the conversion lift comes from the experiment.")
    ws["A12"].font = F_SUB
    widths(ws, {"A": 38, "B": 14, "C": 24, "D": 14, "E": 90})
    ws.freeze_panes = "A5"


def sheet_data_sample(wb, df: pd.DataFrame) -> None:
    ws = wb.create_sheet("Data_Sample")
    sample = df.head(5000)
    title(ws, "Data sample - first 5,000 cleaned rows",
          f"The full dataset has {len(df):,} rows - too large for a clean workbook. All other sheets use aggregates "
          "of the full data (see data/processed/ab_clean.csv).")
    cols = list(sample.columns)
    start = 4
    for j, c in enumerate(cols, start=1):
        cell = ws.cell(row=start, column=j, value=c)
        cell.font = F_HEAD
        cell.fill = FILL_HEAD
    for i, rec in enumerate(sample.itertuples(index=False), start=start + 1):
        for j, v in enumerate(rec, start=1):
            if hasattr(v, "item"):
                v = v.item()
            ws.cell(row=i, column=j, value=v)
    end_row = start + len(sample)
    ref = f"A{start}:{get_column_letter(len(cols))}{end_row}"
    tab = Table(displayName="tblSample", ref=ref)
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(tab)
    for j, c in enumerate(cols, start=1):
        ws.column_dimensions[get_column_letter(j)].width = max(12, len(c) + 4)
        if c in {"user_id", "total_ads"}:
            for r in range(start + 1, end_row + 1):
                ws.cell(row=r, column=j).number_format = "0"
    ws.freeze_panes = f"A{start + 1}"


def sheet_summary(wb, df: pd.DataFrame, st: dict) -> None:
    ws = wb.create_sheet("Summary_by_Group")
    title(ws, "Summary by test group", "Counts are data; every rate and test statistic below is a formula.")
    header(ws, 4, 1, ["Group", "Users", "Conversions", "Non-converters", "Conversion rate",
                      "Total ad impressions", "Avg ads per user", "Share of users"])
    g = df.groupby("test_group").agg(users=("user_id", "size"), conv=("converted_int", "sum"),
                                     ads=("total_ads", "sum"))
    for r, grp in [(5, "ad"), (6, "psa")]:
        put(ws, f"A{r}", grp, font=F_BOLD)
        put(ws, f"B{r}", int(g.loc[grp, "users"]), INT)
        put(ws, f"C{r}", int(g.loc[grp, "conv"]), INT)
        put(ws, f"D{r}", f"=B{r}-C{r}", INT)
        put(ws, f"E{r}", f"=C{r}/B{r}", PCT3)
        put(ws, f"F{r}", int(g.loc[grp, "ads"]), INT)
        put(ws, f"G{r}", f"=F{r}/B{r}", "0.00")
        put(ws, f"H{r}", f"=B{r}/$B$7", PCT2)
    put(ws, "A7", "Total", font=F_BOLD, fill=FILL_TOTAL)
    for col, fmt in [("B", INT), ("C", INT), ("D", INT), ("F", INT)]:
        put(ws, f"{col}7", f"=SUM({col}5:{col}6)", fmt, F_BOLD, FILL_TOTAL)
    put(ws, "E7", "=C7/B7", PCT3, F_BOLD, FILL_TOTAL)
    put(ws, "G7", "=F7/B7", "0.00", F_BOLD, FILL_TOTAL)
    put(ws, "H7", "=SUM(H5:H6)", PCT2, F_BOLD, FILL_TOTAL)

    header(ws, 9, 1, ["Lift and significance (formulas)", "Value", "Python cross-check"])
    z = st["ztest"]
    rows = [
        ("Absolute lift (ad - psa)", "=E5-E6", PCT3, z["abs_lift"]),
        ("Relative lift (abs lift / psa rate)", "=B10/E6", PCT2, z["rel_lift"]),
        ("Pooled conversion rate", "=C7/B7", PCT3, None),
        ("Standard error, pooled (for z-test)", "=SQRT(B12*(1-B12)*(1/B5+1/B6))", "0.000000", None),
        ("z statistic", "=B10/B13", "0.000", z["z"]),
        ("p-value (two-sided)", "=2*_xlfn.NORM.S.DIST(-ABS(B14),TRUE)", PVAL, z["p_value"]),
        ("Significant at alpha?", '=IF(B15<in_Alpha,"Yes - reject H0","No")', None, None),
        ("Standard error, unpooled (for CI)", "=SQRT(E5*(1-E5)/B5+E6*(1-E6)/B6)", "0.000000", None),
        ("z critical (1 - alpha/2)", "=_xlfn.NORM.S.INV(1-in_Alpha/2)", "0.000", None),
        ("Absolute lift - CI low", "=B10-B18*B17", PCT3, z["abs_ci"][0]),
        ("Absolute lift - CI high", "=B10+B18*B17", PCT3, z["abs_ci"][1]),
        ("SE of log risk ratio", "=SQRT(1/C5-1/B5+1/C6-1/B6)", "0.000000", None),
        ("Relative lift - CI low", "=(E5/E6)*EXP(-B18*B21)-1", PCT2, z["rel_ci"][0]),
        ("Relative lift - CI high", "=(E5/E6)*EXP(B18*B21)-1", PCT2, z["rel_ci"][1]),
    ]
    for i, (lab, f, fmt, chk) in enumerate(rows, start=10):
        put(ws, f"A{i}", lab, font=F_BOLD)
        put(ws, f"B{i}", f, fmt, fill=FILL_KEY if i in (10, 11, 15) else None)
        if chk is not None:
            put(ws, f"C{i}", chk, fmt, Font(name=FONT, size=10, italic=True, color="666666"))
    ws["A25"] = ("Python cross-check column = statsmodels / scipy results from scripts/stats_tests.py (static). "
                 "The formula column should match it.")
    ws["A25"].font = F_SUB
    ws["A26"] = "CIs: Wald (unpooled) for the absolute lift; log risk-ratio method for the relative lift. alpha comes from Assumptions."
    ws["A26"].font = F_SUB
    widths(ws, {"A": 38, "B": 16, "C": 18, "D": 15, "E": 16, "F": 20, "G": 16, "H": 15})
    ws.freeze_panes = "B5"


def segment_sheet(ws, labels, counts: pd.DataFrame, first_col_name: str, extra=None) -> int:
    """Common layout for By_Day / By_Hour / By_Ads_Bucket. Returns total row number."""
    cols = [first_col_name, extra[0] if extra else "#", "Ad users", "Ad conversions", "Ad conv. rate",
            "PSA users", "PSA conversions", "PSA conv. rate", "Abs lift (pp)", "Relative lift (n/a if PSA = 0)",
            "Ad index vs avg", "Share of ad conversions"]
    header(ws, 4, 1, cols)
    r0 = 5
    for i, lab in enumerate(labels):
        r = r0 + i
        put(ws, f"A{r}", lab, font=F_BOLD)
        put(ws, f"B{r}", extra[1][i] if extra else i + 1)
        put(ws, f"C{r}", int(counts.loc[lab, ("users", "ad")]), INT)
        put(ws, f"D{r}", int(counts.loc[lab, ("conv", "ad")]), INT)
        put(ws, f"E{r}", f"=D{r}/C{r}", PCT3)
        put(ws, f"F{r}", int(counts.loc[lab, ("users", "psa")]), INT)
        put(ws, f"G{r}", int(counts.loc[lab, ("conv", "psa")]), INT)
        put(ws, f"H{r}", f"=G{r}/F{r}", PCT3)
        put(ws, f"I{r}", f"=(E{r}-H{r})*100", '+0.00" pp";-0.00" pp"')
        put(ws, f"J{r}", f'=IF(H{r}>0,E{r}/H{r}-1,"n/a")', PCT1)  # PSA can have 0 conversions
        rt = r0 + len(labels)
        put(ws, f"K{r}", f"=E{r}/$E${rt}*100", "0.0")
        put(ws, f"L{r}", f"=D{r}/$D${rt}", PCT1)
    rt = r0 + len(labels)
    last = rt - 1
    put(ws, f"A{rt}", "Total", font=F_BOLD, fill=FILL_TOTAL)
    put(ws, f"B{rt}", None, fill=FILL_TOTAL)
    for col in "CDFG":
        put(ws, f"{col}{rt}", f"=SUM({col}{r0}:{col}{last})", INT, F_BOLD, FILL_TOTAL)
    put(ws, f"E{rt}", f"=D{rt}/C{rt}", PCT3, F_BOLD, FILL_TOTAL)
    put(ws, f"H{rt}", f"=G{rt}/F{rt}", PCT3, F_BOLD, FILL_TOTAL)
    put(ws, f"I{rt}", f"=(E{rt}-H{rt})*100", '+0.00" pp";-0.00" pp"', F_BOLD, FILL_TOTAL)
    put(ws, f"J{rt}", f"=E{rt}/H{rt}-1", PCT1, F_BOLD, FILL_TOTAL)
    put(ws, f"K{rt}", f"=E{rt}/$E${rt}*100", "0.0", F_BOLD, FILL_TOTAL)
    put(ws, f"L{rt}", f"=SUM(L{r0}:L{last})", PCT1, F_BOLD, FILL_TOTAL)
    widths(ws, {"A": 14, "B": 10, "C": 12, "D": 13, "E": 12, "F": 12, "G": 13, "H": 12, "I": 13, "J": 12,
                "K": 12, "L": 14})
    ws.freeze_panes = "B5"
    return rt


def sheet_by_day(wb, df) -> None:
    ws = wb.create_sheet("By_Day")
    days = sorted(DAY_ORDER, key=DAY_ORDER.get)
    title(ws, "Conversion by day of peak ad exposure",
          "most_ads_day = the day the user saw the most ads. Observational (not randomised). Index 100 = ad-group average.")
    counts = group_counts(df, "most_ads_day", days)
    rt = segment_sheet(ws, days, counts, "Day", ("Day # (Mon=1)", [DAY_ORDER[d] for d in days]))
    # XLOOKUP block
    header(ws, 4, 14, ["Day lookup", "Result"])
    put(ws, "N5", "Choose a day (dropdown)", font=F_BOLD)
    put(ws, "O5", "Monday", font=F_INPUT, fill=FILL_INPUT)
    dv = DataValidation(type="list", formula1=f"=$A$5:$A${rt - 1}", allow_blank=False,
                        showErrorMessage=True, errorTitle="Pick a day", error="Choose a day from the list.")
    ws.add_data_validation(dv)
    dv.add("O5")
    look = [
        ("Ad conversion rate (XLOOKUP)", f'=_xlfn.XLOOKUP(O5,$A$5:$A${rt - 1},$E$5:$E${rt - 1},"not found")', PCT3),
        ("PSA conversion rate (XLOOKUP)", f'=_xlfn.XLOOKUP(O5,$A$5:$A${rt - 1},$H$5:$H${rt - 1},"not found")', PCT3),
        ("Abs lift (XLOOKUP)", f'=_xlfn.XLOOKUP(O5,$A$5:$A${rt - 1},$I$5:$I${rt - 1},"not found")',
         '+0.00" pp";-0.00" pp"'),
        ("Ad users (XLOOKUP)", f'=_xlfn.XLOOKUP(O5,$A$5:$A${rt - 1},$C$5:$C${rt - 1},"not found")', INT),
        ("Rank of ad rate (1 = best)", f"=RANK(O6,$E$5:$E${rt - 1})", "0"),
        ("Ad rate via INDEX/MATCH (pre-2021 Excel)", f"=INDEX($E$5:$E${rt - 1},MATCH(O5,$A$5:$A${rt - 1},0))", PCT3),
    ]
    for i, (lab, f, fmt) in enumerate(look, start=6):
        put(ws, f"N{i}", lab, font=F_BOLD)
        put(ws, f"O{i}", f, fmt)
    ws["N13"] = "XLOOKUP needs Excel 2021 / Microsoft 365; the INDEX/MATCH row gives the same answer in older versions."
    ws["N13"].font = F_SUB
    widths(ws, {"M": 3, "N": 38, "O": 14})


def sheet_by_hour(wb, df) -> None:
    ws = wb.create_sheet("By_Hour")
    hours = list(range(24))
    title(ws, "Conversion by hour of peak ad exposure",
          "most_ads_hour = the hour the user saw the most ads. PSA hourly samples are small - read the PSA columns with care.")
    counts = group_counts(df, "most_ads_hour", hours)
    dp = []
    for h in hours:
        dp.append(next(lab for lab, lo, hi in DAYPARTS if lo <= h <= hi))
    rt = segment_sheet(ws, hours, counts, "Hour", ("Daypart", dp))
    for r in range(5, rt):
        ws[f"A{r}"].number_format = "0"
    # Daypart summary via SUMIF
    header(ws, 4, 14, ["Daypart", "Ad users", "Ad conversions", "Ad conv. rate", "Share of ad users",
                       "Share of ad conversions"])
    for i, (lab, lo, hi) in enumerate(DAYPARTS, start=5):
        put(ws, f"N{i}", lab, font=F_BOLD)
        put(ws, f"O{i}", f"=SUMIF($B$5:$B${rt - 1},N{i},$C$5:$C${rt - 1})", INT)
        put(ws, f"P{i}", f"=SUMIF($B$5:$B${rt - 1},N{i},$D$5:$D${rt - 1})", INT)
        put(ws, f"Q{i}", f"=P{i}/O{i}", PCT3)
        put(ws, f"R{i}", f"=O{i}/$C${rt}", PCT1)
        put(ws, f"S{i}", f"=P{i}/$D${rt}", PCT1)
    put(ws, "N9", "Total", font=F_BOLD, fill=FILL_TOTAL)
    put(ws, "O9", "=SUM(O5:O8)", INT, F_BOLD, FILL_TOTAL)
    put(ws, "P9", "=SUM(P5:P8)", INT, F_BOLD, FILL_TOTAL)
    put(ws, "Q9", "=P9/O9", PCT3, F_BOLD, FILL_TOTAL)
    put(ws, "R9", "=SUM(R5:R8)", PCT1, F_BOLD, FILL_TOTAL)
    put(ws, "S9", "=SUM(S5:S8)", PCT1, F_BOLD, FILL_TOTAL)
    ws["N10"] = "Dayparts: night 0-5, morning 6-11, afternoon 12-17, evening 18-23 (SUMIF on the Daypart column)."
    ws["N10"].font = F_SUB
    widths(ws, {"M": 3, "N": 14, "O": 12, "P": 14, "Q": 13, "R": 14, "S": 16})


def sheet_by_bucket(wb, df) -> None:
    ws = wb.create_sheet("By_Ads_Bucket")
    labels = [b[0] for b in ADS_BUCKETS]
    title(ws, "Conversion by ad exposure (total_ads bucket)",
          "Stratified lift: ad vs PSA within each exposure level. Exposure is NOT randomised - correlation, not causation.")
    counts = group_counts(df, "ads_bucket", labels)
    rt = segment_sheet(ws, labels, counts, "Ads bucket", ("Order", list(range(1, len(labels) + 1))))
    header(ws, 4, 14, ["All users", "All conversions", "All conv. rate", "Share of users", "Share of conversions",
                       "Cumulative share of users", "Cumulative share of conversions"])
    for r in range(5, rt):
        put(ws, f"N{r}", f"=C{r}+F{r}", INT)
        put(ws, f"O{r}", f"=D{r}+G{r}", INT)
        put(ws, f"P{r}", f"=O{r}/N{r}", PCT3)
        put(ws, f"Q{r}", f"=N{r}/$N${rt}", PCT1)
        put(ws, f"R{r}", f"=O{r}/$O${rt}", PCT1)
        put(ws, f"S{r}", f"=SUM($N$5:N{r})/$N${rt}", PCT1)
        put(ws, f"T{r}", f"=SUM($O$5:O{r})/$O${rt}", PCT1)
    put(ws, f"N{rt}", f"=SUM(N5:N{rt - 1})", INT, F_BOLD, FILL_TOTAL)
    put(ws, f"O{rt}", f"=SUM(O5:O{rt - 1})", INT, F_BOLD, FILL_TOTAL)
    put(ws, f"P{rt}", f"=O{rt}/N{rt}", PCT3, F_BOLD, FILL_TOTAL)
    put(ws, f"Q{rt}", f"=SUM(Q5:Q{rt - 1})", PCT1, F_BOLD, FILL_TOTAL)
    put(ws, f"R{rt}", f"=SUM(R5:R{rt - 1})", PCT1, F_BOLD, FILL_TOTAL)
    put(ws, f"S{rt}", None, fill=FILL_TOTAL)
    put(ws, f"T{rt}", None, fill=FILL_TOTAL)
    ws[f"A{rt + 2}"] = ("Conversion climbs with exposure in BOTH groups (heavier browsers see more ads and buy more), so the "
                        "exposure trend is not caused by the ad. The causal effect is the ad-vs-PSA gap within a bucket.")
    ws[f"A{rt + 2}"].font = F_SUB
    widths(ws, {"M": 3, "N": 12, "O": 14, "P": 12, "Q": 12, "R": 14, "S": 15, "T": 16})


def sheet_roi(wb) -> None:
    ws = wb.create_sheet("ROI_Scenario")
    title(ws, "ROI scenario - based on ASSUMPTIONS",
          "Only the lift is measured. CPM, revenue per conversion and audience come from the Assumptions sheet.")
    header(ws, 4, 1, ["Line item", "Value", "How it is calculated"])
    rows = [
        (5, "Planned audience (users)", "=in_Audience", INT, "Assumptions: planned audience size"),
        (6, "Avg ads per user (ad group, measured)", "=Summary_by_Group!G5", "0.00", "Total impressions / users, ad group"),
        (7, "Expected ad impressions", "=B5*B6", INT, "Audience x avg ads per user"),
        (8, "CPM (₹ per 1,000 impressions)", "=in_CPM", INR, "ASSUMPTION"),
        (9, "Ad cost (₹)", "=B7/1000*B8", INR, "Impressions / 1,000 x CPM"),
        (10, "Measured absolute lift", "=Summary_by_Group!B10", PCT3, "Ad rate - PSA rate (experiment)"),
        (11, "Incremental conversions", "=B5*B10", INT, "Audience x absolute lift"),
        (12, "Revenue per conversion (₹)", "=in_RevPerConv", INR, "ASSUMPTION"),
        (13, "Incremental revenue (₹)", "=B11*B12", INR, "Incremental conversions x revenue per conversion"),
        (14, "Net return (₹)", "=B13-B9", INR, "Incremental revenue - ad cost"),
        (15, "ROI", "=B14/B9", PCT1, "Net return / ad cost"),
        (16, "Break-even revenue per conversion (₹)", "=B9/B11", INR2, "Ad cost / incremental conversions (ROI = 0)"),
        (17, "Break-even CPM at assumed revenue (₹)", "=B13/B7*1000", INR2, "Highest CPM that still breaks even"),
        (18, "ROI if lift = CI low", "=(B5*Summary_by_Group!B19*B12-B9)/B9", PCT1, "Pessimistic: lower 95% bound of lift"),
        (19, "ROI if lift = CI high", "=(B5*Summary_by_Group!B20*B12-B9)/B9", PCT1, "Optimistic: upper 95% bound of lift"),
    ]
    for r, lab, f, fmt, note in rows:
        put(ws, f"A{r}", lab, font=F_BOLD)
        put(ws, f"B{r}", f, fmt, fill=FILL_KEY if r in (15, 16) else None)
        put(ws, f"C{r}", note)
    # Sensitivity grid
    ws["A22"] = "ROI sensitivity - rows: CPM (₹), columns: revenue per conversion (₹). Edit the yellow levels."
    ws["A22"].font = F_BOLD
    put(ws, "A23", "CPM \\ Revenue", font=F_HEAD, fill=FILL_HEAD)
    cols = ["B", "C", "D", "E"]
    for c, rev in zip(cols, SENSITIVITY_REVENUE):
        put(ws, f"{c}23", rev, INR, F_INPUT, FILL_INPUT)
    for i, cpm in enumerate(SENSITIVITY_CPM, start=24):
        put(ws, f"A{i}", cpm, INR, F_INPUT, FILL_INPUT)
        for c in cols:
            put(ws, f"{c}{i}", f"=($B$5*$B$10*{c}$23-$B$7/1000*$A{i})/($B$7/1000*$A{i})", PCT0)
    last = 23 + len(SENSITIVITY_CPM)
    ws.conditional_formatting.add(
        f"B24:E{last}",
        ColorScaleRule(start_type="min", start_color="F8696B", mid_type="num", mid_value=0, mid_color="FFFFFF",
                       end_type="max", end_color="63BE7B"))
    ws[f"A{last + 2}"] = ("Red = loses money, green = profitable, white = break-even. Each cell uses the measured lift "
                          "and the row/column assumptions; audience and avg ads come from the block above.")
    ws[f"A{last + 2}"].font = F_SUB
    widths(ws, {"A": 40, "B": 16, "C": 46, "D": 14, "E": 14})
    ws.freeze_panes = "A5"


def sheet_dashboard(wb) -> None:
    ws = wb.create_sheet("Dashboard", 1)
    title(ws, "Campaign A/B Test - Dashboard",
          "Ad vs PSA control. Rates and tests are live formulas; ROI is a scenario based on the Assumptions sheet.")
    tiles = [
        ("Users analysed", "=Summary_by_Group!B7", INT, "ad + psa"),
        ("Ad conversion rate", "=Summary_by_Group!E5", PCT2, "treatment"),
        ("PSA conversion rate", "=Summary_by_Group!E6", PCT2, "control"),
        ("Absolute lift", "=Summary_by_Group!B10*100", '+0.00" pp";-0.00" pp"', "ad - psa"),
        ("Relative lift", "=Summary_by_Group!B11", '+0.0%;-0.0%', "vs psa rate"),
        ("p-value (z-test)", "=Summary_by_Group!B15", PVAL, "two-sided"),
        ("Scenario ROI", "=ROI_Scenario!B15", '+0%;-0%', "ASSUMPTION-based"),
    ]
    for i, (lab, f, fmt, sub) in enumerate(tiles):
        c1 = get_column_letter(2 + i * 2)
        c2 = get_column_letter(3 + i * 2)
        for r in (4, 5, 6):
            ws.merge_cells(f"{c1}{r}:{c2}{r}")
            for cc in (c1, c2):
                ws[f"{cc}{r}"].fill = FILL_TILE
                ws[f"{cc}{r}"].border = Border(left=THIN if cc == c1 else None, right=THIN if cc == c2 else None,
                                               top=THIN if r == 4 else None, bottom=THIN if r == 6 else None)
        ws[f"{c1}4"] = lab
        ws[f"{c1}4"].font = Font(name=FONT, size=9, bold=True, color="666666")
        ws[f"{c1}5"] = f
        ws[f"{c1}5"].number_format = fmt
        ws[f"{c1}5"].font = Font(name=FONT, size=18, bold=True, color=NAVY)
        ws[f"{c1}6"] = sub
        ws[f"{c1}6"].font = Font(name=FONT, size=8, italic=True, color="C00000" if "ASSUMPTION" in sub else "666666")
        for r in (4, 5, 6):
            ws[f"{c1}{r}"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[5].height = 32
    widths(ws, {"A": 2, **{get_column_letter(c): 11 for c in range(2, 16)}})

    s = wb["Summary_by_Group"]
    ch = BarChart()
    ch.type, ch.grouping = "col", "clustered"
    ch.title = "Conversion rate by test group"
    ch.add_data(Reference(s, min_col=5, min_row=4, max_row=6), titles_from_data=True)
    ch.set_categories(Reference(s, min_col=1, min_row=5, max_row=6))
    color_series(ch.series[0], BLUE_AD)
    ch.legend = None
    style_chart(ch, "Conversion rate", "0.0%")
    ws.add_chart(ch, "B8")

    d = wb["By_Day"]
    ch = BarChart()
    ch.type, ch.grouping = "col", "clustered"
    ch.title = "Conversion rate by day of peak exposure"
    ch.add_data(Reference(d, min_col=5, min_row=4, max_row=11), titles_from_data=True)
    ch.add_data(Reference(d, min_col=8, min_row=4, max_row=11), titles_from_data=True)
    ch.set_categories(Reference(d, min_col=1, min_row=5, max_row=11))
    color_series(ch.series[0], BLUE_AD)
    color_series(ch.series[1], ORANGE_PSA)
    style_chart(ch, "Conversion rate", "0.0%")
    ws.add_chart(ch, "I8")

    h = wb["By_Hour"]
    ch = LineChart()
    ch.title = "Ad-group conversion rate by hour of peak exposure"
    ch.add_data(Reference(h, min_col=5, min_row=4, max_row=28), titles_from_data=True)
    ch.set_categories(Reference(h, min_col=1, min_row=5, max_row=28))
    color_series(ch.series[0], BLUE_AD, line=True)
    ch.legend = None
    style_chart(ch, "Conversion rate", "0.0%")
    ws.add_chart(ch, "B24")

    b = wb["By_Ads_Bucket"]
    ch = BarChart()
    ch.type, ch.grouping = "col", "clustered"
    ch.title = "Conversion rate by total ads seen"
    ch.add_data(Reference(b, min_col=5, min_row=4, max_row=10), titles_from_data=True)
    ch.add_data(Reference(b, min_col=8, min_row=4, max_row=10), titles_from_data=True)
    ch.set_categories(Reference(b, min_col=1, min_row=5, max_row=10))
    color_series(ch.series[0], BLUE_AD)
    color_series(ch.series[1], ORANGE_PSA)
    style_chart(ch, "Conversion rate", "0%")
    ws.add_chart(ch, "I24")
    ws["B40"] = ("Day, hour and exposure patterns are observational. Only the ad-vs-PSA difference is causal. "
                 "ROI uses assumed CPM and revenue - see Assumptions.")
    ws["B40"].font = F_SUB


def apply_link_colour(wb) -> None:
    """Green text for formulas that pull from another sheet (outside the Dashboard tiles)."""
    for ws in wb.worksheets:
        if ws.title == "Dashboard":
            continue
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("=") and ("!" in c.value or "in_" in c.value):
                    c.font = Font(name=FONT, size=c.font.size or 10, bold=c.font.bold, color="008000")


def set_base_font(wb) -> None:
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if c.value is not None and (c.font is None or c.font.name != FONT):
                    c.font = Font(name=FONT, size=10, bold=c.font.bold if c.font else False,
                                  italic=c.font.italic if c.font else False,
                                  color=c.font.color if c.font else None)


def main() -> None:
    ensure_dirs()
    df = load_clean()
    st = read_json(STATS_JSON)
    n_ad = int((df["test_group"] == "ad").sum())
    wb = Workbook()
    sheet_readme(wb, len(df))
    sheet_assumptions(wb, n_ad)
    sheet_data_sample(wb, df)
    sheet_summary(wb, df, st)
    sheet_by_day(wb, df)
    sheet_by_hour(wb, df)
    sheet_by_bucket(wb, df)
    sheet_roi(wb)
    sheet_dashboard(wb)  # inserted as 2nd sheet
    apply_link_colour(wb)
    set_base_font(wb)
    wb.calculation.fullCalcOnLoad = True
    wb.save(WORKBOOK)
    print(f"[excel] wrote {WORKBOOK.relative_to(WORKBOOK.parents[1])} ({len(wb.sheetnames)} sheets: {', '.join(wb.sheetnames)})")


if __name__ == "__main__":
    main()
