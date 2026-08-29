"""Run a Lean Six Sigma control chart study on the validated measurement CSV.

Reads the output of validate_data.py, groups the bottle measurements into
their rational subgroups, and computes the classic SPC toolkit:

  - X-bar chart - subgroup means against X-double-bar +/- A2 * R-bar
  - R chart - subgroup ranges against D3/D4 * R-bar
  - p-chart - daily fraction of visually defective bottles against
    p-bar +/- 3 * sqrt(p-bar * (1 - p-bar) / n)
  - Process capability - Cp/Cpk (within, sigma = R-bar / d2),
    Pp/Ppk (overall), DPMO, and the sigma level (with the conventional
    1.5 sigma long-term shift)

Out-of-control points are flagged with two rules: a point beyond the
control limits, and a run of 8 consecutive points on the same side of the
center line. Everything is written to a single Excel workbook with native
Excel line charts, so the control charts stay live and editable.

Subgroups left incomplete by validation rejections are excluded from the
X-bar/R study (the constants assume a fixed subgroup size); the p-chart and
overall statistics use every validated measurement.
"""

import argparse
import csv
import math
import os
import statistics
from statistics import NormalDist

from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.chart.marker import Marker
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from sixsigma_common import (
    CSV_FIELDS,
    LSL_G,
    OUTPUT_WORKBOOK_PATH,
    SPC_CONSTANTS,
    TARGET_WEIGHT_G,
    USL_G,
    VALIDATED_DATA_PATH,
    ProcessMeasurement,
)

HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(bold=True, color="FFFFFF")
SIGNAL_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
GOOD_FILL = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
WARN_FILL = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")

RUN_LENGTH = 8  # consecutive points on one side of the center line


# ---------------------------------------------------------------------------
# Statistics
# ---------------------------------------------------------------------------

def read_measurements(path: str) -> list[ProcessMeasurement]:
    with open(path, newline="", encoding="utf-8") as f:
        return [ProcessMeasurement(**row) for row in csv.DictReader(f)]


def build_subgroups(measurements: list[ProcessMeasurement]) -> tuple[list[dict], int]:
    """Group measurements by (date, subgroup number), keeping only complete subgroups.

    Returns the subgroups in time order plus the count of excluded (incomplete)
    subgroups. "Complete" means the most common subgroup size in the data, so
    the fixed-n SPC constants apply.
    """
    grouped: dict[tuple, list[float]] = {}
    for m in sorted(measurements, key=lambda m: (m.sample_date, m.subgroup, m.unit_number)):
        grouped.setdefault((m.sample_date, m.subgroup), []).append(m.fill_weight_g)

    modal_size = statistics.mode(len(v) for v in grouped.values())
    if modal_size not in SPC_CONSTANTS:
        raise SystemExit(f"Subgroup size {modal_size} is outside the SPC constants table (2-10).")

    subgroups = [
        {
            "label": f"{sample_date.strftime('%m-%d')} #{subgroup}",
            "date": sample_date,
            "subgroup": subgroup,
            "values": values,
            "mean": statistics.fmean(values),
            "range": max(values) - min(values),
        }
        for (sample_date, subgroup), values in grouped.items()
        if len(values) == modal_size
    ]
    excluded = len(grouped) - len(subgroups)
    return subgroups, excluded


def run_rule_signals(values: list[float], center: float) -> set[int]:
    """Indices belonging to any run of RUN_LENGTH+ consecutive points on one side of center."""
    flagged: set[int] = set()
    streak: list[int] = []
    side = 0
    for i, v in enumerate(values):
        this_side = 1 if v > center else -1 if v < center else 0
        if this_side != 0 and this_side == side:
            streak.append(i)
        else:
            streak = [i] if this_side != 0 else []
            side = this_side
        if this_side != 0 and len(streak) >= RUN_LENGTH:
            flagged.update(streak)
    return flagged


def control_limits(subgroups: list[dict]) -> dict:
    """X-bar and R chart center lines, limits, and per-point signals."""
    n = len(subgroups[0]["values"])
    consts = SPC_CONSTANTS[n]
    means = [s["mean"] for s in subgroups]
    ranges = [s["range"] for s in subgroups]

    grand_mean = statistics.fmean(means)
    r_bar = statistics.fmean(ranges)

    xbar_ucl = grand_mean + consts["A2"] * r_bar
    xbar_lcl = grand_mean - consts["A2"] * r_bar
    r_ucl = consts["D4"] * r_bar
    r_lcl = consts["D3"] * r_bar

    xbar_runs = run_rule_signals(means, grand_mean)
    r_runs = run_rule_signals(ranges, r_bar)

    def signal(value: float, ucl: float, lcl: float, i: int, runs: set[int]) -> str:
        if value > ucl or value < lcl:
            return "beyond limits"
        if i in runs:
            return f"run of {RUN_LENGTH}"
        return ""

    for i, s in enumerate(subgroups):
        s["xbar_signal"] = signal(s["mean"], xbar_ucl, xbar_lcl, i, xbar_runs)
        s["r_signal"] = signal(s["range"], r_ucl, r_lcl, i, r_runs)

    return {
        "n": n,
        "grand_mean": grand_mean,
        "r_bar": r_bar,
        "xbar_ucl": xbar_ucl,
        "xbar_lcl": xbar_lcl,
        "r_ucl": r_ucl,
        "r_lcl": r_lcl,
        "sigma_within": r_bar / consts["d2"],
    }


def daily_defect_stats(measurements: list[ProcessMeasurement]) -> list[dict]:
    """p-chart data: per production day, the fraction of visually defective bottles."""
    grouped: dict = {}
    for m in measurements:
        day = grouped.setdefault(m.sample_date, {"inspected": 0, "defective": 0})
        day["inspected"] += 1
        day["defective"] += m.visual_defect

    total_inspected = sum(d["inspected"] for d in grouped.values())
    total_defective = sum(d["defective"] for d in grouped.values())
    p_bar = total_defective / total_inspected if total_inspected else 0.0

    days = []
    for sample_date in sorted(grouped):
        d = grouped[sample_date]
        margin = 3 * math.sqrt(p_bar * (1 - p_bar) / d["inspected"]) if d["inspected"] else 0.0
        proportion = d["defective"] / d["inspected"] if d["inspected"] else 0.0
        ucl = p_bar + margin
        lcl = max(0.0, p_bar - margin)
        days.append(
            {
                "date": sample_date,
                "inspected": d["inspected"],
                "defective": d["defective"],
                "proportion": proportion,
                "p_bar": p_bar,
                "ucl": ucl,
                "lcl": lcl,
                "signal": "beyond limits" if proportion > ucl or proportion < lcl else "",
            }
        )
    return days


def capability_study(measurements: list[ProcessMeasurement], limits: dict) -> dict:
    """Cp/Cpk (within-subgroup sigma), Pp/Ppk (overall sigma), DPMO, sigma level."""
    weights = [m.fill_weight_g for m in measurements]
    mean = statistics.fmean(weights)
    sigma_within = limits["sigma_within"]
    sigma_overall = statistics.stdev(weights)

    def cp_pair(sigma: float) -> tuple[float, float]:
        cp = (USL_G - LSL_G) / (6 * sigma)
        cpk = min(USL_G - mean, mean - LSL_G) / (3 * sigma)
        return cp, cpk

    cp, cpk = cp_pair(sigma_within)
    pp, ppk = cp_pair(sigma_overall)

    out_of_spec = sum(1 for w in weights if w < LSL_G or w > USL_G)
    visual_defects = sum(1 for m in measurements if m.visual_defect)
    # A bottle counts as defective if it fails either check; the demo treats
    # each bottle as a single defect opportunity.
    defective = sum(1 for m in measurements if m.visual_defect or not LSL_G <= m.fill_weight_g <= USL_G)
    dpmo = defective / len(measurements) * 1_000_000

    p_defective = defective / len(measurements)
    if p_defective <= 0:
        sigma_level = 6.0  # zero observed defects: capped for display
    elif p_defective >= 1:
        sigma_level = 0.0
    else:
        sigma_level = NormalDist().inv_cdf(1 - p_defective) + 1.5

    return {
        "units": len(measurements),
        "mean": mean,
        "sigma_within": sigma_within,
        "sigma_overall": sigma_overall,
        "cp": cp,
        "cpk": cpk,
        "pp": pp,
        "ppk": ppk,
        "out_of_spec": out_of_spec,
        "visual_defects": visual_defects,
        "defective": defective,
        "dpmo": dpmo,
        "sigma_level": sigma_level,
    }


# ---------------------------------------------------------------------------
# Excel export
# ---------------------------------------------------------------------------

def write_header(ws, headers: list[str]) -> None:
    ws.append(headers)
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")
    ws.freeze_panes = "A2"


def autosize_columns(ws) -> None:
    for col_idx in range(1, ws.max_column + 1):
        letter = get_column_letter(col_idx)
        width = max(len(str(cell.value)) for cell in ws[letter] if cell.value is not None)
        ws.column_dimensions[letter].width = min(width + 3, 40)


def make_control_chart(ws, title: str, y_title: str, value_cols: list[int], last_row: int) -> LineChart:
    """Build a control chart: measured statistic + CL/UCL/LCL as line series.

    value_cols lists the 1-based columns in order: statistic, CL, UCL, LCL.
    """
    chart = LineChart()
    chart.title = title
    chart.y_axis.title = y_title
    chart.x_axis.title = "Subgroup"
    chart.width = 26
    chart.height = 10

    for col in value_cols:
        chart.add_data(Reference(ws, min_col=col, min_row=1, max_row=last_row), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=last_row))

    stat, cl, ucl, lcl = chart.series
    stat.graphicalProperties.line.solidFill = "1F4E78"
    stat.marker = Marker(symbol="circle", size=6)
    cl.graphicalProperties.line.solidFill = "375623"
    cl.graphicalProperties.line.dashStyle = "dash"
    for series in (ucl, lcl):
        series.graphicalProperties.line.solidFill = "C00000"
        series.graphicalProperties.line.dashStyle = "dash"
    for series in (cl, ucl, lcl):
        series.marker = Marker(symbol="none")

    return chart


def add_input_sheet(wb: Workbook, measurements: list[ProcessMeasurement]) -> None:
    ws = wb.active
    ws.title = "Input Data"
    write_header(ws, CSV_FIELDS)
    for m in measurements:
        ws.append(
            [
                m.unit_id, m.sample_date.isoformat(), m.subgroup, m.unit_number,
                m.machine, m.operator, m.batch_id, m.fill_weight_g, m.visual_defect,
            ]
        )
        if not LSL_G <= m.fill_weight_g <= USL_G or m.visual_defect:
            ws.cell(row=ws.max_row, column=8).fill = SIGNAL_FILL
    autosize_columns(ws)


def add_xbar_r_sheet(wb: Workbook, subgroups: list[dict], limits: dict) -> None:
    ws = wb.create_sheet("X-bar & R")
    write_header(
        ws,
        [
            "Subgroup", "Date", "Sample", "n", "Mean", "Range",
            "Mean CL", "Mean UCL", "Mean LCL", "Range CL", "Range UCL", "Range LCL",
            "Mean signal", "Range signal",
        ],
    )
    for s in subgroups:
        ws.append(
            [
                s["label"], s["date"].isoformat(), s["subgroup"], len(s["values"]),
                round(s["mean"], 3), round(s["range"], 3),
                round(limits["grand_mean"], 3), round(limits["xbar_ucl"], 3), round(limits["xbar_lcl"], 3),
                round(limits["r_bar"], 3), round(limits["r_ucl"], 3), round(limits["r_lcl"], 3),
                s["xbar_signal"], s["r_signal"],
            ]
        )
        if s["xbar_signal"]:
            ws.cell(row=ws.max_row, column=5).fill = SIGNAL_FILL
            ws.cell(row=ws.max_row, column=13).fill = SIGNAL_FILL
        if s["r_signal"]:
            ws.cell(row=ws.max_row, column=6).fill = SIGNAL_FILL
            ws.cell(row=ws.max_row, column=14).fill = SIGNAL_FILL
    autosize_columns(ws)

    last_row = len(subgroups) + 1
    ws.add_chart(
        make_control_chart(ws, "X-bar chart (subgroup means)", "Fill weight (g)", [5, 7, 8, 9], last_row),
        "P2",
    )
    ws.add_chart(
        make_control_chart(ws, "R chart (subgroup ranges)", "Range (g)", [6, 10, 11, 12], last_row),
        "P24",
    )


def add_p_chart_sheet(wb: Workbook, days: list[dict]) -> None:
    ws = wb.create_sheet("P Chart")
    write_header(ws, ["Date", "Inspected", "Defective", "Proportion", "CL", "UCL", "LCL", "Signal"])
    for d in days:
        ws.append(
            [
                d["date"].isoformat(), d["inspected"], d["defective"],
                round(d["proportion"], 4), round(d["p_bar"], 4), round(d["ucl"], 4), round(d["lcl"], 4),
                d["signal"],
            ]
        )
        for col in (4, 5, 6, 7):
            ws.cell(row=ws.max_row, column=col).number_format = "0.0%"
        if d["signal"]:
            ws.cell(row=ws.max_row, column=4).fill = SIGNAL_FILL
            ws.cell(row=ws.max_row, column=8).fill = SIGNAL_FILL
    autosize_columns(ws)

    chart = make_control_chart(
        ws, "p-chart (daily fraction of visual defects)", "Proportion defective", [4, 5, 6, 7], len(days) + 1
    )
    chart.x_axis.title = "Production day"
    ws.add_chart(chart, "J2")


def add_capability_sheet(wb: Workbook, capability: dict, limits: dict, excluded_subgroups: int) -> None:
    ws = wb.create_sheet("Capability")
    write_header(ws, ["Metric", "Value", "Notes"])

    def cpk_fill(value: float) -> PatternFill:
        return GOOD_FILL if value >= 1.33 else WARN_FILL if value >= 1.0 else SIGNAL_FILL

    rows = [
        ("Measurements analyzed", capability["units"], "validated bottles"),
        ("Subgroup size (n)", limits["n"], f"{excluded_subgroups} incomplete subgroup(s) excluded from X-bar/R"),
        ("Target weight (g)", TARGET_WEIGHT_G, ""),
        ("LSL / USL (g)", f"{LSL_G} / {USL_G}", "customer specification"),
        ("Process mean (g)", round(capability["mean"], 3), ""),
        ("Sigma within (g)", round(capability["sigma_within"], 4), "R-bar / d2"),
        ("Sigma overall (g)", round(capability["sigma_overall"], 4), "sample standard deviation"),
        ("Cp", round(capability["cp"], 3), "(USL - LSL) / (6 x sigma within)"),
        ("Cpk", round(capability["cpk"], 3), "min(USL - mean, mean - LSL) / (3 x sigma within)"),
        ("Pp", round(capability["pp"], 3), "(USL - LSL) / (6 x sigma overall)"),
        ("Ppk", round(capability["ppk"], 3), "min(USL - mean, mean - LSL) / (3 x sigma overall)"),
        ("Out-of-spec bottles", capability["out_of_spec"],
         f"{capability['out_of_spec'] / capability['units']:.2%} of measurements"),
        ("Visual defects", capability["visual_defects"], ""),
        ("Defective units", capability["defective"], "failed weight spec or visual inspection"),
        ("DPMO", round(capability["dpmo"]), "one defect opportunity per bottle"),
        ("Sigma level", round(capability["sigma_level"], 2), "includes the conventional 1.5 sigma shift"),
    ]
    for metric, value, notes in rows:
        ws.append([metric, value, notes])
        if metric in ("Cpk", "Ppk"):
            ws.cell(row=ws.max_row, column=2).fill = cpk_fill(float(value))
    autosize_columns(ws)


def write_workbook(
    path: str,
    measurements: list[ProcessMeasurement],
    subgroups: list[dict],
    limits: dict,
    days: list[dict],
    capability: dict,
    excluded_subgroups: int,
) -> None:
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    wb = Workbook()
    add_input_sheet(wb, measurements)
    add_xbar_r_sheet(wb, subgroups, limits)
    add_p_chart_sheet(wb, days)
    add_capability_sheet(wb, capability, limits, excluded_subgroups)
    wb.save(path)


def main() -> None:
    parser = argparse.ArgumentParser(description="Run the SPC / capability analysis and export to Excel.")
    parser.add_argument("--input", type=str, default=VALIDATED_DATA_PATH, help="Path to the validated CSV")
    parser.add_argument(
        "--output", type=str, default=OUTPUT_WORKBOOK_PATH, help="Path to write the results workbook to"
    )
    args = parser.parse_args()

    measurements = read_measurements(args.input)
    if not measurements:
        raise SystemExit("Input file has no measurements; run generate_data.py and validate_data.py first.")

    subgroups, excluded = build_subgroups(measurements)
    if len(subgroups) < 2:
        raise SystemExit("Need at least two complete subgroups to build control charts.")

    limits = control_limits(subgroups)
    days = daily_defect_stats(measurements)
    capability = capability_study(measurements, limits)

    write_workbook(args.output, measurements, subgroups, limits, days, capability, excluded)

    xbar_ooc = sum(1 for s in subgroups if s["xbar_signal"])
    r_ooc = sum(1 for s in subgroups if s["r_signal"])
    p_ooc = sum(1 for d in days if d["signal"])
    print(f"Analyzed {len(measurements)} measurements in {len(subgroups)} subgroups of {limits['n']}"
          + (f" ({excluded} incomplete subgroup(s) excluded)" if excluded else ""))
    print(f"Out-of-control signals: X-bar {xbar_ooc}, R {r_ooc}, p-chart {p_ooc}")
    print(f"Cpk = {capability['cpk']:.2f}, DPMO = {capability['dpmo']:.0f}, "
          f"sigma level = {capability['sigma_level']:.2f}")
    print(f"Workbook -> {args.output}")


if __name__ == "__main__":
    main()
