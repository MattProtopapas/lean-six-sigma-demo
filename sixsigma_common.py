"""Shared constants and data model for the lean six sigma demo.

Used by generate_data.py, validate_data.py, and analyze_process.py so all
three scripts agree on what a valid process measurement looks like.

The demo models a small bottling company's filling line: every hour a
subgroup of consecutive bottles is pulled off the line, weighed, and
visually inspected. Those measurements feed the classic Six Sigma toolkit -
X-bar/R control charts, a p-chart, and a process capability study.
"""

from datetime import date

from pydantic import BaseModel, Field

MACHINES = ["Filler-1", "Filler-2", "Filler-3"]

# Filling process specification (grams). The line targets 500 g bottles and
# the customer contract allows +/- 6 g.
TARGET_WEIGHT_G = 500.0
LSL_G = 494.0
USL_G = 506.0

RAW_DATA_PATH = "data/process_raw.csv"
VALIDATED_DATA_PATH = "data/process_validated.csv"
VALIDATION_REPORT_PATH = "data/validation_report.txt"
OUTPUT_WORKBOOK_PATH = "output/spc_analysis.xlsx"

CSV_FIELDS = [
    "unit_id",
    "sample_date",
    "subgroup",
    "unit_number",
    "machine",
    "operator",
    "batch_id",
    "fill_weight_g",
    "visual_defect",
]

# Standard SPC control chart constants, indexed by subgroup size n.
# Columns: A2 (X-bar limits), d2 (sigma estimate), D3/D4 (R chart limits).
# Source: any SPC reference table, e.g. the ASQ / Montgomery tables.
SPC_CONSTANTS: dict[int, dict[str, float]] = {
    2: {"A2": 1.880, "d2": 1.128, "D3": 0.0, "D4": 3.267},
    3: {"A2": 1.023, "d2": 1.693, "D3": 0.0, "D4": 2.574},
    4: {"A2": 0.729, "d2": 2.059, "D3": 0.0, "D4": 2.282},
    5: {"A2": 0.577, "d2": 2.326, "D3": 0.0, "D4": 2.114},
    6: {"A2": 0.483, "d2": 2.534, "D3": 0.0, "D4": 2.004},
    7: {"A2": 0.419, "d2": 2.704, "D3": 0.076, "D4": 1.924},
    8: {"A2": 0.373, "d2": 2.847, "D3": 0.136, "D4": 1.864},
    9: {"A2": 0.337, "d2": 2.970, "D3": 0.184, "D4": 1.816},
    10: {"A2": 0.308, "d2": 3.078, "D3": 0.223, "D4": 1.777},
}


class ProcessMeasurement(BaseModel):
    """One bottle pulled off the line: its weight and visual inspection result."""

    unit_id: str = Field(min_length=1)
    sample_date: date
    subgroup: int = Field(ge=1)
    unit_number: int = Field(ge=1)
    machine: str = Field(min_length=1)
    operator: str = Field(min_length=1)
    batch_id: str = Field(min_length=1)
    fill_weight_g: float = Field(gt=0, lt=1000)
    visual_defect: bool

    class Config:
        extra = "ignore"
