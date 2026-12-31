# Lean Six Sigma Demo

A small pipeline that generates a fake process measurement dataset for a fictional bottling company, validates it, and runs a classic Lean Six Sigma / SPC study on it — writing the input data, control charts, and capability results into a single Excel workbook.

The scenario: a small company's filling line targets 500 g bottles with a customer spec of ±6 g. Every hour a subgroup of bottles is pulled off the line, weighed, and visually inspected. The pipeline turns those measurements into the standard Six Sigma toolkit:

- **X-bar chart** — subgroup means against `X̿ ± A2 × R̄`, to detect shifts in the process center.
- **R chart** — subgroup ranges against `D3 × R̄` and `D4 × R̄`, to detect changes in process variation.
- **p-chart** — daily fraction of visually defective bottles against `p̄ ± 3 × sqrt(p̄(1 − p̄) / n)`.
- **Out-of-control rules** — a point beyond the control limits, or a run of 8 consecutive points on the same side of the center line.
- **Process capability** — `Cp`/`Cpk` using the within-subgroup sigma estimate `R̄ / d2`, and `Pp`/`Ppk` using the overall standard deviation.
- **DPMO and sigma level** — defects per million opportunities (a bottle is defective if it fails the weight spec or visual inspection), converted to a sigma level with the conventional 1.5 σ long-term shift.

To make the demo interesting, the data generator injects a **special cause** on one production day (the filler drifts high and the visual defect rate jumps), so the control charts have real out-of-control points to flag.

## How it works

Three scripts, run in order, each consuming the previous one's output:

1. **`generate_data.py`** — uses [Faker](https://faker.readthedocs.io/) to create a fake dataset of bottle-level measurements (fill weight, visual inspection result, machine, operator, batch) and writes it to `data/process_raw.csv`. A small percentage of rows are deliberately corrupted (negative weights, blanks, a nonsense inspection flag, a duplicate unit id) so the next step has real errors to catch.
2. **`validate_data.py`** — checks every row in `data/process_raw.csv` against the schema in `sixsigma_common.py` (via [pydantic](https://docs.pydantic.dev/)), drops invalid or duplicate rows, and writes:
   - `data/process_validated.csv` — the clean rows
   - `data/validation_report.txt` — what was rejected and why
3. **`analyze_process.py`** — reads `data/process_validated.csv`, computes the X-bar/R charts, p-chart, and capability study, and writes a new `output/spc_analysis.xlsx` workbook with four sheets:
   - **Input Data** — the validated measurements the analysis ran on, with out-of-spec or defective bottles highlighted
   - **X-bar & R** — per-subgroup means, ranges, control limits, and signals, with two live Excel control charts; out-of-control points highlighted
   - **P Chart** — daily defect proportions with variable control limits and a live chart
   - **Capability** — process mean, sigma estimates, Cp/Cpk/Pp/Ppk (color-coded), DPMO, and sigma level

`sixsigma_common.py` holds the shared data model, specification limits, SPC constants table, and file paths used by all three scripts.

The control charts are native Excel line charts (not images), so they stay live and editable after export.

> **Note** — subgroups left incomplete by validation rejections are excluded from the X-bar/R study, since the fixed-n SPC constants assume a constant subgroup size. The p-chart and capability study use every validated measurement.

## Setup

### 1. Get the code

```powershell
git clone <your-repo-url>
cd lean-six-sigma-demo
```

### 2. Create and activate a virtual environment

**Windows (PowerShell):**

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
```

**macOS / Linux:**

```bash
python3 -m venv .venv
source .venv/bin/activate
```

### 3. Install dependencies

```powershell
pip install -r requirements.txt
```

Requires Python 3.10+ (uses `statistics.NormalDist` and PEP 604 type hints — no `scipy`, `numpy`, or `pandas` needed).

## Usage

Run the three scripts in order from the project root, with the virtual environment activated:

```powershell
python generate_data.py --seed 42 --end-date 2026-08-29
python validate_data.py
python analyze_process.py
```

Then open `output/spc_analysis.xlsx`.

### Options

| Script | Flag | Default | Description |
| --- | --- | --- | --- |
| `generate_data.py` | `--days` | `20` | Number of production days to simulate |
| | `--samples-per-day` | `5` | Hourly subgroups pulled per day |
| | `--subgroup-size` | `5` | Bottles measured per subgroup (2–10) |
| | `--drift` | `3.0` | Mean shift in grams injected on one day as a special cause (`0` for a process that stays in control) |
| | `--error-rate` | `0.05` | Fraction of rows to deliberately corrupt (`0` for a perfectly clean dataset) |
| | `--seed` | none | Random seed, for reproducible output |
| | `--end-date` | today | Last production day (`YYYY-MM-DD`) |
| | `--output` | `data/process_raw.csv` | Where to write the raw data |
| `validate_data.py` | `--input` | `data/process_raw.csv` | File to validate |
| | `--output` | `data/process_validated.csv` | Where to write the cleaned data |
| | `--report` | `data/validation_report.txt` | Where to write the rejection report |
| `analyze_process.py` | `--input` | `data/process_validated.csv` | File to analyze |
| | `--output` | `output/spc_analysis.xlsx` | Where to write the results workbook |

Every script can also point at a custom input/output path, so you can, for example, drop in your own real measurement CSV (matching the columns in `sixsigma_common.py`) and run it straight through `validate_data.py` and `analyze_process.py`, skipping `generate_data.py`.

## Project layout

```
lean-six-sigma-demo/
├── sixsigma_common.py      # shared schema + spec limits + SPC constants + file paths
├── generate_data.py        # step 1: fake data generation (with an injected special cause)
├── validate_data.py        # step 2: schema validation / cleaning
├── analyze_process.py      # step 3: X-bar/R, p-chart, Cp/Cpk, DPMO -> Excel
├── requirements.txt
├── data/                   # generated CSVs + validation report (not committed)
└── output/                 # results workbooks (.xlsx committed as sample results)
```

`data/` is gitignored (apart from a `.gitkeep` placeholder) since its contents are reproducible by re-running the scripts — as is `.venv/`, so the virtual environment itself is never pushed to the repo. The Excel workbooks in `output/` **are** committed, so the repo always carries sample results (e.g. [output/spc_analysis.xlsx](./output/spc_analysis.xlsx)).

> **Disclaimer** — This software is provided for educational and demonstration purposes only. See the full [Disclaimer & EULA](./DISCLAIMER.md) for details.
