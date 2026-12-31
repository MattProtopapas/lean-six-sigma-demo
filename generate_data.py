"""Generate a fake filling-line measurement dataset with Faker.

Produces a CSV of bottle-level measurements (fill weight, visual inspection
result, machine, operator, batch) that the rest of the pipeline
(validate_data.py, analyze_process.py) consumes.

Two kinds of "problems" are injected on purpose:
  - A special cause: on one production day the filler drifts high and the
    visual defect rate jumps, so the control charts have real out-of-control
    points to flag. Pass --drift 0 for a process that stays in control.
  - Data-quality issues: a small percentage of rows are corrupted (negative
    weights, blanks, a nonsense inspection flag, a duplicate unit id) so
    validate_data.py has real work to do. Pass --error-rate 0 for a
    perfectly clean file.
"""

import argparse
import csv
import os
import random
from datetime import date, timedelta

from faker import Faker

from sixsigma_common import CSV_FIELDS, MACHINES, RAW_DATA_PATH, TARGET_WEIGHT_G

# Standard deviation of the filling process when it is in control (grams).
PROCESS_STD_DEV_G = 2.0

# Chance that a bottle fails visual inspection (caps, labels, leaks).
BASE_DEFECT_PROB = 0.02
DRIFT_DEFECT_PROB = 0.18


def generate_row(
    fake: Faker,
    index: int,
    sample_date: date,
    subgroup: int,
    unit_number: int,
    operators: list[str],
    batch_id: str,
    mean_shift: float,
    defect_prob: float,
) -> dict:
    return {
        "unit_id": f"U-{index:05d}",
        "sample_date": sample_date.isoformat(),
        "subgroup": subgroup,
        "unit_number": unit_number,
        "machine": random.choice(MACHINES),
        "operator": random.choice(operators),
        "batch_id": batch_id,
        "fill_weight_g": round(random.gauss(TARGET_WEIGHT_G + mean_shift, PROCESS_STD_DEV_G), 2),
        "visual_defect": random.random() < defect_prob,
    }


def corrupt_row(row: dict) -> dict:
    """Introduce one realistic data-quality issue into a row, in place."""
    issue = random.choice(
        ["negative_weight", "blank_weight", "blank_operator", "bad_defect_flag", "zero_subgroup"]
    )
    if issue == "negative_weight":
        row["fill_weight_g"] = -abs(row["fill_weight_g"])
    elif issue == "blank_weight":
        row["fill_weight_g"] = ""
    elif issue == "blank_operator":
        row["operator"] = ""
    elif issue == "bad_defect_flag":
        row["visual_defect"] = "maybe"
    elif issue == "zero_subgroup":
        row["subgroup"] = 0
    return row


def generate_dataset(
    days: int,
    samples_per_day: int,
    subgroup_size: int,
    drift: float,
    error_rate: float,
    seed: int | None,
    end_date: date | None = None,
) -> list[dict]:
    if seed is not None:
        random.seed(seed)
        Faker.seed(seed)
    fake = Faker()

    # A small company has a small crew - reuse the same handful of operators.
    operators = [fake.name() for _ in range(5)]

    # The special cause hits about three quarters of the way through the run,
    # so the charts show a stable process first and then a clear signal.
    drift_day = max(1, round(days * 0.75)) if drift else 0

    start_date = (end_date or date.today()) - timedelta(days=days)
    rows: list[dict] = []
    index = 1
    for day in range(1, days + 1):
        sample_date = start_date + timedelta(days=day)
        batch_id = fake.bothify(text="LOT-####")
        mean_shift = drift if day == drift_day else 0.0
        defect_prob = DRIFT_DEFECT_PROB if day == drift_day else BASE_DEFECT_PROB
        for subgroup in range(1, samples_per_day + 1):
            for unit_number in range(1, subgroup_size + 1):
                rows.append(
                    generate_row(
                        fake, index, sample_date, subgroup, unit_number,
                        operators, batch_id, mean_shift, defect_prob,
                    )
                )
                index += 1

    n_errors = round(len(rows) * error_rate)
    for row in random.sample(rows, k=min(n_errors, len(rows))):
        corrupt_row(row)

    # Inject a duplicate unit id to exercise the validator's duplicate check,
    # as long as there's more than one row to work with.
    if error_rate > 0 and len(rows) > 1:
        dup = dict(rows[0])
        dup["unit_id"] = rows[-1]["unit_id"]
        rows.append(dup)  # after the genuine record, so the validator keeps that one and rejects the copy

    return rows


def write_csv(rows: list[dict], path: str) -> None:
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    with open(path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=CSV_FIELDS)
        writer.writeheader()
        writer.writerows(rows)


def main() -> None:
    parser = argparse.ArgumentParser(description="Generate fake filling-line data for the SPC pipeline.")
    parser.add_argument("--days", type=int, default=20, help="Number of production days to simulate (default: 20)")
    parser.add_argument(
        "--samples-per-day", type=int, default=5, help="Hourly subgroups pulled per day (default: 5)"
    )
    parser.add_argument(
        "--subgroup-size", type=int, default=5, help="Bottles measured per subgroup, 2-10 (default: 5)"
    )
    parser.add_argument(
        "--drift",
        type=float,
        default=3.0,
        help="Mean shift in grams injected on one day as a special cause (default: 3.0, use 0 to disable)",
    )
    parser.add_argument(
        "--error-rate",
        type=float,
        default=0.05,
        help="Fraction of rows (0-1) to deliberately corrupt, to exercise validate_data.py (default: 0.05)",
    )
    parser.add_argument("--seed", type=int, default=None, help="Random seed for reproducible output")
    parser.add_argument(
        "--end-date", type=date.fromisoformat, default=None, help="Last production day, YYYY-MM-DD (default: today)"
    )
    parser.add_argument("--output", type=str, default=RAW_DATA_PATH, help="Path to write the raw CSV to")
    args = parser.parse_args()

    if not 2 <= args.subgroup_size <= 10:
        raise SystemExit("--subgroup-size must be between 2 and 10 (the SPC constants table range).")

    rows = generate_dataset(
        args.days, args.samples_per_day, args.subgroup_size, args.drift, args.error_rate, args.seed, args.end_date
    )
    write_csv(rows, args.output)
    print(
        f"Generated {len(rows)} measurements over {args.days} days "
        f"({round(args.error_rate * 100)}% target error rate) -> {args.output}"
    )


if __name__ == "__main__":
    main()
