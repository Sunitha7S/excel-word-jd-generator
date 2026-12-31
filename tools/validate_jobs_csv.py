#!/usr/bin/env python3
"""Check a jobs CSV before it goes into the workbook.

Catches the mistakes that are cheap to find here and annoying to find in
Word: missing columns, blank titles, levels with no config entry, and
category names with no responsibilities under them (or the other way round).

Usage:
    python tools/validate_jobs_csv.py data/demo_jobs.csv data/demo_level_config.csv
"""

import csv
import sys
from pathlib import Path

REQUIRED = ["Job Title", "Department", "Job Level", "Reports To", "Location"]


def read_rows(path):
    with Path(path).open(newline="", encoding="utf-8-sig") as handle:
        return list(csv.DictReader(handle))


def validate(jobs, levels):
    problems = []
    if not jobs:
        return ["jobs file has no data rows"]
    headers = jobs[0].keys()
    for column in REQUIRED:
        if column not in headers:
            problems.append(f"missing column: {column}")
    known_levels = {row["Job Level"].strip() for row in levels if row.get("Job Level")}
    for number, job in enumerate(jobs, start=2):
        title = (job.get("Job Title") or "").strip()
        if not title:
            problems.append(f"row {number}: blank job title")
        level = (job.get("Job Level") or "").strip()
        if known_levels and level not in known_levels:
            problems.append(f"row {number} ({title or '?'}): unknown level '{level}'")
        for index in range(1, 15):
            name = (job.get(f"Category {index} Name") or "").strip()
            body = (job.get(f"Category {index} Responsibilities") or "").strip()
            if name and not body:
                problems.append(f"row {number} ({title}): category {index} has a name but no responsibilities")
            if body and not name:
                problems.append(f"row {number} ({title}): category {index} has responsibilities but no name")
    return problems


def main(argv):
    if len(argv) != 3:
        print(__doc__)
        return 2
    problems = validate(read_rows(argv[1]), read_rows(argv[2]))
    if problems:
        print(f"{len(problems)} problem(s):")
        for problem in problems:
            print(f"  - {problem}")
        return 1
    print("Jobs CSV looks clean.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
