"""Prepare and independently check the two weekly sales review workloads."""

import argparse
from hashlib import sha256
import json
import os
from pathlib import Path
import subprocess

from artifacts import xlsx_rows, xlsx_table_range
from run import OfficeCLI, write_xlsx


WORKLOADS = {
    "one-workbook-two-edits": {
        "branches": ["North", "South"],
        "books": {"week-1.xlsx": [["West", 240], ["North", 125], ["South", 375]]},
    },
    "two-workbooks-six-edits": {
        "branches": ["North", "South", "Central"],
        "books": {
            "week-1.xlsx": [["North", 125], ["South", 375], ["West", 240], ["Central", 290]],
            "week-2.xlsx": [["West", 210], ["Central", 310], ["North", 145], ["South", 405]],
        },
    },
}


def digest(path):
    return sha256(path.read_bytes()).hexdigest()


def prepare(directory, ofrt, officecli):
    directory.mkdir(parents=True, mode=0o700)
    env = {**os.environ, "OFRT_OFFICECLI": str(officecli),
           "OFFICECLI_NO_AUTO_RESIDENT": "1", "OFFICECLI_SKIP_UPDATE": "1"}
    cli = OfficeCLI(officecli, env)
    fixture = {}
    for name, workload in WORKLOADS.items():
        scope = directory / name
        scope.mkdir()
        branches = workload["branches"]
        books = []
        for filename, sales in workload["books"].items():
            path = scope / filename
            rows = [["Branch", "Amount", "Review"], *[[branch, amount, "Pending"] for branch, amount in sales]]
            write_xlsx(cli, path, rows, table="Sales")
            expected = [[branch, amount, "Reviewed" if branch in branches else review] for branch, amount, review in rows]
            cells = [f"/Sheet1/C{number}" for number, row in enumerate(rows, 1) if row[0] in branches]
            assert xlsx_rows(path) == rows
            books.append({"file": filename, "sha256": digest(path), "rows": expected, "cells": cells,
                          "table_range": xlsx_table_range(path, "Sales")})
        recipe = {
            "version": 1, "table": "Sales", "key": "Branch",
            "description": f"Weekly sales sign-off. Mark {', '.join(branches)} Reviewed in the Sales table.",
            "changes": [{"row": branch, "column": "Review", "value": "Reviewed"} for branch in branches],
        }
        recipe_file = scope / "weekly-review.json"
        recipe_file.write_text(json.dumps(recipe, indent=2) + "\n")
        subprocess.run([ofrt, "job", "recipes", "--recipes", scope / "recipes", "import", "weekly-review", recipe_file],
                       env=env, timeout=30, check=True)
        fixture[name] = {"branches": branches, "books": books}
    (directory / "fixture.json").write_text(json.dumps(fixture, indent=2) + "\n")


def check(directory, workload, output):
    books = json.loads((directory / "fixture.json").read_text())[workload]["books"]
    wanted = {book["file"] for book in books}
    actual = {path.name for path in output.glob("*.xlsx")}
    if actual != wanted:
        raise ValueError(f"Expected files {sorted(wanted)}, found {sorted(actual)}")
    receipts = []
    for book in books:
        filename = book["file"]
        path = output / filename
        if digest(directory / workload / filename) != book["sha256"]:
            raise ValueError(f"Source bytes changed for {filename}")
        rows = xlsx_rows(path)
        if rows != book["rows"] or xlsx_table_range(path, "Sales") != book["table_range"]:
            raise ValueError(f"Unexpected workbook contents in {filename}")
        receipts.append({"file": filename, "sha256": digest(path), "rows": rows, "table": book["table_range"]})
    print(json.dumps({"verified": True, "files": receipts}))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    setup = commands.add_parser("prepare")
    setup.add_argument("--fixture", required=True, type=Path)
    setup.add_argument("--ofrt", required=True, type=Path)
    setup.add_argument("--officecli", required=True, type=Path)
    validate = commands.add_parser("check")
    validate.add_argument("--fixture", required=True, type=Path)
    validate.add_argument("--workload", required=True, choices=WORKLOADS)
    validate.add_argument("--output", required=True, type=Path)
    args = parser.parse_args()
    if args.command == "prepare":
        prepare(args.fixture, args.ofrt, args.officecli)
    else:
        check(args.fixture, args.workload, args.output)
