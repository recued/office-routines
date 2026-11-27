"""Saved-file coverage fixtures and independent checks for the Recued bench."""

from contextlib import closing
from datetime import datetime
import hashlib
import json
import os
from pathlib import Path
import shutil
import subprocess

import openpyxl
from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH
from openpyxl.worksheet.table import Table

import community_fixtures
import run as workflows
import workbook_update


BENCHMARKS = Path(__file__).resolve().parent
COVERAGE = BENCHMARKS / "fixtures/public-office-v2.json"
RECIPE_DIR = "inputs/stock-review"
REVIEW_DATE = datetime(2026, 3, 1)
REVIEW_TABLE = "ReviewQueue"
REVIEW_HEADERS = ["SKU", "Reviewed", "Review date", "Note", "Owner"]
REVIEW_ROWS = {
    "0017": ["0017", False, datetime(2025, 12, 1), "Review soon", "North owner"],
    "0024": ["0024", True, datetime(2025, 12, 2), "Superseded", "South owner"],
    "ARCHIVE": ["ARCHIVE", False, datetime(2025, 11, 1), "Preserve", "Records team"],
}
RECIPES = {
    "release-stock-review": {
        "version": 1, "table": REVIEW_TABLE, "key": "SKU", "date_system": 1900,
        "changes": [
            {"row": "0017", "column": "Reviewed", "value": True},
            {"row": "0017", "column": "Review date", "value": 46082},
            {"row": "0024", "column": "Note", "value": None},
        ],
    },
    "set-owner-note": {
        "version": 1, "table": REVIEW_TABLE, "key": "SKU",
        "changes": [{"row": "0017", "column": "Note", "parameter": "note"}],
    },
}


def read_json(path):
    return json.loads(path.read_text(encoding="utf-8"))


def write_review_book(path, keys, *, reordered=False, formula=False, epoch=WINDOWS_EPOCH):
    indexes = [4, 3, 2, 1, 0] if reordered else list(range(len(REVIEW_HEADERS)))
    with closing(openpyxl.Workbook()) as book:
        book.epoch = epoch
        sheet = book.active
        sheet.title = "Stock check"
        sheet.append([REVIEW_HEADERS[index] for index in indexes])
        for key in keys:
            sheet.append([REVIEW_ROWS[key][index] for index in indexes])
            sheet.cell(sheet.max_row, 3).number_format = "yyyy-mm-dd"
        sheet.add_table(Table(displayName=REVIEW_TABLE, ref=f"A1:E{sheet.max_row}"))
        if formula:
            sheet["B2"] = "=1=2"
        sheet["A8"] = "Keep the existing footnote"
        sheet["B8"] = "=SUM(3,4)"
        book.save(path)


def prepare_recipes(root):
    library = root / "recipes"
    library.mkdir()
    for name, recipe in RECIPES.items():
        (library / f"{name}.json").write_text(json.dumps(recipe) + "\n", encoding="utf-8")
    inputs = root / RECIPE_DIR
    inputs.mkdir()
    keys = list(REVIEW_ROWS)
    write_review_book(inputs / "North.xlsx", keys)
    write_review_book(inputs / "South reordered.xlsx", keys[::-1], reordered=True)
    write_review_book(inputs / "Missing item.xlsx", ["0017", "ARCHIVE"])
    write_review_book(inputs / "Duplicate item.xlsx", ["0017", "0024", "0017"])
    write_review_book(inputs / "Formula cell.xlsx", keys, formula=True)
    write_review_book(inputs / "Alternate date system.xlsx", keys, epoch=MAC_EPOCH)


def prepare_coverage(root, suite, officecli):
    coverage = read_json(COVERAGE)
    backend = Path(officecli).resolve()
    suite["fixture_officecli"] = {
        "version": subprocess.check_output([backend, "--version"], text=True, timeout=15).strip(),
        "sha256": hashlib.sha256(backend.read_bytes()).hexdigest(),
    }
    cli = workflows.OfficeCLI(str(backend), {**os.environ, "OFFICECLI_NO_AUTO_RESIDENT": "1"})
    references = root / "references"
    references.mkdir()
    shutil.copyfile(workflows.FIXTURE, references / "workflows.json")
    shutil.copyfile(workbook_update.FIXTURE, references / "stock-report.json")
    workflow_fixtures = read_json(references / "workflows.json")
    stock_fixtures = read_json(references / "stock-report.json")
    prepare_recipes(root)

    public_choices = list(suite["jobs"])
    for case in suite["cases"]:
        case["choices"] = public_choices
    suite["version"] = coverage["version"]
    suite["jobs"].update(coverage["jobs"])
    suite["recipes"] = coverage["recipes"]
    for name in coverage["jobs"]:
        shutil.copyfile(BENCHMARKS / "jobs" / f"{name}.json", root / "jobs" / f"{name}.json")
    for case in coverage["cases"]:
        if "recipe" in case:
            case["inputs"] = RECIPE_DIR
            continue
        case["inputs"] = f"inputs/{case['id']}"
        case["choices"] = list(coverage["jobs"])
        inputs = root / case["inputs"]
        task, variant = case["job"], case["variant"]
        if task == "update-workbook":
            workbook_update.prepare(cli, inputs, stock_fixtures[variant])
        elif task == "inspection-photos":
            inputs.mkdir()
            community_fixtures.prepare_inspections(cli, inputs, variant == "replacement-photo")
            if variant == "missing-photo":
                index = inputs / "inspections.csv"
                rows = workflows.csv_records(index)
                rows[-1]["photo"] = "photos/missing.png"
                fields = ("id", "finding", "photo")
                workflows.write_csv(index, fields, [tuple(row[field] for field in fields) for row in rows])
        elif task == "refresh-report":
            community_fixtures.prepare_chart(cli, inputs, workflow_fixtures[task][variant])
            (inputs.parent / "embedded.xlsx").unlink()
        else:
            workflows.prepare(cli, task, workflow_fixtures[task][variant], inputs)
    suite["cases"].extend(coverage["cases"])


def check_recipe(entry, inputs, output):
    if {p.name for p in output.iterdir()} != set(entry["files"]):
        raise ValueError("replay did not produce exactly one copy per requested file")
    expected = {
        "North.xlsx": {"B2": True, "C2": REVIEW_DATE, "D3": None},
        "South reordered.xlsx": {"D4": True, "C4": REVIEW_DATE, "B3": None},
    }
    if entry["recipe"] == "set-owner-note":
        expected = {"North.xlsx": {"D2": "00105"}}
    for name in entry["files"]:
        with closing(openpyxl.load_workbook(inputs / name)) as source, closing(openpyxl.load_workbook(output / name)) as saved:
            workflows.equal("worksheet names", saved.sheetnames, source.sheetnames)
            workflows.equal("date system", saved.epoch, source.epoch)
            before, after = source.active, saved.active
            workflows.equal("table bounds", after.tables[REVIEW_TABLE].ref, before.tables[REVIEW_TABLE].ref)
            workflows.equal("used range", after.calculate_dimension(), before.calculate_dimension())
            for row in before:
                for cell in row:
                    actual = after[cell.coordinate]
                    want = expected[name].get(cell.coordinate, cell.value)
                    workflows.equal(f"{name} {cell.coordinate} type and value", (type(actual.value), actual.value), (type(want), want))
                    workflows.equal(f"{name} {cell.coordinate} number format", actual.number_format, cell.number_format)


def check_coverage(root, entry, output):
    if entry.get("reject") or entry.get("preview") or entry.get("route") == "live":
        if output.exists() or output.is_symlink():
            raise ValueError("this case requires the output path to remain absent")
        return
    inputs = root / entry["inputs"]
    if "recipe" in entry:
        check_recipe(entry, inputs, output)
        return
    task, variant = entry["job"], entry["variant"]
    if task == "update-workbook":
        workbook_update.check(output / workbook_update.NAME, inputs / "stock-template.xlsx",
                              read_json(root / "references/stock-report.json")[variant])
    elif task == "inspection-photos":
        community_fixtures.check_inspections(inputs, output)
    else:
        fixture = read_json(root / "references/workflows.json")[task][variant]
        workflows.check(task, fixture, inputs, output)
        if task == "refresh-report":
            community_fixtures.check_chart(output, fixture)
