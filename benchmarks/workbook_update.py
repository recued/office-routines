#!/usr/bin/env python3
"""Compare updating a named Excel table in a saved workbook on both routes."""

import argparse
from decimal import Decimal
import hashlib
import json
import os
from pathlib import Path
import platform
import shutil
import subprocess
import tempfile
import time
from zipfile import ZipFile

from artifacts import NS, texts, xlsx_sheet, xlsx_table_range, xml
from rss import PeakRSS
from run import CASES, OfficeCLI, add, csv_records, edit, equal, executable, hashes, write_csv


ROOT = Path(__file__).resolve().parent
FIXTURE = ROOT / "fixtures/workbook-update-v1.json"
JOB = ROOT / "jobs/update-workbook.json"
FIELDS = ("Stock", "Cost", "Active", "Note")
INPUT_FIELDS = ("stock", "amount", "active", "note")
BEFORE = (75, "0.99", True, "Old estimate")
TABLE = "StockReport"
NAME = "stock-report.xlsx"


def column(start, offset):
    return chr(ord(start) + offset)


def prepare(cli, directory, case):
    updates = directory / "updates"
    updates.mkdir(parents=True)
    for number, rows in enumerate(case["incoming"], 1):
        write_csv(updates / f"{number:02d}.csv", ("key", *INPUT_FIELDS), rows)
    book = directory / "stock-template.xlsx"
    cli.run("create", book)
    start, row = case["origin"]
    headers = case["headers"]
    tasks = [edit(f"/Sheet1/{column(start, i)}{row}", value=field) for i, field in enumerate(headers)]
    for number, item in enumerate(case["items"], row + 1):
        initial = {"Item": item, "Owner": f"Keep {item}", **dict(zip(FIELDS, BEFORE))}
        for i, field in enumerate(headers):
            props = cell_edit(field, initial[field])
            if field == "Cost":
                props["numberformat"] = "0.00"
            tasks.append(edit(f"/Sheet1/{column(start, i)}{number}", **props))
    last_cell = f"{column(start, len(headers) - 1)}{row + len(case['items'])}"
    tasks.append(add("/Sheet1", "table", name=TABLE, range=f"{start}{row}:{last_cell}"))
    tasks.extend([edit("/Sheet1/A12", formula="1+2"), edit("/Sheet1/B12", value="Outside the report")])
    cli.batch(book, tasks)


def cell_edit(field, value):
    if value is None:
        return {"clear": True}
    if field == "Active":
        return {"type": "boolean", "value": str(value).lower()}
    kind = "string"
    if field == "Stock" or field == "Cost" and abs(Decimal(value) * 100) <= 999_999_999_999_999:
        kind = "number"
    return {"type": kind, "value": str(value)}


def reference(cli, inputs, output):
    items = {}
    for source in sorted((inputs / "updates").glob("*.csv")):
        items.update({row["key"]: row for row in csv_records(source)})
    book = inputs / "stock-template.xlsx"
    region = xlsx_table_range(book, TABLE)
    first_row = int(region.split(":", 1)[0].lstrip("ABCDEFGHIJKLMNOPQRSTUVWXYZ"))
    response = json.loads(cli.run("get", book, "/Sheet1/" + region, "--json"))
    cells = response["data"]["results"][0]["children"]
    values = {cell["path"].rsplit("/", 1)[1]: cell["text"] for cell in cells}
    headers = {value: address.rstrip("0123456789") for address, value in values.items()
               if int(address.lstrip("ABCDEFGHIJKLMNOPQRSTUVWXYZ")) == first_row}
    item_column = headers["Item"]
    rows = {value: int(address[len(item_column):]) for address, value in values.items()
            if address.rstrip("0123456789") == item_column and address != f"{item_column}{first_row}"}
    tasks = []
    for key, item in items.items():
        for field, source in zip(FIELDS, INPUT_FIELDS):
            value = item[source] or None
            tasks.append(edit(f"/Sheet1/{headers[field]}{rows[key]}", **cell_edit(field, value)))
    output.mkdir()
    shutil.copyfile(book, output / NAME)
    cli.batch(output / NAME, tasks)


def saved_cells(path):
    with ZipFile(path) as package:
        shared = []
        if "xl/sharedStrings.xml" in package.namelist():
            shared = [texts(node, ".//s:t") for node in xml(package, "xl/sharedStrings.xml")]
        sheet = xml(package, xlsx_sheet(package, "Sheet1"))
        values = {}
        for cell in sheet.findall("s:sheetData/s:row/s:c", NS):
            kind = cell.get("t", "n")
            value = cell.findtext("s:v", namespaces=NS)
            if kind == "s":
                kind, value = "text", shared[int(value)]
            elif kind == "inlineStr":
                kind, value = "text", texts(cell, ".//s:t")
            elif kind == "str":
                kind = "text"
            elif kind == "b":
                value = value == "1"
            elif kind == "n" and value is not None:
                value = Decimal(value)
            values[cell.get("r")] = (value, kind, cell.get("s", "0"), cell.findtext("s:f", namespaces=NS))
        return values


def check(saved, template, case):
    equal("table position", xlsx_table_range(saved, TABLE), xlsx_table_range(template, TABLE))
    actual, original = saved_cells(saved), saved_cells(template)
    start, header_row = case["origin"]
    changed = set()
    for row, key in enumerate(case["items"], header_row + 1):
        if key not in case["updated"]:
            continue
        for field, wanted in zip(FIELDS, case["updated"][key]):
            address = column(start, case["headers"].index(field)) + str(row)
            value, kind, style, formula = actual.get(address, (None, "n", "0", None))
            if wanted is None:
                equal(address, value, None)
            elif field == "Cost" and wanted == "92233720368547758.07":
                equal(address, (value, kind), (wanted, "text"))
            elif field == "Cost":
                equal(address, (value, kind), (Decimal(wanted), "n"))
            else:
                equal(address, (value, kind), (wanted, {"Stock": "n", "Active": "b", "Note": "text"}[field]))
            equal(f"{address} style and formula", (style, formula), (original[address][2], None))
            changed.add(address)
    equal("unchanged workbook cells", {k: v for k, v in actual.items() if k not in changed},
          {k: v for k, v in original.items() if k not in changed})


def run(args):
    backend, candidate = executable(args.officecli), executable(args.officerelay)
    env = dict(os.environ, OFFICERELAY_OFFICECLI=backend, OFFICECLI_NO_AUTO_RESIDENT="1")
    fixture = json.loads(FIXTURE.read_text(encoding="utf-8"))
    receipt = {"host": platform.platform(), "fixture_sha256": hashlib.sha256(FIXTURE.read_bytes()).hexdigest(),
               "job_sha256": hashlib.sha256(JOB.read_bytes()).hexdigest(),
               "officecli_sha256": hashlib.sha256(Path(backend).read_bytes()).hexdigest(),
               "officerelay_sha256": hashlib.sha256(Path(candidate).read_bytes()).hexdigest(),
               "officecli_version": subprocess.check_output([backend, "--version"], text=True).strip(), "attempts": []}
    with tempfile.TemporaryDirectory(prefix="officerelay-saved-table-") as directory:
        root = Path(directory)
        for name in CASES:
            case = fixture[name]
            inputs = root / name / "inputs"
            cli = OfficeCLI(backend, env)
            start = time.perf_counter()
            prepare(cli, inputs, case)
            setup_ms, setup_calls = 1000 * (time.perf_counter() - start), cli.calls
            before = hashes(inputs)
            for lane in ("officecli", "officerelay"):
                output = inputs.parent / lane
                calls = cli.calls
                entry = {"case": name, "lane": lane, "setup_ms": setup_ms, "setup_calls": setup_calls, "passed": False}
                try:
                    with PeakRSS() as memory:
                        start = time.perf_counter()
                        if lane == "officecli":
                            reference(cli, inputs, output)
                            entry["officecli_calls"] = cli.calls - calls
                        else:
                            done = subprocess.run([candidate, "job", "run", "--inputs", inputs, "--output", output, JOB],
                                                  text=True, capture_output=True, env=env, timeout=120)
                            if done.returncode:
                                raise RuntimeError(done.stderr.strip())
                            entry["officecli_calls"] = json.loads(done.stdout)["officecli_calls"]
                        entry["elapsed_ms"] = 1000 * (time.perf_counter() - start)
                    entry.update(memory.metrics())
                    check(output / NAME, inputs / "stock-template.xlsx", case)
                    equal("saved inputs", hashes(inputs), before)
                    entry["passed"] = True
                except (OSError, ValueError, AssertionError, RuntimeError, subprocess.SubprocessError) as failure:
                    entry["error"] = str(failure)
                receipt["attempts"].append(entry)
    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(json.dumps(receipt, indent=2) + "\n")
    return 0 if all(entry["passed"] for entry in receipt["attempts"]) else 1


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--officecli", default=os.getenv("OFFICERELAY_OFFICECLI", "officecli"))
    binary = "officerelay.exe" if os.name == "nt" else "officerelay"
    parser.add_argument("--officerelay", default=os.getenv("OFFICERELAY_BINARY", str(ROOT.parent / "bin" / binary)))
    parser.add_argument("--out", type=Path, required=True)
    raise SystemExit(run(parser.parse_args()))
