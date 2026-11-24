#!/usr/bin/env python3
"""Run the OfficeCLI reference workflows and check their saved artifacts."""

import argparse
import csv
import hashlib
import json
import os
from pathlib import Path
import platform
import shutil
import subprocess
import tempfile
import time
from collections import defaultdict

from artifacts import docx_content, docx_table, pptx_chart, xlsx_rows


FIXTURE = Path(__file__).resolve().parent / "fixtures" / "v2.json"
TASKS = ("compare-exports", "generate-invoices", "refresh-report")
CASES = ("initial", "repeat")
BALANCE_HEADER = ["Order ID", "Ordered", "Shipped", "Outstanding", "Status"]
INVOICE_HEADER = ["Description", "Quantity", "Unit price", "Line amount"]
REGISTER_HEADER = ["Invoice ID", "Customer", "Total cents"]
REPORT_TITLE = "Orders awaiting shipment"
OWNER_NOTE = "Review with the branch leads before Friday"
LINE_CAPTION = "Invoice line items"
WORD_CAPTION = "Outstanding by region"
CHART_NAME = "outstanding_by_region"
DECOY_TABLE = [["Owner notes"], ["Keep this reference table"]]


class OfficeCLI:
    def __init__(self, executable, env):
        self.executable = executable
        self.env = env
        self.calls = 0

    def run(self, *args, stdin=None):
        self.calls += 1
        result = subprocess.run(
            [self.executable, *map(str, args)], text=True, input=stdin,
            capture_output=True, env=self.env, timeout=60,
        )
        if result.returncode:
            raise RuntimeError(f"officecli {args[0]} exited {result.returncode}: "
                               f"{(result.stderr + result.stdout).strip()[:2000]}")
        return result.stdout

    def batch(self, file, steps):
        result = json.loads(self.run("batch", file, "--json", stdin=json.dumps(steps)))
        if not result.get("success"):
            raise RuntimeError(f"OfficeCLI batch failed for {file.name}: {result}")


def add(path, element, **props):
    return {"command": "add", "path": path, "type": element, "props": props}


def edit(path, **props):
    return {"command": "set", "path": path, "props": props}


def write_xlsx(cli, path, rows):
    cli.run("create", path)
    cli.batch(path, [
        edit(f"/Sheet1/{chr(ord('A') + column)}{number}", value=value)
        for number, row in enumerate(rows, 1)
        for column, value in enumerate(row)
    ])


def write_csv(path, header, rows):
    with path.open("w", encoding="utf-8", newline="") as handle:
        csv.writer(handle).writerows([header, *rows])


def csv_records(path):
    with path.open(encoding="utf-8", newline="") as handle:
        return list(csv.DictReader(handle))


def prepare(cli, task, fixture, inputs):
    inputs.mkdir()
    if task == "compare-exports":
        write_xlsx(cli, inputs / "orders.xlsx", [["Order ID", "Ordered"], *fixture["orders"]])
        shipments = inputs / "shipments"
        shipments.mkdir()
        write_csv(shipments / "north.csv", ["Order ID", "Shipped"], fixture["north"])
        write_csv(shipments / "south.csv", ["quantity", "order_id"],
                  [(quantity, key) for key, quantity in fixture["south"]])
    elif task == "generate-invoices":
        write_csv(inputs / "invoices.csv", ["Invoice ID", "Customer", "Issued"],
                  fixture["invoices"])
        write_csv(inputs / "items.csv", ["Invoice ID", "Description", "Quantity", "Unit cents"],
                  fixture["items"])
        template = inputs / "invoice.docx"
        cli.run("create", template)
        steps = [
            add("/body", "paragraph", text="Invoice {{invoice_id}} for {{customer}}",
                style="Heading 1"),
            add("/body", "paragraph", text="Issued {{date}}"),
        ]
        if fixture.get("decoy_table"):
            steps.append(add("/body", "table", data=";".join(row[0] for row in DECOY_TABLE),
                             caption="Reference"))
        steps.extend([
            add("/body", "table", data=",".join(fixture.get("line_headers", INVOICE_HEADER)),
                caption=LINE_CAPTION),
            add("/body", "paragraph", text="Total {{total}}"),
            add("/body", "paragraph", text="Payment due within 30 days"),
        ])
        cli.batch(template, steps)
    else:
        write_csv(inputs / "regions.csv", ["Region", "Outstanding"], fixture["regions"])
        note = inputs / "report.docx"
        cli.run("create", note)
        steps = [
            add("/body", "paragraph", text="Outstanding orders "),
            add("/body/p[1]", "bookmark", name="outstanding", text="99"),
            add("/body", "paragraph", text=OWNER_NOTE, style="Heading 2"),
        ]
        if fixture.get("decoy_table"):
            steps.append(add("/body", "table", data=";".join(row[0] for row in DECOY_TABLE),
                             caption="Reference"))
        rows = ["Region,Outstanding", *(region + ",0" for region in fixture["word_regions"])]
        steps.append(add("/body", "table", caption=WORD_CAPTION, data=";".join(rows)))
        cli.batch(note, steps)
        deck = inputs / "report.pptx"
        cli.run("create", deck)
        steps = [
            add("/", "slide"),
            add("/slide[1]", "shape", text=OWNER_NOTE),
        ]
        if fixture.get("decoy_chart"):
            steps.append(add("/slide[1]", "chart", chartType="column", title="Historical snapshot",
                             name="historical_snapshot", categories="North,South", data="Historical:22,35"))
        steps.append(
            add("/slide[1]", "chart", chartType="column", title=REPORT_TITLE, name=CHART_NAME,
                categories=",".join(fixture["chart_regions"]), data="Outstanding:4,7"),
        )
        cli.batch(deck, steps)


def read_orders(cli, path):
    # This fixed window is the same for both fresh and repeat small fixtures.
    result = json.loads(cli.run("get", path, "/Sheet1/A1:B32", "--json"))
    cells = {cell["path"].rsplit("/", 1)[-1]: cell["text"]
             for cell in result["data"]["results"][0]["children"] if "text" in cell}
    orders = {}
    for index in range(2, 33):
        key = cells.get(f"A{index}")
        if key:
            if key in orders:
                raise ValueError(f"duplicate order {key}")
            orders[key] = int(cells[f"B{index}"])
    return orders


def compare_exports(cli, inputs, output):
    orders = read_orders(cli, inputs / "orders.xlsx")
    shipped = defaultdict(int)
    for row in csv_records(inputs / "shipments" / "north.csv"):
        shipped[row["Order ID"]] += int(row["Shipped"])
    for row in csv_records(inputs / "shipments" / "south.csv"):
        shipped[row["order_id"]] += int(row["quantity"])
    rows = [BALANCE_HEADER]
    for key in sorted(orders.keys() | shipped.keys()):
        ordered, actual = orders.get(key, 0), shipped.get(key, 0)
        balance = ordered - actual
        if key not in orders:
            status = "unknown_order"
        elif balance == 0:
            status = "matched"
        elif balance < 0:
            status = "over_shipped"
        elif actual == 0:
            status = "missing"
        else:
            status = "partial"
        rows.append([key, ordered, actual, balance, status])
    write_xlsx(cli, output / "outstanding.xlsx", rows)


def money(cents):
    return f"{cents // 100}.{cents % 100:02d}"


def generate_invoices(cli, inputs, output):
    items = defaultdict(list)
    for row in csv_records(inputs / "items.csv"):
        quantity, unit = int(row["Quantity"]), int(row["Unit cents"])
        items[row["Invoice ID"]].append((row["Description"], quantity, unit))
    register = [REGISTER_HEADER]
    table_index, table = docx_table(inputs / "invoice.docx", LINE_CAPTION)
    positions = [INVOICE_HEADER.index(name) for name in table[0]]
    for invoice in sorted(csv_records(inputs / "invoices.csv"), key=lambda row: row["Invoice ID"]):
        key = invoice["Invoice ID"]
        total = sum(quantity * unit for _, quantity, unit in items[key])
        file = output / (key + ".docx")
        data = {"invoice_id": key, "customer": invoice["Customer"],
                "date": invoice["Issued"], "total": money(total)}
        cli.run("merge", inputs / "invoice.docx", file, "--data", json.dumps(data))
        edits = []
        for description, quantity, unit in items[key]:
            values = [description, str(quantity), money(unit), money(quantity * unit)]
            columns = {f"c{index}": values[position] for index, position in enumerate(positions, 1)}
            edits.append(add(f"/body/tbl[{table_index}]", "row", **columns))
        cli.batch(file, edits)
        register.append([key, invoice["Customer"], total])
    write_xlsx(cli, output / "register.xlsx", register)


def refresh_report(cli, inputs, output):
    totals = {row["Region"]: int(row["Outstanding"]) for row in csv_records(inputs / "regions.csv")}
    note, deck = output / "report.docx", output / "report.pptx"
    shutil.copyfile(inputs / note.name, note)
    shutil.copyfile(inputs / deck.name, deck)
    index, table = docx_table(note, WORD_CAPTION)
    cli.batch(note, [
        edit("/bookmark[@name=outstanding]", text=str(sum(totals.values()))),
        *(edit(f"/body/tbl[{index}]/tr[{row}]/tc[2]", text=str(totals[values[0]]))
          for row, values in enumerate(table[1:], 2)),
    ])
    chart = pptx_chart(deck, CHART_NAME)
    cli.batch(deck, [edit(chart["target"], **{
        "series1.values": ",".join(str(totals[region]) for region in chart["categories"]),
    })])


REFERENCE = {
    "compare-exports": compare_exports,
    "generate-invoices": generate_invoices,
    "refresh-report": refresh_report,
}


def equal(label, actual, expected):
    if actual != expected:
        raise ValueError(f"{label}: expected {expected!r}, got {actual!r}")


def check(task, fixture, inputs, output):
    if task == "compare-exports":
        equal("outstanding workbook", xlsx_rows(output / "outstanding.xlsx"),
              [BALANCE_HEADER, *fixture["expected"]])
    elif task == "generate-invoices":
        names = sorted(path.name for path in output.glob("*.docx"))
        equal("invoice files", names, sorted(item["register"][0] + ".docx" for item in fixture["expected"]))
        headers = fixture.get("line_headers", INVOICE_HEADER)
        positions = [INVOICE_HEADER.index(name) for name in headers]
        decoy = [DECOY_TABLE] if fixture.get("decoy_table") else []
        _, _, styles = docx_content(inputs / "invoice.docx")
        for item in fixture["expected"]:
            key = item["register"][0]
            fields, tables, output_styles = docx_content(output / (key + ".docx"))
            equal(f"{key} fields", fields, item["fields"])
            rows = [[row[i] for i in positions] for row in item["rows"]]
            equal(f"{key} line items and existing tables", tables, [*decoy, [headers, *rows]])
            equal(f"{key} paragraph styles", output_styles, styles)
        equal("invoice register", xlsx_rows(output / "register.xlsx"),
              [REGISTER_HEADER, *(item["register"] for item in fixture["expected"])])
    else:
        fields, tables, styles = docx_content(output / "report.docx")
        _, _, old_styles = docx_content(inputs / "report.docx")
        counts = dict(zip(fixture["chart_regions"], fixture["expected_values"]))
        expected_rows = [["Region", "Outstanding"], *[
            [region, str(counts[region])] for region in fixture["word_regions"]
        ]]
        expected_tables = [DECOY_TABLE, expected_rows] if fixture.get("decoy_table") else [expected_rows]
        equal("Word report", (fields, tables),
              ([f"Outstanding orders {fixture['expected_total']}", OWNER_NOTE], expected_tables))
        equal("Word report paragraph styles", styles, old_styles)
        chart = pptx_chart(output / "report.pptx", CHART_NAME)
        expected = pptx_chart(inputs / "report.pptx", CHART_NAME)
        expected["values"] = fixture["expected_values"]
        equal("PowerPoint report", chart, expected)
        if fixture.get("decoy_chart"):
            equal("historical chart", pptx_chart(output / "report.pptx", "historical_snapshot"),
                  pptx_chart(inputs / "report.pptx", "historical_snapshot"))


def hashes(directory):
    return {file.relative_to(directory).as_posix(): hashlib.sha256(file.read_bytes()).hexdigest()
            for file in sorted(directory.rglob("*")) if file.is_file()}


def executable(name):
    location = shutil.which(name)
    if not location:
        raise SystemExit(f"Executable not found: {name}")
    return str(Path(location).absolute())


def timed_attempt(lane, task, case, round_number, command, inputs, output, fixture, env):
    cli = OfficeCLI(env["OFFICERELAY_OFFICECLI"], env)
    before = hashes(inputs)
    start = time.perf_counter()
    attempt = {"lane": lane, "task": task, "case": case, "round": round_number,
               "input_hashes": before, "exit_passed": False, "artifact_passed": False}
    try:
        if lane == "officecli":
            REFERENCE[task](cli, inputs, output)
        else:
            result = subprocess.run(
                [command, "--task", task, "--inputs", str(inputs), "--output", str(output)],
                capture_output=True, text=True, env=env, timeout=120,
            )
            if result.returncode:
                raise RuntimeError(f"candidate exited {result.returncode}: "
                                   f"{(result.stderr + result.stdout).strip()[:2000]}")
            if result.stdout.strip():
                report = json.loads(result.stdout)
                if "officecli_calls" in report:
                    attempt["officecli_calls"] = report["officecli_calls"]
        attempt["exit_passed"] = True
    except Exception as failure:
        attempt["error"] = str(failure)
    finally:
        attempt["elapsed_ms"] = round((time.perf_counter() - start) * 1000, 3)
        if lane == "officecli":
            attempt["officecli_calls"] = cli.calls
    if attempt["exit_passed"]:
        try:
            equal("original input files", hashes(inputs), before)
            check(task, fixture, inputs, output)
            attempt["artifact_passed"] = True
        except Exception as failure:
            attempt["error"] = str(failure)
    attempt["output_hashes"] = hashes(output)
    return attempt


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--task", choices=TASKS)
    parser.add_argument("--case", choices=CASES)
    parser.add_argument("--rounds", type=int, default=1)
    parser.add_argument("--officecli", default=os.environ.get("OFFICERELAY_OFFICECLI", "officecli"))
    parser.add_argument("--candidate", help="Executable benchmark adapter for OfficeRelay")
    parser.add_argument("--out", type=Path, help="Path for the JSON receipt")
    args = parser.parse_args()
    if args.rounds < 1:
        parser.error("--rounds must be positive")
    candidate = executable(args.candidate) if args.candidate else None
    officecli = executable(args.officecli)
    env = dict(os.environ, OFFICECLI_NO_AUTO_RESIDENT="1", OFFICERELAY_OFFICECLI=officecli)
    fixture_bytes = FIXTURE.read_bytes()
    fixtures = json.loads(fixture_bytes)
    cli = OfficeCLI(officecli, env)
    receipt = {
        "fixture_version": fixtures["version"],
        "fixture_sha256": hashlib.sha256(fixture_bytes).hexdigest(),
        "host": {"os": platform.system(), "release": platform.release(),
                 "architecture": platform.machine(), "python": platform.python_version()},
        "officecli_version": cli.run("--version").strip(),
        "officecli_resident": False,
        "candidate": ({"path": candidate, "sha256": hashlib.sha256(Path(candidate).read_bytes()).hexdigest()}
                      if candidate else None),
        "attempts": [],
    }
    if candidate and Path(candidate).resolve() == FIXTURE.parent.parent / "relay.py":
        binary_name = "officerelay.exe" if os.name == "nt" else "officerelay"
        binary = executable(env.get("OFFICERELAY_BINARY", str(FIXTURE.parents[2] / "bin" / binary_name)))
        env["OFFICERELAY_BINARY"] = binary
        receipt["candidate"]["officerelay_sha256"] = hashlib.sha256(Path(binary).read_bytes()).hexdigest()
    with tempfile.TemporaryDirectory(prefix="officerelay-bench-") as temp:
        root = Path(temp)
        for task in (args.task,) if args.task else TASKS:
            for case in (args.case,) if args.case else CASES:
                fixture = fixtures[task][case]
                orig = root / task / case / "original"
                orig.parent.mkdir(parents=True)
                prepare(cli, task, fixture, orig)
                for round_number in range(1, args.rounds + 1):
                    lanes = ["officecli", "officerelay"] if candidate else ["officecli"]
                    if round_number % 2 == 0:
                        lanes.reverse()
                    for lane in lanes:
                        run = orig.parent / f"{round_number}-{lane}"
                        inputs, output = run / "inputs", run / "output"
                        shutil.copytree(orig, inputs)
                        if lane == "officecli":
                            output.mkdir()
                        receipt["attempts"].append(timed_attempt(
                            lane, task, case, round_number, candidate, inputs, output, fixture, env,
                        ))
    payload = json.dumps(receipt, indent=2) + "\n"
    if args.out:
        args.out.parent.mkdir(parents=True, exist_ok=True)
        args.out.write_text(payload, encoding="utf-8")
    else:
        print(payload, end="")
    return 0 if all(result["artifact_passed"] for result in receipt["attempts"]) else 1


if __name__ == "__main__":
    raise SystemExit(main())
