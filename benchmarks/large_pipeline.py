#!/usr/bin/env python3
"""Measure a larger mixed-source pipeline and verify all published files."""

import argparse
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
import csv
import hashlib
import json
import os
from pathlib import Path
import platform
import subprocess
import tempfile
import time
from xml.sax.saxutils import escape
from zipfile import ZIP_DEFLATED, ZipFile

from rss import INTERVAL_MS, PeakRSS
from run import FIXTURE, OfficeCLI, check, combine_files, equal, executable, hashes, money, write_csv


LARGE = FIXTURE.with_name("large-v1.json")


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def catalog(path, count, width, origin, shared_strings=True):
    main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    office_type = "application/vnd.openxmlformats-officedocument.spreadsheetml."
    rels = "http://schemas.openxmlformats.org/package/2006/relationships"
    column, first = origin
    second = chr(ord(column) + 1)
    region = f"{column}{first}:{second}{first + count}"
    def relationship(items):
        return f'<Relationships xmlns="{rels}">' + "".join(
            f'<Relationship Id="rId{i}" Type="{office}/{kind}" Target="{target}"/>'
            for i, (kind, target) in enumerate(items, 1)) + "</Relationships>"
    with ZipFile(path, "w", compression=ZIP_DEFLATED) as book:
        parts = [("/xl/workbook.xml", "sheet.main"), ("/xl/worksheets/sheet1.xml", "worksheet"),
                 ("/xl/tables/table1.xml", "table")]
        workbook_links = [("worksheet", "worksheets/sheet1.xml")]
        if shared_strings:
            parts.insert(2, ("/xl/sharedStrings.xml", "sharedStrings"))
            workbook_links.append(("sharedStrings", "sharedStrings.xml"))
        content = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        content += '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        content += "".join(f'<Override PartName="{name}" ContentType="{office_type}{kind}+xml"/>' for name, kind in parts)
        book.writestr("[Content_Types].xml", content + "</Types>")
        book.writestr("_rels/.rels", relationship((("officeDocument", "xl/workbook.xml"),)))
        book.writestr("xl/workbook.xml", (f'<workbook xmlns="{main}" xmlns:r="{office}"><sheets>'
                                         '<sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>'))
        book.writestr("xl/_rels/workbook.xml.rels", relationship(workbook_links))
        book.writestr("xl/worksheets/_rels/sheet1.xml.rels", relationship((("table", "../tables/table1.xml"),)))
        book.writestr("xl/tables/table1.xml", (f'<table xmlns="{main}" id="1" name="StockCatalog" '
                                              f'displayName="StockCatalog" ref="{region}" totalsRowShown="0">'
                                              f'<autoFilter ref="{region}"/><tableColumns count="2">'
                                              '<tableColumn id="1" name="SKU"/><tableColumn id="2" name="Product"/>'
                                              '</tableColumns></table>'))
        if shared_strings:
            with book.open("xl/sharedStrings.xml", "w") as strings:
                strings.write(f'<sst xmlns="{main}" count="{2*count+2}" uniqueCount="{2*count+2}">'.encode())
                strings.write(b"<si><t>SKU</t></si><si><t>Product</t></si>")
                for i in range(count):
                    product = escape(f"Product {i:06d} " + "x" * (width - 15))
                    strings.write(f"<si><t>{i:06d}</t></si><si><t>{product}</t></si>".encode())
                strings.write(b"</sst>")
        with book.open("xl/worksheets/sheet1.xml", "w") as sheet:
            sheet.write(f'<worksheet xmlns="{main}" xmlns:r="{office}"><sheetData>'.encode())
            for i in range(count + 1):
                row = first + i
                if shared_strings:
                    cells = (f'<c r="{column}{row}" t="s"><v>{2*i}</v></c>'
                             f'<c r="{second}{row}" t="s"><v>{2*i+1}</v></c>')
                else:
                    sku, product = ("SKU", "Product") if i == 0 else (f"{i-1:06d}", f"Product {i-1:06d} " + "x" * (width - 15))
                    cells = (f'<c r="{column}{row}" t="inlineStr"><is><t>{sku}</t></is></c>'
                             f'<c r="{second}{row}" t="inlineStr"><is><t>{escape(product)}</t></is></c>')
                sheet.write(f'<row r="{row}">{cells}</row>'.encode())
            sheet.write(b'</sheetData><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>')


def prepare(directory, sizes, config):
    directory.mkdir()
    (directory / "north").mkdir()
    count = sizes["catalog_rows"]
    catalog(directory / "catalog.xlsx", count, sizes["product_text_bytes"], config["catalog_origin"])
    totals = defaultdict(lambda: [0, 0])
    unknown = []
    size = config["transactions"]
    with (directory / "north/a.csv").open("w", newline="", encoding="utf-8") as a, \
         (directory / "north/b.csv").open("w", newline="", encoding="utf-8") as b, \
         (directory / "south.csv").open("w", newline="", encoding="utf-8") as south:
        first, second, last = [csv.writer(handle) for handle in (a, b, south)]
        for writer in (first, second):
            writer.writerow(["Event", "SKU", "Branch", "Units", "Amount"])
        last.writerow(["Side", "Total", "Entry", "Product", "Qty"])
        for i in range(size):
            event = f"{i:07d}"
            sku = f"{i % count:06d}" if i % 37 else f"UNKNOWN-{i}"
            branch = f"Branch-{i % 12:02d}"
            units = 1 + i % 3 if i % 17 else 0
            cents = (29 * i + config["price_offset"]) % 100000
            row = [event, sku, branch, units, money(cents)]
            if i < size // 3:
                first.writerow(row)
            elif i < 2 * size // 3:
                second.writerow(row)
            else:
                if i % 97 == 0:
                    first.writerow([event, "000000", "Discard this duplicate", 5, "5000.00"])
                last.writerow([branch, row[4], event, sku, units])
            if units:
                if i % 37:
                    totals[branch][0] += 1
                    totals[branch][1] += cents
                else:
                    unknown.append([event, sku, branch, str(units), row[4]])
    return {"expected_summary": [[branch, count, money(cents)] for branch, (count, cents) in totals.items()],
            "expected_unknown": unknown}


def check_outputs(case, output, expected, count):
    check("combine-files", expected, case, output)
    with (output / "catalog-count.csv").open(newline="", encoding="utf-8") as handle:
        equal("catalog projection count", list(csv.reader(handle)), [["items"], [str(count)]])


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--officecli", default=os.getenv("OFRT_OFFICECLI", "officecli"))
    default = FIXTURE.parents[2] / "bin" / ("ofrt.exe" if os.name == "nt" else "ofrt")
    parser.add_argument("--ofrt", default=os.getenv("OFRT_BINARY", str(default)))
    parser.add_argument("--out", required=True, type=Path)
    args = parser.parse_args()
    binary, officecli = executable(args.ofrt), executable(args.officecli)
    env = dict(os.environ, OFFICECLI_NO_AUTO_RESIDENT="1", OFRT_OFFICECLI=officecli)
    sizes = json.loads(LARGE.read_bytes())
    report = {"fixture_sha256": digest(LARGE), "host": platform.platform(), "officecli": OfficeCLI(officecli, env).run("--version").strip(),
              "officecli_sha256": digest(Path(officecli)), "officerelay_sha256": digest(Path(binary)), "rss_interval_ms": INTERVAL_MS,
              "input_hashes": {}, "setup_ms": {}, "attempts": []}
    count = sizes["catalog_rows"]
    spec = json.loads((FIXTURE.parents[1] / "jobs/combine-files.json").read_bytes())
    spec["storage"] = {"memory_bytes": sizes["memory_bytes"], "disk_bytes": sizes["disk_bytes"]}
    projection = {**spec["sources"][0]["files"][0], "columns": {"sku": "SKU"}}
    spec["sources"].append({"name": "keys", "columns": [{"name": "sku", "type": "text"}], "files": [projection]})
    spec["steps"].append({"name": "catalog_size", "op": "group", "input": "keys", "totals": [{"name": "items", "op": "count"}]})
    spec["outputs"].append({"table": "catalog_size", "file": "catalog-count.csv"})

    with tempfile.TemporaryDirectory(prefix="ofrt-large-") as tmp:
        root = Path(tmp)
        spec_file = root / "pipeline.json"
        spec_file.write_text(json.dumps(spec), encoding="utf-8")
        expected = {}
        for case, config in sizes["cases"].items():
            start = time.perf_counter()
            expected[case] = prepare(root / case, sizes, config)
            report["setup_ms"][case] = round((time.perf_counter()-start)*1000, 1)
            report["input_hashes"][case] = hashes(root / case)

        def run_case(lane, case, parallel=False):
            inputs, output = root / case, root / f"{lane}-{case}-{parallel}"
            attempt = {"lane": lane, "case": case, "parallel": parallel, "passed": False}
            cli = OfficeCLI(officecli, env)
            start = time.perf_counter()
            attempt["start_ns"] = time.monotonic_ns()
            try:
                if lane == "officecli":
                    output.mkdir()
                    reference = combine_files(cli, inputs, output)
                    write_csv(output / "catalog-count.csv", ["items"], [[reference["catalog_rows"]]])
                    attempt["officecli_calls"] = cli.calls
                else:
                    command = subprocess.run([binary, "job", "run", "--inputs", inputs, "--output", output, spec_file],
                                             capture_output=True, text=True, env=env, timeout=180)
                    if command.returncode:
                        raise RuntimeError(command.stderr.strip())
                    result = json.loads(command.stdout)
                    equal("source files opened for data", result["reads"]["source_reads"], 4)
                    equal("worksheet traversals", result["reads"]["worksheet_reads"], 1)
                    equal("workspace spill", result["pipeline"]["storage"], "disk")
                    if result["pipeline"]["scratch_peak_bytes"] > sizes["disk_bytes"]:
                        raise RuntimeError("scratch exceeded its quota")
                    attempt["receipt"] = result
            except Exception as failure:
                attempt["error"] = str(failure)
            attempt["elapsed_ms"] = round((time.perf_counter()-start)*1000, 1)
            attempt["end_ns"] = time.monotonic_ns()
            return attempt

        def verify(attempt):
            if "error" in attempt:
                return
            lane, case = attempt["lane"], attempt["case"]
            inputs, output = root / case, root / f"{lane}-{case}-{attempt['parallel']}"
            try:
                check_outputs(inputs, output, expected[case], count)
                equal("input files", hashes(inputs), report["input_hashes"][case])
                attempt["published_bytes"] = sum(file.stat().st_size for file in output.rglob("*") if file.is_file())
                attempt["passed"] = True
            except Exception as failure:
                attempt["error"] = str(failure)

        for i, case in enumerate(expected):
            for lane in (("officecli", "officeroutines") if i == 0 else ("officeroutines", "officecli")):
                with PeakRSS() as memory:
                    attempt = run_case(lane, case)
                attempt.update(memory.metrics())
                verify(attempt)
                report["attempts"].append(attempt)
        with PeakRSS() as memory, ThreadPoolExecutor(max_workers=2) as workers:
            parallel = list(workers.map(lambda case: run_case("officeroutines", case, parallel=True), expected))
        for attempt in parallel:
            verify(attempt)
        report["attempts"].extend(parallel)
        report["parallel"] = memory.metrics()
        overlap = min(attempt["end_ns"] for attempt in parallel) - max(attempt["start_ns"] for attempt in parallel)
        report["parallel"]["overlap_ms"] = round(max(0, overlap) / 1_000_000, 1)
    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(json.dumps(report, indent=2) + "\n", encoding="utf-8")
    return 0 if all(item["passed"] for item in report["attempts"]) else 1


if __name__ == "__main__":
    raise SystemExit(main())
