#!/usr/bin/env python3
"""Prepare and check the live Excel route against versioned saved inputs."""

import argparse
import csv
from decimal import Decimal
import hashlib
import json
import os
from pathlib import Path
import platform
import shutil
import subprocess
import time

import psutil

from artifacts import xlsx_rows, xlsx_table_range
from rss import INTERVAL_MS, PeakRSS
from run import CASES, FIXTURE, SUMMARY_HEADER, OfficeCLI, check, combine_files, edit, equal, executable, hashes, prepare, write_xlsx


CASE_TASK = "combine-files"
REPORT_HEADER = [*SUMMARY_HEADER, "Owner note"]
REPORT_START = [["North", 0, 0, "Review"], ["South", 0, 0, "Keep"], ["Archive", 7, 9, "Do not change"]]


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def save_json(path, value):
    path.write_text(json.dumps(value, indent=2) + "\n", encoding="utf-8")


def prepare_cases(root, fixture, cli):
    start = time.perf_counter()
    root.mkdir()
    job = json.loads((FIXTURE.parents[1] / "jobs/combine-files.json").read_text(encoding="utf-8"))
    job.pop("output", None)
    catalog = job["sources"][0]["files"][0]
    catalog.pop("path")
    catalog["workbook"] = "catalog"
    save_json(root / "export-live.json", job)
    job["outputs"] = [{"table": "totals", "live": {"workbook": "report", "table": "Totals", "keys": ["branch"],
                                                    "columns": dict(zip(("branch", "shipments", "total"), SUMMARY_HEADER))}}]
    save_json(root / "patch-live.json", job)
    save_json(root / "readback-live.json", {
        "version": 1, "kind": "pipeline",
        "sources": [{"name": "report", "files": [{"workbook": "report", "table": "Totals"}],
                     "columns": [{"name": name, "type": kind, **({"scale": 2} if kind == "decimal" else {})}
                                 for name, kind in zip(REPORT_HEADER, ("text", "integer", "decimal", "text"))]}],
        "outputs": [{"table": "report", "file": "report.csv"}],
    })
    states = {}
    for case in CASES:
        directory = root / case
        directory.mkdir()
        values = fixture[CASE_TASK][case]
        prepare(cli, CASE_TASK, values, directory / "inputs")
        catalog = directory / "catalog-open.xlsx"
        shutil.copyfile(directory / "inputs/catalog.xlsx", catalog)
        if case == "repeat":
            column, first_row = values["catalog_origin"]
            row = first_row + 1 + next(i for i, entry in enumerate(values["catalog"]) if entry[0] == "X-00")
            address = f"{column}{row}"
            cli.batch(catalog, [edit(f"/Sheet1/{address}", value="Pending-part")])
            print(f"For the {case} run, change {address} to X-00 in the open catalog and keep it unsaved.")
        write_xlsx(cli, directory / "report.xlsx", [REPORT_HEADER, *REPORT_START], table="Totals")
        states[case] = {"input_hashes": hashes(directory / "inputs"), "open_catalog_sha256": digest(catalog)}
    save_json(root / "prepared.json", {"fixture_version": fixture["version"], "fixture_sha256": digest(FIXTURE),
                                        "cases": states, "setup_ms": round((time.perf_counter() - start) * 1000, 3),
                                        "officecli_setup_calls": cli.calls})


def wanted_report(values):
    wanted = {branch: (count, Decimal(amount)) for branch, count, amount in values["expected_summary"]}
    return [[branch, *wanted.get(branch, (count, Decimal(amount))), note] for branch, count, amount, note in REPORT_START]


def verify_workbook(path, values):
    equal("saved report table", xlsx_table_range(path, "Totals"), "A1:D4")
    equal("saved report values and notes", xlsx_rows(path), [REPORT_HEADER, *wanted_report(values)])


def run_case(args, fixture, cli):
    directory = args.root / args.case
    inputs = directory / "inputs"
    values = fixture[CASE_TASK][args.case]
    meta = json.loads((args.root / "prepared.json").read_text(encoding="utf-8"))
    equal("fixture revision", digest(FIXTURE), meta["fixture_sha256"])
    prepared = meta["cases"][args.case]
    equal("prepared saved inputs", hashes(inputs), prepared["input_hashes"])
    open_file = directory / "catalog-open.xlsx"
    equal("open catalog on disk", digest(open_file), prepared["open_catalog_sha256"])
    binary = executable(args.officerelay)
    args.out.mkdir()
    receipt = {"scope": "desktop Excel fixture", "case": args.case, "excel_build": args.excel_build,
               "fixture_sha256": meta["fixture_sha256"], "os": platform.platform(), "machine": platform.machine(),
               "officecli_version": cli.run("--version").strip(), "officecli_sha256": digest(Path(cli.executable)),
               "officerelay_sha256": digest(Path(binary)), "prepared": prepared, "attempts": [],
               "fixture_setup_ms": meta["setup_ms"], "officecli_setup_calls": meta["officecli_setup_calls"],
               "rss_interval_ms": INTERVAL_MS, "live_rss_pids": args.rss_pid}
    live_processes = tuple(psutil.Process(pid) for pid in args.rss_pid)
    output = args.out / "officecli"
    output.mkdir()

    def invoke(name, destination=None):
        command = [binary, "job", "run", "--inputs", str(inputs), "--excel", str(args.connection)]
        if destination:
            command += ["--output", str(destination)]
        result = subprocess.run([*command, str(args.root / (name + ".json"))], capture_output=True,
                                text=True, env=cli.env, timeout=150)
        if result.returncode:
            raise RuntimeError(result.stderr.strip())
        return json.loads(result.stdout)

    def attempt(name, run, verify, live=True):
        entry = {"name": name, "passed": False}
        calls = cli.calls
        memory = PeakRSS(additional=live_processes if live else ())
        try:
            with memory:
                start = time.perf_counter()
                try:
                    result = run()
                finally:
                    entry["elapsed_ms"] = round((time.perf_counter() - start) * 1000, 3)
            entry["receipt"] = result or {"officecli_calls": cli.calls - calls}
            verify(result)
            entry["passed"] = True
        except Exception as failure:
            entry["error"] = str(failure)
        entry.update(memory.metrics())
        receipt["attempts"].append(entry)
        save_json(args.out / "receipt.json", receipt)
        return entry["passed"]

    attempt("officecli_saved_export", lambda: combine_files(cli, inputs, output),
            lambda _: check(CASE_TASK, values, inputs, output), live=False)
    exported = args.out / "export"
    exported_ok = attempt("live_catalog_export", lambda: invoke("export-live", exported),
                          lambda _: check(CASE_TASK, values, inputs, exported))
    if exported_ok and attempt("live_keyed_write", lambda: invoke("patch-live"),
                               lambda run: equal("updated report cells", run["pipeline"]["live"]["cells"], 4)):
        def check_live_report(_):
            with (args.out / "readback/report.csv").open(newline="", encoding="utf-8") as handle:
                rows = list(csv.reader(handle))
            equal("live report headers", rows[0], REPORT_HEADER)
            equal("live report values and notes", [[key, int(count), Decimal(cost), note] for key, count, cost, note in rows[1:]],
                  wanted_report(values))

        attempt("live_report_readback", lambda: invoke("readback-live", args.out / "readback"), check_live_report)
    receipt["catalog_stayed_unsaved"] = digest(open_file) == prepared["open_catalog_sha256"]
    save_json(args.out / "receipt.json", receipt)
    return 0 if receipt["catalog_stayed_unsaved"] and len(receipt["attempts"]) == 4 and all(item["passed"] for item in receipt["attempts"]) else 1


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--officecli", default=os.getenv("OFFICERELAY_OFFICECLI", "officecli"))
    commands = parser.add_subparsers(dest="command", required=True)
    for name in ("prepare", "run", "verify-report"):
        command = commands.add_parser(name)
        command.add_argument("root", type=Path)
        if name != "prepare":
            command.add_argument("--case", choices=CASES, required=True)
        if name == "run":
            command.add_argument("--connection", type=Path, required=True)
            command.add_argument("--out", type=Path, required=True)
            command.add_argument("--excel-build", required=True)
            command.add_argument("--rss-pid", action="append", type=int, default=[], help="Include this Excel or companion process in the live RSS samples")
            default = FIXTURE.parents[2] / "bin" / ("officerelay.exe" if os.name == "nt" else "officerelay")
            command.add_argument("--officerelay", default=os.getenv("OFFICERELAY_BINARY", str(default)))
    args = parser.parse_args()
    fixture = json.loads(FIXTURE.read_text(encoding="utf-8"))
    if args.command == "verify-report":
        verify_workbook(args.root / args.case / "report.xlsx", fixture[CASE_TASK][args.case])
        print("Verified the saved report workbook.")
        return 0
    officecli = executable(args.officecli)
    cli = OfficeCLI(officecli, dict(os.environ, OFFICECLI_NO_AUTO_RESIDENT="1", OFFICERELAY_OFFICECLI=officecli))
    if args.command == "prepare":
        prepare_cases(args.root, fixture, cli)
        return 0
    return run_case(args, fixture, cli)


if __name__ == "__main__":
    raise SystemExit(main())
