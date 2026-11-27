#!/usr/bin/env python3
"""Compare OfficeRoutines and OfficeCLI on workflows reported by OfficeCLI users."""

import argparse
from contextlib import ExitStack
import csv
import hashlib
import json
import os
from pathlib import Path
import platform
import subprocess
import tempfile
import time

from community_fixtures import (
    check_chart, check_finance, check_inspections, check_styled, get_cells,
    prepare_chart, prepare_finance, prepare_inspections, prepare_styled,
    reference_finance, reference_inspections, reference_styled,
)
from large_pipeline import catalog
from reuse import CACHE_BYTES, MCP
from rss import INTERVAL_MS, PeakRSS, workbook_resident
from run import FIXTURE, OfficeCLI, check, csv_records, equal, executable, hashes, refresh_report, write_csv


ROOT = Path(__file__).resolve().parent
SCENARIOS = {
    "finance-dashboard": ("initial", "revised-cash"),
    "styled-workbook": ("plain", "styled-blanks"),
    "embedded-chart": ("initial", "repeat"),
    "inspection-photos": ("initial", "replacement-photo"),
}
TASKS = (*SCENARIOS, "ledger-reuse")
ERRORS = (AssertionError, KeyError, OSError, ValueError, RuntimeError, subprocess.SubprocessError)
LEDGER_ROWS = (4_000, 40_000)
LEDGER_WIDTH = 96
LEDGER_HEADER = ("sku", "product", "right_sku", "right_units")


def digest(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def run_job(binary, env, job, inputs, output):
    result = subprocess.run([binary, "job", "run", "--inputs", inputs, "--output", output, job],
                            env=env, text=True, capture_output=True, timeout=120)
    if result.returncode:
        raise RuntimeError(result.stderr.strip())
    return json.loads(result.stdout)


def setup_saved(task, variant, cli, inputs, chart_fixtures):
    if task == "embedded-chart":
        fixture = chart_fixtures[variant]
        prepare_chart(cli, inputs, fixture)

        def verify(output):
            check("refresh-report", fixture, inputs, output)
            check_chart(output, fixture)

        return "refresh-report", refresh_report, verify

    inputs.mkdir()
    if task == "finance-dashboard":
        revised = variant == "revised-cash"
        prepare_finance(cli, inputs, revised)
        return task, reference_finance, lambda output: check_finance(inputs, output, revised)
    if task == "styled-workbook":
        styled = variant == "styled-blanks"
        before = prepare_styled(cli, inputs, styled)
        return task, reference_styled, lambda output: check_styled(output, before, styled)
    prepare_inspections(cli, inputs, variant == "replacement-photo")
    return task, reference_inspections, lambda output: check_inspections(inputs, output)


def record_attempt(receipt, entry, action, verify, resident=None):
    entry["passed"] = False
    memory = PeakRSS(resident)
    try:
        with memory:
            start = time.perf_counter()
            try:
                entry.update(action())
            finally:
                entry["elapsed_ms"] = 1000 * (time.perf_counter() - start)
        checks = verify()
        if checks is not None:
            entry["checks"] = checks
        entry["passed"] = True
    except ERRORS as failure:
        entry["error"] = str(failure)[:2000]
    entry.update(memory.metrics())
    receipt["attempts"].append(entry)
    if not entry["passed"]:
        print(f'{entry["task"]}/{entry["variant"]}/{entry["lane"]}: {entry["error"]}', flush=True)


def run_saved(task, directory, backend, binary, env, receipt, rounds, chart_fixtures):
    for variant in SCENARIOS[task]:
        inputs = directory / variant / "inputs"
        inputs.parent.mkdir(parents=True)
        cli = OfficeCLI(backend, env)
        start = time.perf_counter()
        job_name, reference, verify = setup_saved(task, variant, cli, inputs, chart_fixtures)
        job = ROOT / "jobs" / f"{job_name}.json"
        source = hashes(inputs)
        fixture_entry = {"task": task, "variant": variant, "input_hashes": source, "job_sha256": digest(job),
                         "setup_ms": 1000 * (time.perf_counter() - start), "setup_officecli_calls": cli.calls}
        receipt["fixtures"].append(fixture_entry)
        for round in range(1, rounds + 1):
            order = ("officecli", "officeroutines") if round % 2 else ("officeroutines", "officecli")
            for lane in order:
                output = inputs.parent / f"{round}-{lane}"
                if lane == "officecli":
                    output.mkdir()
                cli = OfficeCLI(backend, env)

                def action():
                    if lane == "officecli":
                        reference(cli, inputs, output)
                        return {"officecli_calls": cli.calls}
                    report = run_job(binary, env, job, inputs, output)
                    return {"officecli_calls": report["officecli_calls"], "reads": report["reads"]}

                def check_output():
                    checks = verify(output)
                    equal("input file fingerprints", hashes(inputs), source)
                    return checks

                record_attempt(receipt, {"task": task, "variant": variant, "lane": lane, "round": round},
                               action, check_output)


def adjustments_for(count, changed):
    return {"000000": 5, f"{count//2:06d}": -3 if changed else -2, f"{count-1:06d}": 11, "unknown": 8}


def reference_ledger(cli, inputs, output, count):
    cells = get_cells(cli, inputs / "catalog.xlsx", "Sheet1", f"A2:B{count+1}")
    changes = {row["sku"]: row["units"] for row in csv_records(inputs / "adjustments.csv")}
    rows = []
    for i in range(2, count + 2):
        sku = cells[f"A{i}"]
        units = changes.get(sku)
        rows.append((sku, cells[f"B{i}"], sku if units is not None else "", units or ""))
    output.mkdir()
    write_csv(output / "ledger.csv", LEDGER_HEADER, rows)


def check_ledger(path, count, changed):
    adjustments = adjustments_for(count, changed)
    with path.open(newline="", encoding="utf-8") as handle:
        rows = csv.reader(handle)
        equal("ledger headings", tuple(next(rows, [])), LEDGER_HEADER)
        for i in range(count):
            sku = f"{i:06d}"
            text = f"Product {i:06d} " + "x" * (LEDGER_WIDTH - 15)
            match = [sku, str(adjustments[sku])] if sku in adjustments else ["", ""]
            equal(f"ledger row {i+1}", next(rows, None), [sku, text, *match])
        equal("unexpected ledger rows", next(rows, None), None)


def run_ledger(directory, backend, binary, env, receipt, repetitions):
    task = "ledger-reuse"
    job = ROOT / "jobs/ledger-reuse.json"
    for count in LEDGER_ROWS:
        for shared in (True, False):
            variant = f'{count}-{"shared" if shared else "inline"}'
            inputs = directory / variant / "inputs"
            inputs.mkdir(parents=True)
            book = inputs / "catalog.xlsx"
            catalog(book, count, LEDGER_WIDTH, ("A", 1), shared_strings=shared)
            receipt["fixtures"].append({"task": task, "variant": variant, "rows": count,
                                        "workbook_bytes": book.stat().st_size, "workbook_sha256": digest(book),
                                        "job_sha256": digest(job)})
            for lane in ("officecli-resident", "relay-cache-off", "relay-cache-on"):
                with ExitStack() as session:
                    start = time.perf_counter()
                    mcp, resident, cli = None, None, None
                    if lane == "officecli-resident":
                        cli = OfficeCLI(backend, dict(env, OFFICECLI_NO_AUTO_RESIDENT="0"))
                        cli.run("open", book, "--json")
                        session.callback(cli.run, "close", book, "--json")
                        resident = workbook_resident(book)
                    else:
                        budget = CACHE_BYTES if lane == "relay-cache-on" else 0
                        mcp = session.enter_context(MCP([binary, "job", "mcp", "--cache-bytes", str(budget)], env))
                    setup_ms = 1000 * (time.perf_counter() - start)
                    states = ["first", *(["repeat"] * repetitions), "revised-adjustments"]
                    for index, state in enumerate(states):
                        changed = state == "revised-adjustments"
                        changes = adjustments_for(count, changed)
                        write_csv(inputs / "adjustments.csv", ("sku", "units"), changes.items())
                        source = hashes(inputs)
                        output = inputs.parent / f"{lane}-{index}"
                        entry = {"task": task, "variant": variant, "lane": lane, "state": state,
                                 "index": index, "case_sha256": source["adjustments.csv"]}
                        if index == 0:
                            entry["session_setup_ms"] = setup_ms
                            entry["session_setup_calls"] = cli.calls if cli is not None else 0

                        def action():
                            if cli is not None:
                                before = cli.calls
                                reference_ledger(cli, inputs, output, count)
                                return {"officecli_calls": cli.calls - before}
                            result = mcp.run(job, inputs, output)
                            return {"officecli_calls": result["officecli_calls"], "reads": result["reads"]}

                        def verify():
                            check_ledger(output / "ledger.csv", count, changed)
                            equal("input file fingerprints", hashes(inputs), source)
                            if mcp is not None:
                                hits = 0
                                if lane == "relay-cache-on" and index > 0:
                                    hits = int(count == LEDGER_ROWS[0]) + int(not changed)
                                equal("cached projections", entry["reads"]["cache_hits"], hits)
                                equal("parsed projections", entry["reads"]["source_reads"], 2 - hits)

                        record_attempt(receipt, entry, action, verify, resident)


def check_missing_photo(directory, candidate, env, receipt):
    inputs = directory / "initial" / "inputs"
    source = inputs / "inspections.csv"
    original = source.read_bytes()
    expected = hashes(inputs)
    output = inputs.parent / "missing-photo"
    records = csv_records(source)
    records[-1]["photo"] = "photos/missing.png"
    entry = {"task": "inspection-photos", "variant": "missing-photo", "passed": False}
    try:
        write_csv(source, ("id", "finding", "photo"), (tuple(row.values()) for row in records))
        result = subprocess.run([candidate, "job", "run", "--inputs", inputs, "--output", output,
                                 ROOT / "jobs/inspection-photos.json"],
                                env=env, text=True, capture_output=True, timeout=120)
        equal("missing input produces an error", result.returncode != 0, True)
        equal("missing input publishes no output", output.exists(), False)
        entry["passed"] = True
    except ERRORS as failure:
        entry["error"] = str(failure)
    finally:
        source.write_bytes(original)
    equal("original inspection inputs", hashes(inputs), expected)
    receipt["failure_checks"].append(entry)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    binary = "ofrt.exe" if os.name == "nt" else "ofrt"
    parser.add_argument("--ofrt", default=os.getenv("OFRT_BINARY", str(ROOT.parent / "bin" / binary)))
    parser.add_argument("--officecli", default=os.getenv("OFRT_OFFICECLI", "officecli"))
    parser.add_argument("--task", choices=TASKS, action="append")
    parser.add_argument("--rounds", type=int, default=3)
    parser.add_argument("--ledger-repeats", type=int, default=3)
    parser.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()
    if min(args.rounds, args.ledger_repeats) < 1:
        parser.error("rounds and ledger repeats must be positive")
    backend, binary = executable(args.officecli), executable(args.ofrt)
    env = dict(os.environ, OFRT_OFFICECLI=backend, OFFICECLI_NO_AUTO_RESIDENT="1", OFFICECLI_SKIP_UPDATE="1")
    cli = OfficeCLI(backend, env)
    chart_fixtures = json.loads(FIXTURE.read_text(encoding="utf-8"))["refresh-report"]
    receipt = {"fixture_version": 1, "host": platform.platform(), "officecli_version": cli.run("--version").strip(),
               "officecli_sha256": digest(backend), "officerelay_sha256": digest(binary), "rss_interval_ms": INTERVAL_MS,
               "saved_rounds": args.rounds, "ledger_repeats": args.ledger_repeats, "cache_budget_bytes": CACHE_BYTES,
               "fixtures": [], "attempts": [], "failure_checks": [], "setup_failures": []}
    with tempfile.TemporaryDirectory(prefix="ofrt-community-") as directory:
        for task in args.task or TASKS:
            target = Path(directory).resolve() / task
            print(f"Running {task}", flush=True)
            try:
                if task == "ledger-reuse":
                    run_ledger(target, backend, binary, env, receipt, args.ledger_repeats)
                else:
                    run_saved(task, target, backend, binary, env, receipt, args.rounds, chart_fixtures)
                    if task == "inspection-photos":
                        check_missing_photo(target, binary, env, receipt)
            except ERRORS as failure:
                receipt["setup_failures"].append({"task": task, "error": str(failure)[:2000]})
                print(f"{task} setup: {failure}", flush=True)
    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(json.dumps(receipt, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    passed = sum(attempt["passed"] for attempt in receipt["attempts"])
    print(f'{passed}/{len(receipt["attempts"])} saved output checks passed. Receipt at {args.out}')
    return int(bool(receipt["setup_failures"]) or passed != len(receipt["attempts"])
               or any(not check["passed"] for check in receipt["failure_checks"]))


if __name__ == "__main__":
    raise SystemExit(main())
