#!/usr/bin/env python3
"""Measure repeated saved-file jobs and verify results after replacing inputs."""

import argparse
from contextlib import ExitStack
import hashlib
import json
import os
from pathlib import Path
import platform
from queue import Empty, Queue
import shutil
import subprocess
import tempfile
from threading import Thread
import time

from rss import INTERVAL_MS, PeakRSS, workbook_resident
from run import FIXTURE, REFERENCE, OfficeCLI, check, equal, executable, hashes, prepare


STEPS = (("first", "initial"), ("reuse", "initial"),
         ("changed", "repeat"), ("reuse_changed", "repeat"))
LANES = ("officecli-resident", "relay-cache-off", "relay-cache-on")
WORKBOOKS = {"compare-exports": "orders.xlsx", "combine-files": "catalog.xlsx"}
CACHE_BYTES = 16 << 20


class MCP:
    """Single-client stdio session with a deadline for each response."""

    def __init__(self, command, env):
        self.command = command
        self.env = env
        self.replies = Queue()
        self.request_id = 0

    def __enter__(self):
        self.proc = subprocess.Popen(self.command, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                                     text=True, encoding="utf-8", env=self.env)
        self.reader = Thread(target=self._read, daemon=True)
        self.reader.start()
        try:
            self.initialize = self.request("initialize", {
                "protocolVersion": "2025-11-25", "capabilities": {},
                "clientInfo": {"name": "officerelay-benchmark", "version": "1"},
            })
            self.send("notifications/initialized")
        except BaseException:
            self.__exit__()
            raise
        return self

    def __exit__(self, *_):
        self.proc.stdin.close()
        try:
            self.proc.wait(timeout=5)
        except subprocess.TimeoutExpired:
            self.proc.kill()
            self.proc.wait()
        self.reader.join()
        self.proc.stdout.close()

    def _read(self):
        for line in self.proc.stdout:
            self.replies.put(line)
        self.replies.put(None)

    def send(self, method, params=None, request_id=None):
        message = {"jsonrpc": "2.0", "method": method}
        if request_id is not None:
            message["id"] = request_id
        if params is not None:
            message["params"] = params
        self.proc.stdin.write(json.dumps(message) + "\n")
        self.proc.stdin.flush()

    def request(self, method, params=None):
        self.request_id += 1
        self.send(method, params, self.request_id)
        deadline = time.monotonic() + 120
        while time.monotonic() < deadline:
            try:
                line = self.replies.get(timeout=max(0, deadline - time.monotonic()))
            except Empty:
                break
            if line is None:
                raise RuntimeError(f"MCP session ended during {method}")
            response = json.loads(line)
            if response.get("id") == self.request_id:
                if "error" in response:
                    raise RuntimeError(response["error"])
                return response["result"]
        raise TimeoutError(f"MCP request timed out: {method}")

    def run(self, spec, inputs, destination):
        result = self.request("tools/call", {
            "name": "officerelay_run_job",
            "arguments": {"job_path": str(spec), "input_directory": str(inputs), "output_path": str(destination)},
        })
        if result.get("isError"):
            raise RuntimeError(result["content"])
        return result["structuredContent"]


def run_session(task, lane, directory, fixture_paths, fixtures, round_number, binary, env, attempts):
    inputs = directory / "inputs"
    spec = FIXTURE.parents[1] / "jobs" / f"{task}.json"
    workbook = inputs / WORKBOOKS[task]
    cli = OfficeCLI(env["OFFICERELAY_OFFICECLI"], env)
    with ExitStack() as session:
        setup_start = time.perf_counter()
        mcp = None
        if lane != "officecli-resident":
            budget = CACHE_BYTES if lane == "relay-cache-on" else 0
            mcp = session.enter_context(MCP([binary, "job", "mcp", "--cache-bytes", str(budget)], env))
            tools = mcp.request("tools/list")["tools"]
            equal("OfficeRelay tool list", [tool["name"] for tool in tools], ["officerelay_run_job"])
        session_setup_ms = round((time.perf_counter() - setup_start) * 1000, 3) if mcp is not None else 0
        resident = None
        open_workbook = ExitStack()
        session.enter_context(open_workbook)
        for state, case in STEPS:
            fixture_setup_ms, resident_setup_ms, resident_setup_calls = 0, 0, 0
            if state in ("first", "changed"):
                if resident is not None:
                    start = time.perf_counter()
                    open_workbook.close()
                    resident_setup_ms = (time.perf_counter() - start) * 1000
                    resident_setup_calls = 1
                start = time.perf_counter()
                if inputs.exists():
                    shutil.rmtree(inputs)
                shutil.copytree(fixture_paths[case], inputs)
                fixture_setup_ms = round((time.perf_counter() - start) * 1000, 3)
                if mcp is None:
                    start = time.perf_counter()
                    cli.run("open", workbook, "--json")
                    open_workbook.callback(cli.run, "close", workbook, "--json")
                    resident = workbook_resident(workbook)
                    resident_setup_ms = round(resident_setup_ms + (time.perf_counter() - start) * 1000, 3)
                    resident_setup_calls += 1
            output = directory / state
            if task == "compare-exports" or mcp is None:
                output.mkdir()
            destination = output / "outstanding.xlsx" if task == "compare-exports" else output
            before = hashes(inputs)
            attempt = {"task": task, "lane": lane, "round": round_number, "state": state, "case": case,
                       "input_hashes": before, "exit_passed": False, "artifact_passed": False,
                       "session_setup_ms": session_setup_ms if state == "first" else 0,
                       "fixture_setup_ms": fixture_setup_ms, "resident_setup_ms": resident_setup_ms,
                       "resident_setup_calls": resident_setup_calls}
            calls_before = cli.calls
            with PeakRSS(resident) as memory:
                start = time.perf_counter()
                try:
                    if mcp is None:
                        REFERENCE[task](cli, inputs, output)
                    else:
                        report = mcp.run(spec, inputs, destination)
                        attempt["officecli_calls"] = report["officecli_calls"]
                        attempt["reads"] = report["reads"]
                    attempt["exit_passed"] = True
                except Exception as failure:
                    attempt["error"] = str(failure)
                attempt["elapsed_ms"] = round((time.perf_counter() - start) * 1000, 3)
            attempt.update(memory.metrics())
            if mcp is None:
                attempt["officecli_calls"] = cli.calls - calls_before
            if attempt["exit_passed"]:
                try:
                    equal("original input files", hashes(inputs), before)
                    check(task, fixtures[task][case], inputs, output)
                    if mcp is not None:
                        reads = attempt["reads"]
                        expected = len(before)
                        equal("projection reads per job", reads["source_reads"] + reads["cache_hits"], expected)
                        hit = lane == "relay-cache-on" and state in ("reuse", "reuse_changed")
                        equal("reused projections", reads["cache_hits"], expected if hit else 0)
                        equal("checked snapshots", reads["saved_snapshots"], expected if lane == "relay-cache-on" else 0)
                    attempt["artifact_passed"] = True
                except Exception as failure:
                    attempt["error"] = str(failure)
            attempt["output_hashes"] = hashes(output)
            attempts.append(attempt)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--task", choices=WORKBOOKS)
    parser.add_argument("--rounds", type=int, default=1)
    parser.add_argument("--officecli", default=os.environ.get("OFFICERELAY_OFFICECLI", "officecli"))
    binary = FIXTURE.parents[2] / "bin" / ("officerelay.exe" if os.name == "nt" else "officerelay")
    parser.add_argument("--officerelay", default=os.environ.get("OFFICERELAY_BINARY", str(binary)))
    parser.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()
    if args.rounds < 1:
        parser.error("--rounds must be positive")
    officecli, binary = executable(args.officecli), executable(args.officerelay)
    env = dict(os.environ, OFFICECLI_NO_AUTO_RESIDENT="1", OFFICERELAY_OFFICECLI=officecli)
    payload = FIXTURE.read_bytes()
    fixtures = json.loads(payload)
    cli = OfficeCLI(officecli, env)
    receipt = {
        "fixture_version": fixtures["version"], "fixture_sha256": hashlib.sha256(payload).hexdigest(),
        "host": {"os": platform.system(), "release": platform.release(), "architecture": platform.machine(),
                 "python": platform.python_version()},
        "officecli_version": cli.run("--version").strip(),
        "officecli_sha256": hashlib.sha256(Path(officecli).read_bytes()).hexdigest(),
        "officerelay_sha256": hashlib.sha256(Path(binary).read_bytes()).hexdigest(),
        "rss_interval_ms": INTERVAL_MS, "cache_budget_bytes": CACHE_BYTES, "attempts": [],
    }
    with tempfile.TemporaryDirectory(prefix="officerelay-reuse-") as temporary:
        root = Path(temporary).resolve()
        for task in (args.task,) if args.task else WORKBOOKS:
            (root / task).mkdir()
            paths = {case: root / task / case for case in ("initial", "repeat")}
            for case, path in paths.items():
                prepare(cli, task, fixtures[task][case], path)
            for round_number in range(1, args.rounds + 1):
                offset = (round_number - 1) % len(LANES)
                for lane in LANES[offset:] + LANES[:offset]:
                    run_session(task, lane, root / task / f"{round_number}-{lane}", paths, fixtures,
                                round_number, binary, env, receipt["attempts"])
    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(json.dumps(receipt, indent=2) + "\n", encoding="utf-8")
    return 0 if all(attempt["artifact_passed"] for attempt in receipt["attempts"]) else 1


if __name__ == "__main__":
    raise SystemExit(main())
