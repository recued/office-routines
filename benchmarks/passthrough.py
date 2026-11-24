#!/usr/bin/env python3
"""Compare the installed OfficeCLI with the same commands through OfficeRelay."""

import argparse
import hashlib
import json
import os
from pathlib import Path
import platform
import select
import shutil
import signal
import subprocess
import tempfile
from xml.etree import ElementTree
from zipfile import ZipFile

from artifacts import xlsx_rows
from run import OfficeCLI, edit, write_xlsx


def resolve(name):
    found = shutil.which(name)
    if found is None:
        raise ValueError(f"cannot find executable {name!r}")
    return str(Path(found).resolve())


def sha256(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def invoke(program, args, environment, cwd, stdin=None):
    return subprocess.run([program, *args], cwd=cwd, env=environment, input=stdin,
                          capture_output=True, timeout=30)


def streams(process):
    return process.returncode, process.stdout, process.stderr


def matched(name, direct, wrapped):
    if streams(direct) != streams(wrapped):
        raise ValueError(f"{name}: exit status or output streams differ")
    return {"case": name, "exit_status": direct.returncode,
            "stdout_bytes": len(direct.stdout), "stderr_bytes": len(direct.stderr)}


def saved_parts(file):
    with ZipFile(file) as package:
        parts = {}
        for name in package.namelist():
            content = package.read(name)
            if name == "docProps/custom.xml":
                properties = ElementTree.fromstring(content)
                for field in properties.findall("{*}property[@name='OfficeCLI.LastModified']/{*}lpwstr"):
                    field.text = "timestamp of this invocation"
                content = ElementTree.tostring(properties)
            parts[name] = hashlib.sha256(content).hexdigest()
        return parts


def interrupt(program, environment, signum):
    request = {"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {
        "protocolVersion": "2024-11-05", "capabilities": {},
        "clientInfo": {"name": "officerelay-passthrough", "version": "1"},
    }}
    with subprocess.Popen([program, "mcp"], env=environment, start_new_session=True,
                          stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE) as process:
        try:
            process.stdin.write(json.dumps(request).encode() + b"\n")
            process.stdin.flush()
            ready, _, _ = select.select([process.stdout], [], [], 10)
            if not ready:
                raise ValueError("OfficeCLI MCP did not initialize")
            response = json.loads(process.stdout.readline())
            if response.get("id") != 1 or "protocolVersion" not in response.get("result", {}):
                raise ValueError(f"unexpected OfficeCLI MCP response: {response}")
            os.killpg(process.pid, signum)
            return process.wait(timeout=5)
        finally:
            if process.poll() is None:
                os.killpg(process.pid, signal.SIGKILL)
                process.wait()


def compare(backend, wrapper):
    env = dict(os.environ, OFFICERELAY_OFFICECLI=backend, OFFICECLI_NO_AUTO_RESIDENT="1")
    with tempfile.TemporaryDirectory(prefix="officerelay passthrough ") as directory:
        root = Path(directory)
        filename = "Orders & stock (draft).xlsx"
        workbook = root / filename
        expected = [["Item", "Quantity"], ["0007", 1]]
        write_xlsx(OfficeCLI(backend, env), workbook, expected)
        original = workbook.read_bytes()
        results = []
        for name, arguments, expected_success in (
            ("version", ["--version"], True),
            ("json_read_with_relative_path_and_spaces", ["get", filename, "/Sheet1/A2", "--json"], True),
            ("missing_workbook_json", ["get", "Missing workbook.xlsx", "/Sheet1", "--json"], False),
            ("missing_workbook_stderr", ["get", "Missing workbook.xlsx", "/Sheet1"], False),
        ):
            direct = invoke(backend, arguments, env, root)
            wrapped = invoke(wrapper, arguments, env, root)
            results.append(matched(name, direct, wrapped))
            if (direct.returncode == 0) != expected_success:
                raise ValueError(f"{name}: unexpected exit status: {direct.returncode}")
            if workbook.read_bytes() != original:
                raise ValueError(f"{name}: workbook changed during a read")
            if name.startswith("json_read") and not json.loads(wrapped.stdout).get("success"):
                raise ValueError("OfficeCLI did not return a successful JSON read")
            if name == "missing_workbook_stderr" and not wrapped.stderr:
                raise ValueError("OfficeCLI did not emit the expected error on stderr")

        value = "À revoir – 東京"
        edit_payload = json.dumps([edit("/Sheet1/A2", value=value), edit("/Sheet1/B2", value=27)],
                                  ensure_ascii=False).encode()
        write = ["batch", filename, "--json"]
        direct = invoke(backend, write, env, root, edit_payload)
        if direct.returncode != 0 or not json.loads(direct.stdout).get("success"):
            raise ValueError(f"OfficeCLI batch failed: {direct.stderr!r}")
        direct_parts = saved_parts(workbook)
        workbook.write_bytes(original)
        wrapped = invoke(wrapper, write, env, root, edit_payload)
        results.append(matched("utf8_batch_stdin", direct, wrapped))
        if xlsx_rows(workbook) != [["Item", "Quantity"], [value, 27]] or saved_parts(workbook) != direct_parts:
            raise ValueError("saved workbook parts differ from the direct OfficeCLI edit")

    signals = {}
    if os.name == "posix":
        for signum in (signal.SIGINT, signal.SIGTERM):
            direct = interrupt(backend, env, signum)
            wrapped = interrupt(wrapper, env, signum)
            if direct != wrapped or direct == 0:
                raise ValueError(f"{signum.name}: OfficeCLI exited {direct}, wrapped OfficeCLI exited {wrapped}")
            signals[signum.name] = wrapped
    return {"cases": results, "signals_after_mcp_initialize": signals}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--officecli", default=os.environ.get("OFFICERELAY_OFFICECLI", "officecli"))
    parser.add_argument("--officerelay", default=os.environ.get("OFFICERELAY_BINARY", "bin/officerelay"))
    parser.add_argument("--out", required=True, type=Path)
    args = parser.parse_args()
    backend, wrapper = resolve(args.officecli), resolve(args.officerelay)
    result = compare(backend, wrapper)
    receipt = {"platform": platform.platform(),
               "officecli_version": subprocess.check_output([backend, "--version"], text=True).strip(),
               "officecli_sha256": sha256(backend), "officerelay_sha256": sha256(wrapper), **result}
    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(json.dumps(receipt, indent=2) + "\n")


if __name__ == "__main__":
    main()
