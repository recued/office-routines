#!/usr/bin/env python3
"""Compare the installed OfficeCLI with the same commands through OfficeRoutines."""

import argparse
import hashlib
import json
import os
from pathlib import Path
import platform
from queue import Empty, SimpleQueue
import shutil
import signal
import subprocess
import sys
import tempfile
from threading import Thread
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


def interrupt(program, environment, signum, arguments=("mcp",)):
    request = {"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {
        "protocolVersion": "2024-11-05", "capabilities": {},
        "clientInfo": {"name": "ofrt-passthrough", "version": "1"},
    }}
    windows = os.name == "nt"
    options = ({"creationflags": subprocess.CREATE_NEW_PROCESS_GROUP} if windows
               else {"start_new_session": True})
    with subprocess.Popen([program, *arguments], env=environment, stdin=subprocess.PIPE,
                          stdout=subprocess.PIPE, stderr=subprocess.PIPE, bufsize=0, **options) as process:
        try:
            process.stdin.write(json.dumps(request).encode() + b"\n")
            process.stdin.flush()
            ready = SimpleQueue()
            reader = Thread(target=lambda: ready.put(process.stdout.readline()), daemon=True)
            reader.start()
            try:
                response = json.loads(ready.get(timeout=10))
            except Empty as err:
                raise ValueError("OfficeCLI MCP did not initialize") from err
            reader.join()
            if response.get("id") != 1 or "protocolVersion" not in response.get("result", {}):
                raise ValueError(f"unexpected OfficeCLI MCP response: {response}")
            if process.poll() is not None:
                raise ValueError("the MCP process exited before interruption")
            if signum is None:
                process.kill()
            elif windows:
                process.send_signal(signum)
            else:
                os.killpg(process.pid, signum)
            process.wait(timeout=5)
            if signum is None:
                # Keep stdin open while checking EOF. Closing it first would
                # let an orphaned backend exit and hide a process leak.
                output = SimpleQueue()
                Thread(target=lambda: output.put((process.stdout.read(), process.stderr.read())),
                       daemon=True).start()
                try:
                    stdout, stderr = output.get(timeout=5)
                except Empty as err:
                    raise ValueError("backend kept its pipes after the launched PID was killed") from err
                finally:
                    process.stdin.close()
            else:
                stdout, stderr = process.communicate(timeout=5)
            return subprocess.CompletedProcess(process.args, process.returncode, stdout, stderr)
        finally:
            if process.poll() is None:
                if windows:
                    # A child reading stdin can exit when the test closes its pipe.
                    process.stdin.close()
                    process.kill()
                else:
                    os.killpg(process.pid, signal.SIGKILL)
                process.wait()


def windows_console_probe(wrapper, env, signum):
    # Exercise a child that writes during shutdown and chooses its own status.
    script = """
import json
import signal
import sys
import time

def finish(signum, frame):
    time.sleep(0.2)
    print('backend received Ctrl+Break', flush=True)
    print('backend completed shutdown', file=sys.stderr, flush=True)
    raise SystemExit(47)

signal.signal(signal.SIGBREAK, finish)
request = json.loads(sys.stdin.readline())
print(json.dumps({'id': request['id'], 'result': {'protocolVersion': '2024-11-05'}}), flush=True)
while True:
    time.sleep(0.05)
"""
    arguments = ("-c", script)
    direct = interrupt(sys.executable, env, signum, arguments)
    wrapped = interrupt(wrapper, dict(env, OFRT_OFFICECLI=sys.executable), signum, arguments)
    if (direct.returncode, direct.stdout.strip(), direct.stderr.strip()) != (
            47, b"backend received Ctrl+Break", b"backend completed shutdown"):
        raise ValueError("the direct console probe did not finish its interrupt handler")
    return matched("windows_console_backend_shutdown", direct, wrapped)


def resident_handoff(backend, wrapper, env, root, workbook):
    settings = dict(env, OFFICECLI_RESIDENT_FLUSH="off")
    settings.pop("OFFICECLI_NO_AUTO_RESIDENT")
    before = workbook.read_bytes()

    def call(program, *args):
        process = invoke(program, [args[0], workbook.name, *args[1:]], settings, root)
        process.check_returncode()

    call(wrapper, "open")
    try:
        call(backend, "set", "/Sheet1/B2", "--prop", "value=37", "--json")
        if workbook.read_bytes() != before:
            raise ValueError("the resident session did not survive the wrapped open")
        call(backend, "save")
        if xlsx_rows(workbook)[1][1] != 37:
            raise ValueError("the resident save did not persist the edit")
    finally:
        call(backend, "close")
    return {"case": "resident_handoff", "saved_value": 37}


def windows_batch_launcher(backend, wrapper, env, root, workbook):
    shim = root / "Launchers & tools (test) %OFRT_TEST_LITERAL%" / "officecli.cmd"
    shim.parent.mkdir()
    shim.write_bytes(b'@echo off\r\n"%OFRT_TEST_BACKEND%" %*\r\nexit /b %errorlevel%\r\n')
    settings = dict(env, OFRT_OFFICECLI=str(shim), OFRT_TEST_BACKEND=backend,
                    OFRT_TEST_LITERAL="variable expansion changed the value")
    before = workbook.read_bytes()
    text = 'À revoir & 東京 (stock) ^! "quoted" | <review> %OFRT_TEST_LITERAL%'
    write = ["set", workbook.name, "/Sheet1/A2", "--prop", f"value={text}", "--json"]
    direct = invoke(backend, write, settings, root)
    direct.check_returncode()
    workbook.write_bytes(before)
    wrapped = invoke(wrapper, write, settings, root)
    result = matched("windows_batch_launcher_quoted_write", direct, wrapped)
    if xlsx_rows(workbook)[1][0] != text:
        raise ValueError("the batch launcher changed the persisted value")
    return result, settings


def compare(backend, wrapper):
    env = dict(os.environ, OFRT_OFFICECLI=backend, OFFICECLI_NO_AUTO_RESIDENT="1")
    with tempfile.TemporaryDirectory(prefix="ofrt passthrough ") as directory:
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

        results.append(resident_handoff(backend, wrapper, env, root, workbook))
        if os.name == "nt":
            result, settings = windows_batch_launcher(backend, wrapper, env, root, workbook)
            results.append(result)
            direct_stop = interrupt(backend, env, None)
            for name, backend_env in (("native", env), ("batch_launcher", settings)):
                wrapped_stop = interrupt(wrapper, backend_env, None)
                results.append(matched(f"windows_forced_stop_{name}", direct_stop, wrapped_stop))

    interrupt_signals = []
    if os.name == "posix":
        interrupt_signals = [signal.SIGINT, signal.SIGTERM]
    elif os.name == "nt":
        interrupt_signals = [signal.CTRL_BREAK_EVENT]
        results.append(windows_console_probe(wrapper, env, signal.CTRL_BREAK_EVENT))
    signals = {}
    for signum in interrupt_signals:
        direct = interrupt(backend, env, signum)
        wrapped = interrupt(wrapper, env, signum)
        matched(signum.name, direct, wrapped)
        signals[signum.name] = wrapped.returncode
    return {"cases": results, "signals_after_mcp_initialize": signals}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--officecli", default=os.environ.get("OFRT_OFFICECLI", "officecli"))
    wrapper_name = "bin/ofrt.exe" if os.name == "nt" else "bin/ofrt"
    parser.add_argument("--ofrt", default=os.environ.get("OFRT_BINARY", wrapper_name))
    parser.add_argument("--out", required=True, type=Path)
    args = parser.parse_args()
    backend, wrapper = resolve(args.officecli), resolve(args.ofrt)
    result = compare(backend, wrapper)
    receipt = {"platform": platform.platform(),
               "officecli_version": subprocess.check_output([backend, "--version"], text=True).strip(),
               "officecli_sha256": sha256(backend), "officerelay_sha256": sha256(wrapper), **result}
    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(json.dumps(receipt, indent=2) + "\n")


if __name__ == "__main__":
    main()
