#!/usr/bin/env python3
"""Adapt the implemented OfficeRelay jobs to the benchmark interface."""

import argparse
import os
from pathlib import Path
import subprocess


ROOT = Path(__file__).resolve().parent


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--task", choices=["compare-exports"], required=True)
    parser.add_argument("--inputs", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()
    binary_name = "officerelay.exe" if os.name == "nt" else "officerelay"
    binary = os.environ.get("OFFICERELAY_BINARY", str(ROOT.parent / "bin" / binary_name))
    command = [binary, "job", "run", "--inputs", str(args.inputs),
               "--output", str(args.output / "outstanding.xlsx"),
               str(ROOT / "jobs" / (args.task + ".json"))]
    if os.name == "posix":
        os.execv(binary, command)
    return subprocess.run(command).returncode


if __name__ == "__main__":
    raise SystemExit(main())
