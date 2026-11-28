#!/usr/bin/env python3
"""Build MCP Bundles (.mcpb) of a release for the MCP Registry and Claude Desktop.

Run on an Apple Silicon Mac after the release's files are built:

    python3 scripts/build-mcpb.py 0.1.0-rc.20 <release files> <output directory>

The release files are the signed macOS disk image and the portable archives.
Each bundle holds one platform's ofrt, started as `ofrt job mcp` with saved
files limited to one folder the user picks. MCPB names an operating system but
not a processor, so the bundles are Apple Silicon, x64 Windows (which Windows
on Arm also runs), and x64 Linux.
"""

import hashlib
import json
import shutil
import subprocess
import sys
import tarfile
import tempfile
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
MCPB = "@anthropic-ai/mcpb@2.1.2"
REPOSITORY = "https://github.com/recued/office-routines"

BUNDLES = [
    # (bundle platform, MCPB platform, release file, program in the bundle)
    ("darwin-arm64", "darwin", "OfficeRoutines-{v}-arm64.dmg", "ofrt"),
    ("win32-x64", "win32", "officeroutines-{v}-windows-amd64.zip", "ofrt.exe"),
    ("linux-x64", "linux", "officeroutines-{v}-linux-amd64.tar.gz", "ofrt"),
]

LONG_DESCRIPTION = """\
OfficeRoutines gives an AI agent Excel, Word, and PowerPoint files: it reads and
changes them through a locked, verified working copy, creates and copies them
(a copy can be a PDF), and replays saved recipes.

The agent reaches saved files only inside the folder you choose, including its
subfolders. Install [OfficeCLI](https://github.com/iOfficeAI/OfficeCLI#for-humans)
too: OfficeRoutines uses it for Office files.

To change documents open in Office, with undo, install the full release and set
up your agent app with `ofrt job mcp install`.
[Releases](https://github.com/recued/office-routines/releases)
"""


def release_files(dmg, archive, program, work):
    """Copy ofrt and the license files out of a release file into work."""
    server = work / "server"
    server.mkdir(parents=True)
    if dmg:
        mount = Path(tempfile.mkdtemp(prefix="ofrt-dmg-"))
        subprocess.run(["hdiutil", "attach", "-quiet", "-nobrowse", "-readonly", "-mountpoint", mount, archive], check=True)
        try:
            contents = mount / "OfficeRoutines.app" / "Contents"
            # Copying keeps the binary's Developer ID signature.
            shutil.copy2(contents / "MacOS" / "ofrt", server / program)
            shutil.copy2(contents / "Resources" / "THIRD_PARTY_NOTICES.txt", work / "THIRD_PARTY_NOTICES.txt")
        finally:
            subprocess.run(["hdiutil", "detach", "-quiet", mount], check=True)
        shutil.copy2(ROOT / "LICENSE", work / "LICENSE")
        return
    unpacked = Path(tempfile.mkdtemp(prefix="ofrt-archive-"))
    if archive.name.endswith(".zip"):
        with zipfile.ZipFile(archive) as z:
            z.extractall(unpacked)
    else:
        with tarfile.open(archive) as t:
            for member in t.getmembers():
                if member.name.startswith("/") or ".." in Path(member.name).parts:
                    sys.exit(f"{archive.name} holds an unsafe path: {member.name}")
            t.extractall(unpacked)
    (top,) = unpacked.iterdir()
    shutil.copy2(top / program, server / program)
    (server / program).chmod(0o755)
    for name in ("LICENSE", "THIRD_PARTY_NOTICES.txt"):
        shutil.copy2(top / name, work / name)


def tools(program):
    """Ask ofrt for its tools, so the manifest lists what it serves."""
    with tempfile.TemporaryDirectory() as folder:
        process = subprocess.Popen([program, "job", "mcp", "--allow-folder", folder], stdin=subprocess.PIPE,
                                   stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, text=True)
        try:
            def call(message):
                process.stdin.write(json.dumps(message) + "\n")
                process.stdin.flush()
                if "id" not in message:
                    return None
                while True:
                    reply = json.loads(process.stdout.readline())
                    if reply.get("id") == message["id"]:
                        return reply
            call({"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {
                "protocolVersion": "2025-06-18", "capabilities": {}, "clientInfo": {"name": "build-mcpb", "version": "1"}}})
            call({"jsonrpc": "2.0", "method": "notifications/initialized"})
            listed = call({"jsonrpc": "2.0", "id": 2, "method": "tools/list"})["result"]["tools"]
        finally:
            process.terminate()
            process.wait()
    return [{"name": tool["name"], "description": tool["description"].split(". ")[0].rstrip(".") + "."} for tool in listed]


def manifest(version, platform, program, served):
    return {
        "manifest_version": "0.3",
        "name": "officeroutines",
        "display_name": "OfficeRoutines",
        "version": version,
        "description": "Give an AI agent Excel, Word, and PowerPoint files: read, change, create, and copy them, and replay recipes.",
        "long_description": LONG_DESCRIPTION,
        "author": {"name": "Recued", "url": "https://recued.com"},
        "repository": {"type": "git", "url": REPOSITORY},
        "homepage": REPOSITORY,
        "documentation": f"{REPOSITORY}/blob/main/docs/mcp.md",
        "support": f"{REPOSITORY}/issues",
        "license": "MIT",
        "icon": "icon.png",
        "keywords": ["excel", "word", "powerpoint", "office", "officecli", "recipes"],
        "server": {
            "type": "binary",
            "entry_point": f"server/{program}",
            "mcp_config": {
                "command": f"${{__dirname}}/server/{program}",
                "args": ["job", "mcp", "--allow-folder", "${user_config.allowed_folder}"],
            },
        },
        "user_config": {
            "allowed_folder": {
                "type": "directory",
                "title": "Allowed folder",
                "description": "The agent reads and changes saved files only in this folder and its subfolders.",
                "required": True,
                "default": "${DOCUMENTS}",
            },
        },
        "tools": served,
        "compatibility": {"platforms": [platform]},
    }


def main():
    if len(sys.argv) != 4:
        sys.exit("Usage: build-mcpb.py VERSION RELEASE_FILES OUTPUT_DIRECTORY")
    version, files, output = sys.argv[1], Path(sys.argv[2]), Path(sys.argv[3])
    if output.exists():
        sys.exit(f"{output} exists; choose a new output directory.")
    output.mkdir(parents=True)
    served = None
    sums = []
    for name, platform, release, program in BUNDLES:
        archive = files / release.format(v=version)
        work = Path(tempfile.mkdtemp(prefix=f"ofrt-mcpb-{name}-"))
        release_files(release.endswith(".dmg"), archive, program, work)
        if served is None:
            served = tools(work / "server" / program)  # the macOS build runs here
        shutil.copy2(ROOT / "mcpb" / "icon.png", work / "icon.png")
        (work / "manifest.json").write_text(json.dumps(manifest(version, platform, program, served), indent=2) + "\n")
        bundle = output / f"officeroutines-{version}-{name}.mcpb"
        subprocess.run(["npx", "-y", MCPB, "pack", work, bundle], check=True, stdout=subprocess.DEVNULL)
        sums.append(f"{hashlib.sha256(bundle.read_bytes()).hexdigest()}  {bundle.name}")
        shutil.rmtree(work)
        print(bundle)
    (output / "SHA256SUMS").write_text("\n".join(sums) + "\n")


if __name__ == "__main__":
    main()
