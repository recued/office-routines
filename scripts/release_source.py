"""Select release inputs and collect the notices for a built binary."""

import argparse
import hashlib
import io
import json
import os
from pathlib import Path
import subprocess
import tarfile


ROOT = Path(__file__).resolve().parents[1]


def snapshot(version, destination):
    tag = f"refs/tags/v{version}"
    try:
        commit = subprocess.check_output(
            ["git", "rev-parse", "--verify", f"{tag}^{{commit}}"], cwd=ROOT, text=True,
        ).strip()
    except subprocess.CalledProcessError as error:
        raise SystemExit(f"Create the release tag v{version} before packaging.") from error
    if subprocess.run(
        ["git", "diff", "--quiet", commit, "--", "macos/build.sh", "scripts"],
        cwd=ROOT,
    ).returncode:
        raise SystemExit("Run the packaging scripts from the release tag.")
    archive = subprocess.check_output(["git", "archive", "--format=tar", commit], cwd=ROOT)
    with tarfile.open(fileobj=io.BytesIO(archive)) as source:
        for member in source.getmembers():
            if Path(member.name).is_absolute() or ".." in Path(member.name).parts or not (
                member.isfile() or member.isdir()
            ):
                raise SystemExit(f"Unsupported release source entry {member.name!r}")
        source.extractall(destination)
    return {"commit": commit, "source_sha256": hashlib.sha256(archive).hexdigest()}


def write_notices(source, destination, platform, architecture):
    env = {**os.environ, "GOOS": platform, "GOARCH": architecture, "CGO_ENABLED": "0"}
    format_modules = "{{with .Module}}{{if not .Main}}{{.Path}}|{{.Version}}|{{.Dir}}{{end}}{{end}}"
    packages = subprocess.check_output(
        ["go", "list", "-mod=readonly", "-deps", "-f", format_modules, "./cmd/ofrt"],
        cwd=source, env=env, text=True,
    )
    goroot = Path(subprocess.check_output(["go", "env", "GOROOT"], cwd=source, env=env, text=True).strip())
    go_version = subprocess.check_output(["go", "env", "GOVERSION"], cwd=source, env=env, text=True).strip()
    modules = [("Go standard library", go_version, goroot)]
    for record in sorted(set(packages.splitlines()) - {""}):
        name, version, directory = record.split("|")
        modules.append((name, version, Path(directory)))

    sections = ["Third-party licenses and notices for the bundled ofrt binary"]
    for name, version, directory in modules:
        notices = [
            path for path in sorted(directory.iterdir())
            if path.is_file() and path.name.upper().startswith(("LICENSE", "COPYING", "NOTICE", "PATENTS"))
        ]
        if name == "Go standard library" and directory.name == "libexec" and not (directory / "LICENSE").exists():
            # Homebrew installs LICENSE beside libexec and keeps PATENTS in GOROOT.
            license_path = directory.parent / "LICENSE"
            if license_path.is_file():
                notices.insert(0, license_path)
        if not any(path.name.upper().startswith(("LICENSE", "COPYING")) for path in notices):
            raise SystemExit(f"No license text found for {name} {version}.")
        for notice in notices:
            sections.append(f"{name} {version} ({notice.name})\n\n{notice.read_text(encoding='utf-8').strip()}")
    destination.write_text("\n\n".join(sections) + "\n", encoding="utf-8")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    export = commands.add_parser("snapshot")
    export.add_argument("version")
    export.add_argument("destination", type=Path)
    notices = commands.add_parser("notices")
    notices.add_argument("source", type=Path)
    notices.add_argument("destination", type=Path)
    notices.add_argument("platform")
    notices.add_argument("architecture")
    args = parser.parse_args()
    if args.command == "snapshot":
        print(json.dumps(snapshot(args.version, args.destination)))
    else:
        write_notices(args.source, args.destination, args.platform, args.architecture)
