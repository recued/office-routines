#!/usr/bin/env python3
"""Build the Linux and Windows portable release archives."""

import argparse
import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import tarfile
import tempfile
import zipfile

from release_source import snapshot, write_notices


ROOT = Path(__file__).resolve().parents[1]
MANIFESTS = ("manifest.xml", "word-manifest.xml", "powerpoint-manifest.xml")


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def build_addin(source, destination, manifest_version):
    subprocess.run(["npm", "--prefix", "excel-addin", "ci", "--ignore-scripts", "--no-audit", "--no-fund"],
                   cwd=source, check=True)
    subprocess.run(["npm", "--prefix", "excel-addin", "run", "build"], cwd=source, check=True)
    shutil.copytree(source / "excel-addin/dist", destination)
    for name in MANIFESTS:
        original = (source / "excel-addin" / name).read_text(encoding="utf-8")
        updated, count = re.subn(r"<Version>[0-9.]+</Version>", f"<Version>{manifest_version}</Version>", original, count=1)
        if count != 1:
            raise SystemExit(f"Manifest version not found in {name}")
        (destination / name).write_text(updated, encoding="utf-8")


def build_bundle(source, bundles, output, addin, platform, architecture, version, identity):
    name = f"officeroutines-{version}-{platform}-{architecture}"
    bundle = bundles / name
    bundle.mkdir()
    binary = bundle / ("ofrt.exe" if platform == "windows" else "ofrt")
    source_id = identity["source_sha256"]
    subprocess.run([
        "go", "build", "-mod=readonly", "-trimpath", "-p", "3",
        "-ldflags", f"-s -w -X main.releaseVersion={version} -X main.releaseSource={source_id}",
        "-o", str(binary), "./cmd/ofrt",
    ], cwd=source, env={**os.environ, "GOOS": platform, "GOARCH": architecture, "CGO_ENABLED": "0"}, check=True)
    for relative in ("LICENSE", "docs/portable-install.md"):
        shutil.copy2(source / relative, bundle / Path(relative).name)
    write_notices(source, bundle / "THIRD_PARTY_NOTICES.txt", platform, architecture)
    if platform == "windows":
        for script in ("install.ps1", "office-pilot.ps1", "office-desktop.ps1"):
            shutil.copy2(source / "windows" / script, bundle / script)
        shutil.copytree(addin, bundle / "addin")
    else:
        shutil.copy2(source / "linux/install.sh", bundle / "install.sh")
        (bundle / "install.sh").chmod(0o755)
    checks = [binary]
    if platform == "windows":
        checks.extend(bundle / name for name in ("office-pilot.ps1", "office-desktop.ps1"))
        checks.extend(path for path in sorted((bundle / "addin").rglob("*")) if path.is_file())
    (bundle / "SHA256SUMS").write_text(
        "".join(f"{digest(path)}  {path.relative_to(bundle).as_posix()}\n" for path in checks), encoding="ascii")
    (bundle / "build.json").write_text(json.dumps({
        **identity, "version": version, "os": platform, "architecture": architecture,
    }, indent=2) + "\n", encoding="utf-8")
    if platform == "windows":
        artifact = output / (name + ".zip")
        with zipfile.ZipFile(artifact, "x", zipfile.ZIP_DEFLATED) as archive:
            for path in sorted(bundle.rglob("*")):
                if path.is_file():
                    archive.write(path, path.relative_to(bundles))
    else:
        artifact = output / (name + ".tar.gz")
        with tarfile.open(artifact, "w:gz") as archive:
            archive.add(bundle, arcname=name)
    print(artifact.name, flush=True)
    return artifact


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("version")
    parser.add_argument("destination", nargs="?")
    args = parser.parse_args()
    version = re.fullmatch(r"(\d+\.\d+\.\d+)(?:-rc\.([1-9]\d{0,3}))?", args.version)
    if not version or (version[2] and int(version[2]) >= 9999):
        parser.error("use a version such as 0.1.0-rc.13")
    destination = Path(args.destination or ROOT / "dist" / "portable" / args.version).absolute()
    if destination.exists() or destination.is_symlink():
        parser.error("choose a new release output directory")
    destination.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix=".ofrt-portable-", dir=destination.parent) as temporary:
        work = Path(temporary)
        source, bundles, output, addin = (work / part for part in ("source", "bundles", "output", "addin"))
        bundles.mkdir()
        output.mkdir()
        identity = snapshot(args.version, source)
        build_addin(source, addin, f"{version[1]}.{version[2] or 9999}")
        artifacts = [
            build_bundle(source, bundles, output, addin, platform, architecture, args.version, identity)
            for platform in ("linux", "windows")
            for architecture in ("amd64", "arm64")
        ]
        (output / "SHA256SUMS").write_text(
            "".join(f"{digest(path)}  {path.name}\n" for path in artifacts), encoding="ascii")
        (output / "build.json").write_text(json.dumps({
            **identity, "version": args.version, "archives": [path.name for path in artifacts],
        }, indent=2) + "\n", encoding="utf-8")
        if destination.exists() or destination.is_symlink():
            raise SystemExit("The release output directory was created during the build")
        output.rename(destination)
    print(destination)


if __name__ == "__main__":
    main()
