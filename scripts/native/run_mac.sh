#!/bin/bash
# Run the live-document checks on a Mac with desktop Office, over SSH.
#
#   scripts/native/run_mac.sh <ssh-host>
#
# Builds ofrt and the pane from this checkout and stages them on the host in a
# new folder under ~/Library/Application Support/OfficeRoutines. It then runs
# the steps in remote.py there: sideload the test manifests, start the
# companion as a GUI LaunchAgent on port 8876, open the fixtures, pair their
# panes, and run the checks. The receipts are copied into .benchmarks/, and
# the run removes what it installed whether or not the checks pass.
set -euo pipefail

host=${1:?usage: scripts/native/run_mac.sh <ssh-host>}
native=$(cd "$(dirname "$0")" && pwd)
repo=$(cd "$native/../.." && pwd)
label=$(date +%Y%m%d-%H%M%S)
stage=$(mktemp -d "${TMPDIR:-/tmp}/ofrt-native.XXXXXX")
trap 'rm -rf "$stage"' EXIT

GOOS=darwin GOARCH=arm64 go -C "$repo" build -o "$stage/ofrt" ./cmd/ofrt
# macOS keys its consent for driving PowerPoint to a program's path and signature.
# A build signed with a stable identity keeps that consent from one run to the next.
if [[ -n "${OFRT_CODESIGN_IDENTITY:-}" ]]; then
    codesign --force --timestamp=none --identifier com.recued.officeroutines.native-checks \
        --sign "$OFRT_CODESIGN_IDENTITY" "$stage/ofrt"
fi
npm --prefix "$repo/excel-addin" run build >/dev/null
remote_home=$(ssh -o BatchMode=yes "$host" 'printf %s "$HOME"')
remote="$remote_home/Library/Application Support/OfficeRoutines/native-$label"
python3 "$native/stage.py" "$repo" "$stage" "$remote" "$label"
tar -C "$stage" -cf - . | ssh -o BatchMode=yes "$host" "mkdir -p '$remote' && chmod 700 '$remote' && tar -C '$remote' -xf -"

step() { ssh -o BatchMode=yes "$host" "cd '$remote' && /usr/bin/python3 remote.py $1"; }
status=0
if step setup; then
    { step open && step pair && step checks; } || status=$?
else
    status=1
fi
step cleanup || status=1

results="$repo/.benchmarks/native-$label"
mkdir -p "$results"
ssh -o BatchMode=yes "$host" "cd '$remote' && tar -cf - commit.txt test-spec.json *-receipt.json 2>/dev/null" | tar -C "$results" -xf - || true
printf 'Receipts: %s\n' "$results"
exit "$status"
