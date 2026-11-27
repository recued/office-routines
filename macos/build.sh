#!/bin/bash
set -euo pipefail

root=$(cd "$(dirname "$0")/.." && pwd)
version="${1:-}"
destination="${2:-$root/dist/macos/$version}"
sign="${OFRT_CODESIGN_IDENTITY:-}"
profile="${OFRT_NOTARY_PROFILE:-}"
[[ "$(uname -s)" == Darwin && "$(uname -m)" == arm64 ]] || { printf '%s\n' 'Build this release on an Apple Silicon Mac.' >&2; exit 1; }
[[ "$version" =~ ^([0-9]+)\.([0-9]+)\.([0-9]+)(-rc\.([0-9]+))?$ ]] || { printf '%s\n' 'Use a version such as 0.1.0-rc.1.' >&2; exit 2; }
short_version="${BASH_REMATCH[1]}.${BASH_REMATCH[2]}.${BASH_REMATCH[3]}"
build_number="${BASH_REMATCH[5]:-9999}"
[[ "$build_number" =~ ^[1-9][0-9]{0,3}$ && ( "$version" != *-rc.* || "$build_number" -lt 9999 ) ]] || {
    printf '%s\n' 'Use a release candidate number between 1 and 9998.' >&2
    exit 2
}
[[ -n "$profile" && -n "$sign" && "$sign" != - ]] || {
    printf '%s\n' 'Set OFRT_CODESIGN_IDENTITY to a Developer ID Application identity and OFRT_NOTARY_PROFILE to a notarytool Keychain profile.' >&2
    exit 2
}
if [[ "$destination" != /* ]]; then destination="$PWD/$destination"; fi
[[ ! -e "$destination" && ! -L "$destination" ]] || { printf '%s\n' 'Choose a new release output directory.' >&2; exit 2; }
mkdir -p "$(dirname "$destination")"
work=$(mktemp -d "$(dirname "$destination")/.ofrt-build.XXXXXX")
trap 'rm -rf "$work"' EXIT
source="$work/source"
output="$work/output"
mkdir -p "$source" "$output"

python3 "$root/scripts/release_source.py" snapshot "$version" "$source" > "$work/source.json"
source_id=$(python3 -c 'import json,sys; print(json.load(sys.stdin)["source_sha256"])' < "$work/source.json")

image_root="$work/image"
app="$image_root/OfficeRoutines.app"
contents="$app/Contents"
resources="$contents/Resources"
mkdir -p "$contents/MacOS" "$resources/excel"
(
    cd "$source"
    CGO_ENABLED=0 go build -p 3 -mod=readonly -trimpath -ldflags "-s -w -X main.releaseVersion=$version -X main.releaseSource=$source_id" \
        -o "$contents/MacOS/ofrt" ./cmd/ofrt
    npm --prefix excel-addin ci --ignore-scripts --no-audit --no-fund
    npm --prefix excel-addin run build
    cp -R excel-addin/dist/. "$resources/excel/"
    cp macos/companion.sh "$resources/companion.sh"
    cp LICENSE docs/macos-release.md docs/live-documents.md "$resources/"
    python3 scripts/release_source.py notices "$source" "$resources/THIRD_PARTY_NOTICES.txt" darwin arm64
    swiftc -parse-as-library -O -target arm64-apple-macos13.0 macos/OfficeRoutines.swift macos/WorkbookWindowUI.swift macos/ReportJobs.swift macos/AmountJobs.swift -o "$contents/MacOS/OfficeRoutinesSetup"
)
python3 - "$contents/MacOS/ofrt" "$version" "$work/source.json" "$output/build.json" <<'PY'
import json, pathlib, subprocess, sys
binary, version, source_identity, output = sys.argv[1:]
identity = json.loads(pathlib.Path(source_identity).read_text())
result = subprocess.run([binary, 'job', 'version'], capture_output=True, text=True, timeout=5, check=True)
if json.loads(result.stdout) != {'version': version, 'source_sha256': identity['source_sha256']}:
    raise SystemExit('The packaged CLI did not return its expected build identity.')
pathlib.Path(output).write_text(json.dumps({**identity, 'version': version, 'os': 'darwin', 'architecture': 'arm64'}, indent=2) + '\n')
PY
python3 - "$contents" "$source/excel-addin/manifest.xml" "$version" "$short_version" "$build_number" <<'PY'
import pathlib, plistlib, re, sys
contents, manifest = map(pathlib.Path, sys.argv[1:3])
version, short, build = sys.argv[3:]
info = {
    'CFBundleIdentifier': 'com.recued.officeroutines', 'CFBundleExecutable': 'OfficeRoutinesSetup',
    'CFBundleName': 'OfficeRoutines', 'CFBundleDisplayName': 'OfficeRoutines', 'CFBundlePackageType': 'APPL',
    'CFBundleURLTypes': [{'CFBundleURLName': 'com.recued.officeroutines.jobs', 'CFBundleURLSchemes': ['officeroutines']}],
    'CFBundleShortVersionString': short, 'CFBundleVersion': build, 'OfficeRoutinesVersion': version,
    'LSMinimumSystemVersion': '13.0', 'NSHighResolutionCapable': True,
}
(contents / 'Info.plist').write_bytes(plistlib.dumps(info))
for name in ('manifest.xml', 'word-manifest.xml', 'powerpoint-manifest.xml'):
    updated = re.sub(r'<Version>[0-9.]+</Version>', f'<Version>{short}.{build}</Version>',
                     manifest.with_name(name).read_text(), count=1)
    (contents / 'Resources/excel' / name).write_text(updated)
PY

/usr/bin/codesign --force --options runtime --timestamp --sign "$sign" "$contents/MacOS/ofrt"
/usr/bin/codesign --force --options runtime --timestamp --sign "$sign" "$app"
/usr/bin/codesign --verify --deep --strict "$app"
notarize() {
    /usr/bin/xcrun notarytool submit "$1" --keychain-profile "$profile" --wait --timeout 20m --output-format json > "$2"
    python3 - "$2" <<'PY'
import json, sys
with open(sys.argv[1]) as receipt:
    result = json.load(receipt)
if result.get('status') != 'Accepted':
    raise SystemExit(json.dumps(result))
print('Apple notarization accepted')
PY
}
/usr/bin/ditto -c -k --keepParent "$app" "$work/OfficeRoutines.zip"
notarize "$work/OfficeRoutines.zip" "$output/app-notarization.json"
/usr/bin/xcrun stapler staple "$app"
/usr/bin/xcrun stapler validate "$app"
ln -s /Applications "$image_root/Applications"
dmg="$output/OfficeRoutines-$version-arm64.dmg"
/usr/bin/hdiutil create -quiet -srcfolder "$image_root" -volname "OfficeRoutines $version" -format UDZO "$dmg"
/usr/bin/codesign --force --timestamp --sign "$sign" "$dmg"
/usr/bin/codesign --verify "$dmg"
notarize "$dmg" "$output/notarization.json"
/usr/bin/xcrun stapler staple "$dmg"
/usr/bin/xcrun stapler validate "$dmg"
(
    cd "$output"
    /usr/bin/shasum -a 256 "${dmg##*/}" > SHA256SUMS
)
mv "$output" "$destination"
printf '%s\n' "$destination"
