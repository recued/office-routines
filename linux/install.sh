#!/bin/sh
set -eu

usage() {
    printf '%s\n' 'Usage: ./install.sh [--bin-dir DIRECTORY]'
    printf '%s\n' 'Installs the bundled OfficeRoutines binary. The default is ~/.local/bin.'
}

fail() {
    printf '%s\n' "$*" >&2
    exit 1
}

case "${1:-}" in
    -h|--help) usage; exit 0 ;;
    --bin-dir)
        [ "$#" -eq 2 ] && [ -n "$2" ] || { usage >&2; exit 2; }
        bin_dir=$2
        ;;
    '')
        [ "$#" -eq 0 ] || { usage >&2; exit 2; }
        bin_dir="${HOME:?Set HOME or use --bin-dir}/.local/bin"
        ;;
    *) usage >&2; exit 2 ;;
esac

[ "$(uname -s)" = Linux ] || fail 'Use this installer on Linux.'
bundle=$(CDPATH= cd -- "$(dirname -- "$0")" && pwd -P)
[ -f "$bundle/ofrt" ] && [ -f "$bundle/SHA256SUMS" ] ||
    fail 'Extract the full OfficeRoutines Linux archive before installing.'
(cd "$bundle" && sha256sum -c SHA256SUMS)

mkdir -p -- "$bin_dir"
bin_dir=$(CDPATH= cd -- "$bin_dir" && pwd -P)
destination="$bin_dir/ofrt"
if [ -L "$destination" ] || { [ -e "$destination" ] && [ ! -f "$destination" ]; }; then
    fail "Choose a bin directory with a regular OfficeRoutines destination: $destination"
fi
if [ "$destination" = "$bundle/ofrt" ]; then
    fail 'Choose an install directory outside the extracted bundle.'
fi

staged=$(mktemp "$bin_dir/.ofrt.XXXXXXXX")
cleanup() {
    if [ -f "$staged" ]; then rm -- "$staged"; fi
}
trap cleanup EXIT
trap 'exit 130' INT
trap 'exit 143' TERM
install -m 0755 -- "$bundle/ofrt" "$staged"
version=$("$staged" job version) || fail 'The bundled binary could not run. Choose the archive for this Linux architecture.'
mv -T -- "$staged" "$destination"

printf 'Installed %s\n%s\n' "$destination" "$version"
case ":${PATH:-}:" in
    *":$bin_dir:"*) ;;
    *) printf 'Add %s to your PATH to use the ofrt command.\n' "$bin_dir" ;;
esac
