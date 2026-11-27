#!/bin/bash
set -euo pipefail
umask 077

resources=$(cd "$(dirname "$0")" && pwd)
binary="$resources/../MacOS/ofrt"
picker="$resources/../MacOS/OfficeRoutinesSetup"
state="${OFRT_MAC_STATE:-${OFFICERELAY_MAC_STATE:-}}"
if [[ -z "$state" ]]; then
    legacy="$HOME/Library/Application Support/OfficeRelay"
    if [[ -e "$legacy" || -L "$legacy" ]]; then
        state="$legacy"
    else
        state="$HOME/Library/Application Support/OfficeRoutines"
    fi
fi
port="${OFRT_MAC_PORT:-${OFFICERELAY_MAC_PORT:-8765}}"
[[ "$state" == /* && "$port" =~ ^[1-9][0-9]{0,4}$ && "$port" -le 65535 ]] || {
    printf '%s\n' 'Choose an absolute state directory and a valid companion port.' >&2
    exit 2
}
label=com.recued.officeroutines
legacy_label=com.recued.officerelay
if [[ "$port" != 8765 ]]; then
    label="$label.$port"
    legacy_label="$legacy_label.$port"
fi
domain="gui/$(/usr/bin/id -u)"
target="$domain/$label"
legacy_target="$domain/$legacy_label"
agent_dir="$HOME/Library/LaunchAgents"
agent="$agent_dir/$label.plist"
legacy_agent="$agent_dir/$legacy_label.plist"
connection="$state/connection-$port.json"
cert="$state/tls/localhost.crt"
# Use the caller's search path for OfficeCLI and the usual paths for setup utilities.
officecli_search_path="$PATH"
export PATH="/opt/homebrew/bin:/usr/local/bin:/usr/bin:/bin:/usr/sbin:/sbin"

fail() { printf '%s\n' "$*" >&2; exit 1; }

prepare() {
    mkdir -p "$state"
    if [[ "$transport" == https ]]; then
        "$binary" job local-cert --directory "$state/tls"
    fi
}

agent_setting() {
    local path="${2:-$agent}"
    /usr/bin/plutil -extract "EnvironmentVariables.OFRT_$1" raw -o - "$path" 2>/dev/null ||
        /usr/bin/plutil -extract "EnvironmentVariables.OFFICERELAY_$1" raw -o - "$path" 2>/dev/null
}

owned_agent() {
    local path="${1:-$agent}"
    [[ -f "$path" && ! -L "$path" ]] &&
        [[ "$(agent_setting MANAGED_STATE "$path")" == "$state" ]]
}

selected_transport() {
    local selected="${OFRT_MAC_TRANSPORT:-${OFFICERELAY_MAC_TRANSPORT:-}}"
    if [[ -z "$selected" ]]; then
        if owned_agent; then
            selected=$(agent_setting MANAGED_TRANSPORT) || selected=https
        elif owned_agent "$legacy_agent"; then
            selected=$(agent_setting MANAGED_TRANSPORT "$legacy_agent") || selected=https
        elif [[ -f "$cert" ]]; then
            selected=https
        else
            selected=http
        fi
    fi
    case "$selected" in
        http|https) printf '%s\n' "$selected" ;;
        *) fail 'Set OFRT_MAC_TRANSPORT to http or https.' ;;
    esac
}

transport=$(selected_transport)

loaded() { /bin/launchctl print "$target" >/dev/null 2>&1; }
legacy_loaded() { /bin/launchctl print "$legacy_target" >/dev/null 2>&1; }
reachable() { "$binary" job pairing-code --excel "$connection" >/dev/null 2>&1; }

start() {
    prepare
    local office version draft backup was_loaded=0 migrate=0
    office=$(PATH="$officecli_search_path" "$binary" job doctor --officecli-path) ||
        fail 'Install OfficeCLI or set OFRT_OFFICECLI to its executable.'
    version=$(PATH="$officecli_search_path" OFRT_OFFICECLI="$office" "$binary" --version)
    [[ -n "$version" ]] || fail 'OfficeCLI returned no version.'
    mkdir -p "$agent_dir"
    if [[ -e "$agent" || -L "$agent" ]] || loaded; then
        owned_agent || fail 'This LaunchAgent label is already in use by another setup.'
    fi
    if [[ -e "$legacy_agent" || -L "$legacy_agent" ]] || legacy_loaded; then
        owned_agent "$legacy_agent" || fail 'An earlier companion label belongs to another setup.'
        migrate=1
    fi
    draft=$(mktemp "$agent_dir/.ofrt.XXXXXX")
    backup=$(mktemp "$agent_dir/.ofrt-backup.XXXXXX")
    trap "$(printf 'rm -f -- %q %q' "$draft" "$backup")" EXIT
    rm "$draft"
    /usr/bin/plutil -create xml1 "$draft"
    /usr/bin/plutil -insert Label -string "$label" "$draft"
    /usr/bin/plutil -insert ProgramArguments -json '[]' "$draft"
    local args=("$binary" job serve --port "$port" --transport "$transport"
        --addin "$resources/excel" --connection "$connection" --enrollment "$state/excel-$port.enrollment"
        --recipes "$state/recipes" --desktop "$resources/../.." --private-pairing-code)
    if [[ "$transport" == https ]]; then
        args+=(--cert "$cert" --key "$state/tls/localhost.key")
    fi
    [[ ! -f "$state/workbooks.json" ]] || args+=(--workbooks "$state/workbooks.json")
    local i
    for ((i=0; i<${#args[@]}; i++)); do
        /usr/bin/plutil -insert "ProgramArguments.$i" -string "${args[$i]}" "$draft"
    done
    /usr/bin/plutil -insert RunAtLoad -bool YES "$draft"
    /usr/bin/plutil -insert KeepAlive -bool YES "$draft"
    /usr/bin/plutil -insert Umask -integer 63 "$draft"
    /usr/bin/plutil -insert StandardErrorPath -string "$state/companion.log" "$draft"
    /usr/bin/plutil -insert EnvironmentVariables -json '{}' "$draft"
    /usr/bin/plutil -insert EnvironmentVariables.OFRT_MANAGED_STATE -string "$state" "$draft"
    /usr/bin/plutil -insert EnvironmentVariables.OFRT_MANAGED_TRANSPORT -string "$transport" "$draft"
    /usr/bin/plutil -insert EnvironmentVariables.OFRT_BUILD -string "$("$binary" job version)" "$draft"
    /usr/bin/plutil -insert EnvironmentVariables.OFRT_OFFICECLI -string "$office" "$draft"
    /usr/bin/plutil -insert EnvironmentVariables.PATH -string "$officecli_search_path" "$draft"
    /usr/bin/plutil -insert EnvironmentVariables.OFRT_MAC_PICKER -string "$picker" "$draft"
    /usr/bin/plutil -lint "$draft" >/dev/null
    [[ ! -f "$agent" ]] || cp "$agent" "$backup"
    if loaded; then
        if [[ "$migrate" == 0 ]] && cmp -s "$agent" "$draft" && reachable; then
            printf 'OfficeRoutines companion is running at %s://localhost:%s.\n' "$transport" "$port"
            return
        fi
        was_loaded=1
        /bin/launchctl bootout "$target"
    fi
    if legacy_loaded; then
        if ! /bin/launchctl bootout "$legacy_target"; then
            [[ "$was_loaded" != 1 ]] || /bin/launchctl bootstrap "$domain" "$agent"
            fail 'The earlier companion could not be stopped.'
        fi
        was_loaded=2
    fi
    if /usr/bin/nc -4 -z -G 1 127.0.0.1 "$port" 2>/dev/null ||
       /usr/bin/nc -6 -z -G 1 ::1 "$port" 2>/dev/null; then
        restore_service "$was_loaded"
        fail "Local port $port is already in use."
    fi
    if ! mv -f "$draft" "$agent"; then
        restore_service "$was_loaded"
        fail 'Could not write the OfficeRoutines LaunchAgent.'
    fi
    if /bin/launchctl bootstrap "$domain" "$agent"; then
        for _ in {1..30}; do
            if reachable; then
                if [[ "$migrate" == 1 ]] && ! rm -f -- "$legacy_agent"; then
                    break
                fi
                printf 'OfficeRoutines companion is running at %s://localhost:%s.\n' "$transport" "$port"
                return
            fi
            sleep 0.2
        done
        /bin/launchctl bootout "$target" || true
    fi
    if [[ -s "$backup" ]]; then
        mv -f "$backup" "$agent"
    else
        rm -f "$agent"
    fi
    restore_service "$was_loaded"
    fail "OfficeRoutines could not start. Service diagnostics are in $state/companion.log."
}

restore_service() {
    case "$1" in
        1) /bin/launchctl bootstrap "$domain" "$agent" ;;
        2) /bin/launchctl bootstrap "$domain" "$legacy_agent" ;;
    esac
}

stop() {
    if loaded; then
        owned_agent || fail 'This LaunchAgent label belongs to another setup.'
        /bin/launchctl bootout "$target"
    fi
    printf '%s\n' 'OfficeRoutines companion stopped.'
}

trust() {
    if [[ "$transport" == http ]]; then
        printf '%s\n' 'This setup uses local HTTP. Certificate trust applies to an HTTPS setup.'
        return
    fi
    prepare
    if ! /usr/bin/security verify-cert -c "$cert" -p ssl -s localhost -L >/dev/null 2>&1; then
        /usr/bin/security add-trusted-cert -r trustRoot -p ssl -s localhost "$cert"
    fi
    /usr/bin/security verify-cert -c "$cert" -p ssl -s localhost -L >/dev/null
    printf '%s\n' 'The local HTTPS certificate is trusted.'
}

install_pane() {
    local app="$1" bundle manifest
    case "$app" in
        Excel) bundle=com.microsoft.Excel; manifest=manifest.xml ;;
        Word) bundle=com.microsoft.Word; manifest=word-manifest.xml ;;
        PowerPoint) bundle=com.microsoft.Powerpoint; manifest=powerpoint-manifest.xml ;;
        *) fail 'Choose Excel, Word, or PowerPoint.' ;;
    esac
    local pane="$HOME/Library/Containers/$bundle/Data/Documents/wef/OfficeRoutines-test.xml"
    local legacy_pane="${pane%/*}/OfficeRelay-test.xml"
    if [[ ! -e "$pane" && ! -L "$pane" && ( -e "$legacy_pane" || -L "$legacy_pane" ) ]]; then
        pane="$legacy_pane"
    fi
    local source="$resources/excel/$manifest"
    local id
    id=$(/usr/bin/sed -n 's/.*\(<Id>[a-fA-F0-9-]*<\/Id>\).*/\1/p' "$source")
    [[ -n "$id" ]] || fail "The $app test manifest is missing or invalid."
    local parent="${pane%/wef/*}"
    [[ -d "$parent" ]] || fail "Open $app once to create its user container."
    mkdir -p "${pane%/*}"
    if [[ -e "$pane" || -L "$pane" ]]; then
        [[ -f "$pane" && ! -L "$pane" ]] && /usr/bin/grep -Fq "$id" "$pane" ||
            fail 'An unrelated manifest occupies the OfficeRoutines test manifest path.'
    fi
    local draft
    draft=$(mktemp "${pane%/*}/.ofrt.XXXXXX")
    trap "$(printf 'rm -f -- %q' "$draft")" EXIT
    /usr/bin/sed "s|https://localhost:8765/|$transport://localhost:$port/|g" "$source" > "$draft"
    mv -f "$draft" "$pane"
    printf '%s\n' "$app test pane installed. Reopen $app to load the manifest."
}

case "${1:-status}" in
    prepare) prepare ;;
    start) start ;;
    stop) stop ;;
    trust) trust ;;
    install-test-pane) install_pane Excel ;;
    install-word-pane) install_pane Word ;;
    install-powerpoint-pane) install_pane PowerPoint ;;
    pairing-code|forget-excel) "$binary" job "$1" --excel "$connection" ;;
    uninstall-service)
        stop
        if [[ -e "$agent" || -L "$agent" ]]; then
            owned_agent || fail 'This LaunchAgent label belongs to another setup.'
            rm "$agent"
        fi
        ;;
    status)
        PATH="$officecli_search_path" "$binary" job doctor --excel "$connection"
        ;;
    *) fail 'Choose prepare, start, stop, trust, install-test-pane, install-word-pane, install-powerpoint-pane, pairing-code, forget-excel, status, or uninstall-service.' ;;
esac
