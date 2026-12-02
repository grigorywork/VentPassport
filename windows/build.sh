#!/usr/bin/env bash
set -euo pipefail

windows_dir="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd -P)"
repository="$(cd -- "$windows_dir/.." && pwd -P)"
input="${1:-"$repository/dist/ventilation-passport.html"}"
output="${2:-"$repository/dist/VentilationPassports.exe"}"
go_command="${VENTILATION_GO:-go}"

if [[ ! -s "$input" ]]; then
    printf 'Application HTML is missing or empty: %s\n' "$input" >&2
    exit 1
fi

if ! compiler="$(command -v -- "$go_command")"; then
    printf 'Go compiler not found: %s\n' "$go_command" >&2
    exit 1
fi

compiler="$(cd -- "$(dirname -- "$compiler")" && pwd -P)/$(basename -- "$compiler")"
mkdir -p -- "$(dirname -- "$output")"
output="$(cd -- "$(dirname -- "$output")" && pwd -P)/$(basename -- "$output")"

stage="$(mktemp -d)"
trap 'rm -rf -- "$stage"' EXIT

shopt -s nullglob
cp -- "$windows_dir/go.mod" "$windows_dir"/*.go "$windows_dir"/*.syso "$stage/"
cp -- "$input" "$stage/payload.html"

(
    cd -- "$stage"
    CGO_ENABLED=0 GOOS=windows GOARCH=amd64 GOWORK=off "$compiler" build \
        -trimpath -buildvcs=false -ldflags="-s -w -H windowsgui" -o "$output" .
)
printf 'Built %s\n' "$output"
