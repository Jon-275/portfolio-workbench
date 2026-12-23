#!/usr/bin/env bash
set -euo pipefail

if [[ $# -ne 2 ]]; then
  printf 'Usage: %s BASELINE.xlsx OUTPUT.xlsm\n' "$0" >&2
  printf 'Builds the workbook: the base plan calculated and both optional analyses unrun.\n' >&2
  exit 2
fi

tool_dir=$(cd -- "$(dirname -- "$0")" && pwd)
input_dir=$(cd -- "$(dirname -- "$1")" && pwd)
input="$input_dir/$(basename -- "$1")"
output=$2
[[ "$output" == *.xlsm ]] || { printf 'Choose an .xlsm output for the workbook with its macro buttons.\n' >&2; exit 2; }
[[ -f "$input" && ! -e "$output" ]] || { printf 'Use an existing baseline and a new output path.\n' >&2; exit 2; }
python_bin=${PYTHON_BIN:-python3}
office_bin=${SOFFICE_BIN:-soffice}
# One route: author once, write the base plan the Python engine prices, refresh the saved reports
# in Calc, install the macros and audit the package.
SOFFICE_BIN="$office_bin" PYTHONPATH="$tool_dir" "$python_bin" "$tool_dir/example_values.py" "$input" "$output" >/dev/null
