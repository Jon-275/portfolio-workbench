#!/usr/bin/env bash
set -euo pipefail

candidate_mode=
case ${1:-} in
  --california-candidate|--state-filing-candidate|--ordered-inputs-candidate|--ordered-state-catalog-candidate|--engine-candidate|--formula-candidate) candidate_mode=$1; shift ;;
esac

if [[ $# -ne 2 ]]; then
  printf 'Usage: %s [--california-candidate|--state-filing-candidate|--ordered-inputs-candidate|--ordered-state-catalog-candidate|--engine-candidate|--formula-candidate] BASELINE.xlsx OUTPUT.xlsm\n' "$0" >&2
  printf 'With no flag it builds the engine workbook: the base plan calculated and both optional analyses unrun.\n' >&2
  printf 'With --formula-candidate it builds the v1.7 formula workbook, kept only until the cutover removes it (K-9).\n' >&2
  printf 'With --engine-candidate it builds the release, then the engine candidate from it (design K-6).\n' >&2
  exit 2
fi

tool_dir=$(cd -- "$(dirname -- "$0")" && pwd)
input_dir=$(cd -- "$(dirname -- "$1")" && pwd)
input="$input_dir/$(basename -- "$1")"
output=$2
[[ "$output" == *.xlsm ]] || { printf 'Choose an .xlsm output for the workbook with the market risk button.\n' >&2; exit 2; }
[[ -f "$input" && ! -e "$output" ]] || { printf 'Use an existing baseline and a new output path.\n' >&2; exit 2; }
if [[ "$candidate_mode" == --engine-candidate && -e "$(dirname -- "$output")/release-example.xlsx" ]]; then
  printf 'Use a new folder for the engine candidate.\n' >&2; exit 2
fi
if [[ "$candidate_mode" == --engine-candidate ]]; then
  # The candidate stays outside the repository or under its ignored scratch/ cache (design K-6, 2.4).
  root=$(cd -- "$tool_dir/.." && pwd -P)
  target=$("${PYTHON_BIN:-python3}" -c 'import os, sys; print(os.path.realpath(os.path.dirname(os.path.abspath(sys.argv[1]))))' "$output")
  case "$target/" in
    "$root/scratch/"*) ;;
    "$root/"*) printf 'Build the engine candidate outside the repository or under scratch/.\n' >&2; exit 2 ;;
  esac
fi
python_bin=${PYTHON_BIN:-python3}
office_bin=${SOFFICE_BIN:-soffice}
if [[ -z "$candidate_mode" ]]; then
  # K9-1: with no flag, build the engine workbook. It authors once, writes the base plan the Python
  # engine prices, refreshes the saved reports in Calc, installs the macros and audits the package.
  SOFFICE_BIN="$office_bin" PYTHONPATH="$tool_dir" "$python_bin" "$tool_dir/example_values.py" "$input" "$output" >/dev/null
  exit 0
fi
# The v1.7 formula workbook: the plain six-state formula model and its state catalog runner.
[[ "$candidate_mode" == --formula-candidate ]] && candidate_mode=--release
output_dir=$(dirname -- "$output")
mkdir -p -- "$output_dir"
temp_dir=$(mktemp -d "$output_dir/.workbook-candidate.XXXXXXXX")
case "$candidate_mode" in
  --ordered-inputs-candidate) set -- --test-ordered-inputs-runtime ;;
  --release|--ordered-state-catalog-candidate|--engine-candidate) set -- --test-ordered-state-catalog-runtime ;;
  --state-filing-candidate) set -- --test-state-filing-runtime ;;
  --california-candidate) set -- --test-california-policy ;;
esac
trap 'rm -rf -- "$temp_dir"' EXIT
mkdir -- "$temp_dir/draft"

"$python_bin" "$tool_dir/model_plan.py" "$@" "$input" "$temp_dir/plan.json"
"$python_bin" "$tool_dir/author_model.py" "$temp_dir/plan.json" "$temp_dir/authored.xlsx"
"$python_bin" "$tool_dir/package_model.py" "$input" "$temp_dir/plan.json" "$temp_dir/authored.xlsx" "$temp_dir/draft/retirement-model.xlsx"
draft="$temp_dir/draft/retirement-model.xlsx"
set --
if [[ "$candidate_mode" == --state-filing-candidate ]]; then
  PYTHONPATH="$tool_dir" "$python_bin" - "$draft" "$temp_dir/draft/release-example.xlsx" <<'PYTHON'
from sys import argv
from xlsx_values import write_values

write_values(argv[1], argv[2], {'Inputs': {'D136': 'FL', 'D137': 'Single'}})
PYTHON
  draft="$temp_dir/draft/release-example.xlsx"
  set -- --test-state-filing-runtime
elif [[ "$candidate_mode" == --ordered-inputs-candidate ]]; then
  # The draft already has the ordered editor and uses the combined market schema.
  set -- --test-state-filing-runtime
elif [[ "$candidate_mode" == --release || "$candidate_mode" == --ordered-state-catalog-candidate || "$candidate_mode" == --engine-candidate ]]; then
  # R1: the release ships with empty market results; the user runs the market analysis first.
  set -- --test-state-catalog-runtime --empty-market-results
fi
"$python_bin" "$tool_dir/native_bootstrap.py" "$draft" \
  "$temp_dir/example/retirement-model.xlsx" --soffice "$office_bin" "$@"
"$python_bin" "$tool_dir/../tests/model_acceptance.py" --release "$temp_dir/example/retirement-model.xlsx"
candidate="$temp_dir/retirement-model.xlsm"
if [[ "$candidate_mode" == --engine-candidate ]]; then
  mkdir -- "$temp_dir/engine"
  PYTHONPATH="$tool_dir" "$python_bin" "$tool_dir/engine_candidate.py" "$temp_dir/example/retirement-model.xlsx" \
    "$temp_dir/engine/retirement-model.xlsx"
  "$python_bin" "$tool_dir/package_macro.py" --engine-candidate "$temp_dir/engine/retirement-model.xlsx" "$candidate"
  "$python_bin" -S -B "$tool_dir/check_workbook_commit.py" --engine-candidate "$candidate"
  # The release example beside it is what B15 compares the candidate with (design K-6).
  "$python_bin" -c 'from os import link; import sys; link(*sys.argv[1:])' "$temp_dir/example/retirement-model.xlsx" \
    "$(dirname -- "$output")/release-example.xlsx"
  "$python_bin" -c 'from os import link; import sys; link(*sys.argv[1:])' "$candidate" "$output"
  exit 0
fi
runner=--state-policy-preflight
audit_mode=$candidate_mode
if [[ "$candidate_mode" == --state-filing-candidate || "$candidate_mode" == --ordered-inputs-candidate ]]; then
  runner=--state-filing-preflight
  audit_mode=--state-filing-candidate
elif [[ "$candidate_mode" == --release ]]; then
  runner=--release
  audit_mode=--state-catalog-candidate
elif [[ "$candidate_mode" == --ordered-state-catalog-candidate ]]; then
  runner=--state-catalog-preflight
  audit_mode=--state-catalog-candidate
fi
"$python_bin" "$tool_dir/package_macro.py" "$runner" "$temp_dir/example/retirement-model.xlsx" "$candidate"
"$python_bin" -S -B "$tool_dir/check_workbook_commit.py" "$audit_mode" "$candidate"
"$python_bin" -c 'from os import link; import sys; link(*sys.argv[1:])' "$candidate" "$output"
