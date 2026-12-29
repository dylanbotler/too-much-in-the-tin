#!/bin/sh
# Types answers into the last sheet and prints what Maureen says. Needs LibreOffice.
#   sh make/test.sh PYTHON
t=$(mktemp -d); here=$(dirname "$0")
try() {
  echo "== $1 / $2 / $3"
  "$PY" "$here/build.py" "$t/t.xlsx" "$1" "$2" "$3" >/dev/null || exit 1
  soffice --headless --convert-to ods --outdir "$t" "$t/t.xlsx" >/dev/null 2>&1
  soffice --headless --convert-to 'csv:Text - txt - csv (StarCalc):44,34,76,1,,0,false,true,false,false,false,7' --outdir "$t" "$t/t.ods" >/dev/null 2>&1
  grep -v '^,*$' "$t"/t-Tell*.csv | cut -c1-150
}
PY=${1:-python3}
try 49.40 "Neil Ormond" ""
try "£41.30" "mr ormond" ""
try 41.3 "Alison Marsh" "urn"
try 12 "Tess" "urn"
try 41.30 "Somebody Else" ""
try 41.30 "tessa crewe" "curtains"
try 41.30 "Tess Ormond " "an Urn"
