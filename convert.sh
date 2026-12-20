#!/bin/sh
# Convert every .pub given on the command line (or every .pub in /work) to an editable .docx + a .pdf of the free route.
# Output goes to ./out next to the input files.
set -eu
[ "$#" -gt 0 ] || set -- *.pub
mkdir -p out
for pub in "$@"; do
  [ -f "$pub" ] || { echo "not found: $pub" >&2; continue; }
  name=$(basename "$pub" .pub)
  echo "== $name"
  soffice --headless --convert-to odg --outdir out "$pub" >/dev/null
  odg2docx.py "out/$name.odg" "out/$name.docx"
  soffice --headless --convert-to pdf --outdir out "$pub" >/dev/null
  rm -f "out/$name.odg"
done
echo "done: see ./out (NAME.docx = rebuilt, NAME.pdf = LibreOffice's own reading for comparison)"
