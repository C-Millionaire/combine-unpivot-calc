#!/bin/bash
# Build dist/combine-unpivot-<version>.oxt
set -euo pipefail
cd "$(dirname "$0")"
v=$(grep -oP '<version value="\K[^"]+' ext/description.xml)
python3 -m py_compile ext/combine_unpivot.py ext/pythonpath/combine_unpivot_core.py
find ext -name __pycache__ -prune -exec rm -r {} +
out="$PWD/dist/combine-unpivot-$v.oxt"; rm -f "$out"
(cd ext && zip -qrX "$out" .)
echo "$out"
