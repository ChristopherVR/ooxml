#!/bin/sh
set -eu

if [ "$#" -ne 1 ]; then
  echo "Usage: sh src/core/scripts/regenerate-print-jpeg.sh /path/to/libjpeg-turbo-package" >&2
  exit 2
fi

library=$(cd "$1" && pwd)
source=$(cd "$(dirname "$0")/../drawingml/jpeg-wasm" && pwd)

cd "$source"
emcc -Oz -I "$library/include" encode.c "$library/lib/libjpeg.a" \
  --no-entry -sEXPORTED_FUNCTIONS=_encode_jpeg,_recompress_jpeg,_malloc,_free \
  -sALLOW_MEMORY_GROWTH=1 -sMALLOC=emmalloc -sMODULARIZE=1 -sEXPORT_ES6=1 \
  -sSINGLE_FILE=1 -sENVIRONMENT=web,worker -o runtime.mjs
sed 's/[[:blank:]]*$//' runtime.mjs > runtime.mjs.trimmed
mv runtime.mjs.trimmed runtime.mjs
