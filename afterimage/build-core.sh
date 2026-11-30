#!/bin/sh
# Pass the path to the afterimage folder in the-raft. Requires Zig 0.13.
set -eu
cd "$(dirname "$0")"
zig cc -target wasm32-wasi -O3 -mexec-model=reactor -Wl,--no-entry -Wl,--strip-all \
  -Wl,--export=prepare -Wl,--export=music -Wl,--export=samples \
  -Wl,--export=heights -Wl,--export=albedo -Wl,--export=skymap \
  -Wl,--export=galaxy -Wl,--export=flow -I"${1:?path to Afterimage sources}" core.c -o core.wasm
