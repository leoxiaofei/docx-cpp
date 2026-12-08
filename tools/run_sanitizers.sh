#!/usr/bin/env bash
# Build and run the whole suite under ASan+UBSan. Used for the real-machine
# sanitizer check; kept in the repo so the run is reproducible.
set -u

SRC=${1:-/tmp/docx-src}
BUILD="$SRC/build-asan"
FLAGS='-fsanitize=address,undefined -fno-omit-frame-pointer -g -O1'

cd "$SRC" || exit 1
rm -rf "$BUILD"

cmake -S . -B "$BUILD" -G Ninja \
  -DCMAKE_BUILD_TYPE=Debug \
  -DDOCX_BUILD_BENCH=OFF \
  -DDOCX_BUILD_EXAMPLES=OFF \
  -DCMAKE_CXX_FLAGS="$FLAGS" \
  -DCMAKE_EXE_LINKER_FLAGS='-fsanitize=address,undefined' > /tmp/cmake.log 2>&1
echo "cmake exit=$?"
tail -2 /tmp/cmake.log

cmake --build "$BUILD" > /tmp/build.log 2>&1
echo "build exit=$?"
grep -iE 'error' /tmp/build.log | head -5

export ASAN_OPTIONS=detect_leaks=1:abort_on_error=0:halt_on_error=0
export UBSAN_OPTIONS=print_stacktrace=1:halt_on_error=0

echo '--- tests ---'
"$BUILD/tests/docx_tests" > /tmp/tests.log 2>&1
echo "tests exit=$?"
tail -3 /tmp/tests.log
echo '--- sanitizer reports (tests) ---'
grep -cE 'ERROR: AddressSanitizer|runtime error:' /tmp/tests.log

echo '--- fixture sweep under sanitizers ---'
if [ -x "$BUILD/tools/docx_roundtrip" ]; then
  fails=0
  for f in third_party/docx-rs/fixtures/*/*.docx; do
    "$BUILD/tools/docx_roundtrip" "$f" /tmp/rt.docx > /dev/null 2>>/tmp/sweep.log || fails=$((fails+1))
  done
  echo "roundtrip failures=$fails"
  echo '--- sanitizer reports (sweep) ---'
  grep -cE 'ERROR: AddressSanitizer|runtime error:' /tmp/sweep.log
fi
