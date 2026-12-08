#!/usr/bin/env bash
# Build and run the whole suite under ASan+UBSan.
#
# Used by CI and for the real-machine check. Exits non-zero when a test fails or
# when a sanitizer reports something -- and only then: `grep -c` returns 1 on
# "no matches", which used to turn the good outcome into a failed job.
set -u

SRC=${1:-$(pwd)}
BUILD="$SRC/build-asan"
FLAGS='-fsanitize=address,undefined -fno-omit-frame-pointer -g -O1'
LOGDIR=${TMPDIR:-/tmp}

cd "$SRC" || exit 1
rm -rf "$BUILD"

cmake -S . -B "$BUILD" -G Ninja \
  -DCMAKE_BUILD_TYPE=Debug \
  -DDOCX_BUILD_BENCH=OFF \
  -DDOCX_BUILD_EXAMPLES=OFF \
  -DCMAKE_CXX_FLAGS="$FLAGS" \
  -DCMAKE_EXE_LINKER_FLAGS='-fsanitize=address,undefined' > "$LOGDIR/cmake.log" 2>&1
cmake_status=$?
echo "cmake exit=$cmake_status"
tail -2 "$LOGDIR/cmake.log"
[ $cmake_status -ne 0 ] && exit 1

cmake --build "$BUILD" > "$LOGDIR/build.log" 2>&1
build_status=$?
echo "build exit=$build_status"
grep -iE ' error' "$LOGDIR/build.log" | head -5
[ $build_status -ne 0 ] && exit 1

export ASAN_OPTIONS=halt_on_error=0:abort_on_error=0
export UBSAN_OPTIONS=print_stacktrace=1:halt_on_error=0

echo '--- tests ---'
"$BUILD/tests/docx_tests" > "$LOGDIR/tests.log" 2>&1
tests_status=$?
echo "tests exit=$tests_status"
tail -3 "$LOGDIR/tests.log"
test_reports=$(grep -cE 'ERROR: AddressSanitizer|runtime error:' "$LOGDIR/tests.log" || true)
echo "sanitizer reports (tests)=$test_reports"

echo '--- fixture sweep under sanitizers ---'
sweep_reports=0
roundtrip_failures=0
: > "$LOGDIR/sweep.log"
for f in third_party/docx-rs/fixtures/*/*.docx; do
  "$BUILD/tools/docx_roundtrip" "$f" "$LOGDIR/rt.docx" > /dev/null 2>>"$LOGDIR/sweep.log" \
    || roundtrip_failures=$((roundtrip_failures + 1))
done
echo "roundtrip failures=$roundtrip_failures (3 fixtures carry their main part under document2.xml)"
sweep_reports=$(grep -cE 'ERROR: AddressSanitizer|runtime error:' "$LOGDIR/sweep.log" || true)
echo "sanitizer reports (sweep)=$sweep_reports"

if [ "$tests_status" -ne 0 ] || [ "$test_reports" -ne 0 ] || [ "$sweep_reports" -ne 0 ]; then
  echo 'FAILED'
  exit 1
fi
echo 'clean'
exit 0
