#!/usr/bin/env bash
# macOS sanitizer run. The machine has Xcode and python3 but no cmake/brew, so
# cmake is installed from the PyPI wheel into the user site.
set -u

SRC=${1:-/tmp/docx-src}
BUILD="$SRC/build-asan"
FLAGS='-fsanitize=address,undefined -fno-omit-frame-pointer -g -O1'

cd "$SRC" || exit 1

if ! command -v cmake >/dev/null 2>&1; then
  if [ -x "/usr/local/bin/cmake" ]; then
    PATH="/usr/local/bin:$PATH"
  else
    echo 'installing cmake from PyPI'
    python3 -m pip install --user --quiet cmake 2>/tmp/pip.log || {
      echo 'pip install failed'
      tail -5 /tmp/pip.log
      exit 1
    }
    PYVER=$(python3 -c 'import sys;print("%d.%d" % sys.version_info[:2])')
    PATH="$HOME/Library/Python/$PYVER/bin:$PATH"
  fi
fi
export PATH
echo "cmake: $(command -v cmake $(cmake --version 2>/dev/null | head -1))"
cmake --version | head -1

rm -rf "$BUILD"
cmake -S . -B "$BUILD" -G 'Unix Makefiles' \
  -DCMAKE_BUILD_TYPE=Debug \
  -DDOCX_BUILD_BENCH=OFF \
  -DDOCX_BUILD_EXAMPLES=OFF \
  -DCMAKE_CXX_COMPILER=clang++ \
  -DCMAKE_C_COMPILER=clang \
  -DCMAKE_CXX_FLAGS="$FLAGS" \
  -DCMAKE_EXE_LINKER_FLAGS='-fsanitize=address,undefined' > /tmp/cmake.log 2>&1
echo "cmake exit=$?"
tail -2 /tmp/cmake.log

cmake --build "$BUILD" --parallel 6 > /tmp/build.log 2>&1
echo "build exit=$?"
grep -iE ' error' /tmp/build.log | head -5

# LeakSanitizer is not supported on macOS; asking for it aborts every run.
export ASAN_OPTIONS=halt_on_error=0:abort_on_error=0
export UBSAN_OPTIONS=print_stacktrace=1:halt_on_error=0

echo '--- tests ---'
"$BUILD/tests/docx_tests" > /tmp/tests.log 2>&1
echo "tests exit=$?"
tail -3 /tmp/tests.log
echo '--- sanitizer reports (tests) ---'
grep -cE 'ERROR: AddressSanitizer|runtime error:' /tmp/tests.log || true

echo '--- fixture sweep under sanitizers ---'
fails=0
for f in third_party/docx-rs/fixtures/*/*.docx; do
  "$BUILD/tools/docx_roundtrip" "$f" /tmp/rt.docx > /dev/null 2>>/tmp/sweep.log || fails=$((fails+1))
done
echo "roundtrip failures=$fails"
echo '--- sanitizer reports (sweep) ---'
grep -cE 'ERROR: AddressSanitizer|runtime error:' /tmp/sweep.log || true
