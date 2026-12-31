#!/usr/bin/env bash
# tools/test-wine.sh - run the test suites on Linux, with Microsoft's own
# cscript.exe (Windows Script 5.7) under Wine. Maintainer-only; see README.md.
#
#   tools/test-wine.sh               every suite, plus the minified bundle
#   tools/test-wine.sh core csv      only these suites
#
# JOBS=<n> suites run at once (default 4), TIMEOUT=<s> per suite (default 180).
#
# Wine's built-in cscript is not usable: it has no WScript.StdIn, and on a script
# error it stops silently with exit code 0. That is also why a suite that prints
# no summary counts as a failure here, whatever its exit code.
set -u

ROOT=$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)
KNOWN="$ROOT/tools/wine-known-failures.txt"
export WINEPREFIX="${JSW_WINEPREFIX:-${XDG_CACHE_HOME:-$HOME/.cache}/jscriptowork-wine}"
export WINEARCH=win32 WINEDEBUG=-all WINEDLLOVERRIDES="mscoree,mshtml="
export CI=true                      # offline HTTP stub, no windows
export TIMEOUT="${TIMEOUT:-180}"

for tool in wine winetricks xvfb-run; do
    command -v "$tool" >/dev/null || { echo "test-wine: $tool is not installed" >&2; exit 2; }
done

mkdir -p "$WINEPREFIX"
exec 9>"$WINEPREFIX.lock"
flock -n 9 || { echo "test-wine: another run is using $WINEPREFIX" >&2; exit 2; }

if [ ! -e "$WINEPREFIX/.jsw-ready" ]; then
    echo "First run: setting up $WINEPREFIX (downloads Windows Script 5.7)..."
    if ! { xvfb-run -a wineboot -i && xvfb-run -a winetricks -q wsh57; } >"$WINEPREFIX/setup.log" 2>&1 9>&-; then
        echo "test-wine: setup failed, see $WINEPREFIX/setup.log" >&2; exit 2
    fi
    touch "$WINEPREFIX/.jsw-ready"
fi

# Work on copies: the suites write next to the launcher, and test-build.js
# deletes and recreates dist/.
WORK=$(mktemp -d); export WORK
# Wine's services (and one dllhost.exe per WMI call) outlive the suites, so stop
# this environment at the end. It is ours alone, and the lock keeps a second run
# from being stopped with it.
trap 'timeout 20 wineboot -k >/dev/null 2>&1 9>&-; rm -rf "$WORK"' EXIT
mkdir "$WORK/logs" "$WORK/main"
tar -C "$ROOT" --exclude=./.git --exclude=node_modules -cf - . | tar -C "$WORK/main" -xf -
cp -r "$WORK/main" "$WORK/build"

if [ $# -gt 0 ]; then
    suites=("$@"); minified=no
else
    suites=(qrcode win build)       # slowest first, so the runs overlap well
    for f in "$ROOT"/bin/tests/test-*.js; do
        s=$(basename "$f" .js); s=${s#test-}
        case $s in qrcode|win|build) ;; *) suites+=("$s") ;; esac
    done
    minified=yes
fi

# One "name|folder|launcher|suite" line per run.
jobs=()
for s in "${suites[@]}"; do
    [ -f "$ROOT/bin/tests/test-$s.js" ] || { echo "test-wine: no such suite: $s" >&2; exit 2; }
    dir=main; [ "$s" = build ] && dir=build
    jobs+=("$s|$dir|bin/launcher.js|$s")
done

if [ "$minified" = yes ]; then
    if [ -d "$ROOT/tools/node_modules/terser" ]; then
        (cd "$WORK/main" && timeout "$TIMEOUT" wine cscript.exe //nologo build.js) >"$WORK/logs/bundle" 2>&1 </dev/null 9>&-
        rm -f "$WORK/main/dist/launcher.min.js"
        if ! grep -q 'Build complete' "$WORK/logs/bundle" ||
           ! node "$ROOT/tools/minify.mjs" --quiet --in "$WORK/main/dist/launcher.js" \
                  --out "$WORK/main/dist/launcher.min.js"; then
            echo "test-wine: could not build the minified bundle" >&2; exit 1
        fi
        for s in core polyfills csv crypto; do jobs+=("min-$s|main|dist/launcher.min.js|$s"); done
    else
        echo "NOTE: minified bundle not tested (run 'npm install' in tools/ first)"
    fi
fi

run_one() {
    IFS='|' read -r name dir launcher suite <<<"$1"
    cd "$WORK/$dir" || exit 1
    timeout -k 5 "$TIMEOUT" wine cscript.exe //nologo "$launcher" "bin/tests/test-$suite.js" \
        </dev/null >"$WORK/logs/$name.raw" 2>&1
    echo $? >"$WORK/logs/$name.exit"
    # A file, not a pipe: Wine's services inherit stdout and would keep it open.
    tr -d '\r' <"$WORK/logs/$name.raw" >"$WORK/logs/$name.log"
}
export -f run_one
printf '%s\n' "${jobs[@]}" | xargs -d '\n' -P "${JOBS:-4}" -I{} bash -c 'run_one "$1"' _ {} 9>&-

bad=0; known_total=0
for j in "${jobs[@]}"; do
    name=${j%%|*}; suite=${j##*|}; log="$WORK/logs/$name.log"
    code=$(cat "$WORK/logs/$name.exit" 2>/dev/null || echo '?')
    result=$(grep -aE '^  (ALL TESTS PASSED|PASSED |FAILED |SKIPPED|NO TESTS RAN)' "$log" | tr -s ' ' | tr '\n' ' ')
    unexpected=(); known=0
    while IFS= read -r line; do
        label="${line#  FAIL  }"; hit=no
        while IFS='|' read -r ks kt; do
            [ "$ks" = "$name" ] && [ -n "$kt" ] && [[ "$label" == "$kt: "* ]] && hit=yes
        done <"$KNOWN"
        if [ $hit = yes ]; then known=$((known + 1)); else unexpected+=("$label"); fi
    done < <(grep -a '^  FAIL  ' "$log")

    status=ok
    if [ -z "$result" ]; then
        status=BROKEN; result=" no summary (exit $code)"
    elif [ ${#unexpected[@]} -gt 0 ]; then
        status=FAIL
    elif [ "$code" != 0 ]; then
        if [ $known -gt 0 ] && [ "$code" = 1 ]; then status=known; else status=FAIL; fi
    fi
    known_total=$((known_total + known))
    printf '%-7s %-14s%s\n' "$status" "$name" "$result"
    for u in ${unexpected[@]+"${unexpected[@]}"}; do echo "          $u"; done
    [ "$status" = BROKEN ] && tail -5 "$log" | sed 's/^/          /'
    case $status in ok|known) ;; *) bad=1 ;; esac
done

echo
[ $known_total -gt 0 ] && echo "$known_total failure(s) are known under Wine (tools/wine-known-failures.txt)."
if [ $bad = 0 ]; then echo "OK - nothing unexpected."; else echo "FAILED - see above."; fi
exit $bad
