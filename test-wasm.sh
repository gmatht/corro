#!/usr/bin/env bash
# One command to try corro in a browser.
#
#     ./test-wasm.sh              # install what is missing, build, smoke test, serve
#     ./test-wasm.sh --fresh      # rebuild the module even if web/ looks current
#     ./test-wasm.sh --no-install # never install anything; report everything missing
#     ./test-wasm.sh --build-only # build the module and stop (what CI's wasm.yml checks)
#     ./test-wasm.sh --no-smoke   # build and serve, do not drive a browser
#     ./test-wasm.sh --open       # ... and hand the URL to the desktop browser
#     PORT=9000 ./test-wasm.sh    # serve on another port
#
# Run it from the repo root. It checks every prerequisite first, installs the
# ones that need no password (a rustup target, the wasm-bindgen CLI into
# ~/.cargo, Playwright's Chromium into ~/.cache), builds with the same cargo
# commands `.github/workflows/wasm.yml` runs, runs `scripts/wasm_smoke.mjs`
# against a server, and leaves that server up; open the printed URL, Ctrl+C
# stops it. It wraps the existing pieces -- `scripts/serve-wasm.sh` serves
# `web/`, the smoke test drives it -- rather than replacing them.
#
# Exit codes: 0 built and (if run) the smoke test passed, 1 a check or the
# build failed, 2 a prerequisite is missing and was not installed.
#
set -euo pipefail

if [ "${WASM_TEST_DEBUG:-0}" = 1 ]; then
    set -x
fi
SCRIPT_DIR=$(cd "$(dirname "$0")" && pwd -P)
# The check below needs `die`; everything before the argument loop uses plain
# printf so an early failure has no ordering dependency on the helpers.
die() { printf 'error: %s\n' "$*" >&2; exit 2; }
# The repo root is the cwd, and it has to *be* the checkout: this script lives
# in the repo root and is run as `./test-wasm.sh`. Deriving the parent from
# `$0` was tried and is wrong whenever the script is found through a relative
# `..`; and a checkout that is not the cwd is a mistake worth reporting (the
# build would run in the wrong tree) rather than silently working around.
ROOT=$PWD
if [ ! -f "$ROOT/Cargo.toml" ] || [ ! -d "$ROOT/rustxWidgets" ] || [ ! -f "$ROOT/web/index.html" ]; then
    die "run this from the corro checkout, e.g.
    cd /path/to/corro && ./test-wasm.sh [options]
    (the cwd was $ROOT)"
fi

PORT="${PORT:-8099}"
URL_="http://127.0.0.1:$PORT/"
TOOLCHAIN="${WASM_TOOLCHAIN:-stable}"
TARGET=wasm32-unknown-unknown
OUT="$ROOT/web"

DO_INSTALL=1
DO_SMOKE=1
DO_SERVE=1
DO_OPEN=0
FRESH=0
for arg in "$@"; do
    case "$arg" in
        --fresh)        FRESH=1 ;;
        --no-install)   DO_INSTALL=0 ;;
        --no-smoke)     DO_SMOKE=0 ;;
        --build-only)   DO_SMOKE=0; DO_SERVE=0 ;;
        --serve-only)   DO_SMOKE=0 ;;
        --open)         DO_OPEN=1 ;;
        -h|--help)      sed -n '2,19p' "$ROOT/test-wasm.sh" | sed 's/^# \{0,1\}//'; exit 0 ;;
        *) printf 'unknown argument: %s (try --help)\n' "$arg" >&2; exit 2 ;;
    esac
done

say()  { printf '%s\n' "$*"; }
step() { printf '\n== %s\n' "$*"; }
warn() { printf 'warning: %s\n' "$*" >&2; }
# The repo's `grep` may be a ripgrep wrapper, which reads a bundled short
# cluster (`-oE`) as an unknown flag. Separated flags mean the same thing to
# both; scripts/serve-wasm.sh learned this the same way.
pinned() {
    grep -o -E -- '^wasm-bindgen = "=([0-9.]+)"' "$ROOT/Cargo.toml" \
        | grep -o -E -- '[0-9]+\.[0-9]+\.[0-9]+' | head -1
}
# Same search as wasm_smoke.mjs, so a missing browser is reported up front
# rather than after a several-minute build. Newest Playwright build first.
find_chrome() {
    if [ -n "${CHROME:-}" ]; then printf '%s\n' "$CHROME"; return; fi
    for p in chromium chromium-browser google-chrome google-chrome-stable; do
        if command -v "$p" >/dev/null; then command -v "$p"; return; fi
    done
    if [ -d "$HOME/.cache/ms-playwright" ]; then
        command find "$HOME/.cache/ms-playwright" -maxdepth 3 -type f \
            \( -name chrome -o -name chrome-headless-shell \) 2>/dev/null \
            | sort -r | head -1
    fi
}

# --- 0. prerequisites, all of them, before anything is built ----------------
# Initialised explicitly because an empty array is "unbound" to bash < 4.4,
# and the oldest macOS bash is 3.2.
MISSING=""
missing() { MISSING="$MISSING
  - $1"; }

step "checking prerequisites"

command -v cargo  >/dev/null || missing "cargo (install rustup: https://rustup.rs)"
command -v python3 >/dev/null || missing "python3 (serves web/)"
command -v curl   >/dev/null || missing "curl (polls the server)"

if command -v rustup >/dev/null; then
    # rust-toolchain.toml pins nightly, which has no wasm32 std on most
    # machines; the build pins +stable, as CI's wasm.yml does. A missing
    # toolchain is named, not installed: rustup's own message is the right one.
    if ! rustup run "$TOOLCHAIN" rustc --version >/dev/null 2>&1; then
        missing "the '$TOOLCHAIN' toolchain (rustup toolchain install $TOOLCHAIN)"
    elif ! rustup target list --toolchain "$TOOLCHAIN" --installed 2>/dev/null | grep -q -x -- "$TARGET"; then
        if [ "$DO_INSTALL" = 1 ]; then
            step "installing $TARGET for $TOOLCHAIN"
            rustup target add "$TARGET" --toolchain "$TOOLCHAIN"
        else
            missing "the $TARGET target for $TOOLCHAIN (rustup target add $TARGET --toolchain $TOOLCHAIN)"
        fi
    fi
else
    missing "rustup (the wasm32 target is installed through it)"
fi

PIN=$(pinned)
[ -n "$PIN" ] || die "no exact \`wasm-bindgen = \"=x.y.z\"\` pin in Cargo.toml"

# The CLI must be the crate's exact version or wasm-bindgen refuses the module.
# A *different* version is reported, not silently replaced: `cargo install
# --force` recompiles the CLI for a minute or two, which is a choice.
BINDGEN_OK=0
if command -v wasm-bindgen >/dev/null; then
    HAVE=$(wasm-bindgen --version | grep -o -E -- '[0-9]+\.[0-9]+\.[0-9]+' | head -1)
    if [ "$HAVE" = "$PIN" ]; then
        BINDGEN_OK=1
        say "ok   wasm-bindgen CLI $HAVE (matches the Cargo.toml pin)"
    else
        missing "wasm-bindgen CLI $PIN, but $HAVE is installed -- cargo install wasm-bindgen-cli --version $PIN --locked --force"
    fi
elif [ "$DO_INSTALL" = 1 ]; then
    step "installing wasm-bindgen-cli $PIN (one-time, a few minutes)"
    cargo install wasm-bindgen-cli --version "$PIN" --locked \
        || die "wasm-bindgen-cli $PIN failed to install (see above)"
    BINDGEN_OK=1
else
    missing "wasm-bindgen CLI $PIN (cargo install wasm-bindgen-cli --version $PIN --locked)"
fi

CHROME=""
if [ "$DO_SMOKE" = 1 ]; then
    command -v node >/dev/null || missing "node >= 22 (runs the browser smoke test)"
    CHROME=$(find_chrome || true)
    if [ -z "$CHROME" ] && [ "$DO_INSTALL" = 1 ] && command -v npx >/dev/null; then
        # Playwright's Chromium needs no root and no npm package: it lands in
        # ~/.cache/ms-playwright, where wasm_smoke.mjs looks.
        step "installing a headless Chromium into ~/.cache/ms-playwright"
        if npx --yes playwright install chromium >/tmp/corro-wasm-playwright.log 2>&1; then
            CHROME=$(find_chrome || true)
        else
            warn "npx playwright install chromium failed (log: /tmp/corro-wasm-playwright.log)"
        fi
    fi
    [ -n "$CHROME" ] || missing "a Chromium-compatible browser (set \$CHROME / --no-smoke, or 'npx playwright install chromium')"
fi

if [ -d "$ROOT/target" ] && [ ! -w "$ROOT/target" ]; then
    die "target/ is not writable (a dangling symlink?); set CARGO_TARGET_DIR to a directory that exists"
fi

if [ -n "$MISSING" ]; then
    step "missing prerequisites"
    printf '%s\n' "$MISSING" >&2
    printf '\nInstall the above and re-run, or use --no-smoke to skip the browser.\n' >&2
    exit 2
fi
say "ok   cargo, rustup, $TOOLCHAIN + $TARGET, wasm-bindgen $PIN, node, python3, curl${CHROME:+, $CHROME}"

# --- 1. does it still compile? ----------------------------------------------
# The check `.github/workflows/wasm.yml` runs, and the one question the
# WASM_MISSING.md ticks cannot answer after weeks of grid work. Two steps
# because the app reaches cfg gates (`main.rs`, `src/io`, the GUI pipeline)
# that rswidgets alone never compiles -- that is where the app-crate errors
# were.
#
# `-D warnings` is set the way CI sets it (wasm.yml's `RUSTFLAGS`), so this
# reports what the job would. `WASM_ALLOW_WARNINGS=1` downgrades that to the
# plain build for a local experiment that is allowed to be noisy.
cd "$ROOT"
RUSTFLAGS_WASM="-D warnings"
[ "${WASM_ALLOW_WARNINGS:-0}" = 1 ] && RUSTFLAGS_WASM=""

step "cargo check -p rswidgets (wasm32)"
RUSTFLAGS="$RUSTFLAGS_WASM" cargo "+$TOOLCHAIN" check -p rswidgets --target "$TARGET" --no-default-features

step "cargo check --features wasm (wasm32, app crate)"
RUSTFLAGS="$RUSTFLAGS_WASM" cargo "+$TOOLCHAIN" check --target "$TARGET" --features wasm --no-default-features

# --- 2. build the module and run wasm-bindgen -------------------------------
# Skipped when the glue in web/ is newer than every source it is built from.
# Cargo decides what is stale inside that; this only decides whether to enter
# cargo at all, which is what makes "look at it again" instant.
# GNU-only find/stat are avoided (`-printf`, `stat -c`): a macOS run must not
# fail on this shortcut. `-newer` is POSIX and answers the only question asked
# -- is any source newer than the glue? `-quit` is GNU but sits in the path that
# exists only when the answer is "yes", where a plain (slower) run is fine.
GLUE="$OUT/corro.js"
NEED_BUILD=1
if [ "$FRESH" = 0 ] && [ -s "$GLUE" ]; then
    if [ -z "$(command find "$ROOT/Cargo.toml" "$ROOT/Cargo.lock" "$ROOT/src" "$ROOT/rustxWidgets/rswidgets" \
            -type f \( -name '*.rs' -o -name '*.toml' -o -name '*.lock' -o -name '*.mjs' \) \
            -newer "$GLUE" -print -quit 2>/dev/null)" ]; then
        NEED_BUILD=0
    fi
fi

if [ "$NEED_BUILD" = 1 ]; then
    step "building corro for $TARGET and running wasm-bindgen $PIN"
    # No `-D warnings` on the build: the checks above are where a warning
    # should stop the run, and a module that warns still runs -- the point of
    # this step is a page to look at.
    cargo "+$TOOLCHAIN" build --target "$TARGET" --features wasm --no-default-features
    # Follow a target/ symlink or an explicit CARGO_TARGET_DIR, as
    # serve-wasm.sh does.
    TARGET_DIR=$(cargo "+$TOOLCHAIN" metadata --format-version 1 --no-deps 2>/dev/null \
        | grep -o -E -- '"target_directory":"[^"]+"' | head -1 | cut -d'"' -f4)
    TARGET_DIR="${CARGO_TARGET_DIR:-$TARGET_DIR}"
    WASM="$TARGET_DIR/$TARGET/debug/corro.wasm"
    [ -s "$WASM" ] || die "no artifact at $WASM"
    # The module's output name is a content hash, so an old pair left behind
    # can be answered with a 304 by a server and reused by an old tab.
    rm -f "$OUT"/corro*.js "$OUT"/corro*_bg.wasm
    wasm-bindgen --target web --no-typescript --out-dir "$OUT" "$WASM"
    say "ok   $(du -h "$WASM" | cut -f1) module -> web/"
else
    say "ok   web/ glue is up to date with the sources (--fresh to rebuild)"
fi

if [ "$DO_SERVE" = 0 ]; then
    printf '\n'
    say "done: the wasm backend builds."
    exit 0
fi

# --- 3. serve, drive it, then leave the server up ---------------------------
SERVER_PID=""
cleanup() { [ -z "$SERVER_PID" ] || kill "$SERVER_PID" 2>/dev/null || true; }
trap cleanup EXIT

if curl -fsS -o /dev/null --max-time 2 "$URL_"; then
    say "ok   a server is already answering at $URL_ (reusing it)"
else
    step "serving web/ at $URL_"
    # One place knows how the page is served. Its build is a no-op now that
    # web/ is current; if it rebuilds, that is the same code path.
    ("$ROOT/scripts/serve-wasm.sh" "$PORT") >/tmp/corro-wasm-serve.log 2>&1 &
    SERVER_PID=$!
    for _ in $(seq 1 300); do
        if curl -fsS -o /dev/null --max-time 1 "$URL_"; then break; fi
        if ! kill -0 "$SERVER_PID" 2>/dev/null; then
            printf 'error: the server exited; log:\n' >&2
            cat /tmp/corro-wasm-serve.log >&2
            exit 1
        fi
        sleep 1
    done
    curl -fsS -o /dev/null --max-time 2 "$URL_" || {
        printf 'error: the page never answered at %s; log:\n' "$URL_" >&2
        cat /tmp/corro-wasm-serve.log >&2
        exit 1
    }
fi

SMOKE_STATUS="skipped"
if [ "$DO_SMOKE" = 1 ]; then
    step "driving it in a headless browser"
    # SMOKE_VERBOSE prints the app's own action log after the checks, which is
    # the useful part when a check fails.
    if SMOKE_VERBOSE=1 node "$ROOT/scripts/wasm_smoke.mjs" --url "$URL_" --browser "$CHROME"; then
        SMOKE_STATUS=passed
    else
        SMOKE_STATUS=FAILED
    fi
fi

# --- 4. hand the page to the user -------------------------------------------
# The page is what this script is for, so a failed smoke test does not close
# it: the most useful thing after a failed check is the page to look at.
step "corro in a browser"
case "$SMOKE_STATUS" in
    passed)  say "smoke test: passed" ;;
    FAILED)  say "smoke test: FAILED (details above)" ;;
esac
printf '\n  open  %s\n\n' "$URL_"
if [ "$DO_OPEN" = 1 ]; then
    if command -v xdg-open >/dev/null; then xdg-open "$URL_" >/dev/null 2>&1 || true
    elif command -v open >/dev/null; then open "$URL_" >/dev/null 2>&1 || true
    fi
fi

# Interactive: a person watching a terminal gets "Ctrl+C to stop" and `wait` on
# the server, so the signal reaches it. Non-interactive (a script, an agent):
# nobody can Ctrl+C, and pinning the caller to a foreground server it cannot
# stop would be worse than stopping it -- so the server is stopped and the
# `--serve-only` command that keeps it up is printed.
if [ -t 0 ] && [ -t 1 ]; then
    say "Ctrl+C stops the server."
    trap 'cleanup; exit 130' INT TERM
    if [ -n "$SERVER_PID" ]; then
        wait "$SERVER_PID"
    else
        while :; do sleep 3600; done
    fi
else
    cleanup
    say "non-interactive: server stopped. Run ./test-wasm.sh --serve-only in a"
    say "terminal to keep it up, or scripts/serve-wasm.sh $PORT directly."
fi

[ "$SMOKE_STATUS" != "FAILED" ]
