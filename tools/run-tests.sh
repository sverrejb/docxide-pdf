#!/usr/bin/env bash
# Compact test runner — runs cargo test and reports only what changed.
# Produces ~4-10 lines instead of ~666 lines of raw cargo test output.
#
# Usage:
#   ./tools/run-tests.sh                        # run all tests
#   ./tools/run-tests.sh --test visual_comparison  # one suite (a module of tests/suite)
#   ./tools/run-tests.sh --case case5           # one fixture
#   ./tools/run-tests.sh --libreoffice          # include LibreOffice comparison (opt-in)
#   ./tools/run-tests.sh --palette              # the palette (colour) comparison only (opt-in)
#   ./tools/run-tests.sh --verbose              # show full cargo output

set -euo pipefail
cd "$(dirname "$0")/.."

VERBOSE=0
TEST_NAME=""
CASE_FILTER=""
GROUP_FILTER=""
LO_COMPARE=0
PALETTE=0

while [[ $# -gt 0 ]]; do
    case "$1" in
        --verbose|-v) VERBOSE=1; shift ;;
        --test) TEST_NAME="$2"; shift 2 ;;
        --case) CASE_FILTER="$2"; shift 2 ;;
        --group) GROUP_FILTER="$2"; shift 2 ;;
        --libreoffice|--lo) LO_COMPARE=1; shift ;;
        --palette) PALETTE=1; shift ;;
        *) echo "Unknown arg: $1"; exit 1 ;;
    esac
done
[[ $PALETTE -eq 1 && -z $TEST_NAME ]] && TEST_NAME=palette_comparison

# Build cargo command. --no-fail-fast: one failing suite (e.g. accessibility)
# must not skip the others, or their scores silently go missing.
CARGO_ARGS=("test" "--no-fail-fast")
# The suites are modules of the one `suite` binary; the name filters the tests run.
if [[ -n "$TEST_NAME" ]]; then
    CARGO_ARGS+=("--test" "suite")
fi
CARGO_ARGS+=("--" "--nocapture")
[[ -n "$TEST_NAME" ]] && CARGO_ARGS+=("$TEST_NAME")

# Set env filters
[[ -n "$CASE_FILTER" ]] && export DOCXIDE_CASE="$CASE_FILTER"
[[ -n "$GROUP_FILTER" ]] && export DOCXIDE_GROUP="$GROUP_FILTER"
[[ "$LO_COMPARE" -eq 1 ]] && export DOCXIDE_LO_COMPARE=1
[[ "$PALETTE" -eq 1 ]] && export DOCXIDE_PALETTE=1

# The harness reuses a generated.pdf that is newer than every src/ file, so a src/ edit made while
# a run converts leaves PDFs from the old code that look current. Touching lib.rs makes them stale.
STARTED=tests/output/.run-started
src_edited_during_run() {
    [[ -f $STARTED && -n $(find src -newer "$STARTED" -print -quit) ]] || return 1
    touch src/lib.rs
    echo "src/ changed during a run: touched src/lib.rs, so the next run converts again."
}
src_edited_during_run || true # an interrupted run never reached finish_run
mkdir -p tests/output
touch "$STARTED"

# tools/worktree.sh seeds new worktrees from runs that converted every fixture from committed code.
COMMIT=$(git rev-parse HEAD)
[[ -z $(git status --porcelain -- src tests/fixtures Cargo.toml Cargo.lock) ]] || COMMIT=dirty
SCOPE=partial
if [[ -z ${DOCXIDE_CASE:-}${DOCXIDE_GROUP:-} && ( -z $TEST_NAME || $TEST_NAME == visual_comparison ) ]]; then
    SCOPE=${TEST_NAME:-full}
fi
finish_run() {
    src_edited_during_run && COMMIT=dirty
    # No scores means the tests never ran (a compile error, say): nothing was converted.
    [[ -f tests/output/latest_scores.json ]] || SCOPE=partial
    rm -f "$STARTED"
    echo "$COMMIT $SCOPE" >tests/output/.last_run
}

# Verbose mode: just pass through
if [[ "$VERBOSE" -eq 1 ]]; then
    CARGO_EXIT=0
    cargo "${CARGO_ARGS[@]}" || CARGO_EXIT=$?
    finish_run
    exit $CARGO_EXIT
fi

# Clean slate for scores and hashes
rm -f tests/output/latest_scores.json
rm -f tests/output/latest_hashes.json
rm -f tests/output/palette_report.txt

# Run tests, capture output
TMPFILE=$(mktemp tests/output/.run-log.XXXXXX) # inside the repo: the sandbox may refuse the system temp dir
trap 'rm -f "$TMPFILE"' EXIT

CARGO_EXIT=0
cargo "${CARGO_ARGS[@]}" > "$TMPFILE" 2>&1 || CARGO_EXIT=$?
finish_run

# Extract compilation errors (lines with "error[E" or "error:" after Compiling)
# Cargo's own "error: test failed" / "error: N targets failed" summaries are
# test failures, not compilation errors.
NOT_COMPILE='^error: (test failed|[0-9]+ targets? failed)'
COMPILE_ERRORS=$(grep -E '^\s*error(\[E[0-9]+\]|:)' "$TMPFILE" 2>/dev/null | grep -Ev "$NOT_COMPILE" || true)

# Extract test result lines (skip trivial "0 passed; 0 failed" and doc tests)
TEST_RESULTS=$(grep '^test result:' "$TMPFILE" 2>/dev/null | grep -v '[^0-9]0 passed; 0 failed; 0 ignored' || true)

# Extract panic messages: the message follows the "panicked at" line, and
# conversion threads are unnamed, so the [SKIP] lines are what name the case
# (every suite prints its own copy).
PANICS=$( { grep -A1 'thread.*panicked' "$TMPFILE" | grep -v '^--$'; grep '\[SKIP\].*conversion failed' "$TMPFILE"; } 2>/dev/null | awk '!seen[$0]++' || true)

# Print compact report
if [[ -n "$COMPILE_ERRORS" ]]; then
    echo "Compilation errors:"
    # Show errors with 2 lines of context for location info
    grep -E -B1 '^\s*error(\[E[0-9]+\]|:)' "$TMPFILE" 2>/dev/null | grep -Ev "$NOT_COMPILE" | head -30
    echo ""
fi

if [[ -n "$PANICS" ]]; then
    echo "Panics and failed conversions:"
    echo "$PANICS"
    echo ""
fi

# Summarize test results into one line
if [[ -n "$TEST_RESULTS" ]]; then
    TOTAL_PASS=0
    TOTAL_FAIL=0
    while IFS= read -r line; do
        p=$(echo "$line" | grep -oE '[0-9]+ passed' | grep -oE '[0-9]+')
        f=$(echo "$line" | grep -oE '[0-9]+ failed' | grep -oE '[0-9]+')
        TOTAL_PASS=$((TOTAL_PASS + ${p:-0}))
        TOTAL_FAIL=$((TOTAL_FAIL + ${f:-0}))
    done <<< "$TEST_RESULTS"
    if [[ $TOTAL_FAIL -gt 0 ]]; then
        echo "Tests: $TOTAL_PASS passed, $TOTAL_FAIL failed"
    else
        echo "Tests: $TOTAL_PASS passed"
    fi
fi

# Run compact diff report if scores were produced
if [[ -f tests/output/latest_scores.json ]]; then
    python3 tools/compact_report.py
    REPORT_EXIT=$?
    # Use the worse exit code
    if [[ $REPORT_EXIT -ne 0 && $CARGO_EXIT -eq 0 ]]; then
        CARGO_EXIT=$REPORT_EXIT
    fi
elif [[ $CARGO_EXIT -ne 0 && -z "$COMPILE_ERRORS" ]]; then
    echo "Tests failed but no scores produced. Run with --verbose for details."
fi

[[ -f tests/output/palette_report.txt ]] && { echo; cat tests/output/palette_report.txt; }

exit $CARGO_EXIT
