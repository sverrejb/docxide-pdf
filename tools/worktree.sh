#!/usr/bin/env bash
# Worktrees for parallel sessions (CLAUDE.md, "Working alongside other sessions").
#   tools/worktree.sh new <name> [base]  .worktrees/<name> on a new branch <name> from base
#                                        (default origin/main), fonts/ linked, tests/output seeded
#   tools/worktree.sh remove <name>      delete the worktree and its branch once origin/main has it
#   tools/worktree.sh list               each worktree: merged into origin/main?, target/ size,
#                                        uncommitted changes; then directories git no longer tracks
# new and remove write .git/worktrees, which the sandbox keeps read-only: run them with it off.
set -euo pipefail
ROOT=$(cd "$(git rev-parse --git-common-dir)/.." && pwd)
cd "$ROOT"

# Test caches are fresh while newer than their inputs, so a new checkout makes them all stale and a
# cold full suite takes ~15 min (veraPDF runs ~2000 times). The caches of a run that converted every
# fixture stay valid where src/ and the existing fixtures are unchanged: clone them (APFS, no disk
# cost) and touch them newer than the checkout. run-tests.sh writes .last_run for this.
seed() {
    local wt=$1 head want src commit scope
    head=$(git -C "$wt" rev-parse HEAD)
    for want in full visual_comparison; do
        for src in tests/output .worktrees/*/tests/output; do
            [[ -f $src/.last_run && ! -e $src/.run-started ]] || continue
            read -r commit scope <"$src/.last_run"
            [[ $scope == "$want" && $commit != dirty ]] || continue
            git diff --quiet "$commit" "$head" -- src tests/common tests/suite Cargo.toml Cargo.lock 2>/dev/null || continue
            git diff --quiet --diff-filter=MD "$commit" "$head" -- tests/fixtures 2>/dev/null || continue
            cp -Rc "$src/." "$wt/tests/output/"
            git -C "$wt" checkout -q -- tests/output # tracked files there keep this commit's version
            find "$wt/tests/output" -exec touch {} +
            rm -f "$wt"/tests/output/{latest_scores.json,latest_hashes.json,.last_run}
            # Only the visual suite ran there, so the other suites' caches may predate its PDFs.
            if [[ $scope != full ]]; then
                find "$wt/tests/output" \( -name 'generated.*.json' -o -name text_boundary.json \) -delete
            fi
            echo "seeded tests/output from $src ($scope run at ${commit:0:9})"
            return
        done
    done
    echo "no seed: no finished full or visual_comparison run matches this commit, so the first run is cold"
}

worktree_dir() { echo ".worktrees/${1//\//-}"; }

new() {
    local name=${1:?usage: tools/worktree.sh new <name> [base]} base=${2:-origin/main} wt
    wt=$(worktree_dir "$name")
    git fetch -q origin
    git worktree add -q -b "$name" "$wt" "$base"
    ln -s "$ROOT/fonts" "$wt/fonts" # gitignored; without it every score collapses to Arial
    seed "$wt"
    echo "ready: $ROOT/$wt"
}

remove() {
    local name=${1:?usage: tools/worktree.sh remove <name>} wt branch
    wt=$(worktree_dir "$name")
    if [[ -n $(git -C "$wt" status --porcelain) ]]; then
        echo "$wt has uncommitted changes:"
        git -C "$wt" status --short
        exit 1
    fi
    git fetch -q origin
    if ! git -C "$wt" merge-base --is-ancestor HEAD origin/main; then
        echo "$wt has commits origin/main does not have; push them, or use git worktree remove --force"
        exit 1
    fi
    branch=$(git -C "$wt" rev-parse --abbrev-ref HEAD)
    git worktree remove --force "$wt" # --force: ignored files (target/, tests/output) are expected
    # -D: the branch is in origin/main, but local main may not have caught up
    if [[ $branch != HEAD ]]; then git branch -D -q "$branch"; fi
    echo "removed $wt"
}

list() {
    local registered wt d state size changes
    git fetch -q origin
    registered=$(git worktree list --porcelain | awk '/^worktree /{print $2}')
    printf '%-9s %7s  %s\n' state target/ worktree
    while read -r wt; do
        [[ $wt == "$ROOT" ]] && continue
        state=unmerged
        if git -C "$wt" merge-base --is-ancestor HEAD origin/main; then state=merged; fi
        size=-
        if [[ -d $wt/target ]]; then size=$(du -sh "$wt/target" | cut -f1); fi
        changes=
        if [[ -n $(git -C "$wt" status --porcelain) ]]; then changes="  (uncommitted changes)"; fi
        printf '%-9s %7s  %s%s\n' "$state" "$size" "${wt#"$ROOT"/}" "$changes"
    done <<<"$registered"
    for d in .worktrees/*/; do
        d=${d%/}
        if ! grep -qxF "$ROOT/$d" <<<"$registered"; then
            printf '%-9s %7s  %s\n' not-git "$(du -sh "$d" | cut -f1)" "$d"
        fi
    done
}

case ${1:-} in
new | remove | list) "$@" ;;
*)
    sed -n '2,8p' "$0"
    exit 1
    ;;
esac
