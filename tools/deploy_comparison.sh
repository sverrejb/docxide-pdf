#!/usr/bin/env sh
# Publish comparison/ (minus its work/ cache, per comparison/.gitignore) to GitHub Pages as a single orphan commit.
#
# The branch carries no history: every run replaces it with one commit holding the current
# site, so nothing accumulates. Only the files the branch does not hold yet are uploaded: the
# commit there is fetched first, without its file contents (see incremental below).
#
#   tools/deploy_comparison.sh                      # push to origin, branch gh-pages
#   tools/deploy_comparison.sh origin comparison    # other branch name
#   tools/deploy_comparison.sh git@github.com:USER/docxide-pdf-comparison.git   # separate repo
#   DRY_RUN=1 tools/deploy_comparison.sh            # build the commit, print, do not push
#
# First time only, enable Pages for the target (branch must exist first):
#   gh api -X POST repos/OWNER/REPO/pages -f build_type=legacy -f 'source[branch]=gh-pages' -f 'source[path]=/'
set -eu

ROOT=$(cd "$(dirname "$0")/.." && pwd)
SITE="$ROOT/comparison"
REMOTE=${1:-origin}
BRANCH=${2:-gh-pages}

[ -f "$SITE/index.html" ] || {
    echo "no $SITE/index.html; build it first: python3 tools/engine_compare.py" >&2
    exit 1
}

URL=$(git -C "$ROOT" remote get-url "$REMOTE" 2>/dev/null || echo "$REMOTE")
touch "$SITE/.nojekyll"   # stop GitHub running Jekyll over 9k files

# A throwaway .git elsewhere; comparison/ itself is the work tree, nothing is copied.
# `git add -A` honours comparison/.gitignore, which excludes work/ (PDFs, PNGs, LO profiles).
TMP=
drop_tmp() { [ -z "$TMP" ] || rm -rf "$TMP" 2>/dev/null || :; }   # a cleanup failure must not fail a deploy that already pushed
trap drop_tmp EXIT
g() { git --git-dir="$TMP/.git" --work-tree="$SITE" "$@"; }

# commit_site [incremental]: the site as one parentless commit in a new repository.
# incremental: the branch's current commit and trees are fetched first, without the files (1 s,
# 2 MB). A push sends what the remote's refs do not reach, and a new repository knows nothing of
# them: every deploy used to upload the whole site, 1 GB for a handful of changed pages (45 s,
# and 8 min on 2026-12-27). --depth 1 is part of it: only from a shallow repository does a push
# exclude the files of a commit that is no ancestor of the one pushed.
commit_site() {
    drop_tmp
    TMP=$(mktemp -d)
    g init -q
    g config gc.auto 0   # 17k loose objects trigger a *background* gc that is still writing when the trap removes .git
    g config core.compression 0   # lossless WebP does not deflate; trying took most of the 20 s `git add` needed
    if [ "${1:-}" = incremental ]; then
        g fetch -q --depth 1 --filter=blob:none "$URL" "$BRANCH" 2>/dev/null ||
            echo "nothing fetched from $BRANCH (first deploy?): uploading every file"
    fi
    g add -A
    g -c user.name="engine_compare" -c user.email="engine_compare@localhost" \
        commit -q -m "engine comparison $(date +%Y-%m-%d) ($(g ls-files | grep -c 'page_' | tr -d ' ') pages)"
}
# pack.window=0: no delta search. WebP gains nothing from one, and with the branch's files absent
# here it would download them one at a time as delta bases.
push_site() { g -c pack.window=0 push --force "$URL" "HEAD:refs/heads/$BRANCH"; }

commit_site incremental
SIZE=$( (du -sh --exclude=work "$SITE" 2>/dev/null || du -sh -I work "$SITE") | cut -f1)   # GNU du, then BSD du
echo "commit $(g rev-parse --short HEAD): $(g ls-files | wc -l | tr -d ' ') files, $SIZE -> $URL $BRANCH"

if [ -n "${DRY_RUN:-}" ]; then
    echo "dry run, not pushing"
    exit 0
fi
push_site || {
    echo "incremental push failed; uploading every file" >&2
    commit_site
    push_site
}
echo "pushed. Site: https://$(echo "$URL" | sed -E 's#.*github.com[:/]([^/]+)/([^/.]+).*#\1.github.io/\2#')/"
