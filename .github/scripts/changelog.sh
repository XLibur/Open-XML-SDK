#!/usr/bin/env bash
#
# CHANGELOG.md helpers for the release workflow.
#
#   changelog.sh roll  <version> [date]   Turn "## [Unreleased]" into "## [<version>] - <date>"
#                                         and leave a fresh, empty "## [Unreleased]" above it.
#   changelog.sh notes <version>          Print the body of the "## [<version>]" section.
#
# The date defaults to today (UTC). Both fail when the section they need is missing,
# and roll fails when Unreleased is empty: releasing with nothing written down is
# almost always a mistake.

set -euo pipefail

command=${1:?usage: changelog.sh roll|notes <version> [date]}
version=${2:?usage: changelog.sh roll|notes <version> [date]}
version=${version#v}
changelog=${CHANGELOG:-"$(dirname "$0")/../../CHANGELOG.md"}

# Prints the lines between the heading that matches $1 exactly (trailing
# whitespace and CR ignored) and the next "## " heading.
section() {
  awk -v want="$1" '
    { line = $0; sub(/[[:space:]]+$/, "", line) }
    inside && /^## / { exit }
    inside { print line }
    line == want { inside = 1 }
  ' "$changelog"
}

case $command in
  roll)
    date=${3:-$(date -u +%Y-%m-%d)}

    if ! grep -qE '^## \[Unreleased\][[:space:]]*$' "$changelog"; then
      echo "::error::No '## [Unreleased]' heading in $changelog" >&2
      exit 3
    fi
    if grep -qF "## [$version]" "$changelog"; then
      echo "::error::$changelog already has a heading for $version" >&2
      exit 4
    fi
    body=$(section '## [Unreleased]')
    if [[ -z ${body//[[:space:]]/} ]]; then
      echo "::error::The Unreleased section of $changelog is empty: nothing to release" >&2
      exit 5
    fi

    tmp=$(mktemp)
    awk -v heading="## [$version] - $date" '
      { print }
      { line = $0; sub(/[[:space:]]+$/, "", line) }
      !done && line == "## [Unreleased]" {
        cr = ($0 ~ /\r$/) ? "\r" : ""
        print cr
        print heading cr
        done = 1
      }
    ' "$changelog" >"$tmp"
    mv "$tmp" "$changelog"
    echo "Rolled [Unreleased] into [$version] - $date"
    ;;

  notes)
    heading=$(grep -m1 -E "^## \[${version//./\\.}\]" "$changelog" | sed 's/[[:space:]]*$//') || true
    if [[ -z $heading ]]; then
      echo "::error::No '## [$version]' heading in $changelog" >&2
      exit 3
    fi
    section "$heading" | sed -e '/./,$!d'
    ;;

  *)
    echo "usage: changelog.sh roll|notes <version> [date]" >&2
    exit 2
    ;;
esac
