#!/usr/bin/env bash
# Tests check-pr-changelog.sh with changelogs of its own. Prints the cases that fail.
#
# Usage: check-pr-changelog-test.sh
set -uo pipefail

SCRIPT="$(cd "$(dirname "$0")/.." && pwd)/check-pr-changelog.sh"
WORK="$(mktemp -d)"
trap 'rm -rf "${WORK}"' EXIT
failures=0
cases=0

# changelog <file> <lines under [Unreleased]>: with a released version below, whose entries do not count
changelog() {
  printf '# Changelog\n\n## [Unreleased]\n\n%b\n\n## [1.0.0] - 2026-01-01\n\n### Upgrade notes\n\n- Released.\n' "$2" > "${WORK}/$1"
}

# expect <case> <labels, with \n between them> <base file> <pull request file> <part of the problem, or "" for none>
expect() {
  local name="$1" labels="$2" base="$3" head="$4" problem="$5" output status=0
  cases=$(( cases + 1 ))
  output="$(PR_LABELS="$(printf '%b' "${labels}")" bash "${SCRIPT}" "${WORK}/${base}" "${WORK}/${head}" 2>&1)" || status=$?
  if [[ -z "${problem}" ]]; then
    [[ "${status}" == 0 ]] && return
  else
    # Only this problem, or the case would not show which rule failed.
    [[ "${status}" == 1 && "$(grep -c '^::error ' <<<"${output}")" == 1 && "${output}" == *"${problem}"* ]] && return
  fi
  echo "FAILED ${name}: exit ${status}, output: ${output}"
  failures=$(( failures + 1 ))
}

ENTRY="Add an entry to CHANGELOG.md"
UPGRADE="add an entry under ### Upgrade notes"

: > "${WORK}/missing"
# The first release has no section below, only the link.
printf '## [Unreleased]\n\n### Added\n\n- One.\n\n### Upgrade notes\n\n[Unreleased]: https://example.com\n' > "${WORK}/only-link"
changelog empty ""
changelog added "### Added\n\n- One."
changelog added2 "### Added\n\n- One.\n- Two."
changelog blank "### Upgrade notes\n\n### Added\n\n- One.\n- Two."
changelog upgrade "### Upgrade notes\n\n- Change this.\n\n### Added\n\n- One."
changelog upgrade-added2 "### Upgrade notes\n\n- Change this.\n\n### Added\n\n- One.\n- Two."
changelog highlights "### Highlights\n\n- **One.** It is new.\n\n### Upgrade notes\n\n- Change this.\n\n### Added\n\n- One."
changelog upgrade2 "### Upgrade notes\n\n- Change this.\n- And that.\n\n### Added\n\n- One."

expect "entry" enhancement added added2 ""
expect "first entry after a release" bug empty added ""
expect "first changelog" enhancement missing added ""
expect "no entry" enhancement added added "${ENTRY}"
expect "no entry needed" skip-changelog added added ""
expect "dependencies need no entry" dependencies added added ""
expect "no label" "" added added2 "Add a label"
expect "breaking alone is no category" breaking added upgrade "Add a label"

expect "breaking, first upgrade note" 'enhancement\nbreaking' added upgrade ""
expect "breaking, first entry at all" 'enhancement\nbreaking' empty upgrade ""
expect "breaking, with highlights" 'enhancement\nbreaking' added highlights ""
expect "breaking, another upgrade note" 'enhancement\nbreaking' upgrade upgrade2 ""
expect "breaking, there are no upgrade notes" 'enhancement\nbreaking' added added2 "${UPGRADE}"
expect "breaking, only the heading" 'enhancement\nbreaking' added blank "${UPGRADE}"
expect "breaking, only the heading above the link" 'enhancement\nbreaking' added only-link "${UPGRADE}"
expect "breaking, only the notes of others" 'enhancement\nbreaking' upgrade upgrade-added2 "${UPGRADE}"
expect "breaking, upgrade notes removed" 'enhancement\nbreaking' upgrade added2 "${UPGRADE}"
expect "breaking without an entry, skip-changelog" 'skip-changelog\nbreaking' added added "${UPGRADE}"

if (( failures > 0 )); then
  echo "${failures} of ${cases} cases failed."
  exit 1
fi
echo "All ${cases} cases passed."
