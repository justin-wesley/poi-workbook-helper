#!/usr/bin/env bash
# Tests check-docs-version.sh with a repository on disk as GitHub. Prints the cases that fail.
#
# Usage: check-docs-version-test.sh
set -uo pipefail

SCRIPT="$(cd "$(dirname "$0")/.." && pwd)/check-docs-version.sh"
WORK="$(mktemp -d)"
trap 'rm -rf "${WORK}"' EXIT
failures=0
cases=0
ref=refs/heads/main

# repository <name> <tag...>: a checkout without tags, whose origin has them
repository() {
  local origin="${WORK}/$1-origin"
  git init -q "${origin}"
  git -C "${origin}" -c user.name=test -c user.email=test@example.com commit -q --allow-empty -m test
  git init -q "${WORK}/$1"
  git -C "${WORK}/$1" remote add origin "${origin}"
  shift
  for tag in "$@"; do
    git -C "${origin}" -c user.name=test -c user.email=test@example.com -c tag.gpgSign=false tag -a -m test "${tag}"
  done
}

# expect <case> <repository> <tag, or a part of the error> <argument...>
expect() {
  local name="$1" repo="${WORK}/$2" expected="$3" output status=0 tag
  shift 3
  cases=$(( cases + 1 ))
  : > "${WORK}/output"
  output="$(cd "${repo}" && GITHUB_REF="${ref}" GITHUB_OUTPUT="${WORK}/output" bash "${SCRIPT}" "$@" 2>&1)" || status=$?
  tag="$(cat "${WORK}/output")"
  if [[ "${expected}" == v* ]]; then
    [[ "${status}" == 0 && "${tag}" == "tag=${expected}" ]] && return
  else
    # One line, or the rest of the message is not part of the annotation.
    [[ "${status}" == 1 && -z "${tag}" && "$(grep -c '^::error::' <<<"${output}")" == 1 ]] \
      && grep '^::error::' <<<"${output}" | grep -qF "${expected}" && return
  fi
  echo "FAILED ${name}: expected '${expected}', got exit ${status}, '${tag}', '${output}'"
  failures=$(( failures + 1 ))
}

repository none
repository first v1.0.0-RC1 v1.0.0
repository several v1.0.0 v1.9.0 v1.10.0 v1.11.0-RC1 v3 vNext
repository offline
git -C "${WORK}/offline" remote set-url origin "${WORK}/nowhere"

expect "first release" first v1.0.0 1.0.0
expect "newest release" several v1.10.0 1.10.0
expect "newest release, allowed to replace" several v1.10.0 1.10.0 true
expect "a newer pre-release does not count" several v1.10.0 1.10.0 false
expect "older version" several "1.9.0 is older than 1.10.0" 1.9.0
expect "older version, refused" several "1.9.0 is older than 1.10.0" 1.9.0 false
expect "older version, asked for" several v1.9.0 1.9.0 true

expect "never released" several "no tag v1.12.0" 1.12.0
expect "never released, allowed to replace" several "no tag v1.12.0" 1.12.0 true
expect "nothing released" none "no tag v1.0.0" 1.0.0
expect "part of a version" several "no tag v1.1.0" 1.1.0

expect "pre-release" first "isn't a final version" 1.0.0-RC1 true
expect "snapshot" first "SNAPSHOT version" 1.0.0-SNAPSHOT
expect "snapshot in small letters" first "SNAPSHOT version" 1.0.0-snapshot
expect "tag instead of a version" first "isn't a final version" v1.0.0
expect "leading zero" first "isn't a final version" 1.00.0
expect "pattern" first "isn't a final version" '2.*.0'
expect "blank" first "isn't a final version" ""
expect "newline" first "isn't a final version" $'1.0.0\n::error::x'
expect "tags can't be looked up" offline "Couldn't look up the tags" 1.0.0

ref=refs/heads/other
expect "other branch" first "only be published from main" 1.0.0
ref=refs/tags/v1.0.0
expect "tag as the ref" first "only be published from main" 1.0.0

if (( failures > 0 )); then
  echo "${failures} of ${cases} cases failed."
  exit 1
fi
echo "All ${cases} cases passed."
