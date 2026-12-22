#!/usr/bin/env bash
# Tests previous-release-tag.sh in a repository of its own. Prints the cases that fail.
#
# Usage: previous-release-tag-test.sh
set -uo pipefail

SCRIPT="$(cd "$(dirname "$0")/.." && pwd)/previous-release-tag.sh"
WORK="$(mktemp -d)"
trap 'rm -rf "${WORK}"' EXIT
failures=0
cases=0

# expect <case> <tag to release> <expected previous tag> <existing tag...>
expect() {
  local name="$1" tag="$2" expected="$3" repo actual
  shift 3
  cases=$(( cases + 1 ))
  repo="${WORK}/${cases}"
  git init -q "${repo}"
  git -C "${repo}" -c user.name=test -c user.email=test@example.com commit -q --allow-empty -m test
  for existing in "$@"; do
    git -C "${repo}" -c tag.gpgSign=false tag "${existing}"
  done
  actual="$(cd "${repo}" && bash "${SCRIPT}" "${tag}")" || actual="exit $?"
  if [[ "${actual}" != "${expected}" ]]; then
    echo "FAILED ${name}: expected '${expected}', got '${actual}'"
    failures=$(( failures + 1 ))
  fi
}

OLD=(poi-workbook-helper-1.0.0 poi-workbook-helper-1.6.4 poi-workbook-helper-1.6.3)

expect "no tags" v2.0.0 ""
expect "first v tag" v2.0.0 poi-workbook-helper-1.6.4 "${OLD[@]}"
expect "first v tag, already created" v2.0.0 poi-workbook-helper-1.6.4 "${OLD[@]}" v2.0.0
expect "old tags compare as numbers" v2.0.0 poi-workbook-helper-1.10.0 "${OLD[@]}" poi-workbook-helper-1.10.0
expect "first v tag is a pre-release" v2.0.0-RC1 poi-workbook-helper-1.6.4 "${OLD[@]}"
expect "second pre-release" v2.0.0-RC2 v2.0.0-RC1 "${OLD[@]}" v2.0.0-RC1
expect "release after its pre-releases" v2.0.0 poi-workbook-helper-1.6.4 "${OLD[@]}" v2.0.0-RC1 v2.0.0-RC2
expect "patch release" v2.0.1 v2.0.0 "${OLD[@]}" v2.0.0
expect "release after a release and a pre-release" v2.1.0 v2.0.1 "${OLD[@]}" v2.0.0 v2.0.1 v2.1.0-RC1
expect "versions compare as numbers" v2.11.0 v2.10.0 "${OLD[@]}" v2.9.0 v2.10.0

if (( failures > 0 )); then
  echo "${failures} of ${cases} cases failed."
  exit 1
fi
echo "All ${cases} cases passed."
