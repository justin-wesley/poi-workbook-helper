#!/usr/bin/env bash
# Tests check-release-push.sh against a repository in a temporary directory that stands for GitHub.
# Prints the cases that fail.
#
# Usage: check-release-push-test.sh
set -uo pipefail

SCRIPT="$(cd "$(dirname "$0")/.." && pwd)/check-release-push.sh"
WORK="$(mktemp -d)"
trap 'rm -rf "${WORK}"' EXIT
failures=0
cases=0

commit() {
  git -c user.name=test -c user.email=test@example.com commit -q --allow-empty -m "$1"
}

# expect <case> <exit code> <text in the output> <commands that change the checkout or the remote>
expect() {
  local name="$1" code="$2" text="$3" setup="$4" output actual
  cases=$(( cases + 1 ))
  local dir="${WORK}/${cases}"
  git init -q --bare "${dir}/origin"
  git init -q "${dir}/checkout"
  cd "${dir}/checkout" || exit 1
  git remote add origin "${dir}/origin"
  commit first
  git push -q origin HEAD:refs/heads/master
  eval "${setup}"
  actual=0
  output="$(bash "${SCRIPT}" v2.0.0 2>&1)" || actual=$?
  if [[ "${actual}" != "${code}" || "${output}" != *"${text}"* ]]; then
    echo "FAILED ${name}: exit ${actual}, output: ${output}"
    failures=$(( failures + 1 ))
  fi
  cd "${WORK}" || exit 1
}

expect "ready" 0 "" ":"
expect "master moved on" 1 "master on GitHub is at" \
  'commit second; git push -q origin HEAD:refs/heads/master; git reset -q --hard HEAD~1'
expect "commit that is not on GitHub" 1 "master on GitHub is at" 'commit second'
expect "tag exists" 1 "Tag v2.0.0 already exists" \
  'git push -q origin HEAD:refs/tags/v2.0.0'
expect "only an old tag exists" 0 "" \
  'git push -q origin HEAD:refs/tags/poi-workbook-helper-2.0.0'
expect "no push access" 1 "can't push to master" \
  'git remote set-url --push origin "${dir}/missing"'
expect "GitHub cannot be reached" 128 "" 'git remote set-url origin "${dir}/missing"'

if (( failures > 0 )); then
  echo "${failures} of ${cases} cases failed."
  exit 1
fi
echo "All ${cases} cases passed."
