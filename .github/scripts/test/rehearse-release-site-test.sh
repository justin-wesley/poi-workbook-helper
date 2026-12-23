#!/usr/bin/env bash
# Tests rehearse-release-site.sh with a Gradle and an npm that only write down what they see. Prints the cases that fail.
#
# Usage: rehearse-release-site-test.sh
set -uo pipefail

SCRIPT="$(cd "$(dirname "$0")/.." && pwd)/rehearse-release-site.sh"
WORK="$(mktemp -d)"
trap 'rm -rf "${WORK}"' EXIT
failures=0
cases=0

# expect <case> <version> <text of [Unreleased]> <npm script that fails> <expected exit code> <expected calls>
expect() {
  local name="$1" version="$2" entries="$3" broken="$4" expected="$5" calls="$6" repo status actual before
  cases=$(( cases + 1 ))
  repo="${WORK}/${cases}"
  mkdir -p "${repo}/website" "${repo}/bin"
  printf 'version=%s\norg.gradle.caching=true\n' "${version}" > "${repo}/gradle.properties"
  printf '# Changelog\n\n## [Unreleased]\n\n%s\n\n[Unreleased]: https://example.com\n' "${entries}" > "${repo}/CHANGELOG.md"
  cat > "${repo}/gradlew" <<'STUB'
#!/usr/bin/env bash
echo "gradlew $1 $(sed -n 's/^version=//p' gradle.properties)" >> calls
echo released >> CHANGELOG.md
STUB
  cat > "${repo}/bin/npm" <<STUB
#!/usr/bin/env bash
echo "npm \$2 \${3:-}\$(tail -n 1 ../CHANGELOG.md)" >> ../calls
[[ "\$2" != "${broken}" ]]
STUB
  chmod +x "${repo}/gradlew" "${repo}/bin/npm"
  touch "${repo}/calls"
  before="$(cat "${repo}/CHANGELOG.md" "${repo}/gradle.properties")"
  (cd "${repo}" && PATH="${repo}/bin:${PATH}" bash "${SCRIPT}" > /dev/null 2>&1)
  status=$?
  actual="$(paste -sd ';' "${repo}/calls")"
  if [[ "${status}" != "${expected}" || "${actual}" != "${calls}" ]]; then
    echo "FAILED ${name}: expected ${expected} '${calls}', got ${status} '${actual}'"
    failures=$(( failures + 1 ))
  elif [[ "$(cat "${repo}/CHANGELOG.md" "${repo}/gradle.properties")" != "${before}" ]]; then
    echo "FAILED ${name}: the files are not as before"
    failures=$(( failures + 1 ))
  fi
}

ALL="gradlew releaseChangelog 1.0.0;npm build released;npm assemble release-sitereleased"
expect "a snapshot" 1.0.0-SNAPSHOT "- One" none 0 "${ALL}"
expect "a pre-release" 1.0.0-RC2-SNAPSHOT "- One" none 0 "${ALL}"
expect "no entries" 1.0.1-SNAPSHOT "" none 0 ""
expect "the website fails" 1.0.0-SNAPSHOT "- One" build 1 "gradlew releaseChangelog 1.0.0;npm build released"
expect "a link leads nowhere" 1.0.0-SNAPSHOT "- One" assemble 1 "${ALL}"

if (( failures > 0 )); then
  echo "${failures} of ${cases} cases failed."
  exit 1
fi
echo "All ${cases} cases passed."
