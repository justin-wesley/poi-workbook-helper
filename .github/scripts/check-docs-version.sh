#!/usr/bin/env bash
# Decides whether the API documentation of a version may go online, where it replaces that of any other
# version, and fails before anything is built if not.
#
# Only final versions (X.Y.Z) with a tag may, and only from main, because the github-pages environment
# refuses every other branch. A version that is older than another released one also needs "true" as the
# second argument. Any git error fails the check too: a lookup that can't be made doesn't count as a pass.
#
# Writes tag to $GITHUB_OUTPUT when that is set. Tested by test/check-docs-version-test.sh.
#
# Usage: check-docs-version.sh <version> [true to replace a newer version]   (in a checkout, with GITHUB_REF set)
set -euo pipefail

VERSION="${1-}"
REPLACE_NEWER="${2:-false}"
NUMBER='(0|[1-9][0-9]*)'
TAG="v${VERSION}"

# The typed version reaches the message, so it's escaped as workflow commands require: a newline would
# otherwise end the annotation and start a line of its own.
fail() {
  local message="$1 Nothing was put online."
  message="${message//'%'/%25}"
  message="${message//$'\r'/%0D}"
  message="${message//$'\n'/%0A}"
  echo "::error::${message}"
  exit 1
}

if [[ "${GITHUB_REF:?GITHUB_REF is required}" != refs/heads/main ]]; then
  fail "The documentation can only be published from main, and this run is from ${GITHUB_REF}."
fi
if [[ "${VERSION^^}" == *SNAPSHOT* ]]; then
  fail "${VERSION} is a SNAPSHOT version. Give a released version such as 1.0.0."
fi
if [[ ! "${VERSION}" =~ ^${NUMBER}\.${NUMBER}\.${NUMBER}$ ]]; then
  fail "'${VERSION}' isn't a final version such as 1.0.0. The site only has these, so no pre-releases."
fi

if ! remote_tags="$(git ls-remote --refs --tags origin 'refs/tags/v*')"; then
  fail "Couldn't look up the tags on GitHub."
fi
# grep finds nothing before the first release, which is no error.
released="$(sed -n 's|.*\trefs/tags/v||p' <<<"${remote_tags}" | { grep -xE '[0-9]+\.[0-9]+\.[0-9]+' || true; } | sort -V)"

if ! grep -qxF "${VERSION}" <<<"${released}"; then
  fail "There is no tag ${TAG}, so ${VERSION} was never released from here."
fi
newest="$(tail -n 1 <<<"${released}")"
if [[ "${VERSION}" != "${newest}" ]]; then
  if [[ "${REPLACE_NEWER}" != true ]]; then
    fail "${VERSION} is older than ${newest}, whose documentation it would replace. Set replace_newer if you want that."
  fi
  echo "::warning::${VERSION} replaces the documentation of the newer ${newest}, as asked for."
fi

echo "The documentation of ${VERSION} comes from ${TAG}."
if [[ -n "${GITHUB_OUTPUT:-}" ]]; then
  echo "tag=${TAG}" >> "${GITHUB_OUTPUT}"
fi
