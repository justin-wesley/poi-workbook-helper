#!/usr/bin/env bash
# Builds the website as the release of the current version would, with the entries of [Unreleased] as its section, and
# checks its links. Needs the API documentation from ./gradlew apiSite. The site goes to build/release-site.
# CHANGELOG.md and gradle.properties are as before when it ends.
#
# Usage: rehearse-release-site.sh
set -euo pipefail

SCRIPTS="$(cd "$(dirname "$0")" && pwd)"

if ! bash "${SCRIPTS}/changelog-section.sh" Unreleased > /dev/null 2>&1; then
  echo "[Unreleased] has no entries, so there is nothing to release."
  exit 0
fi

root="${PWD}"
backup="$(mktemp -d)"
cp CHANGELOG.md gradle.properties "${backup}"
trap 'cp "${backup}/CHANGELOG.md" "${backup}/gradle.properties" "${root}" && rm -rf "${backup}"' EXIT

version="$(sed -n 's/^version=//p' gradle.properties)"
version="${version%%-*}"
sed "s/^version=.*/version=${version}/" "${backup}/gradle.properties" > gradle.properties
echo "Building the website as the release of ${version} would"
./gradlew releaseChangelog --no-daemon

cd website
npm run build
npm run assemble release-site
