#!/usr/bin/env bash
# Fails when the release could not push its commits and tag. The release publishes to Maven Central,
# which can't be undone, before it pushes, so this runs before the build and again just before the
# upload. Any git error fails it too: a lookup that can't be made doesn't count as a pass.
#
# The dry-run push proves the credentials (the deploy key in the release workflow) authenticate and
# reach GitHub's push endpoint. It sends no ref updates, so GitHub never evaluates master's ruleset: a
# deploy key that has lost its bypass still passes.
#
# Usage: check-release-push.sh <tag>   (run in the release checkout of master)
set -euo pipefail

TAG="${1:?tag is required}"

checked_out="$(git rev-parse HEAD)"
remote_main="$(git ls-remote origin refs/heads/master | cut -f1)"
if [[ "${remote_main}" != "${checked_out}" ]]; then
  echo "::error::master on GitHub is at ${remote_main}, not at the checked-out ${checked_out}. This run published nothing. If no earlier run published the version either, run the release again from master."
  exit 1
fi

tag_lookup=0
git ls-remote --exit-code --tags origin "refs/tags/${TAG}" > /dev/null || tag_lookup=$?
case "${tag_lookup}" in
  0)
    echo "::error::Tag ${TAG} already exists on GitHub. This run published nothing."
    exit 1
    ;;
  2) ;;
  *)
    echo "::error::Couldn't look up tag ${TAG} on GitHub (git exited ${tag_lookup}). This run published nothing."
    exit 1
    ;;
esac

if ! git push --dry-run origin HEAD:refs/heads/master; then
  echo "::error::The release can't push to master with these credentials. This run published nothing."
  exit 1
fi
