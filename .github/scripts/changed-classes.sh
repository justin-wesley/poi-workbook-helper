#!/usr/bin/env bash
# Prints the classes of the library that differ between two commits, for PIT's pitTargets: each class and
# its nested ones, separated by commas. Prints nothing if no class of the library changed.
#
# Usage: changed-classes.sh [base] [head]
# Without arguments it compares the checked-out commit with its first parent. For a pull request, GitHub checks
# out a merge commit, whose first parent is the base branch.
set -euo pipefail

SOURCES=core/src/main/java/

git diff --name-only --no-renames --diff-filter=d "${1:-HEAD^1}" "${2:-HEAD}" -- "${SOURCES}" | awk -v sources="${SOURCES}" '
  /\.java$/ && !/\/(package|module)-info\.java$/ {
    name = substr($0, length(sources) + 1)
    sub(/\.java$/, "", name)
    gsub(/\//, ".", name)
    printf "%s%s,%s$*", (count++ ? "," : ""), name, name
  }
  END { if (count) print "" }
'
