#!/usr/bin/env bash
# Prints the classes of the library that differ between two commits, for PIT's pitTargets: each class and
# its nested ones, separated by commas. Prints nothing if no class of the library changed.
#
# A Kotlin file can have several classes with names of their own, so they are read from the file. Its functions
# outside of them are in a class named after the file, such as ReferencesKt, which is printed even if there are none.
#
# Usage: changed-classes.sh [base] [head]
# Without arguments it compares the checked-out commit with its first parent. For a pull request, GitHub checks
# out a merge commit, whose first parent is the base branch.
set -euo pipefail

JAVA=core/src/main/java/
KOTLIN=kotlin/src/main/kotlin/
head="${2:-HEAD}"

files="$(git diff --name-only --no-renames --diff-filter=d "${1:-HEAD^1}" "${head}" -- "${JAVA}" "${KOTLIN}")"

while IFS= read -r file; do
  case "${file}" in
    */package-info.java | */module-info.java) ;;
    "${JAVA}"*.java)
      name="${file#"${JAVA}"}"
      echo "${name%.java}"
      ;;
    "${KOTLIN}"*.kt)
      name="${file#"${KOTLIN}"}"
      echo "${name%.kt}Kt"
      git show "${head}:${file}" |
        sed -nE 's/^(@[^ (]+(\(.*\))? +|[a-z]+ +)*(class|interface|object) +(`([^`]+)`|([^` <({:]+)).*/\5\6/p' |
        while IFS= read -r class; do echo "$(dirname "${name}")/${class}"; done
      ;;
  esac
done <<< "${files}" | awk '
  {
    gsub(/\//, ".")
    printf "%s%s,%s$*", (count++ ? "," : ""), $0, $0
  }
  END { if (count) print "" }
'
