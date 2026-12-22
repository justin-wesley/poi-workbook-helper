#!/usr/bin/env bash
# Tests changed-classes.sh in a repository of its own.
set -euo pipefail

script="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)/changed-classes.sh"
work="$(mktemp -d)"
trap 'rm -rf "${work}"' EXIT
cd "${work}"
git init -q -b main .
git config user.name test
git config user.email test@example.invalid
git config commit.gpgsign false
git config core.autocrlf false

main=core/src/main/java/com/example
mkdir -p "${main}/internal" core/src/test/java/com/example examples/src/main/java/com/example
echo a > "${main}/First.java"
echo b > "${main}/internal/Second.java"
echo c > "${main}/Removed.java"
git add -A
git commit -qm base

cases=0
expect() {
  local name="$1" expected="$2" actual
  shift 2
  actual="$(bash "${script}" "$@")"
  if [[ "${actual}" != "${expected}" ]]; then
    echo "${name}: expected '${expected}', got '${actual}'" >&2
    exit 1
  fi
  cases=$((cases + 1))
}
commit() {
  git add -A
  git commit -qm "$1"
}

echo changed > "${main}/First.java"
commit 'one class'
expect 'one class' 'com.example.First,com.example.First$*'

echo changed > "${main}/internal/Second.java"
echo new > "${main}/Third.java"
commit 'two classes'
expect 'changed and new classes' \
  'com.example.Third,com.example.Third$*,com.example.internal.Second,com.example.internal.Second$*'

echo test > core/src/test/java/com/example/FirstTest.java
echo example > examples/src/main/java/com/example/Example.java
echo docs > "${main}/package-info.java"
echo readme > README.md
commit 'no classes of the library'
expect 'tests, examples and docs' ''

git rm -q "${main}/Removed.java"
commit 'removed'
expect 'removed class' ''

git mv "${main}/Third.java" "${main}/Fourth.java"
commit 'renamed'
expect 'renamed class' 'com.example.Fourth,com.example.Fourth$*'

expect 'between two commits' 'com.example.First,com.example.First$*' HEAD~5 HEAD~4

# As GitHub checks out a pull request whose base has moved on.
git switch -q -c feature HEAD~1
echo again > "${main}/First.java"
commit 'on the branch'
git switch -q main
echo again > "${main}/internal/Second.java"
commit 'on main'
git merge -q --no-edit feature
expect 'merge commit of a pull request' 'com.example.First,com.example.First$*'

kotlin=kotlin/src/main/kotlin/com/example
mkdir -p "${kotlin}" kotlin/src/test/kotlin/com/example
cat > "${kotlin}/Scopes.kt" <<'EOF'
package com.example

/** A class of its own, although this comment has the word class. */
@Marker("a b")
public class First internal constructor() {
    private class Nested
}
internal data class Second(val value: Int)
@JvmInline value class Third(val value: Int)
fun interface Fourth { fun run() }
private object Fifth
@Suppress("a (b)") class Sixth
@kotlin.Suppress("a", "b") internal class Seventh<T>
class `In backticks`
class Übergröße(val value: Int)
data object Last: Any()
val anonymous = object : Any() {}
internal fun classOf(value: Any) = value.javaClass
EOF
echo test > kotlin/src/test/kotlin/com/example/ScopesTest.kt
commit 'a Kotlin file'
expected=
for class in ScopesKt First Second Third Fourth Fifth Sixth Seventh 'In backticks' Übergröße Last; do
  expected+="${expected:+,}com.example.${class},com.example.${class}\$*"
done
expect 'every class of a Kotlin file' "${expected}"

echo 'fun one() = 1' > "${kotlin}/Functions.kt"
echo more > "${main}/First.java"
commit 'both languages'
expect 'Java and Kotlin' 'com.example.First,com.example.First$*,com.example.FunctionsKt,com.example.FunctionsKt$*'

echo 'class Uncommitted' > "${kotlin}/Functions.kt"
expect 'the file as it is in the commit' 'com.example.First,com.example.First$*,com.example.FunctionsKt,com.example.FunctionsKt$*'

git rm -qf "${kotlin}/Functions.kt"
commit 'removed Kotlin file'
expect 'removed Kotlin file' ''

echo "changed-classes: all ${cases} cases passed."
