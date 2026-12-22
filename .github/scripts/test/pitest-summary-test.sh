#!/usr/bin/env bash
# Tests pitest-summary.sh against mutations.xml reports written the way PIT writes them, each case in
# a temporary directory. Prints the cases that fail. SCRIPT_UNDER_TEST runs the cases against another
# copy of the script.
#
# Usage: pitest-summary-test.sh
set -uo pipefail

SCRIPT="${SCRIPT_UNDER_TEST:-$(cd "$(dirname "$0")/.." && pwd)/pitest-summary.sh}"
WORK="$(mktemp -d)"
trap 'rm -rf "${WORK}"' EXIT

cases=0
failures=0

# mutation <status> <class> <method> <line> <mutator> <index> <description> [<method descriptor>],
# as PIT writes one. The descriptor is ()V unless given.
mutation() {
  local detected=false source="${2##*.}"
  [[ "$1" =~ ^(KILLED|TIMED_OUT|MEMORY_ERROR|RUN_ERROR)$ ]] && detected=true
  printf "<mutation detected='%s' status='%s' numberOfTestsRun='1'><sourceFile>%s.kt</sourceFile>" \
    "${detected}" "$1" "${source%%\$*}"
  printf '<mutatedClass>%s</mutatedClass><mutatedMethod>%s</mutatedMethod>' "$2" "$3"
  printf '<methodDescription>%s</methodDescription><lineNumber>%s</lineNumber>' "${8:-()V}" "$4"
  printf '<mutator>org.pitest.mutationtest.engine.gregor.mutators.%s</mutator>' "$5"
  printf '<indexes><index>%s</index></indexes><blocks><block>1</block></blocks><killingTest/>' "$6"
  printf '<description>%s</description></mutation>\n' "$7"
}

# report <file> [mutation line...]
report() {
  local file="$1"
  shift
  mkdir -p "$(dirname "${file}")"
  {
    printf '<?xml version="1.0" encoding="UTF-8"?>\n<mutations partial="true">\n'
    printf '%s\n' "$@"
    printf '</mutations>\n'
  } > "${file}"
}

# run <directory> [argument...]
run() {
  local dir="$1"
  shift
  status=0
  stdout="$(cd "${dir}" && bash "${SCRIPT}" "$@" 2> "${WORK}/stderr")" || status=$?
  stderr="$(< "${WORK}/stderr")"
}

# verdict <name> <problem, or empty when the case passed>
verdict() {
  cases=$((cases + 1))
  if [[ -n "$2" ]]; then
    failures=$((failures + 1))
    echo "FAIL $1:$2"
    echo "     exit ${status}, printed: ${stdout}"
    echo "     stderr: ${stderr}"
  fi
}

# ok <name> <directory> <expected stdout> [argument...]
ok() {
  local name="$1" dir="$2" expected="$3" problem=""
  shift 3
  run "${dir}" "$@"
  (( status == 0 )) || problem+=" exited ${status}."
  [[ "${stdout}" == "${expected}" ]] || problem+=" printed something else. Expected: ${expected}"
  verdict "${name}" "${problem}"
}

# fails <name> <directory> <message> [argument...]
fails() {
  local name="$1" dir="$2" message="$3" problem=""
  shift 3
  run "${dir}" "$@"
  (( status == 1 )) || problem+=" exited ${status}, not 1."
  [[ -z "${stdout}" ]] || problem+=" printed a summary."
  [[ "${stderr}" == "${message}" ]] || problem+=" didn't say: ${message}"
  verdict "${name}" "${problem}"
}

P=com.example
GENERATOR="${P}.Generator"
RETURNS=returns.PrimitiveReturnsMutator
NEGATE=NegateConditionalsMutator

# One report
dir="${WORK}/one"
report "${dir}/extension/build/reports/pitest/mutations.xml" \
  "$(mutation KILLED "${GENERATOR}" count 12 "${NEGATE}" 4 'negated conditional')" \
  "$(mutation SURVIVED "${GENERATOR}" count 10 "${RETURNS}" 9 'replaced int return with 0 for com/example/Generator::count')" \
  "$(mutation NO_COVERAGE "${GENERATOR}" '&lt;init&gt;' 3 "${NEGATE}" 2 'negated conditional')" \
  "$(mutation TIMED_OUT "${GENERATOR}" count 11 IncrementsMutator 5 'Changed increment from 1 to -1')" \
  "$(mutation SURVIVED "${GENERATOR}" name 9 returns.EmptyObjectReturnValsMutator 1 'replaced return value with &quot;&quot; for com/example/Generator::name')"
EXPECTED="PIT: 5 mutants, 1 killed, 2 survived, 1 no coverage, 1 timed out
SURVIVED    ${GENERATOR}.name(Generator.kt:9) EmptyObjectReturnValsMutator: replaced return value with \"\" for com/example/Generator::name
SURVIVED    ${GENERATOR}.count(Generator.kt:10) PrimitiveReturnsMutator: replaced int return with 0 for com/example/Generator::count
NO_COVERAGE ${GENERATOR}.<init>(Generator.kt:3) NegateConditionalsMutator: negated conditional"
touch -d '2026-01-02 03:04:05' "${dir}/extension/build/reports/pitest/mutations.xml"
ok "reads the modules' reports by default" "${dir}" "${EXPECTED}"
problem=""
[[ "${stderr}" == "Read extension/build/reports/pitest/mutations.xml, written 2026-01-02 03:04:05" ]] \
  || problem=" said something else."
verdict "names the report it read and when it was written, apart from the summary" "${problem}"
mkdir -p "${WORK}/tmp"
status=0
stdout="$(cd "${dir}" && TMPDIR="${WORK}/tmp" bash "${SCRIPT}" 2> /dev/null)" || status=$?
problem=""
[[ -z "$(ls -A "${WORK}/tmp")" ]] || problem=" left $(ls -A "${WORK}/tmp") behind."
verdict "removes its temporary file" "${problem}"
ok "reads a report directory" "${WORK}" "${EXPECTED}" one/extension/build/reports/pitest/
ok "reads a report file" "${WORK}" "${EXPECTED}" one/extension/build/reports/pitest/mutations.xml

# Reports that share mutants, as extension's and annotation-processor's do for validation
dir="${WORK}/shared"
VALIDATOR="${P}.Validator"
report "${dir}/extension/build/reports/pitest/mutations.xml" \
  "$(mutation KILLED "${VALIDATOR}" check 5 "${NEGATE}" 1 'negated conditional')" \
  "$(mutation SURVIVED "${VALIDATOR}" check 6 "${NEGATE}" 2 'negated conditional')" \
  "$(mutation NO_COVERAGE "${VALIDATOR}" check 7 "${NEGATE}" 3 'negated conditional')" \
  "$(mutation SURVIVED "${VALIDATOR}" check 8 "${NEGATE}" 4 'negated conditional')" \
  "$(mutation TIMED_OUT "${VALIDATOR}" check 9 "${NEGATE}" 5 'negated conditional')"
report "${dir}/annotation-processor/build/reports/pitest/mutations.xml" \
  "$(mutation SURVIVED "${VALIDATOR}" check 5 "${NEGATE}" 1 'negated conditional')" \
  "$(mutation KILLED "${VALIDATOR}" check 6 "${NEGATE}" 2 'negated conditional')" \
  "$(mutation SURVIVED "${VALIDATOR}" check 7 "${NEGATE}" 3 'negated conditional')" \
  "$(mutation SURVIVED "${VALIDATOR}" check 8 "${NEGATE}" 4 'negated conditional')" \
  "$(mutation KILLED "${VALIDATOR}" check 9 "${NEGATE}" 5 'negated conditional')"
touch -d '2026-01-02 03:04:05' "${dir}/annotation-processor/build/reports/pitest/mutations.xml"
touch -d '2025-12-31 23:59:58' "${dir}/extension/build/reports/pitest/mutations.xml"
ok "a mutant any report killed is killed, one any test covered is covered" "${dir}" \
  "PIT: 5 mutants, 3 killed, 2 survived, 0 no coverage, 0 timed out
SURVIVED    ${VALIDATOR}.check(Validator.kt:7) NegateConditionalsMutator: negated conditional
SURVIVED    ${VALIDATOR}.check(Validator.kt:8) NegateConditionalsMutator: negated conditional"
problem=""
[[ "${stderr}" == "Read annotation-processor/build/reports/pitest/mutations.xml, written 2026-01-02 03:04:05
Read extension/build/reports/pitest/mutations.xml, written 2025-12-31 23:59:58" ]] || problem=" said something else."
verdict "names each report it read with the time it was written" "${problem}"

dir="${WORK}/methods"
report "${dir}/r/mutations.xml" \
  "$(mutation KILLED "${P}.Pair" getA 3 "${RETURNS}" 1 'replaced int return with 0' '()I')" \
  "$(mutation SURVIVED "${P}.Pair" getB 3 "${RETURNS}" 1 'replaced int return with 0' '()I')" \
  "$(mutation KILLED "${P}.Pair" of 5 "${RETURNS}" 1 'replaced int return with 0' '(I)I')" \
  "$(mutation SURVIVED "${P}.Pair" of 5 "${RETURNS}" 1 'replaced int return with 0' '(J)I')"
ok "mutants of other methods on one line, or of overloads, are others" "${dir}" \
  "PIT: 4 mutants, 2 killed, 2 survived, 0 no coverage, 0 timed out
SURVIVED    ${P}.Pair.getB(Pair.kt:3) PrimitiveReturnsMutator: replaced int return with 0
SURVIVED    ${P}.Pair.of(Pair.kt:5) PrimitiveReturnsMutator: replaced int return with 0" r

dir="${WORK}/distinct"
report "${dir}/a/mutations.xml" \
  "$(mutation SURVIVED "${VALIDATOR}" check 5 "${NEGATE}" 1 'negated conditional')" \
  "$(mutation SURVIVED "${VALIDATOR}" check 5 "${NEGATE}" 2 'negated conditional')" \
  "$(mutation SURVIVED "${VALIDATOR}" check 5 ConditionalsBoundaryMutator 1 'changed conditional boundary')"
report "${dir}/b/mutations.xml" "$(mutation KILLED "${VALIDATOR}" check 5 "${NEGATE}" 2 'negated conditional')"
ok "mutants on one line with another index or mutator are others" "${dir}" \
  "PIT: 3 mutants, 1 killed, 2 survived, 0 no coverage, 0 timed out
SURVIVED    ${VALIDATOR}.check(Validator.kt:5) ConditionalsBoundaryMutator: changed conditional boundary
SURVIVED    ${VALIDATOR}.check(Validator.kt:5) NegateConditionalsMutator: negated conditional" a b

dir="${WORK}/order"
report "${dir}/r/mutations.xml" \
  "$(mutation SURVIVED "${P}.B" b 2 "${NEGATE}" 1 'negated conditional')" \
  "$(mutation NO_COVERAGE "${P}.A" a 100 "${NEGATE}" 1 'negated conditional')" \
  "$(mutation SURVIVED "${P}.A" a 10 "${NEGATE}" 1 'negated conditional')" \
  "$(mutation SURVIVED "${P}.A" a 9 "${NEGATE}" 1 'negated conditional')" \
  "$(mutation NO_COVERAGE "${P}.A" a 20 "${NEGATE}" 1 'negated conditional')"
ok "lists survivors, then mutants no test covered, by class and line" "${dir}" \
  "PIT: 5 mutants, 0 killed, 3 survived, 2 no coverage, 0 timed out
SURVIVED    ${P}.A.a(A.kt:9) NegateConditionalsMutator: negated conditional
SURVIVED    ${P}.A.a(A.kt:10) NegateConditionalsMutator: negated conditional
SURVIVED    ${P}.B.b(B.kt:2) NegateConditionalsMutator: negated conditional
NO_COVERAGE ${P}.A.a(A.kt:20) NegateConditionalsMutator: negated conditional
NO_COVERAGE ${P}.A.a(A.kt:100) NegateConditionalsMutator: negated conditional" r

dir="${WORK}/other"
report "${dir}/r/mutations.xml" \
  "$(mutation RUN_ERROR "${P}.A" a 1 "${NEGATE}" 1 'negated conditional')" \
  "$(mutation MEMORY_ERROR "${P}.A" a 2 "${NEGATE}" 1 'negated conditional')" \
  "$(mutation RUN_ERROR "${P}.A" a 3 "${NEGATE}" 1 'negated conditional')" \
  "$(mutation NOT_STARTED "${P}.A" a 4 "${NEGATE}" 1 'negated conditional')"
ok "counts other statuses" "${dir}" \
  "PIT: 4 mutants, 0 killed, 0 survived, 0 no coverage, 0 timed out, 1 memory error, 2 run error, 1 not started" r

dir="${WORK}/ampersand"
report "${dir}/r/mutations.xml" \
  "$(mutation SURVIVED "${P}.A" 'a$lambda' 1 "${NEGATE}" 1 'replaced &amp;&amp; with &apos;&lt;&apos; in &amp;lt;')"
ok "decodes the escaped characters once" "${dir}" \
  "PIT: 1 mutant, 0 killed, 1 survived, 0 no coverage, 0 timed out
SURVIVED    ${P}.A.a\$lambda(A.kt:1) NegateConditionalsMutator: replaced && with '<' in &lt;" r

dir="${WORK}/crlf"
report "${dir}/lf.xml" "$(mutation SURVIVED "${P}.A" a 1 "${NEGATE}" 1 'negated conditional')"
mkdir -p "${dir}/r"
awk '{ printf "%s\r\n", $0 }' "${dir}/lf.xml" > "${dir}/r/mutations.xml"
ok "reads a report with CRLF line endings" "${dir}" \
  "PIT: 1 mutant, 0 killed, 1 survived, 0 no coverage, 0 timed out
SURVIVED    ${P}.A.a(A.kt:1) NegateConditionalsMutator: negated conditional" r

# Checks the Kotlin compiler inserts
VOID=VoidMethodCallMutator
REMOVED='removed call to kotlin/jvm/internal/Intrinsics::'
dir="${WORK}/compiler-checks"
report "${dir}/a/mutations.xml" \
  "$(mutation SURVIVED "${P}.A" a 1 "${VOID}" 1 "${REMOVED}checkNotNull")" \
  "$(mutation NO_COVERAGE "${P}.A" a 2 "${VOID}" 1 "${REMOVED}checkNotNullExpressionValue")" \
  "$(mutation KILLED "${P}.A" a 3 "${VOID}" 1 "${REMOVED}checkNotNullParameter")" \
  "$(mutation SURVIVED "${P}.A" a 4 "${VOID}" 1 "${REMOVED}checkNotNull")" \
  "$(mutation SURVIVED "${P}.A" a 5 "${VOID}" 1 "${REMOVED}throwUninitializedPropertyAccessException")" \
  "$(mutation SURVIVED "${P}.A" a 6 "${VOID}" 1 'removed call to com/example/Intrinsics::checkNotNull')" \
  "$(mutation SURVIVED "${P}.A\$a\$1" invokeSuspend 7 "${VOID}" 1 'removed call to kotlin/ResultKt::throwOnFailure')"
report "${dir}/b/mutations.xml" "$(mutation KILLED "${P}.A" a 4 "${VOID}" 1 "${REMOVED}checkNotNull")"
ok "counts surviving removals of Kotlin's own checks without listing them, lists uncovered ones" "${dir}" \
  "PIT: 7 mutants, 2 killed, 2 survived, 1 no coverage, 0 timed out, 2 uncaught removals of Kotlin compiler checks not listed
SURVIVED    ${P}.A.a(A.kt:5) VoidMethodCallMutator: ${REMOVED}throwUninitializedPropertyAccessException
SURVIVED    ${P}.A.a(A.kt:6) VoidMethodCallMutator: removed call to com/example/Intrinsics::checkNotNull
NO_COVERAGE ${P}.A.a(A.kt:2) VoidMethodCallMutator: ${REMOVED}checkNotNullExpressionValue" a b

dir="${WORK}/compiler-check"
report "${dir}/r/mutations.xml" "$(mutation SURVIVED "${P}.A" a 1 "${VOID}" 1 "${REMOVED}checkNotNull")"
ok "one uncaught removal of a Kotlin compiler check" "${dir}" \
  "PIT: 1 mutant, 0 killed, 0 survived, 0 no coverage, 0 timed out, 1 uncaught removal of Kotlin compiler checks not listed" r

# Lines past the end of the source file, where the compiler puts the code it inlines
dir="${WORK}/inlined"
mkdir -p "${dir}/extension/src/main/kotlin/com/example" "${dir}/validation/src/main/java/com/example"
printf 'package com.example\n\nclass Generator\n' > "${dir}/extension/src/main/kotlin/com/example/Generator.kt"
printf 'package com.example;\nclass Checker {}' > "${dir}/validation/src/main/java/com/example/Checker.java"
printf 'class Bare\n' > "${dir}/extension/src/main/kotlin/Bare.kt"
report "${dir}/extension/build/reports/pitest/mutations.xml" \
  "$(mutation SURVIVED "${GENERATOR}" a 3 "${NEGATE}" 1 'negated conditional')" \
  "$(mutation SURVIVED "${GENERATOR}" a 4 "${NEGATE}" 1 'negated conditional')" \
  "$(mutation SURVIVED "${GENERATOR}" a 12 "${NEGATE}" 1 'negated conditional')" \
  "$(mutation NO_COVERAGE "${GENERATOR}\$a\$1" invoke 9 "${NEGATE}" 1 'negated conditional')" \
  "$(mutation SURVIVED "${P}.Checker" check 2 "${NEGATE}" 1 'negated conditional' | sed 's/Checker\.kt/Checker.java/')" \
  "$(mutation SURVIVED "${P}.Checker" check 3 "${NEGATE}" 1 'negated conditional' | sed 's/Checker\.kt/Checker.java/')" \
  "$(mutation SURVIVED "${P}.Missing" m 99 "${NEGATE}" 1 'negated conditional')" \
  "$(mutation SURVIVED Bare m 1 "${NEGATE}" 1 'negated conditional')" \
  "$(mutation SURVIVED Bare m 2 "${NEGATE}" 1 'negated conditional')" \
  "$(mutation SURVIVED "${GENERATOR}\$a\$\$inlined\$filter\$1" invoke 1 "${NEGATE}" 1 'negated conditional' \
    | sed 's/Generator\.kt/_Sequences.kt/')" \
  "$(mutation SURVIVED "${GENERATOR}\$inlined" invoke 1 "${NEGATE}" 1 'negated conditional')"
ok "marks code copied in from an inline function" "${dir}" \
  "PIT: 11 mutants, 0 killed, 10 survived, 1 no coverage, 0 timed out
SURVIVED    Bare.m(Bare.kt:1) NegateConditionalsMutator: negated conditional
SURVIVED    Bare.m(Bare.kt:2) NegateConditionalsMutator: negated conditional [inlined]
SURVIVED    ${P}.Checker.check(Checker.java:2) NegateConditionalsMutator: negated conditional
SURVIVED    ${P}.Checker.check(Checker.java:3) NegateConditionalsMutator: negated conditional [inlined]
SURVIVED    ${GENERATOR}.a(Generator.kt:3) NegateConditionalsMutator: negated conditional
SURVIVED    ${GENERATOR}.a(Generator.kt:4) NegateConditionalsMutator: negated conditional [inlined]
SURVIVED    ${GENERATOR}.a(Generator.kt:12) NegateConditionalsMutator: negated conditional [inlined]
SURVIVED    ${GENERATOR}\$a\$\$inlined\$filter\$1.invoke(_Sequences.kt:1) NegateConditionalsMutator: negated conditional [inlined]
SURVIVED    ${GENERATOR}\$inlined.invoke(Generator.kt:1) NegateConditionalsMutator: negated conditional
SURVIVED    ${P}.Missing.m(Missing.kt:99) NegateConditionalsMutator: negated conditional
NO_COVERAGE ${GENERATOR}\$a\$1.invoke(Generator.kt:9) NegateConditionalsMutator: negated conditional [inlined]"

dir="${WORK}/empty"
report "${dir}/r/mutations.xml"
ok "a report with no mutants" "${dir}" "PIT: 0 mutants, 0 killed, 0 survived, 0 no coverage, 0 timed out" r

# Reports that can't be summarized
mkdir -p "${WORK}/none/extension/build/reports/pitest"
fails "no reports" "${WORK}/none" \
  "No PIT reports found: ./gradlew pitest -PpitTargets=<classes> hasn't run, or found none of the classes."
fails "a missing report" "${WORK}/none" "Can't read missing.xml." missing.xml
fails "a directory without a report" "${WORK}/none" \
  "Can't read extension/build/reports/pitest/mutations.xml." extension/build/reports/pitest
dir="${WORK}/unfinished"
report "${dir}/finished.xml" "$(mutation KILLED "${P}.A" a 1 "${NEGATE}" 1 'negated conditional')"
mkdir -p "${dir}/r"
sed '$d' "${dir}/finished.xml" > "${dir}/r/mutations.xml"
fails "an unfinished report" "${dir}" "r/mutations.xml is incomplete: the PIT run that wrote it didn't finish." r

if (( failures > 0 )); then
  echo "pitest-summary: ${failures} of ${cases} cases failed."
  exit 1
fi
echo "pitest-summary: all ${cases} cases passed."
