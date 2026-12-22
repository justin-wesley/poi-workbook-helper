#!/usr/bin/env bash
# Prints a summary of PIT's mutations.xml reports to paste into a review: the counts, then one line
# per mutant that survived or that no test covered. A mutant in more than one report, as validation's
# are (both extension's and annotation-processor's tests run them), counts as killed if any report
# killed it.
#
# A surviving mutant that removes a check the Kotlin compiler inserts is only counted, not listed: a
# null check (kotlin/jvm/internal/Intrinsics::check...) fails only when a null reaches it, and
# kotlin/ResultKt::throwOnFailure only when a coroutine resumes with an exception. One that no test
# covers is listed, since no test runs its line.
#
# A mutant is marked [inlined] when its line is past the end of its source file, found under
# */src/main in the current directory, or its class is named $$inlined$: that's how the compiler
# numbers the lines and names the classes it copies in from another file's inline function.
#
# Usage: pitest-summary.sh [mutations.xml or report directory...]
# With no arguments it reads */build/reports/pitest/mutations.xml under the current directory. It
# names each report it reads on stderr, with the time the report was written.
set -euo pipefail

reports=()
if (( $# == 0 )); then
  for report in */build/reports/pitest/mutations.xml; do
    [[ -e "${report}" ]] && reports+=("${report}")
  done
else
  for argument in "$@"; do
    if [[ -d "${argument}" ]]; then
      reports+=("${argument%/}/mutations.xml")
    else
      reports+=("${argument}")
    fi
  done
fi

if (( ${#reports[@]} == 0 )); then
  echo "No PIT reports found: ./gradlew pitest -PpitTargets=<classes> hasn't run," \
    "or found none of the classes." >&2
  exit 1
fi
for report in "${reports[@]}"; do
  if [[ ! -r "${report}" ]]; then
    echo "Can't read ${report}." >&2
    exit 1
  fi
  # PIT writes the closing tag last, so a report without it is from a run that didn't finish.
  if ! grep -q '^</mutations>' "${report}"; then
    echo "${report} is incomplete: the PIT run that wrote it didn't finish." >&2
    exit 1
  fi
done

for report in "${reports[@]}"; do
  echo "Read ${report}, written $(date -r "${report}" '+%Y-%m-%d %H:%M:%S')" >&2
done

lengths="$(mktemp)"
trap 'rm -f "${lengths}"' EXIT
sources=()
for directory in */src/main; do
  [[ -d "${directory}" ]] && sources+=("${directory}")
done
if (( ${#sources[@]} > 0 )); then
  find "${sources[@]}" -type f \( -name '*.kt' -o -name '*.java' \) -exec awk '
    FNR == 1 && NR > 1 { print count "\t" name }
    { name = FILENAME; count = FNR }
    END { if (NR) print count "\t" name }
  ' {} + > "${lengths}"
fi

# PIT writes one <mutation> element per line. Each line printed starts with a sort key that cut
# removes: the counts come first, then survivors, then mutants no test covered, each by class and line.
awk -v lengths="${lengths}" '
  function element(line, name,    open, start, rest, end) {
    open = "<" name ">"
    start = index(line, open)
    if (start == 0) return ""
    rest = substr(line, start + length(open))
    end = index(rest, "</" name ">")
    return end ? substr(rest, 1, end - 1) : ""
  }
  function attribute(line, name,    open, start, rest) {
    open = " " name "=\047"
    start = index(line, open)
    if (start == 0) return ""
    rest = substr(line, start + length(open))
    return substr(rest, 1, index(rest, "\047") - 1)
  }
  function unescape(text) {
    gsub(/&lt;/, "<", text)
    gsub(/&gt;/, ">", text)
    gsub(/&quot;/, "\"", text)
    gsub(/&apos;/, "\047", text)
    gsub(/&amp;/, "\\&", text)
    return text
  }
  BEGIN {
    # Best first: when reports disagree about a mutant, the best status wins.
    statuses = split("KILLED TIMED_OUT MEMORY_ERROR RUN_ERROR EQUIVALENT SURVIVED NO_COVERAGE NON_VIABLE", order, " ")
    for (i = 1; i <= statuses; i++) rank[order[i]] = i
  }
  FILENAME == lengths {
    # <line count><tab><module>/src/main/<language>/<package path>/<file>
    path = $0
    sub(/^[^\t]*\t/, "", path)
    sub(/^.*\/src\/main\/[^\/]+\//, "", path)
    lineCount[path] = $0 + 0
    next
  }
  /^<mutation / {
    status = attribute($0, "status")
    if (!(status in rank)) {
      order[++statuses] = status
      rank[status] = statuses
    }
    class = unescape(element($0, "mutatedClass"))
    line = element($0, "lineNumber")
    mutator = element($0, "mutator")
    key = class SUBSEP element($0, "mutatedMethod") SUBSEP element($0, "methodDescription") SUBSEP line \
      SUBSEP mutator SUBSEP element($0, "indexes")
    if (key in best) {
      if (rank[status] < rank[best[key]]) best[key] = status
      next
    }
    best[key] = status
    sub(/.*\./, "", mutator)
    description = unescape(element($0, "description"))
    compilerCheck[key] = index(description, "removed call to kotlin/jvm/internal/Intrinsics::check") == 1 \
      || index(description, "removed call to kotlin/ResultKt::throwOnFailure") == 1
    sourceFile = unescape(element($0, "sourceFile"))
    source = class
    if (sub(/\.[^.]*$/, "", source)) {
      gsub(/\./, "/", source)
      source = source "/"
    } else {
      source = ""
    }
    source = source sourceFile
    sortKey[key] = class "\t" sprintf("%09d", line)
    inlined = index(class, "$$inlined$") > 0 || ((source in lineCount) && line + 0 > lineCount[source])
    text[key] = class "." unescape(element($0, "mutatedMethod")) "(" sourceFile ":" line ") " mutator ": " description \
      (inlined ? " [inlined]" : "")
  }
  END {
    for (key in best) {
      total++
      if (compilerCheck[key] && best[key] == "SURVIVED") {
        compilerChecks++
        continue
      }
      tally[best[key]]++
      if (best[key] == "SURVIVED") print "1\t" sortKey[key] "\tSURVIVED    " text[key]
      if (best[key] == "NO_COVERAGE") print "2\t" sortKey[key] "\tNO_COVERAGE " text[key]
    }
    summary = sprintf("PIT: %d %s, %d killed, %d survived, %d no coverage, %d timed out",
      total, total == 1 ? "mutant" : "mutants", tally["KILLED"], tally["SURVIVED"], tally["NO_COVERAGE"], tally["TIMED_OUT"])
    for (i = 1; i <= statuses; i++) {
      status = order[i]
      if (tally[status] && status !~ /^(KILLED|SURVIVED|NO_COVERAGE|TIMED_OUT)$/) {
        name = tolower(status)
        gsub(/_/, " ", name)
        summary = summary ", " tally[status] " " name
      }
    }
    if (compilerChecks) {
      summary = summary ", " compilerChecks " uncaught " (compilerChecks == 1 ? "removal" : "removals") \
        " of Kotlin compiler checks not listed"
    }
    print "0\t\t\t" summary
  }
' "${lengths}" "${reports[@]}" | LC_ALL=C sort | cut -f4-
