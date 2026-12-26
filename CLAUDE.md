# CLAUDE.md

These rules apply to every change, in every session. The build, tests and release are described in [README.md](README.md).

## Every change

- Open an issue, then a pull request that closes it (`Closes #N`). `main` accepts only pull requests, and they must pass
  the required checks.
- Add a label and an entry in `CHANGELOG.md` under `[Unreleased]`. The `changelog` check says what is missing.
- Before calling a change non-breaking, go through the table below.
- Ask before every release.
- No AI attribution anywhere on GitHub: no "Generated with" lines in pull requests or issues, and no `Co-Authored-By` trailers for
  an AI in commits.

## What can change in which version

A workbook is *rightfully correct* if Excel opens it and it shows what the caller asked for. A file that Excel refuses, a
value that is lost without a word or a wrong result was never rightfully correct, so fixing it breaks nothing.

| | Patch (1.0.x) | Minor (1.x.0) | Major (x.0.0) |
|---|---|---|---|
| **In short** | Fixes only, not breaking | Additions, not breaking | The only place for breaking changes |
| **Rightfully correct workbooks** | Same contents and look | Same, unless the caller uses something new | Can change, such as another default format or table style |
| **Input that gave a broken workbook** | Can be refused with a clear exception, or written correctly | Same as in a patch | Same as in a patch |
| **Input that works today** | Stays accepted | Stays accepted | Can be refused |
| **Public Java and Kotlin API** | No changes | Additions and deprecations | Can be removed, renamed or changed |
| **Exceptions** | Clearer messages. The documented type stays | Same as in a patch | Documented types can change |
| **Minimum Java and Kotlin** | Stay | Stay | Can rise |
| **Apache POI, which users get as part of the API** | Updates that need no change in user code | Same as in a patch | Updates that need changes in user code |
| **`com.wesleyhome.poi.api.internal`** | Anything | Anything | Anything |
| **Speed and cleanup** | If all of the above stays | If all of the above stays | Yes |

When it is unclear whether someone could reasonably rely on something, ask, with a recommendation.

### Additions that break code anyway

- An abstract method in an interface that users implement: `ReportConfiguration`, `ColumnConfiguration`, `ReportStyler`,
  `TableConfiguration`, or a superclass such as `AbstractReportConfiguration`. Give it a default implementation. The
  generators, such as `SheetGenerator`, are only implemented here, so they can get new methods.
- A component in a public record, such as `Link`, or a parameter in a Kotlin function, also with a default value. Code that
  was compiled before does not find it any more. Keep the old constructor or function as an overload.
- A class of `internal` in the signature of a public one. It is part of the API from then on.

### How to mark it

- Added to the public API: `@since` with the version, such as `@since 1.1.0`, in the Javadoc or KDoc of each new class, method and
  annotation element. The website only has the API documentation of the latest release, so this tells users of an older one
  what they do not have.
- Breaking: the label `breaking`, an entry under `### Upgrade notes` that says what to change, and a major milestone.
- A fix that refuses input which was accepted before: the label `bug`, and an entry under `### Fixed` that names the input. It is
  not breaking.

### How to write a changelog entry

`CHANGELOG.md` is the only place where changes are written down. The release copies its section to the GitHub release, and
the [website](https://wesleyhome-com.github.io/poi-workbook-helper/releases/) builds its release notes and "New in" from it.

- Write for someone who upgrades, not as a commit message: a bold title that says what is different for them, the number
  of the issue, then what happened before and what happens now.
- Name the exception, method or setting that they will see, and what to do if anything is needed.
- Links need their whole `https://` address.
- A release with more than a few entries starts with `### Highlights`, one to four short bullets.

```markdown
- **Formulas with arguments no longer depend on the language of the computer** (#29). With German settings,
  `withFormula("SUM(A1*%.2f)", 1.5)` wrote `SUM(A1*1,50)`, which has two arguments and a wrong result. It now always
  writes `1.50`.
```

## Milestones

- The title is exactly the version, such as `1.0.1`, because the release looks it up. The release stops while the milestone has
  an open issue or pull request.
- The description says in one or two sentences what users get.
- An issue gets a milestone once it is planned for a version. Ideas have none.
