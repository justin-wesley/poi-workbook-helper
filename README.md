# poi-workbook-helper

Creates Excel workbooks with fluent builders, or from annotated classes, on top of Apache POI.

| `WorkbookType` | File | Notes |
| --- | --- | --- |
| `EXCEL_OPEN` (default) | `.xlsx` | Supports everything. |
| `EXCEL_STREAM` | `.xlsx` | POI keeps only the latest rows in memory. Tables are left out. |
| `EXCEL_BIN` | `.xls` | The format of Excel 97 to 2003. Tables are left out. |

Annotated reports always use `EXCEL_OPEN`.

## Snapshots

Every change on `master` publishes a snapshot to Maven Central's snapshot repository, which has to be added by name:

```kotlin
repositories {
    mavenCentral()
    maven("https://central.sonatype.com/repository/maven-snapshots/") {
        mavenContent { snapshotsOnly() }
    }
}

dependencies {
    implementation("com.wesleyhome.poi:poi-workbook-helper:2.0.0-SNAPSHOT")
}
```

The API still changes between snapshots.

## Building

Needs a JDK 17 or newer to start Gradle, which downloads JDK 17 for the build itself if it is missing.

```
./gradlew build
```

This also runs the [examples](examples/src/main/java/com/wesleyhome/poi/examples), which write their
workbooks to `examples/build/workbooks`.

## Mutation tests

[PIT](https://pitest.org) changes the library one small step at a time and checks that a test fails. It is not part of
`build`, but CI runs it on every pull request and fails below the score set in `buildlogic.mutation-conventions`.

```
./gradlew pitest && bash .github/scripts/pitest-summary.sh
./gradlew pitest -PpitTargets=com.wesleyhome.poi.api.CellNameHelper
```

## Logging

Apache POI logs through the Log4j 2 API. Without a logging provider on the classpath, such as `log4j-core` or
`log4j-to-slf4j`, it prints `Log4j API could not find a logging provider` once. That is harmless.

## License

[Apache License 2.0](LICENSE)

## Releasing

For maintainers. Releases go to Maven Central from GitHub Actions, and a published version can never be changed or
removed.

Set up once:

- An SSH key pair without a passphrase. Its public half is a deploy key of this repository **with write access**, and its
  private half is the secret `RELEASE_DEPLOY_KEY`. The release pushes its commits and tag with it. If `master` is
  protected, deploy keys must be allowed to bypass that.
- The secrets `MAVEN_CENTRAL_USERNAME`, `MAVEN_CENTRAL_PASSWORD`, `SIGNING_KEY` and `SIGNING_KEY_PASSWORD`, which the
  snapshots use as well.
- The labels that `pr-changelog.yml` asks for: `build`, `documentation`, `dependencies`, `breaking` and
  `skip-changelog`, next to GitHub's own `bug` and `enhancement`.

For each release:

1. Finish everything in the milestone that is named after the version, such as `2.0.0`. A release without that
   milestone, or with open issues in it, stops before it builds anything. Pre-releases such as `2.0.0-RC1` need none.
2. Check `[Unreleased]` in the [changelog](CHANGELOG.md), which becomes the release notes.
3. Run **Release To Maven Central** from `master` in the Actions tab. Without input it releases the version in
   `gradle.properties` without `-SNAPSHOT`, and `master` moves on to the next patch version.

If the run fails, look on the [Central portal](https://central.sonatype.com/publishing/deployments) first. If the version
is published there, do not run the release again: push the missing commits and tag, create the GitHub release and
close the milestone by hand.
