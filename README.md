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
