# poi-workbook-helper

#### Only supports open xml formats (XLSX files)

## Building

Needs a JDK 17 or newer to start Gradle, which downloads JDK 17 for the build itself if it is missing.

```
./gradlew build
```

This also runs the [examples](examples/src/main/java/com/wesleyhome/poi/examples/Examples.java), which write their
workbooks to `examples/build/workbooks`.

## Logging

Apache POI logs through the Log4j 2 API. Without a logging provider on the classpath, such as `log4j-core` or
`log4j-to-slf4j`, it prints `Log4j API could not find a logging provider` once. That is harmless.
