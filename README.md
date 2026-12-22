# poi-workbook-helper

#### Only supports open xml formats (XLSX files)

## Building

Needs a JDK 17 or newer to start Gradle, which downloads JDK 17 for the build itself if it is missing.

```
./gradlew build
```

This also runs the [examples](examples/src/main/java/com/wesleyhome/poi/examples/Examples.java), which write their
workbooks to `examples/build/workbooks`.
