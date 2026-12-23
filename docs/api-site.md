# Module POI Workbook Helper

Version @version@. Creates Excel workbooks with fluent builders, or from annotated classes, on top of
[Apache POI](https://poi.apache.org). Rows and cells follow each other, styles have names, and an annotated class or record
becomes an Excel table. The result is an ordinary POI `Workbook`.

- [Java API](@site@java/index.html) of `poi-workbook-helper`, with a search of its own
- [Kotlin API](@site@poi-workbook-helper-kotlin/index.html) of `poi-workbook-helper-kotlin`
- [README](https://github.com/wesleyhome-com/poi-workbook-helper/blob/@ref@/README.md): quick starts and what is good to know
- [Migration guide](https://github.com/wesleyhome-com/poi-workbook-helper/blob/@ref@/MIGRATION.md): from 1.6 to 2.0
- [Changelog](https://github.com/wesleyhome-com/poi-workbook-helper/blob/@ref@/CHANGELOG.md)

## Java

```kotlin
implementation("com.wesleyhome.poi:poi-workbook-helper:@version@")
```

It needs Java 17 or newer.

```java
@code:SalesQuickStart.java@
```

## Kotlin

```kotlin
implementation("com.wesleyhome.poi:poi-workbook-helper-kotlin:@version@")
```

It needs Kotlin 2.2 or newer, and brings the Java library with it.

```kotlin
@code:KotlinQuickStart.kt@
```
@snapshot@
@snapshot@## Snapshots
@snapshot@
@snapshot@Snapshots are in a repository of their own:
@snapshot@
@snapshot@```kotlin
@snapshot@repositories {
@snapshot@    mavenCentral()
@snapshot@    maven("https://central.sonatype.com/repository/maven-snapshots/") {
@snapshot@        mavenContent { snapshotsOnly() }
@snapshot@    }
@snapshot@}
@snapshot@```
