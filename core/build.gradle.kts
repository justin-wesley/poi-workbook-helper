plugins {
    `java-library`
    id("buildlogic.java-conventions")
    id("buildlogic.coverage-conventions")
    id("buildlogic.mutation-conventions")
    id("buildlogic.publishing-conventions")
}

description = "Fluent builders and annotated reports for Excel workbooks, on top of Apache POI."

dependencies {
    api(libs.poi.ooxml)

    testImplementation(platform(libs.junit.bom))
    testImplementation(libs.junit.jupiter)
    testRuntimeOnly(libs.junit.platform.launcher)
    testImplementation(libs.assertj.core)
    testImplementation(libs.junit.params.generated)
    // Has data classes from the Kotlin compiler.
    testImplementation(libs.kotlin.stdlib)
}

/** For the site: without the internal package, and with links to the sites of others. The published Javadoc has neither. */
val siteJavadoc = tasks.register<Javadoc>("siteJavadoc") {
    description = "Generates the Javadoc for the API site."
    source = sourceSets.main.get().allJava
    exclude("**/internal/**")
    classpath = files(sourceSets.main.map { it.output }, sourceSets.main.map { it.compileClasspath })
    setDestinationDir(layout.buildDirectory.dir("docs/site-javadoc").get().asFile)
    title = "${project.name} $version API"
    val links = listOf(jdkApi(), poiApi())
    val stylesheet = rootProject.file("docs/javadoc.css")
    inputs.files(links.map { it.packageList } + stylesheet).withPathSensitivity(PathSensitivity.NONE).withPathSensitivity(PathSensitivity.NONE)
    (options as StandardJavadocDocletOptions).apply {
        links.forEach { linksOffline(it.site, it.packageList.parent) }
        addFileOption("-add-stylesheet", stylesheet)
        header = "<a href=\"{@docRoot}/../index.html\">POI Workbook Helper</a>"
    }
}

configurations.consumable("siteJavadocElements") {
    outgoing.artifact(siteJavadoc.map { it.destinationDir!! })
}

pitest {
    // The score when this was added, rounded down. Raise it as tests are added.
    mutationThreshold = 97
}

tasks.jacocoTestCoverageVerification {
    violationRules {
        // Current coverage on Windows, which cannot run some tests, rounded down to the percent. Raise it as tests are added.
        rule {
            limit {
                counter = "LINE"
                minimum = "0.97".toBigDecimal()
            }
            limit {
                counter = "BRANCH"
                minimum = "0.97".toBigDecimal()
            }
        }
    }
}
