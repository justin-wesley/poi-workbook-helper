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
