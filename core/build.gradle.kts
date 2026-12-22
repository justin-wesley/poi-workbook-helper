plugins {
    `java-library`
    id("buildlogic.java-conventions")
    id("buildlogic.coverage-conventions")
    id("buildlogic.mutation-conventions")
    id("buildlogic.publishing-conventions")
}

description = "Fluent builders and annotated reports for Excel workbooks, on top of Apache POI."

dependencies {
    // poi-ooxml brings poi-ooxml-lite, a subset of the classes in poi-ooxml-full. Both on one
    // classpath means duplicate classes, so it is excluded here, which also reaches consumers.
    api(libs.poi.ooxml) {
        exclude(group = "org.apache.poi", module = "poi-ooxml-lite")
    }
    // api, because TotalsRowFunction exposes one of its enums.
    api(libs.poi.ooxml.full)
    implementation(libs.commons.lang3)
    implementation(libs.commons.text)
    implementation(libs.guava)
    compileOnly(libs.lombok)
    annotationProcessor(libs.lombok)

    testImplementation(platform(libs.junit.bom))
    testImplementation(libs.junit.jupiter)
    testRuntimeOnly(libs.junit.platform.launcher)
    testImplementation(libs.assertj.core)
    testImplementation(libs.junit.params.generated)
}

tasks.jacocoTestCoverageVerification {
    violationRules {
        // Current coverage, rounded down to the percent. Raise it as tests are added.
        rule {
            limit {
                counter = "LINE"
                minimum = "0.96".toBigDecimal()
            }
            limit {
                counter = "BRANCH"
                minimum = "0.97".toBigDecimal()
            }
        }
    }
}
