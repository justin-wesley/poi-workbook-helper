plugins {
    `java-library`
    id("buildlogic.kotlin-conventions")
}

description = "A Kotlin DSL for POI Workbook Helper."

dependencies {
    api(project(":poi-workbook-helper"))

    testImplementation(platform(libs.junit.bom))
    testImplementation(libs.junit.jupiter)
    testRuntimeOnly(libs.junit.platform.launcher)
    testImplementation(libs.assertj.core)
}
