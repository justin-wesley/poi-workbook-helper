plugins {
    // Downloads the JDK the toolchain asks for when it is not installed.
    id("org.gradle.toolchains.foojay-resolver-convention") version "1.0.0"
}

rootProject.name = "poi-workbook-helper-parent"

include("core", "kotlin", "examples")
// The published artifact keeps the name it has always had.
project(":core").name = "poi-workbook-helper"
project(":kotlin").name = "poi-workbook-helper-kotlin"
