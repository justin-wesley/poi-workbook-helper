import org.jetbrains.kotlin.gradle.dsl.KotlinVersion

plugins {
    id("buildlogic.java-conventions")
    kotlin("jvm")
}

kotlin {
    explicitApi()
    // A compiler reads classes of at most one version after its own, so these work from Kotlin 2.2 on.
    coreLibrariesVersion = "2.3.21"
    compilerOptions {
        apiVersion = KotlinVersion.KOTLIN_2_3
        languageVersion = KotlinVersion.KOTLIN_2_3
        allWarningsAsErrors = true
    }
}
