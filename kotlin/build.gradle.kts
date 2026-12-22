import org.jetbrains.kotlin.gradle.dsl.abi.ExperimentalAbiValidation

plugins {
    `java-library`
    id("buildlogic.kotlin-conventions")
}

description = "A Kotlin DSL for POI Workbook Helper."

kotlin {
    explicitApi()
    // Fails if the public functions differ from those in api/. Run updateKotlinAbi after a change that is meant.
    @OptIn(ExperimentalAbiValidation::class)
    abiValidation()
}

// For the test that compiles sources with mistakes. The module itself must not depend on the compiler or its newer stdlib.
val compiler = configurations.dependencyScope("compiler")
val compilerClasspath = configurations.resolvable("compilerClasspath") { extendsFrom(compiler.get()) }

dependencies {
    api(project(":poi-workbook-helper"))
    compiler(libs.kotlin.compiler)

    testImplementation(platform(libs.junit.bom))
    testImplementation(libs.junit.jupiter)
    testRuntimeOnly(libs.junit.platform.launcher)
    testImplementation(libs.assertj.core)
}

tasks.test {
    val classpath = compilerClasspath.map { it.asPath }
    jvmArgumentProviders.add { listOf("-Dcompiler.classpath=${classpath.get()}") }
}
