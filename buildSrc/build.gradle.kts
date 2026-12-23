plugins {
    `kotlin-dsl`
}

repositories {
    mavenCentral()
    gradlePluginPortal()
}

dependencies {
    implementation(libs.dokka.gradle.plugin)
    implementation(libs.kotlin.gradle.plugin)
    implementation(libs.maven.publish.gradle.plugin)
    implementation(libs.pitest.gradle.plugin)
    implementation(libs.pitest.entry)
}

// PIT loads the filter in the JDK of the modules, which can be older than that of Gradle.
tasks.compileJava {
    options.release = 17
}
