plugins {
    `kotlin-dsl`
}

repositories {
    mavenCentral()
    gradlePluginPortal()
}

dependencies {
    implementation(libs.maven.publish.gradle.plugin)
    implementation(libs.pitest.gradle.plugin)
}
