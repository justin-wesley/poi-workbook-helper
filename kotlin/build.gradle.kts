import buildlogic.KotlinNullCheckFilterFactory
import com.vanniktech.maven.publish.JavadocJar
import com.vanniktech.maven.publish.KotlinJvm
import com.vanniktech.maven.publish.SourcesJar
import org.jetbrains.dokka.gradle.tasks.DokkaGenerateTask
import org.jetbrains.kotlin.gradle.dsl.abi.ExperimentalAbiValidation

plugins {
    `java-library`
    id("buildlogic.kotlin-conventions")
    id("buildlogic.coverage-conventions")
    id("buildlogic.mutation-conventions")
    id("buildlogic.dokka-conventions")
    id("buildlogic.publishing-conventions")
}

description = "A Kotlin DSL for POI Workbook Helper."

kotlin {
    explicitApi()
    // Fails if the public functions differ from those in api/. Run updateKotlinAbi after a change that is meant.
    @OptIn(ExperimentalAbiValidation::class)
    abiValidation()
}

val apiLinks = listOf(jdkApi(), kotlinApi(), poiApi(), coreApi())

dokka {
    dokkaSourceSets.configureEach {
        includes.from("api-docs.md")
        // These would be downloaded.
        enableJdkDocumentationLink = false
        enableKotlinStdLibDocumentationLink = false
        for (link in apiLinks) {
            externalDocumentationLinks.register(link.site) {
                url(link.site)
                packageListUrl = link.packageList.toURI()
            }
        }
    }
}

tasks.withType<DokkaGenerateTask>().configureEach {
    needPackageLists(apiLinks)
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

    pitest(files(KotlinNullCheckFilterFactory::class.java.protectionDomain.codeSource.location))
}

mavenPublishing {
    configure(KotlinJvm(javadocJar = JavadocJar.Dokka("dokkaGeneratePublicationHtml"), sourcesJar = SourcesJar.Sources()))
    pom {
        name = "POI Workbook Helper Kotlin DSL"
    }
}

tasks.test {
    val classpath = compilerClasspath.map { it.asPath }
    jvmArgumentProviders.add { listOf("-Dcompiler.classpath=${classpath.get()}") }
}

pitest {
    // Most of what survives are lambdas that return Unit, which nobody uses.
    mutationThreshold = 90
}

tasks.jacocoTestCoverageVerification {
    violationRules {
        rule {
            limit {
                counter = "LINE"
                minimum = "0.99".toBigDecimal()
            }
            limit {
                counter = "BRANCH"
                minimum = "0.99".toBigDecimal()
            }
        }
    }
}
