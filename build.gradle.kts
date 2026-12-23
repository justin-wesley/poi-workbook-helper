import java.util.concurrent.Callable

plugins {
    // The release plugin fails without a build task in this project.
    base
    id("buildlogic.dokka-conventions")
    alias(libs.plugins.release)
}

// Dokka downloads its own parts from here.
repositories {
    mavenCentral()
}

val siteJavadoc = configurations.dependencyScope("siteJavadoc")
val siteJavadocFiles = configurations.resolvable("siteJavadocFiles") { extendsFrom(siteJavadoc.get()) }

dependencies {
    dokka(project(":poi-workbook-helper-kotlin"))
    siteJavadoc(project(":poi-workbook-helper", "siteJavadocElements"))
}

val apiSiteStartPage = tasks.register<ApiSiteStartPage>("apiSiteStartPage") {
    description = "Writes the start page of the API documentation."
    template = layout.projectDirectory.file("docs/api-site.md")
    examples.from(layout.projectDirectory.dir("examples/src/main").asFileTree)
    libraryVersion = version.toString()
    page = layout.buildDirectory.file("tmp/apiSiteStartPage/start-page.md")
}

dokka {
    moduleName = "POI Workbook Helper"
    dokkaPublications.html {
        includes.from(apiSiteStartPage)
    }
}

// Dokka knows neither records nor the syntax of Java, so the core has its Javadoc.
tasks.register<ApiSite>("apiSite") {
    group = "documentation"
    description = "Puts the API documentation of both modules together in build/api-site."
    kotlinPages = tasks.dokkaGeneratePublicationHtml.flatMap { it.outputDirectory }
    javaPages.from(siteJavadocFiles)
    publishedJavaPages = coreApi().site
    site = layout.buildDirectory.dir("api-site")
}

release {
    tagTemplate = "v${'$'}version"
    preTagCommitMessage = "[Gradle Release Plugin] - pre tag commit:"
    newVersionCommitMessage = "[Gradle Release Plugin] - new version commit:"
    // A name rather than a path, so it runs in every project. Publishing builds the Javadoc.
    buildTasks = listOf("build")
    git {
        requireBranch = "main"
    }
}

// The modules go to Maven Central in one deployment, which it accepts or refuses as a whole.
val publishRelease = listOf(":poi-workbook-helper", ":poi-workbook-helper-kotlin").map { "$it:publishAndReleaseToMavenCentral" }

// The upload to Maven Central runs when the release build finishes, and only if every task in it succeeded, so this
// stops the release before anything is published. Running it last narrows the window in which main can move before
// the release plugin pushes.
val checkReleasePush = tasks.register<Exec>("checkReleasePush") {
    description = "Fails the release if its commits and tag could not be pushed."
    commandLine("bash", ".github/scripts/check-release-push.sh", "v$version")
    // After every project's build task too, not only the publish, because the projects are built in parallel.
    mustRunAfter(Callable {
        allprojects.flatMap { project -> release.buildTasks.get().mapNotNull(project.tasks::findByName) }
    })
    mustRunAfter(publishRelease)
}

tasks.named("afterReleaseBuild") {
    dependsOn(publishRelease, checkReleasePush)
}

// Runs before anything is built or published, and the release plugin's pre-tag commit (git commit -a) picks up the
// edited CHANGELOG.md, so the tag carries the dated section.
val releaseChangelog = tasks.register("releaseChangelog") {
    description = "Renames the [Unreleased] section of CHANGELOG.md to the release version."
    val changelog = layout.projectDirectory.file("CHANGELOG.md").asFile
    val releaseVersion = version.toString()
    doLast {
        check(!releaseVersion.endsWith("SNAPSHOT")) { "Not a release version: $releaseVersion" }
        val text = changelog.readText()
        val unreleased = "## [Unreleased]"
        val entries = text.substringAfter(unreleased, "").substringBefore("\n## ").trim()
        check(entries.isNotEmpty()) {
            "CHANGELOG.md has no entries under $unreleased for $releaseVersion. " +
                "Add them in a pull request before releasing."
        }
        // A pre-release leaves its entries under [Unreleased], so that the final version gets all of them.
        if ("-" in releaseVersion) return@doLast
        // Before the first release, there is no tag to compare with.
        val unreleasedLink = Regex("""^\[Unreleased]: (.+)/(?:commits/main|compare/(\S+)\.\.\.HEAD)$""", RegexOption.MULTILINE)
        val link = checkNotNull(unreleasedLink.find(text)) { "CHANGELOG.md has no [Unreleased] link to a comparison or to commits/main" }
        val (repository, previousTag) = link.destructured
        val tag = "v$releaseVersion"
        val changes = if (previousTag.isEmpty()) "releases/tag/$tag" else "compare/$previousTag...$tag"
        changelog.writeText(
            text.replaceFirst(unreleased, "$unreleased\n\n## [$releaseVersion] - ${java.time.LocalDate.now()}")
                .replace(
                    link.value,
                    "[Unreleased]: $repository/compare/$tag...HEAD\n" +
                        "[$releaseVersion]: $repository/$changes"
                )
        )
    }
}

tasks.named("beforeReleaseBuild") {
    dependsOn(releaseChangelog)
}
