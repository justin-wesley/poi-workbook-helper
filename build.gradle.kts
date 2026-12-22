import java.util.concurrent.Callable

plugins {
    // The release plugin fails without a build task in this project.
    base
    alias(libs.plugins.release)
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
        // The tag is poi-workbook-helper-1.6.4 before the first release from here, and v2.0.0 or later after it.
        val compareLink = Regex("""^\[Unreleased]: (.+)/compare/(\S+)\.\.\.HEAD$""", RegexOption.MULTILINE)
        val link = checkNotNull(compareLink.find(text)) { "CHANGELOG.md has no [Unreleased] compare link" }
        val (repository, previousTag) = link.destructured
        val tag = "v$releaseVersion"
        changelog.writeText(
            text.replaceFirst(unreleased, "$unreleased\n\n## [$releaseVersion] - ${java.time.LocalDate.now()}")
                .replace(
                    link.value,
                    "[Unreleased]: $repository/compare/$tag...HEAD\n" +
                        "[$releaseVersion]: $repository/compare/$previousTag...$tag"
                )
        )
    }
}

tasks.named("beforeReleaseBuild") {
    dependsOn(releaseChangelog)
}
