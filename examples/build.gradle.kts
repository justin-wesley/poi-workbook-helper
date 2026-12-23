plugins {
    application
    id("buildlogic.kotlin-conventions")
}

dependencies {
    implementation(project(":poi-workbook-helper"))
    implementation(project(":poi-workbook-helper-kotlin"))

    testImplementation(platform(libs.junit.bom))
    testImplementation(libs.junit.jupiter)
    testImplementation(libs.assertj.core)
    testRuntimeOnly(libs.junit.platform.launcher)
}

application {
    mainClass = "com.wesleyhome.poi.examples.Examples"
}

// The website shows the code of these tests, and draws the sheets in this file.
tasks.test {
    val demo = rootProject.layout.projectDirectory.file("website/data/demo.json").asFile
    inputs.file(demo).withPropertyName("websiteDemo").withPathSensitivity(PathSensitivity.NONE)
    systemProperty("website.demo", demo.path)
    systemProperty("website.created", layout.buildDirectory.file("website/demo.json").get().asFile.path)
}

val exampleWorkbooks = layout.buildDirectory.dir("workbooks")

tasks.named<JavaExec>("run") {
    description = "Writes the example workbooks to build/workbooks."
    args(exampleWorkbooks.get().asFile.path)
    systemProperty("java.awt.headless", "true")
}

// An example that no longer runs fails the build.
tasks.check {
    dependsOn(tasks.named("run"))
}

/** Fails unless every Java and Kotlin sample in the README is the code between the readme markers of the source it names. */
abstract class CheckReadmeSamples : DefaultTask() {
    @get:InputFile
    @get:PathSensitive(PathSensitivity.NONE)
    abstract val readme: RegularFileProperty

    @get:InputFiles
    @get:PathSensitive(PathSensitivity.RELATIVE)
    abstract val sources: ConfigurableFileCollection

    // Only there so that Gradle can skip the task when nothing changed.
    @get:OutputFile
    abstract val marker: RegularFileProperty

    @TaskAction
    fun check() {
        val lines = readme.get().asFile.readLines()
        // Any spelling of such a block, as ~~~java or ```Java title="x". Gradle scripts are marked as kts.
        val samples = lines.indices.filter { Regex("\\s*(`{3,}|~{3,})\\s*(java|kotlin)\\b.*", RegexOption.IGNORE_CASE).matches(lines[it]) }
        val shown = lines.mapNotNull { Regex("<!-- sample: (\\S+) -->").matchEntire(it)?.groupValues?.get(1) }
        sources.files.filter { "// readme:start" in it.readLines() && it.name !in shown }.forEach {
            throw GradleException("README.md does not show the sample in ${it.name}")
        }
        for (fence in samples) {
            val name = Regex("<!-- sample: (\\S+) -->").matchEntire(lines.getOrElse(fence - 1) { "" })?.groupValues?.get(1)
                ?: throw GradleException("README.md line ${fence + 1}: write <!-- sample: Source.java --> above the sample")
            val source = sources.files.singleOrNull { it.name == name }
                ?: throw GradleException("README.md line $fence: there is no example $name")
            val expected = source.readLines().dropWhile { it != "// readme:start" }.drop(1).takeWhile { it != "// readme:end" }
            val actual = lines.drop(fence + 1).takeWhile { !it.trim().startsWith(lines[fence].trim().take(3)) }
            if (expected != actual) {
                val at = (0..maxOf(expected.size, actual.size)).first { expected.getOrNull(it) != actual.getOrNull(it) }
                throw GradleException(
                    "README.md line ${fence + 2 + at} differs from $name. Copy the code between its readme markers.\n" +
                        "  README: ${actual.getOrNull(at) ?: "(end)"}\n  source: ${expected.getOrNull(at) ?: "(end)"}"
                )
            }
        }
        marker.get().asFile.writeText("")
    }
}

val checkReadmeSamples = tasks.register<CheckReadmeSamples>("checkReadmeSamples") {
    group = "verification"
    description = "Checks that the samples in the README are the same as the examples that run."
    readme = rootProject.layout.projectDirectory.file("README.md")
    sources.from(layout.projectDirectory.dir("src/main").asFileTree)
    marker = layout.buildDirectory.file("checkReadmeSamples/ok")
}

tasks.check {
    dependsOn(checkReadmeSamples)
}
