import org.gradle.api.DefaultTask
import org.gradle.api.file.ConfigurableFileCollection
import org.gradle.api.file.RegularFileProperty
import org.gradle.api.provider.Property
import org.gradle.api.tasks.CacheableTask
import org.gradle.api.tasks.Input
import org.gradle.api.tasks.InputFile
import org.gradle.api.tasks.InputFiles
import org.gradle.api.tasks.OutputFile
import org.gradle.api.tasks.PathSensitive
import org.gradle.api.tasks.PathSensitivity
import org.gradle.api.tasks.TaskAction

/** Fills in the version and the code of the examples. */
@CacheableTask
abstract class ApiSiteStartPage : DefaultTask() {
    @get:InputFile
    @get:PathSensitive(PathSensitivity.NONE)
    abstract val template: RegularFileProperty

    /** Of these, the code between the readme markers. */
    @get:InputFiles
    @get:PathSensitive(PathSensitivity.NAME_ONLY)
    abstract val examples: ConfigurableFileCollection

    @get:Input
    abstract val libraryVersion: Property<String>

    @get:OutputFile
    abstract val page: RegularFileProperty

    @TaskAction
    fun write() {
        val version = libraryVersion.get()
        val isSnapshot = version.endsWith("-SNAPSHOT")
        val lines = template.get().asFile.readLines()
            .filter { isSnapshot || !it.startsWith("@snapshot@") }
            .map { it.removePrefix("@snapshot@") }
            .flatMap { line ->
                val name = Regex("@code:(\\S+)@").matchEntire(line)?.groupValues?.get(1)
                if (name == null) {
                    // Dokka would leave out the link without a warning.
                    val relative = Regex("""(?<=]\()(?!https?://|@site@)[^)]*""").find(line)
                    check(relative == null) { "Write @site@ before the relative link ${relative?.value} in ${template.get().asFile}" }
                    listOf(line.replace("@version@", version).replace("@site@", ApiSite.PLACEHOLDER).replace("@ref@", if (isSnapshot) "main" else "v$version"))
                } else {
                    codeOf(name)
                }
            }
        page.get().asFile.writeText(lines.joinToString("\n", postfix = "\n"))
    }

    private fun codeOf(name: String): List<String> {
        val code = examples.single { it.name == name }.readLines()
            .dropWhile { it != "// readme:start" }.drop(1).takeWhile { it != "// readme:end" }
        check(code.isNotEmpty()) { "$name has no code between readme markers" }
        return code
    }
}
