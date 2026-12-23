import org.gradle.api.DefaultTask
import org.gradle.api.GradleException
import org.gradle.api.file.ConfigurableFileCollection
import org.gradle.api.file.DirectoryProperty
import org.gradle.api.file.FileSystemOperations
import org.gradle.api.provider.Property
import org.gradle.api.tasks.CacheableTask
import org.gradle.api.tasks.Input
import org.gradle.api.tasks.InputDirectory
import org.gradle.api.tasks.InputFiles
import org.gradle.api.tasks.OutputDirectory
import org.gradle.api.tasks.PathSensitive
import org.gradle.api.tasks.PathSensitivity
import org.gradle.api.tasks.TaskAction
import java.io.File
import java.net.URLDecoder
import javax.inject.Inject

/**
 * The start page and the pages of the Kotlin module, with the Javadoc of the core in the folder java. Links between them
 * stay on the site, and the task fails if one leads nowhere.
 */
@CacheableTask
abstract class ApiSite : DefaultTask() {
    @get:InputDirectory
    @get:PathSensitive(PathSensitivity.RELATIVE)
    abstract val kotlinPages: DirectoryProperty

    @get:InputFiles
    @get:PathSensitive(PathSensitivity.RELATIVE)
    abstract val javaPages: ConfigurableFileCollection

    /** Where the links in the Kotlin pages lead to, which is replaced by the folder java. */
    @get:Input
    abstract val publishedJavaPages: Property<String>

    @get:OutputDirectory
    abstract val site: DirectoryProperty

    @get:Inject
    abstract val files: FileSystemOperations

    @TaskAction
    fun write() {
        files.sync {
            from(kotlinPages)
            from(javaPages) { into("java") }
            into(site)
        }
        val root = site.get().asFile
        val pages = kotlinPages.get().asFileTree.matching { include("**/*.html") }.map { root.resolve(it.relativeTo(kotlinPages.get().asFile)) }
        for (page in pages) {
            val text = page.readText()
            val toRoot = "../".repeat(page.parentFile.relativeTo(root).invariantSeparatorsPath.split('/').count(String::isNotEmpty))
            val changed = text.replace(publishedJavaPages.get(), "${toRoot}java/").replace(PLACEHOLDER, toRoot)
            if (changed != text) page.writeText(changed)
        }
        // The Javadoc of JDK 17 has a wrong link in its table of constants.
        val broken = root.walk().filter { it.extension == "html" && it.name != "constant-values.html" }.flatMap(::brokenLinks).toList()
        if (broken.isNotEmpty()) {
            throw GradleException("Links that lead nowhere:\n" + broken.joinToString("\n") { "  $it" })
        }
    }

    private val anchors = mutableMapOf<File, Set<String>>()

    private fun brokenLinks(page: File): List<String> {
        val attributes = attributesOf(page)
        val unresolved = attributes.filter { it.first == "data-unresolved-link" }.map { it.second }
        val broken = attributes.filter { it.first == "href" || it.first == "src" }.map { it.second }.filterNot { leadsSomewhere(page, it) }
        return (unresolved + broken).map { "${page.relativeTo(site.get().asFile).invariantSeparatorsPath}: $it" }.distinct().toList()
    }

    private fun leadsSomewhere(page: File, link: String): Boolean {
        if (Regex("([a-zA-Z][a-zA-Z0-9+.-]*:|//).*").matches(link)) return true
        val path = decode(link.substringBefore('#').substringBefore('?'))
        val anchor = decode(link.substringAfter('#', ""))
        val target = if (path.isEmpty()) page else page.parentFile.resolve(path).normalize()
        // Only Javadoc has an id for each anchor. The scripts of Dokka find theirs.
        val isJavadoc = target.startsWith(site.get().asFile.resolve("java"))
        return target.exists() && (anchor.isEmpty() || !isJavadoc || anchor in anchors.getOrPut(target) { idsOf(target) })
    }

    private fun idsOf(page: File) = attributesOf(page).filter { it.first == "id" || it.first == "name" }.map { decode(it.second) }.toSet()

    /** The attributes of all tags, but not what looks like one in a code sample, script or comment. */
    private fun attributesOf(page: File): List<Pair<String, String>> {
        val text = page.readText().replace(Regex("<!--.*?-->|(<script[^>]*>).*?</script>", RegexOption.DOT_MATCHES_ALL), "$1")
        return Regex("<[a-zA-Z](?:[^<>\"]++|\"[^\"]*\")*+>").findAll(text)
            .flatMap { Regex("([a-zA-Z-]+)=\"([^\"]*)\"").findAll(it.value) }
            .map { it.groupValues[1] to it.groupValues[2] }.toList()
    }

    private fun decode(text: String) = URLDecoder.decode(text.replace("+", "%2B").replace("&lt;", "<").replace("&gt;", ">").replace("&amp;", "&"), "UTF-8")

    companion object {
        /** Stands for the root of the site, because Dokka drops relative links in Markdown. */
        const val PLACEHOLDER = "https://site.invalid/"
    }
}
