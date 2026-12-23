import org.gradle.api.Project
import org.gradle.api.Task
import org.gradle.api.artifacts.VersionCatalogsExtension
import org.gradle.api.tasks.PathSensitivity
import java.io.File

/** Another site with API documentation, and the file with its packages, so that nothing is downloaded from it. */
class ApiLink(val site: String, val packageList: File)

private fun Project.apiLink(site: String, packageList: String) = ApiLink(site, rootProject.file("gradle/package-lists/$packageList"))

/** Fails when the task runs, rather than right away, so that everything else works without the files. */
fun Task.needPackageLists(links: List<ApiLink>) {
    val siteOfFile = links.associate { it.packageList to it.site }
    // To Dokka and Javadoc, only their paths are inputs.
    inputs.files(siteOfFile.keys).withPropertyName("packageLists").withPathSensitivity(PathSensitivity.NONE)
    doFirst {
        for ((file, site) in siteOfFile) {
            check(file.exists()) { "Save $site${file.name} as $file" }
        }
    }
}

fun Project.jdkApi() = apiLink("https://docs.oracle.com/en/java/javase/17/docs/api/", "jdk-17/element-list")

fun Project.kotlinApi() = apiLink("https://kotlinlang.org/api/core/kotlin-stdlib/", "kotlin-stdlib/package-list")

/** POI has a site for each minor version. */
fun Project.poiApi(): ApiLink {
    val version = extensions.getByType(VersionCatalogsExtension::class.java).named("libs").findVersion("poi").get().requiredVersion
    val minor = version.split('.').take(2).joinToString(".")
    return apiLink("https://poi.apache.org/apidocs/$minor/", "poi-$minor/element-list")
}

/** Where the Javadoc of the core is once this version is released. The site has its own copy. */
fun Project.coreApi() = apiLink(
    "https://javadoc.io/doc/com.wesleyhome.poi/poi-workbook-helper/${version.toString().removeSuffix("-SNAPSHOT")}/",
    "poi-workbook-helper/element-list"
)
