plugins {
    java
    id("info.solidsoft.pitest")
}

val libs = the<VersionCatalogsExtension>().named("libs")

dependencies {
    "pitest"(libs.findLibrary("pitest-junit5-plugin").get())
}

fun globs(property: String): Provider<Set<String>> = providers.gradleProperty(property).map { value ->
    value.split(',').map(String::trim).filter(String::isNotEmpty).toSet()
}.filter(Set<String>::isNotEmpty)

// The threshold of a module only means something for all of its classes and tests.
val isWholeModule = listOf("pitTargets", "pitTests").none { providers.gradleProperty(it).isPresent }

pitest {
    pitestVersion = libs.findVersion("pitest").get().requiredVersion
    // The modules declare the launcher themselves.
    addJUnitPlatformLauncher = false
    targetClasses = globs("pitTargets").orElse(setOf("com.wesleyhome.poi.*"))
    targetTests = globs("pitTests").orElse(setOf("com.wesleyhome.poi.*Test"))
    // They fill a workbook up to the limit of Excel, and would run again for many mutations.
    excludedGroups = setOf("slow")
    outputFormats = setOf("HTML", "XML")
    // pitest-summary.sh reads the report from reportDir itself.
    timestampedReports = false
    // Half the cores, so that the computer stays usable. A CI runner has nothing else to do.
    threads = Runtime.getRuntime().availableProcessors().let { if (providers.environmentVariable("CI").isPresent) it else maxOf(2, it / 2) }
    // An annotation or a plain interface has nothing to mutate.
    failWhenNoMutations = isWholeModule
    // Through provider, not tasks.test.map, which would make the pitest task run the tests first.
    jvmArgs = provider { tasks.test.get().systemProperties.map { (key, value) -> "-D$key=$value" } }
}

afterEvaluate {
    if (!isWholeModule) pitest.mutationThreshold = null as Int?
}
