dependencyResolutionManagement {
    // Reuse the main build's version catalog.
    versionCatalogs {
        create("libs", { from(files("../gradle/libs.versions.toml")) })
    }
}

rootProject.name = "buildSrc"
