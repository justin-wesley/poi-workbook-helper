plugins {
    id("org.jetbrains.dokka")
}

dokka {
    dokkaPublications.configureEach {
        // The packages of the other sites are in gradle/package-lists, so that no site can break or change a release.
        offlineMode = true
        // Such as links that lead nowhere.
        failOnWarning = true
    }
    pluginsConfiguration.html {
        homepageLink = "https://github.com/wesleyhome-com/poi-workbook-helper"
        // The default has the current year, which would change the files.
        footerMessage = "Apache License, Version 2.0"
    }
}
