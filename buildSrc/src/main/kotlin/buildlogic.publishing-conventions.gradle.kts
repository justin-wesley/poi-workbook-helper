plugins {
    id("com.vanniktech.maven.publish")
}

mavenPublishing {
    // Snapshots are available at once. A release would be as well, without a confirmation in the Central portal.
    publishToMavenCentral(automaticRelease = true)
    signAllPublications()
    pom {
        name = "POI Workbook Helper"
        description = provider { project.description }
        url = "https://github.com/wesleyhome-com/poi-workbook-helper"
        inceptionYear = "2018"
        scm {
            connection = "scm:git:https://github.com/wesleyhome-com/poi-workbook-helper.git"
            developerConnection = "scm:git:https://github.com/wesleyhome-com/poi-workbook-helper.git"
            url = "https://github.com/wesleyhome-com/poi-workbook-helper"
        }
        developers {
            developer {
                id = "justin"
                name = "Justin Wesley"
            }
        }
        licenses {
            license {
                name = "The Apache Software License, Version 2.0"
                url = "https://www.apache.org/licenses/LICENSE-2.0.txt"
            }
        }
    }
}

tasks.withType<Javadoc>().configureEach {
    // Everything but missing comments, which would hide the real mistakes.
    (options as StandardJavadocDocletOptions).addStringOption("Xdoclint:all,-missing", "-quiet")
}
