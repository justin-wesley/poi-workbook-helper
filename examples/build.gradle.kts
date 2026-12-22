plugins {
    application
    id("buildlogic.java-conventions")
}

dependencies {
    implementation(project(":poi-workbook-helper"))
}

application {
    mainClass = "com.wesleyhome.poi.examples.Examples"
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
