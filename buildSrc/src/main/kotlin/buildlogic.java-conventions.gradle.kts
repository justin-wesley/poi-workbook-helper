plugins {
    java
}

group = "com.wesleyhome.poi"
version = providers.gradleProperty("version").get()

repositories {
    mavenCentral()
}

java {
    toolchain {
        languageVersion = JavaLanguageVersion.of(17)
    }
}

tasks.withType<JavaCompile>().configureEach {
    options.encoding = "UTF-8"
}

tasks.withType<Test>().configureEach {
    useJUnitPlatform()
    // Nothing here may need a display: autosizing columns has to work on a server.
    systemProperty("java.awt.headless", "true")
}
