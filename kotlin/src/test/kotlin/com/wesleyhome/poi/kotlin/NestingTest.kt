package com.wesleyhome.poi.kotlin

import org.assertj.core.api.Assertions.assertThat
import org.junit.jupiter.api.Tag
import org.junit.jupiter.api.Test
import org.junit.jupiter.api.io.TempDir
import java.nio.file.Path
import kotlin.io.path.Path
import kotlin.io.path.pathString
import kotlin.io.path.writeText

/** Compiles sources with blocks in the wrong place, all at once because the compiler takes seconds to start. */
@Tag("slow")
class NestingTest {

    @Test
    fun `blocks in the wrong place do not compile`(@TempDir directory: Path) {
        val wrong = listOf(
            "row { row { } }",
            "row { cell(1) { cell(2) } }",
            "row { cell(1) { skip() } }",
            "row { cell(1) { skipRows() } }",
            "row { table { header(\"a\") } }",
            "row { sheet(\"B\") { } }",
            "row { style(\"a\") { } }",
            "table { header(\"a\"); row { totals(\"b\") } }",
            "table { header(\"a\"); row { row { } } }",
            "table { header(\"a\"); totals { header(\"b\") } }",
            "table { skipRows() }",
            "table { table { } }",
            "print { row { } }",
            "report(listOf(1 to 2))",
        )
        val right = "val a: CellRef; val b: CellRef; row { a = cell(1) }; table { header(\"a\"); row { b = cell(2) } }; row { formula(\"\$a+\$b\") }"

        val failed = compile(directory, wrong + right)

        assertThat(failed).containsExactlyElementsOf(wrong)
    }

    /** Returns the blocks that a call out of reach keeps from compiling. */
    private fun compile(directory: Path, blocks: List<String>): List<String> {
        blocks.forEachIndexed { index, block ->
            directory.resolve("Block$index.kt")
                .writeText("import com.wesleyhome.poi.kotlin.*\nfun block$index() = workbook { sheet(\"A\") { $block } }\n")
        }
        val arguments = directory.resolve("arguments")
        val classpath = System.getProperty("java.class.path").replace('\\', '/')
        arguments.writeText("-no-stdlib\n-jvm-target\n17\n-classpath\n\"$classpath\"\n-d\n\"${directory.resolve("classes").toString().replace('\\', '/')}\"\n")
        val process = ProcessBuilder(
            Path(System.getProperty("java.home"), "bin", "java").pathString, "-cp", System.getProperty("compiler.classpath"),
            "org.jetbrains.kotlin.cli.jvm.K2JVMCompiler", "@$arguments", directory.pathString,
        ).redirectErrorStream(true).start()
        val output = process.inputStream.bufferedReader().readText()
        process.waitFor()

        val errors = output.lines().filter { "error:" in it }
        assertThat(errors).describedAs(output).isNotEmpty().allMatch { "cannot be called in this context with an implicit receiver" in it }
        return blocks.filterIndexed { index, _ -> errors.any { "Block$index.kt" in it } }
    }
}
