package com.wesleyhome.poi.kotlin

import org.apache.poi.ss.usermodel.CellType
import org.apache.poi.ss.usermodel.DataFormatter
import org.assertj.core.api.Assertions.assertThat
import org.assertj.core.api.Assertions.assertThatIllegalArgumentException
import org.assertj.core.api.Assertions.assertThatIllegalStateException
import org.junit.jupiter.api.Test
import java.math.BigDecimal
import java.nio.file.Path
import java.sql.SQLException
import java.time.LocalDate
import java.time.LocalDateTime
import java.time.ZoneId
import java.util.GregorianCalendar
import java.util.Locale
import kotlin.time.Duration.Companion.minutes
import kotlin.time.DurationUnit

class RowScopeTest {
    @JvmInline
    value class Cents(val value: Int)

    enum class Size { SMALL }

    @Test
    fun `cells follow each other`() {
        val sheet = sheetWith {
            row(from = "B") {
                assertThat(number).isEqualTo(1)
                height(33.5)
                cell("a")
                skip()
                cell("b")
                skip(2)
                cells("c", 1)
                cells(listOf("d", 2))
                skip(0)
                formula("=1+1")
            }
        }

        assertThat(sheet.contents()).isEqualTo(
            mapOf("B1" to "a", "D1" to "b", "G1" to "c", "H1" to "1.0", "I1" to "d", "J1" to "2.0", "K1" to "1+1"),
        )
        assertThat(sheet.getRow(0).heightInPoints).isEqualTo(33.5f)
    }

    @Test
    fun `values keep their type`() {
        val sheet = sheetWith {
            row { cells(1, 2L, 2.5, BigDecimal("3.25"), true, LocalDate.of(2026, 1, 2), LocalDateTime.of(2026, 1, 2, 12, 0), Size.SMALL, 'x') }
        }

        assertThat(listOf("A1", "B1", "C1", "D1").map { sheet[it]!!.numericCellValue }).containsExactly(1.0, 2.0, 2.5, 3.25)
        assertThat(sheet["E1"]!!.booleanCellValue).isTrue()
        assertThat(sheet["F1"]!!.localDateTimeCellValue).isEqualTo(LocalDateTime.of(2026, 1, 2, 0, 0))
        assertThat(sheet["G1"]!!.localDateTimeCellValue).isEqualTo(LocalDateTime.of(2026, 1, 2, 12, 0))
        assertThat(listOf("H1", "I1").map { sheet[it]!!.stringCellValue }).containsExactly("SMALL", "x")
    }

    @Test
    fun `null is a blank cell that keeps its look`() {
        val cell = sheetWith { row { cell(null) { wrap() } } }["A1"]!!

        assertThat(cell.toString()).isEmpty()
        assertThat(cell.cellStyle.wrapText).isTrue()
    }

    @Test
    fun `unsigned numbers are numbers`() {
        val sheet = sheetWith { row { cells(UInt.MAX_VALUE, ULong.MAX_VALUE, UShort.MAX_VALUE, UByte.MAX_VALUE) } }

        assertThat(sheet.getRow(0).map { it.cellType }).containsOnly(CellType.NUMERIC)
        assertThat(sheet.getRow(0).map { it.numericCellValue }).containsExactly(4294967295.0, 18446744073709551615.0, 65535.0, 255.0)
    }

    @Test
    fun `objects of value classes are refused`() {
        assertThatIllegalArgumentException().isThrownBy { sheetWith { row { cell(Cents(5)) } } }
            .withMessage("Cents is a value class, so it is not clear what the cell should show. Pass the value in it, or its text")
        assertThatIllegalArgumentException().isThrownBy { sheetWith { cell("A1", 5.minutes) } }.withMessageStartingWith("Duration is a value class")
    }

    @Test
    fun `a cell as the value of another one is refused`() {
        assertThatIllegalArgumentException().isThrownBy { sheetWith { row { cell(cell(1)) } } }
            .withMessage("A cell cannot have the cell A1 as its value. Use formula(\"A1\")")
    }

    @Test
    fun `the block counts more than the last style, and that more than the first`() {
        val sheet = workbook {
            val first = style("first") { fontSize(10); bold() }
            val last = style("last") { fontSize(20); italic() }
            sheet("A") {
                row {
                    cell(1, first, last)
                    formula("1+1", first, last) { fontSize(30) }
                    cells(3, 4, styles = listOf(first)) { italic() }
                }
            }
        }.reopen().getSheetAt(0)

        val fonts = sheet.getRow(0).map { sheet.workbook.getFontAt(it.cellStyle.fontIndex) }
        assertThat(fonts.map { it.fontHeightInPoints.toInt() }).containsExactly(20, 30, 10, 10)
        assertThat(fonts).allMatch { it.bold && it.italic }
    }

    @Test
    fun `links are blue unless they have a style`() {
        val sheet = workbook {
            val plain = style("plain") { italic() }
            sheet("A") {
                row {
                    link("https://example.com/a")
                    link("https://example.com/b", "b")
                    link("https://example.com/c", "c", plain) { bold() }
                }
            }
        }.reopen().getSheetAt(0)

        assertThat(sheet.contents()).isEqualTo(mapOf("A1" to "https://example.com/a", "B1" to "b", "C1" to "c"))
        assertThat(sheet.getRow(0).map { it.hyperlink.address }).containsExactly("https://example.com/a", "https://example.com/b", "https://example.com/c")
        val fonts = sheet.getRow(0).map { sheet.workbook.getFontAt(it.cellStyle.fontIndex) }
        assertThat(fonts.map { it.underline.toInt() }).containsExactly(1, 1, 0)
        assertThat(fonts.map { it.bold && it.italic }).containsExactly(false, false, true)
    }

    @Test
    fun `a wide cell pushes the next one away`() {
        val sheet = sheetWith {
            row { cell("a") { span(3); width(20) }; cell("b") { span(1) }; cell("c") }
        }

        assertThat(sheet.contents()).isEqualTo(mapOf("A1" to "a", "D1" to "b", "E1" to "c"))
        assertThat(sheet.mergedRegions.map { it.formatAsString() }).containsExactly("A1:C1")
        assertThat(sheet.getColumnWidth(0)).isGreaterThanOrEqualTo(20 * 256)
    }

    @Test
    fun `wrong widths and gaps are refused`() {
        assertThatIllegalArgumentException().isThrownBy { sheetWith { row { cell(1) { span(0) } } } }.withMessage("A cell cannot cover 0 columns")
        assertThatIllegalStateException().isThrownBy { sheetWith { row { cell(1) { span(2); span(3) } } } }.withMessage("The cell already covers 2 columns")
        assertThatIllegalArgumentException().isThrownBy { sheetWith { row { skip(-1) } } }.withMessage("Cannot skip -1 cells")
    }

    @Test
    fun `the Java API reaches the row and the cell`() {
        val sheet = sheetWith { row { cell(1) { generator.withBoldFont() }; generator.cell(4).havingValue("java") } }

        assertThat(sheet.contents()).isEqualTo(mapOf("A1" to "1.0", "E1" to "java"))
        assertThat(sheet.workbook.getFontAt(sheet["A1"]!!.cellStyle.fontIndex).bold).isTrue()
    }

    @Test
    fun `several values or none are refused as one`() {
        fun refused(value: Any?, message: String) {
            assertThatIllegalArgumentException().isThrownBy { sheetWith { row { cell(value) } } }.withMessage(message)
            assertThatIllegalArgumentException().isThrownBy { sheetWith { row { cells(1, value) } } }.withMessage(message)
            assertThatIllegalArgumentException().isThrownBy { sheetWith { cell("A1", value) } }.withMessage(message)
        }

        refused(arrayOf(1, 2), "A cell has one value, not an array. Use cells(*array)")
        refused(intArrayOf(1, 2), "A cell has one value, not an array. Use cells(*array)")
        refused(1..2, "A cell has one value, not those of kotlin.ranges.IntRange. Use cells(...) with a list")
        refused(mapOf(1 to 2), "A cell has one value, not those of java.util.Collections\$SingletonMap. Use cells(...) with a list")
        assertThatIllegalArgumentException().isThrownBy { sheetWith { row { cells(sequenceOf(1, 2)) } } }
            .withMessageMatching("A cell has one value, not those of kotlin\\.\\S+. Use cells\\(\\.\\.\\.\\) with a list")
        refused(Unit, "A kotlin.Unit has no text for a cell")
        refused(Any(), "A java.lang.Object has no text for a cell")
        assertThatIllegalArgumentException().isThrownBy { sheetWith { row { cell({ 1 }) } } }.withMessageEndingWith("has no text for a cell")
    }

    @Test
    fun `a path and an exception are texts`() {
        assertThat(sheetWith { row { cell(SQLException("no")) } }["A1"]!!.stringCellValue).isEqualTo("java.sql.SQLException: no")
        assertThat(sheetWith { row { cell(Path.of("a")); cells(*arrayOf("b", "c")) } }.contents().values).containsExactly("a", "b", "c")
    }

    @Test
    fun `a range as the value of a cell is refused`() {
        assertThatIllegalArgumentException().isThrownBy { sheetWith { row { val one = cell(1); cell(one..one) } } }
            .withMessage("A cell cannot have the cells A1:A1 as its value. Use a formula such as SUM(A1:A1)")
    }

    @Test
    fun `dates and times look like that without a format`() {
        val time = LocalDateTime.of(2026, 1, 15, 13, 45)
        val zoned = time.atZone(ZoneId.of("Asia/Tokyo"))
        val sheet = sheetWith {
            row { cells(time.toLocalDate(), time, time.toLocalTime(), zoned, zoned.toOffsetDateTime(), GregorianCalendar.from(zoned)) }
            row { cell(time) { format("yyyy") } }
        }

        val formatter = DataFormatter(Locale.US)
        assertThat(sheet.getRow(0).map(formatter::formatCellValue))
            .containsExactly("1/15/26", "1/15/26 13:45", "13:45", "1/15/26 13:45", "1/15/26 13:45", "1/15/26")
        assertThat(formatter.formatCellValue(sheet["A2"])).isEqualTo("2026")
        assertThat(listOf("D1", "E1", "F1").map { sheet[it]!!.localDateTimeCellValue }).containsOnly(time)
    }

    @Test
    fun `an instant is a text and a duration of Kotlin is refused`() {
        val text = "2026-01-15T13:45:00Z"
        val sheet = sheetWith { row { cells(kotlin.time.Instant.parse(text), java.time.Instant.parse(text), 90.minutes.toDouble(DurationUnit.HOURS)) } }

        assertThat(sheet.contents()).isEqualTo(mapOf("A1" to text, "B1" to text, "C1" to "1.5"))
        assertThatIllegalArgumentException().isThrownBy { sheetWith { row { cell(90.minutes) } } }.withMessageStartingWith("Duration is a value class")
    }
}
