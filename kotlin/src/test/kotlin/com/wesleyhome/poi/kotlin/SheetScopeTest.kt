package com.wesleyhome.poi.kotlin

import com.wesleyhome.poi.api.Banding
import com.wesleyhome.poi.api.Validation
import org.assertj.core.api.Assertions.assertThat
import org.assertj.core.api.Assertions.assertThatIllegalArgumentException
import org.assertj.core.api.Assertions.assertThatIllegalStateException
import org.junit.jupiter.api.Test

class SheetScopeTest {

    @Test
    fun `rows go below each other wherever other cells are`() {
        val sheet = sheetWith {
            row { cell("a") }
            cell("F9", "far")
            formula("F1", "=1+1") { bold() }
            row { }
            skipRows()
            row { cell("b") }
            skipRows(2)
            row { cell("c") }
        }

        assertThat(sheet.contents()).isEqualTo(mapOf("A1" to "a", "F1" to "1+1", "A4" to "b", "A7" to "c", "F9" to "far"))
        assertThat(sheet.workbook.getFontAt(sheet["F1"]!!.cellStyle.fontIndex).bold).isTrue()
    }

    @Test
    fun `a cell at an address has its styles and says where it is`() {
        val sheet = workbook {
            val bold = style("bold") { bold() }
            sheet("A") {
                assertThat(cell("C2", 1, bold) { width(30) }).hasToString("C2")
                assertThat(formula("D2", "C2", bold)).hasToString("D2")
            }
        }.reopen().getSheetAt(0)

        assertThat(sheet.getRow(1).map { sheet.workbook.getFontAt(it.cellStyle.fontIndex).bold }).containsExactly(true, true)
        assertThat(sheet.getColumnWidth(2)).isGreaterThanOrEqualTo(30 * 256)
    }

    @Test
    fun `a cell that is taken is refused where it is written again`() {
        fun refused(address: String, block: SheetScope.() -> Unit) = assertThatIllegalStateException().isThrownBy { sheetWith(block) }
            .withMessage("$address on sheet 'Test' is taken already. Use skipRows or another address")

        refused("B1") { row { cells(1, 2) }; cell("B1", 3) }
        refused("B1") { row { cells(1, 2) }; formula("B1", "1") }
        refused("B1") { cell("B1", 3); row { cells(1, 2) } }
        refused("C1") { cell("C1", 3); row { cell(1) { span(3) } } }
        refused("B1") { row { cell(1) { span(3) } }; cell("B1", 3) }
        refused("B2") { cell("B2", 3); table { header("a", "b"); row { cell(1) } } }
        refused("B1") { cell("B1", 3); table { header("a", "b") } }
        refused("B2") { table { header("a", "b"); row { cell(1) } }; cell("B2", 3) }
        refused("A3") { cell("A3", 3); table { header("a", "b"); row { cell(1) }; totals("Total") } }
        refused("B3") { table { header("a", "b"); row { cell(1) }; totals("Total") }; cell("B3", 3) }
    }

    @Test
    fun `a cell next to a wide one or a table is free`() {
        val sheet = sheetWith {
            row { cell(1) { span(2) } }
            cell("C1", 2)
            table(from = "B") { header("a", "b") }
            cell("A2", 3)
            cell("D2", 4)
        }

        assertThat(sheet.contents()).containsOnlyKeys("A1", "C1", "A2", "B2", "C2", "D2")
    }

    @Test
    fun `negative gaps are refused`() {
        assertThatIllegalArgumentException().isThrownBy { sheetWith { skipRows(-1) } }.withMessage("Cannot skip -1 rows")
        assertThat(sheetWith { skipRows(0); row { cell(1) } }.contents()).containsOnlyKeys("A1")
    }

    @Test
    fun `rows and columns stay in view`() {
        val pane = sheetWith { row { cell(1) }; freeze(rows = 2, columns = 1) }.paneInformation

        assertThat(pane.isFreezePane).isTrue()
        assertThat(pane.horizontalSplitPosition.toInt()).isEqualTo(2)
        assertThat(pane.verticalSplitPosition.toInt()).isEqualTo(1)
        assertThat(sheetWith { row { cell(1) }; freeze(rows = 2); freeze(columns = 1) }.paneInformation.horizontalSplitPosition.toInt()).isZero()
    }

    @Test
    fun `columns get as wide as their content`() {
        val text = "a text that is much longer than a column"
        val some = sheetWith { row { cells(text, text) }; autosize("B") }
        val all = sheetWith { row { cells(text, text) }; autosize() }

        assertThat(some.getColumnWidth(0)).isLessThan(some.getColumnWidth(1))
        assertThat(all.getColumnWidth(0)).isEqualTo(all.getColumnWidth(1)).isEqualTo(some.getColumnWidth(1))
    }

    @Test
    fun `columns can be hidden`() {
        val sheet = sheetWith { row { cells(1, 2, 3) }; hide("A", "C") }

        assertThat((0..2).map(sheet::isColumnHidden)).containsExactly(true, false, true)
    }

    @Test
    fun `banding and validation of a range`() {
        val sheet = sheetWith {
            row { cell(1) }
            banding("A1:B9", Banding.rows(rgb("#F2F2F2")))
            validation("B2:B9", Validation.list("yes", "no"))
        }

        assertThat(sheet.sheetConditionalFormatting.getConditionalFormattingAt(0).formattingRanges.map { it.formatAsString() }).containsExactly("A1:B9")
        val validation = sheet.dataValidations.single()
        assertThat(validation.regions.cellRangeAddresses.map { it.formatAsString() }).containsExactly("B2:B9")
        assertThat(validation.validationConstraint.explicitListValues).containsExactly("yes", "no")
    }

    @Test
    fun `rows of the Java API need skipRows`() {
        val sheet = sheetWith {
            generator.cell("A1").havingValue("java")
            skipRows()
            row { cell("kotlin") }
        }

        assertThat(sheet.contents()).isEqualTo(mapOf("A1" to "java", "A2" to "kotlin"))
    }
}
