package com.wesleyhome.poi.kotlin

import com.wesleyhome.poi.api.Banding
import com.wesleyhome.poi.api.Validation
import com.wesleyhome.poi.api.WorkbookType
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
    fun `rows of the Java API at the end of the sheet count`() {
        val sheet = workbook {
            generator.sheet("A").cell("A2").havingValue("java")
            sheet("A") {
                row { cell("kotlin") }
                generator.nextRow().cell(0).havingValue("java")
                skipRows()
                row { cell("kotlin") }
            }
            generator.sheet("A").cell("A7").havingValue("java")
            sheet("A") { table { header("a") } }
        }.reopen().getSheetAt(0)

        assertThat(sheet.contents())
            .isEqualTo(mapOf("A2" to "java", "A3" to "kotlin", "A4" to "java", "A6" to "kotlin", "A7" to "java", "A8" to "a"))
    }

    @Test
    fun `a cell of the Java API cannot be written again`() {
        assertThatIllegalStateException().isThrownBy { sheetWith { generator.cell("B1").havingValue("java"); cell("B1", 1) } }
            .withMessageStartingWith("B1 on sheet 'Test' is taken already")
        assertThatIllegalStateException().isThrownBy { sheetWith { row { generator.cell(1).havingValue("java"); cells(1, 2) } } }
            .withMessageStartingWith("B1 on sheet 'Test' is taken already")
    }

    @Test
    fun `places outside the sheet are refused where they are`() {
        fun refused(message: String, type: WorkbookType = WorkbookType.EXCEL_OPEN, block: SheetScope.() -> Unit) =
            assertThatIllegalArgumentException().isThrownBy { workbook(type) { sheet("Test", block) } }.withMessage(message)

        val end = "is outside the sheet, which ends at XFD1048576"
        refused("XFE1 $end") { row(from = "XFE") { } }
        refused("XFE1 $end") { hide("XFE") }
        refused("XFE1 $end") { autosize("XFE") }
        refused("XFE1 $end") { row(from = "XFD") { cells(1, 2) } }
        refused("XFE1 $end") { row { cell(1) { span(Int.MAX_VALUE) } } }
        refused("XFE1 $end") { table(from = "XFD") { header("a", "b") } }
        refused("A1048577 $end") { skipRows(1_048_576); row { } }
        refused("Cannot skip 2147483647 rows") { row { }; skipRows(Int.MAX_VALUE) }
        refused("Cannot skip 1048577 rows") { skipRows(1_048_577) }
        refused("Cannot skip 1048576 rows") { row { }; skipRows(1_048_576) }
        refused("Cannot skip 16384 cells") { row { cell(1); skip(16_384) } }
        refused("IW1 is outside the sheet, which ends at IV65536", WorkbookType.EXCEL_BIN) { cell("IW1", 1) }
        refused("A65537 is outside the sheet, which ends at IV65536", WorkbookType.EXCEL_BIN) { cell("A65537", 1) }
    }

    @Test
    fun `the last places of a sheet can be used`() {
        val sheet = sheetWith { skipRows(1_048_575); row { skip(16_382); cells(1, 2); skip(0) }; cell("XFD1", 3) }

        assertThat(sheet.contents()).containsOnlyKeys("XFD1", "XFC1048576", "XFD1048576")
    }

    @Test
    fun `a sheet that got another name goes on`() {
        val workbook = workbook {
            sheet("Old") { row { cell(1) }; generator.withSheetName("New"); table { header("a") } }
            sheet("New") { row { cell(2) } }
        }.reopen()

        assertThat(workbook.getSheet("New").contents()).containsOnlyKeys("A1", "A2", "A4")
    }

    @Test
    fun `cells of the Java API cannot disappear under merged ones`() {
        fun refused(address: String, block: SheetScope.() -> Unit) = assertThatIllegalStateException().isThrownBy { sheetWith(block) }
            .withMessageStartingWith("$address on sheet 'Test' is taken already")

        refused("C1") { generator.cell("C1").havingValue("java"); cell("B1", "x") { span(3) } }
        refused("D1") { row { generator.cell(3).havingValue("java"); cell("x") { span(4) } } }
        refused("C1") { generator.cell("B1").havingValue("java").mergeWithNextXCells(1); cell("C1", "x") }
        refused("C1") { generator.cell("B1").havingValue("java").mergeWithNextXCells(3); generator.cell("C1"); cell("C1", "x") { span(3) } }
        refused("B1") { cell("A1", "x") { generator.mergeWithNextXCells(1) }; cell("B1", "y") }
        refused("B2") { cell("H9", 0); generator.cell("B2").havingValue("java"); table { header("a", "b"); row { cell(1) } } }
        refused("B2") { table { header("a", "b"); row { cell(1); generator.cell(1).havingValue("java"); cell(2) } } }
    }

    @Test
    fun `the first of the cells that the Java API merged can be filled`() {
        val sheet = sheetWith {
            generator.cell("B2").mergeWithNextXCells(2)
            cell("B2", "title")
            row {
                generator.cell(0).mergeWithNextXCells(1)
                cells("wide", "right")
                cell("own") { generator.mergeWithNextXCells(1) }
                cell("last")
            }
        }

        assertThat(sheet.contents()).isEqualTo(mapOf("B2" to "title", "A3" to "wide", "C3" to "right", "D3" to "own", "F3" to "last"))
        assertThat(sheet.mergedRegions.map { it.formatAsString() }).containsExactlyInAnyOrder("B2:D2", "A3:B3", "D3:E3")
    }

    @Test
    fun `cells that the Java API merged cannot be merged again`() {
        assertThatIllegalStateException().isThrownBy { sheetWith { generator.cell("B2").mergeWithNextXCells(2); cell("B2", "title") { span(2) } } }
            .withMessage("The cell already covers 3 columns")
        for (merged in listOf("C2", "D2")) {
            assertThatIllegalStateException().isThrownBy { sheetWith { generator.cell(merged).mergeWithNextXCells(2); cell("B2", "title") { span(3) } } }
                .withMessageStartingWith("$merged on sheet 'Test' is taken already")
        }
        assertThatIllegalStateException().isThrownBy { sheetWith { cell("H9", 0); generator.cell("A1").mergeWithNextXCells(1); table { header("a", "b") } } }
            .withMessageStartingWith("A1 on sheet 'Test' is taken already")
        assertThatIllegalArgumentException().isThrownBy { sheetWith { table { header("a", "b"); row { cell(1) { generator.mergeWithNextXCells(1) }; cell(null) } } } }
            .withMessage("The table A1:B2 on sheet 'Test' cannot contain the merged cells A2:B2")
        // Another merged area covers the start of this one.
        assertThatIllegalStateException().isThrownBy { sheetWith { generator.cell("A2").mergeWithNextXCells(1); generator.cell("B2").mergeWithNextXCells(1); cell("B2", 1) } }
            .withMessageStartingWith("B2 on sheet 'Test' is taken already")
        assertThatIllegalStateException().isThrownBy { sheetWith { generator.cell("A10").mergeWithNextXCells(1); cell("A10", 1); cell("B10", 2) } }
            .withMessageStartingWith("B10 on sheet 'Test' is taken already")
    }

    @Test
    fun `cells next to those of the Java API are free`() {
        val sheet = sheetWith {
            generator.cell("B1").havingValue("java").mergeWithNextXCells(1)
            generator.cell("E1")
            cell("A1", 1)
            cell("D1", 2) { span(2) }
            cell("B2", 3) { span(2) }
        }

        assertThat(sheet.contents()).containsOnlyKeys("A1", "B1", "D1", "B2")
    }
}
