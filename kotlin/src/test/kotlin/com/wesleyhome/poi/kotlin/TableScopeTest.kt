package com.wesleyhome.poi.kotlin

import com.wesleyhome.poi.api.TableStyle
import com.wesleyhome.poi.api.TotalsRowFunction
import com.wesleyhome.poi.api.WorkbookType
import org.assertj.core.api.Assertions.assertThat
import org.assertj.core.api.Assertions.assertThatIllegalArgumentException
import org.assertj.core.api.Assertions.assertThatIllegalStateException
import org.junit.jupiter.api.Test

class TableScopeTest {

    @Test
    fun `a table has a name, a style and a place`() {
        val sheet = sheetWith {
            skipRows()
            table("Sales", TableStyle.TABLE_STYLE_MEDIUM_2, from = "B") {
                header("Region", "Units") { italic() }
                row { cells("North", 3) }
                row { cell("South") }
            }
            row { cell("below") }
        }

        assertThat(sheet.table.name).isEqualTo("Sales")
        assertThat(sheet.table.styleName).isEqualTo("TableStyleMedium2")
        assertThat(sheet.table.area.formatAsString()).isEqualTo("B2:C4")
        assertThat(sheet.contents()).isEqualTo(
            mapOf("B2" to "Region", "C2" to "Units", "B3" to "North", "C3" to "3.0", "B4" to "South", "A5" to "below"),
        )
        assertThat(sheet.workbook.getFontAt(sheet["C2"]!!.cellStyle.fontIndex).italic).isTrue()
    }

    @Test
    fun `a header can have named styles`() {
        val sheet = workbook {
            val head = style("head") { italic() }
            sheet("A") { table { header("a", styles = listOf(head)) } }
        }.reopen().getSheetAt(0)

        assertThat(sheet.workbook.getFontAt(sheet["A1"]!!.cellStyle.fontIndex).italic).isTrue()
    }

    @Test
    fun `a table without rows gets a blank one`() {
        val sheet = sheetWith { table { header("a", "b") }; row { cell("below") } }

        assertThat(sheet.table.area.formatAsString()).isEqualTo("A1:B2")
        assertThat(sheet.contents()).containsKeys("A3").hasSize(3)
    }

    @Test
    fun `totals of every kind`() {
        val sheet = sheetWith {
            table {
                header("What", "Sum", "Mean", "Least", "Most", "Count", "Product", "Own", "Text")
                row { cells("a", 1, 1, 1, 1, 1, 1, 1, "x") }
                row { cells("b", 3, 3, 3, 3, null, 3, 3, "y") }
                totals("Total") {
                    sum("Sum")
                    average("mean")
                    min("Least")
                    max("Most")
                    count("Count")
                    total("Product", TotalsRowFunction.STD_DEV)
                    formula("Own", "SUM([Own])*10")
                    label("Text", "end")
                }
            }
            row { cell("below") }
        }

        assertThat(sheet["A4"]!!.stringCellValue).isEqualTo("Total")
        assertThat(sheet["I4"]!!.stringCellValue).isEqualTo("end")
        assertThat(listOf("B4", "C4", "D4", "E4", "F4").map(sheet::calculate)).containsExactly(4.0, 2.0, 1.0, 3.0, 1.0)
        assertThat(sheet["G4"]!!.cellFormula).startsWith("SUBTOTAL(107,")
        assertThat(sheet.calculate("H4")).isEqualTo(40.0)
        assertThat(sheet["A5"]!!.stringCellValue).isEqualTo("below")
    }

    @Test
    fun `totals work without a label`() {
        val sheet = sheetWith { table { header("a"); row { cell(2) }; totals { sum("a") } } }

        assertThat(sheet.calculate("A3")).isEqualTo(2.0)
    }

    @Test
    fun `the other file types get the same cells`() {
        for (type in WorkbookType.entries) {
            val sheet = workbook(type) {
                sheet("A") { table { header("a", "b"); row { cells("x", 2) }; totals("Total") { sum("b") } }; row { cell("below") } }
            }.reopen().getSheetAt(0)

            assertThat(sheet.contents()).describedAs("%s", type).containsOnlyKeys("A1", "B1", "A2", "B2", "A3", "B3", "A4")
            assertThat(sheet.calculate("B3")).isEqualTo(2.0)
        }
    }

    @Test
    fun `the header comes first and only once`() {
        fun refused(message: String, block: TableScope.() -> Unit) =
            assertThatIllegalStateException().isThrownBy { sheetWith { table(block = block) } }.withMessage(message)

        refused("The table needs its header first") { row { cell(1) }; header("a") }
        refused("The table needs its header first") { totals("Total"); header("a") }
        refused("The table needs its header first") { streamRows(listOf(1)) { cell(it) }; header("a") }
        refused("The table needs its header first") { }
        refused("The table already has a header") { header("a"); row { cell(1) }; header("b") }
        refused("The table already has totals") { header("a"); totals("Total"); totals("Total") }
    }

    @Test
    fun `wrong headers are refused`() {
        assertThatIllegalArgumentException().isThrownBy { sheetWith { table { header() } } }.withMessage("The header needs a text for each column")
        assertThatIllegalArgumentException().isThrownBy { sheetWith { table { header("a", "b", "A") } } }.withMessage("The table already has a column 'A'")
    }

    @Test
    fun `totals for a column that is not there are refused in their line`() {
        val message = "The table has no column 'x', only a, b"
        for (total in listOf<TotalsScope.() -> Unit>({ sum("x") }, { formula("x", "1") }, { label("x", "text") })) {
            var reached = false
            assertThatIllegalArgumentException().isThrownBy {
                sheetWith { table { header("a", "b"); totals { total(); reached = true } } }
            }.withMessage(message)
            assertThat(reached).isFalse()
        }
    }

    @Test
    fun `totals that show nothing are refused`() {
        assertThatIllegalArgumentException().isThrownBy { sheetWith { table { header("a"); totals() } } }
            .withMessage("The totals need a label or a function for a column")
        assertThatIllegalArgumentException().isThrownBy { sheetWith { table { header("a"); totals { total("a", TotalsRowFunction.NONE) } } } }
            .withMessage("Leave out 'a' if it has no total")
    }

    @Test
    fun `a row cannot have more cells than the header, or merged ones`() {
        assertThatIllegalStateException().isThrownBy { sheetWith { table(from = "B") { header("a", "b"); row { cells(1, 2, 3) } } } }
            .withMessage("D2 is outside the table, which has fewer headers")
        assertThatIllegalStateException().isThrownBy { sheetWith { table { header("a", "b"); row { cell(1) { span(2) } } } } }
            .withMessage("A table cannot have merged cells")
    }

    @Test
    fun `headers are the same if they are to Excel`() {
        assertThatIllegalArgumentException().isThrownBy { sheetWith { table { header("Straße", "STRASSE") } } }.withMessage("The table already has a column 'STRASSE'")
        val sheet = sheetWith { table { header("a", "Straße", "caf\u00e9"); row { cells(1, 2, 3) }; totals { sum("STRASSE"); sum("CAFE\u0301") } } }
        assertThat(listOf("B3", "C3").map(sheet::calculate)).containsExactly(2.0, 3.0)
    }

    @Test
    fun `a label and a total for the same column are refused in their line`() {
        fun refused(block: TableScope.() -> Unit) {
            var reached = false
            assertThatIllegalArgumentException().isThrownBy { sheetWith { table { header("Amount", "b"); block(); reached = true } } }
                .withMessage("The column 'amount' cannot have both a label and a total. Use label(...) with another column")
            assertThat(reached).isFalse()
        }

        refused { totals("Total") { sum("amount") } }
        refused { totals("Total") { formula("amount", "1") } }
        refused { totals { sum("Amount"); label("amount", "Total") } }
        val sheet = sheetWith { table { header("Amount", "b"); row { cells(1, 2) }; totals { sum("Amount"); average("Amount"); label("b", "x"); label("b", "Mean") } } }
        assertThat(sheet["A3"]!!.cellFormula).startsWith("SUBTOTAL(101,")
        assertThat(sheet["B3"]!!.stringCellValue).isEqualTo("Mean")
    }

    @Test
    fun `a blank cell of a table is taken before the table ends`() {
        assertThatIllegalStateException().isThrownBy { sheetWith { table { header("a", "b"); row { cell(1) }; this@sheetWith.cell("B2", 2) } } }
            .withMessageStartingWith("B2 on sheet 'Test' is taken already")
    }

    @Test
    fun `a table can be right beside merged cells`() {
        val sheet = sheetWith { cell("C1", "note") { span(2) }; table { header("a", "b"); row { cells(1, 2) } } }

        assertThat(sheet.table.cellReferences.formatAsString()).isEqualTo("A1:B2")
        assertThat(sheet.mergedRegions.map { it.formatAsString() }).containsExactly("C1:D1")
    }

    @Test
    fun `a table that fails is not left open`() {
        val workbook = workbook {
            sheet("A") {
                assertThatIllegalArgumentException().isThrownBy { table("A1") { header("a"); row { cell(1) } } }
                runCatching { table { header("b"); error("stop") } }
                row { cell("next") }
                table("Good") { header("c") }
            }
        }.reopen()

        assertThat(workbook.getSheet("A").contents()).isEqualTo(mapOf("A1" to "a", "A2" to "1.0", "A3" to "b", "A4" to "next", "A5" to "c"))
        assertThat(workbook.getSheet("A").table.name).isEqualTo("Good")
    }

    @Test
    fun `a table that has ended is refused`() {
        lateinit var table: TableScope
        lateinit var failed: TableScope
        sheetWith {
            table { table = this; header("a") }
            runCatching { table { failed = this; error("stop") } }
        }

        for (late in listOf<() -> Unit>({ table.row { } }, { table.totals("Total") }, { table.streamRows(listOf(1)) { cell(it) } }, { failed.header("a") })) {
            assertThatIllegalStateException().isThrownBy(late).withMessage("The table has ended already")
        }
    }
}
