package com.wesleyhome.poi.kotlin

import com.wesleyhome.poi.api.Banding
import com.wesleyhome.poi.api.Validation
import org.assertj.core.api.Assertions.assertThat
import org.assertj.core.api.Assertions.assertThatIllegalArgumentException
import org.junit.jupiter.api.Test

class ReferencesTest {

    @Test
    fun `a cell knows its address`() {
        lateinit var cell: CellRef
        workbook {
            sheet("A") {
                skipRows(4)
                row(from = "AB") {
                    cell = cell(1)
                    assertThat("$cell").isEqualTo("AB5")
                    assertThat(cell.absolute).isEqualTo("\$AB\$5")
                }
            }
        }
        assertThat(cell.row).isEqualTo(5)
        assertThat(cell.column).isEqualTo("AB")
    }

    @Test
    fun `a cell of another sheet comes with the name of its sheet`() {
        val workbook = workbook {
            val first: CellRef
            val last: CellRef
            sheet("Costs 2026") {
                row { first = cell(3) }
                row { last = cell(4) }
                row { formula("SUM($first:$last)") }
            }
            val total = "SUM($first:$last)"
            sheet("Summary") {
                row {
                    formula("SUM($first:$last)")
                    formula(total)
                    formula("${first.absolute}*2")
                }
            }
        }.reopen()

        assertThat(workbook.getSheet("Costs 2026")["A3"]!!.cellFormula).isEqualTo("SUM(A1:A2)")
        val summary = workbook.getSheet("Summary")
        assertThat(summary["C1"]!!.cellFormula).isEqualTo("'Costs 2026'!\$A\$1*2")
        assertThat(listOf("A1", "B1", "C1").map(summary::calculate)).containsExactly(7.0, 7.0, 6.0)
    }

    @Test
    fun `a range of a sheet has quotes if its name needs them`() {
        workbook {
            assertThat(sheet("Costs") { row { cell(1) } }.ref("A1:B2")).isEqualTo("Costs!A1:B2")
            assertThat(sheet("It's 2026") { assertThat(ref("A1")).isEqualTo("'It''s 2026'!A1") }.ref("A1")).isEqualTo("'It''s 2026'!A1")
        }
    }

    @Test
    fun `a sheet whose name Excel does not allow is found by the name that it gets`() {
        val workbook = workbook {
            val sheet = sheet("a/b") { row { cell(5) } }
            assertThat(sheet).hasToString("a/b")
            sheet("Other") { row { formula(sheet.ref("A1")) } }
        }.reopen()

        assertThat(workbook.getSheet("Other").calculate("A1")).isEqualTo(5.0)
    }

    @Test
    fun `a reference with two sheets is refused`() {
        workbook {
            val cell: CellRef
            val costs = sheet("Costs") { row { cell = cell(1) } }
            assertThatIllegalArgumentException().isThrownBy { costs.ref("$cell") }.withMessage("Costs!A1 names a sheet already")
        }
    }

    @Test
    fun `text that is no column is refused`() {
        for (text in listOf("", "1", "A1", "ABCD", "Ä")) {
            assertThatIllegalArgumentException().isThrownBy { sheetWith { row(from = text) { } } }
                .withMessage("'$text' is not a column such as B")
        }
        assertThat(sheetWith { row(from = "b") { cell(1) } }.contents()).containsOnlyKeys("B1")
    }

    @Test
    fun `a range of two cells works in formulas and validations of every sheet`() {
        val workbook = workbook {
            val first: CellRef
            val last: CellRef
            sheet("Costs 2026") {
                row { first = cell(3) }
                row { last = cell(4) }
                row { formula("SUM(${first..last})") }
                assertThat((first..last).absolute).isEqualTo("\$A\$1:\$A\$2")
                banding("${first..last}", Banding.rows(rgb("#F2F2F2")))
            }
            sheet("Entry") {
                row { formula("SUM(${first..last})"); formula("SUM(${(first..last).absolute})") }
                validation("A2:A9", Validation.listFrom((first..last).absolute))
            }
        }.reopen()

        assertThat(workbook.getSheet("Costs 2026")["A3"]!!.cellFormula).isEqualTo("SUM(A1:A2)")
        val entry = workbook.getSheet("Entry")
        assertThat(listOf("A1", "B1").map { entry[it]!!.cellFormula }).containsExactly("SUM('Costs 2026'!A1:A2)", "SUM('Costs 2026'!\$A\$1:\$A\$2)")
        assertThat(entry.calculate("A1")).isEqualTo(7.0)
        assertThat(entry.dataValidations.single().validationConstraint.formula1).isEqualTo("'Costs 2026'!\$A\$1:\$A\$2")
    }

    @Test
    fun `a range across two sheets is refused`() {
        workbook {
            val here: CellRef
            val there: CellRef
            sheet("A") { row { here = cell(1) } }
            sheet("B") { row { there = cell(1) } }
            assertThatIllegalArgumentException().isThrownBy { here..there }.withMessage("A range cannot go from sheet 'A' to sheet 'B'")
        }
    }
}
