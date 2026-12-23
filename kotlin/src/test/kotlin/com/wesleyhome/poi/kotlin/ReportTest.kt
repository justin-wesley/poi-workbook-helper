package com.wesleyhome.poi.kotlin

import com.wesleyhome.poi.api.DefaultTableConfiguration
import com.wesleyhome.poi.api.TableStyle
import com.wesleyhome.poi.api.TotalsRowFunction
import com.wesleyhome.poi.api.WorkbookType
import com.wesleyhome.poi.api.report.AnnotatedReportConfiguration
import com.wesleyhome.poi.api.report.annotations.CalculatedColumn
import com.wesleyhome.poi.api.report.annotations.Report
import com.wesleyhome.poi.api.report.annotations.ReportColumn
import org.apache.poi.xssf.usermodel.XSSFSheet
import org.assertj.core.api.Assertions.assertThat
import org.assertj.core.api.Assertions.assertThatIllegalArgumentException
import org.assertj.core.api.Assertions.assertThatIllegalStateException
import org.junit.jupiter.api.Test

/** Reports next to the other blocks of a workbook. */
class ReportTest {
    data class City(val name: String, val people: Int?)

    @Report(sheetName = "City", title = "", tableName = "Visits")
    data class Visit(@ReportColumn val city: String, @ReportColumn(totalFunction = TotalsRowFunction.SUM) val days: Int, val note: String = "hidden")

    private val cities = listOf(City("Oslo", 700_000), City("Atlantis", null))
    private val visits = listOf(Visit("Oslo", 3), Visit("Rome", 4))

    private fun sheet(name: String = "City", block: WorkbookScope.() -> Unit) = workbook(block = block).reopen().getSheet(name) as XSSFSheet
    private fun XSSFSheet.tableAreas() = tables.map { it.area.formatAsString() }.sorted()

    @Test
    fun `a report has a sheet of its own next to the others`() {
        val workbook = workbook {
            sheet("Before") { row { cell(1) } }
            report(cities)
            sheet("After") { row { formula("SUM(Table1[PEOPLE])") } }
        }.reopen()

        assertThat(workbook.map { it.sheetName }).containsExactly("Before", "City", "After")
        assertThat(workbook.getSheet("City").contents())
            .isEqualTo(mapOf("A1" to "City", "A3" to "NAME", "B3" to "PEOPLE", "A4" to "Oslo", "B4" to "700000.0", "A5" to "Atlantis"))
        assertThat(workbook.getSheet("After").calculate("A1")).isEqualTo(700_000.0)
    }

    @Test
    fun `a streamed workbook has the same reports and tables`() {
        fun written(type: WorkbookType) = workbook(type) {
            report(visits)
            sheet("Other") { table("Other") { header("a"); row { formula("SUM(Visits[DAYS])") }; totals { sum("a") } } }
        }.reopen()

        val streamed = written(WorkbookType.EXCEL_STREAM)
        val inMemory = written(WorkbookType.EXCEL_OPEN)

        assertThat(streamed.flatMap { (it as XSSFSheet).tables }.map { it.ctTable.xmlText() }).hasSize(2)
            .isEqualTo(inMemory.flatMap { (it as XSSFSheet).tables }.map { it.ctTable.xmlText() })
        assertThat(streamed.map { it.contents() }).isEqualTo(inMemory.map { it.contents() })
    }

    @Test
    fun `a class or a configuration can say what is in the report`() {
        val byType = sheet { report(cities) }.contents()

        assertThat(sheet { report(cities, City::class.java) }.contents()).isEqualTo(byType)
        val configuration = object : AnnotatedReportConfiguration<City>(City::class.java) {
            override fun getReportTitle() = "Places"
        }
        assertThat(sheet { report(cities, configuration) }.contents()).isEqualTo(byType + ("A1" to "Places"))
    }

    @Test
    fun `annotations choose the columns`() {
        assertThat(sheet { report(visits) }.contents())
            .isEqualTo(mapOf("A1" to "CITY", "B1" to "DAYS", "A2" to "Oslo", "B2" to "3.0", "A3" to "Rome", "B3" to "4.0", "A4" to "Total", "B4" to "SUBTOTAL(109,Visits[DAYS])"))
    }

    @Test
    fun `rows go on right below a report and its totals`() {
        val sheet = sheet {
            report(visits)
            sheet("City") { row { cell("below") }; row { cell("next") } }
        }

        assertThat(sheet["A5"]!!.stringCellValue).isEqualTo("below")
        assertThat(sheet["A6"]!!.stringCellValue).isEqualTo("next")
    }

    @Test
    fun `skipped rows and tables count from the end of the report`() {
        val skipped = sheet { report(visits); sheet("City") { skipRows(2); row { cell("below") } } }
        val table = sheet { report(visits); sheet("City") { table { header("a"); row { cell(1) } } } }

        assertThat(skipped["A7"]!!.stringCellValue).isEqualTo("below")
        assertThat(table.tableAreas()).containsExactly("A1:B4", "A5:A6")
    }

    @Test
    fun `a report starts below everything on its sheet`() {
        val sheet = sheet {
            sheet("City") { row { cell("above") }; skipRows(20); cell("F4", "far") }
            report(visits)
            sheet("City") { row { cell("below") } }
        }

        assertThat(sheet.tableAreas()).containsExactly("A6:B9")
        assertThat(sheet["A22"]!!.stringCellValue).isEqualTo("below")
    }

    @Test
    fun `reports and rows take turns`() {
        val sheet = sheet {
            report(visits)
            sheet("City") { row { cell("between") } }
            report(cities)
            report(cities)
            sheet("City") { row { cell("below") } }
        }

        assertThat(sheet["A5"]!!.stringCellValue).isEqualTo("between")
        assertThat(sheet.tableAreas()).containsExactly("A15:B17", "A1:B4", "A9:B11")
        assertThat(sheet["A18"]!!.stringCellValue).isEqualTo("below")
    }

    @Test
    fun `a report can come in the middle of the block of its sheet`() {
        val sheet = workbook {
            sheet("City") {
                row { cell("above") }
                this@workbook.report(visits)
                row { cell("below") }
            }
        }.reopen().getSheet("City") as XSSFSheet

        assertThat(sheet.tableAreas()).containsExactly("A3:B6")
        assertThat(sheet["A7"]!!.stringCellValue).isEqualTo("below")
    }

    @Test
    fun `a cell next to a report moves neither the next row nor the next report`() {
        val sheet = sheet {
            report(visits)
            sheet("City") { cell("D1", "beside") }
            report(cities)
        }
        val below = sheet {
            report(visits)
            sheet("City") { cell("D9", "far"); row { cell("below") } }
        }

        assertThat(sheet["A6"]!!.stringCellValue).isEqualTo("City")
        assertThat(below["A5"]!!.stringCellValue).isEqualTo("below")
    }

    @Test
    fun `a cell of a report cannot be written again`() {
        assertThatIllegalStateException().isThrownBy { sheet { report(visits); sheet("City") { cell("B2", 1) } } }
            .withMessage("B2 on sheet 'City' is taken already. Use skipRows or another address")
        assertThatIllegalStateException().isThrownBy { sheet { report(visits); sheet("City") { formula("B4", "1") } } }
            .withMessageStartingWith("B4 on sheet 'City' is taken already")
    }

    @Test
    fun `a report below the header of a table is in the way of its rows`() {
        assertThatIllegalStateException().isThrownBy {
            workbook { sheet("City") { table { header("a"); this@workbook.report(cities); row { cell(1) }; row { cell(2) } } } }
        }.withMessageStartingWith("A3 on sheet 'City' is taken already")
    }

    @Test
    fun `a report that fails leaves nothing behind`() {
        val sheet = sheet {
            sheet("City") { row { cell("above") } }
            assertThatIllegalArgumentException().isThrownBy { report(listOf(City("x".repeat(40_000), 1))) }
            sheet("City") { row { cell("below") } }
        }

        assertThat(sheet.contents()).isEqualTo(mapOf("A1" to "above", "A2" to "below"))
    }

    @Test
    fun `workbooks without tables are refused`() {
        assertThatIllegalArgumentException().isThrownBy { workbook(WorkbookType.EXCEL_BIN) { report(cities) } }
            .withMessageContaining("EXCEL_OPEN")
    }

    @Report(title = "")
    @CalculatedColumn(header = "DOUBLE", formula = "[@VALUE]*2")
    @CalculatedColumn(header = "TRIPLE", formula = "[@VALUE]*3")
    data class Calculated(val value: Int)

    @Test
    fun `a data class can have several calculated columns`() {
        val sheet = sheet("Calculated") { report(listOf(Calculated(4))) }

        assertThat(sheet.contents().keys).containsExactly("A1", "B1", "C1", "A2", "B2", "C2")
        assertThat(listOf("B2", "C2").map(sheet::calculate)).containsExactly(8.0, 12.0)
    }

    @Test
    fun `merged and blank cells of a report cannot be written either`() {
        // The title covers A1 and B1, and Atlantis has no number of people in B5.
        for (address in listOf("B1", "B5")) {
            var reached = false
            assertThatIllegalStateException().isThrownBy { sheet { report(cities); sheet("City") { cell(address, 1); reached = true } } }
                .withMessage("$address on sheet 'City' is taken already. Use skipRows or another address")
            assertThat(reached).isFalse()
        }
        assertThatIllegalStateException().isThrownBy { sheet { sheet("City") { cell("C1", 1) }; report(cities); sheet("City") { cell("A5", 1) } } }
    }

    @Test
    fun `the cells around a report are free`() {
        val sheet = sheet { report(cities); sheet("City") { cell("C1", "right"); cell("A2", "between") { span(3) }; cell("C5", "beside") } }

        assertThat(sheet.contents()).containsEntry("C1", "right").containsEntry("A2", "between").containsEntry("C5", "beside")
    }

    @Test
    fun `a configuration can name the table of a class without annotations`() {
        val configuration = object : AnnotatedReportConfiguration<City>(City::class.java) {
            override fun getTableConfiguration() = DefaultTableConfiguration(TableStyle.TABLE_STYLE_MEDIUM_6).withName("Cities")
        }
        val workbook = workbook {
            report(cities, configuration)
            sheet("Summary") { row { formula("SUM(Cities[PEOPLE])") } }
        }.reopen()

        assertThat(workbook.getSheet("Summary").calculate("A1")).isEqualTo(700_000.0)
    }

    @Test
    fun `an annotation that only names the table keeps all columns`() {
        @Report(tableName = "Prices") data class Price(val item: String, val dollars: Int)

        val workbook = workbook {
            report(listOf(Price("Pen", 2), Price("Book", 9)))
            sheet("Summary") { row { formula("SUM(Prices[DOLLARS])") } }
        }.reopen()

        assertThat(workbook.getSheet("Price").contents()).containsEntry("A3", "ITEM").containsEntry("B3", "DOLLARS")
        assertThat(workbook.getSheet("Summary").calculate("A1")).isEqualTo(11.0)
    }
}
