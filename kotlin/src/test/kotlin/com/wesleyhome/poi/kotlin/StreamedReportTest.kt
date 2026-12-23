package com.wesleyhome.poi.kotlin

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
import org.junit.jupiter.params.ParameterizedTest
import org.junit.jupiter.params.provider.EnumSource

/** Reports whose records are read while the workbook is written. */
class StreamedReportTest {
    data class City(val name: String, val people: Int?)

    @Report(tableName = "Visits")
    @CalculatedColumn(header = "Hours", formula = "[@DAYS]*24", totalFunction = TotalsRowFunction.SUM)
    data class Visit(@ReportColumn val city: String, @ReportColumn(totalFunction = TotalsRowFunction.MAX) val days: Int, val note: String = "hidden")

    private val configuration = object : AnnotatedReportConfiguration<Visit>(Visit::class.java) {
        override fun getReportTitle() = "Configured"
    }

    @ParameterizedTest
    @EnumSource(WorkbookType::class, mode = EnumSource.Mode.EXCLUDE, names = ["EXCEL_BIN"])
    fun `are the same as others`(type: WorkbookType) {
        for (count in listOf(0, 1, 150)) {
            val cities = List(count) { City("City $it", if (it % 5 == 0) null else it) }
            val visits = List(count) { Visit("City $it", it) }
            fun written(cityReport: WorkbookScope.() -> Unit, visitReport: WorkbookScope.() -> Unit) = workbook(type) {
                sheet("City") { row { cell("above") } }
                cityReport()
                visitReport()
                sheet("Summary") { row { formula("SUM(Visits[Hours])") } }
            }

            fun contentsOf(sheets: org.apache.poi.ss.usermodel.Workbook) =
                sheets.map { sheet -> sheet.contents() to (sheet as XSSFSheet).tables.map { it.ctTable.xmlText() } }

            val plain = contentsOf(written({ report(cities) }, { report(visits) }).reopen())
            val configured = contentsOf(written({ report(cities) }, { report(visits, configuration) }).reopen())
            val streamed = listOf(
                written({ streamedReport(cities) }, { streamedReport(visits) }) to plain,
                written({ streamedReport(cities, City::class.java) }, { streamedReport(visits, configuration) }) to configured,
                written({ streamedReport(cities.asSequence()) }, { streamedReport(visits.asSequence(), configuration) }) to configured,
                written({ streamedReportFrom({ cities.stream() }) }, { streamedReportFrom(visits::stream) }) to plain,
                written({ streamedReportFrom(cities::stream, City::class.java) }, { streamedReportFrom(visits::stream, configuration) }) to configured,
            )
            for ((workbook, expected) in streamed) {
                repeat(2) { assertThat(contentsOf(workbook.reopen())).isEqualTo(expected) }
            }
        }
    }

    @Test
    fun `nothing can go below them`() {
        val message = "Row 5 of sheet 'City' cannot be written, because the rows from 4 on belong to a streamed report, which must come last on its sheet"
        for (below in listOf<SheetScope.() -> Unit>({ cell("A5", "below") }, { skipRows(); row { cell("below") } })) {
            assertThatIllegalStateException().isThrownBy { workbook { streamedReport(listOf(City("Oslo", 1))); sheet("City") { below() } } }
                .withMessage(message)
        }
        assertThatIllegalStateException().isThrownBy { workbook { streamedReport(listOf(City("Oslo", 1))); report(listOf(City("Rome", 1))) } }
            .withMessageContaining("belong to a streamed report")

        val sheet = workbook { streamedReport(listOf(City("Oslo", 1))); sheet("City") { cell("D1", "beside the title") } }.reopen().getSheet("City")
        assertThat(sheet.contents()).containsEntry("D1", "beside the title").containsEntry("A4", "Oslo")
    }

    @Test
    fun `a record that is too long is named when the workbook is created`() {
        val workbook = workbook(WorkbookType.EXCEL_STREAM) { streamedReport(sequenceOf(City("Oslo", 1), City("x".repeat(40_000), 1))) }

        assertThatIllegalArgumentException().isThrownBy { workbook.createWorkbook() }.withMessageStartingWith("Property 'name' of record 2 ")
    }
}
