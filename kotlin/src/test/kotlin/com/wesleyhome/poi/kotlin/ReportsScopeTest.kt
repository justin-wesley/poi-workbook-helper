package com.wesleyhome.poi.kotlin

import com.wesleyhome.poi.api.report.ColumnType
import com.wesleyhome.poi.api.report.AnnotatedReportConfiguration
import com.wesleyhome.poi.api.report.annotations.CalculatedColumn
import com.wesleyhome.poi.api.report.annotations.Report
import com.wesleyhome.poi.api.report.annotations.ReportColumn
import org.assertj.core.api.Assertions.assertThat
import org.junit.jupiter.api.Test

class ReportsScopeTest {

    @JvmRecord
    data class City(val name: String, val people: Int?)

    @JvmInline
    value class Cents(val value: Int)

    @Report(sheetName = "Orders", title = "Open orders")
    @CalculatedColumn(header = "DOUBLE", formula = "[@QUANTITY]*2")
    @CalculatedColumn(header = "TRIPLE", formula = "[@QUANTITY]*3")
    data class Order(
        @ReportColumn(columnType = ColumnType.URL, urlFormattingText = "https://example.com/${ReportColumn.THIS}") val id: String,
        @ReportColumn val quantity: Int,
        @ReportColumn val customer: String?,
        @ReportColumn val price: Cents,
        val note: String = "not shown",
    )

    private val cities = listOf(City("Oslo", 700_000), City("Atlantis", null))

    @Test
    fun `a record needs no annotations`() {
        val sheet = reopen(reports { report(cities) }.createWorkbook()).getSheetAt(0)

        assertThat(sheet.contents().values).containsSubsequence("Oslo", "700000.0", "Atlantis")
    }

    @Test
    fun `a data class shows its annotated properties in their order`() {
        val sheet = reopen(reports { report(listOf(Order("a b", 4, null, Cents(995)))) }.createWorkbook()).getSheet("Orders")

        assertThat(sheet.getRow(2).map { it.stringCellValue }).containsExactly("ID", "QUANTITY", "CUSTOMER", "PRICE", "DOUBLE", "TRIPLE")
        val row = sheet.getRow(3)
        assertThat(row.getCell(0).hyperlink.address).isEqualTo("https://example.com/a%20b")
        assertThat(row.getCell(2).toString()).isEmpty()
        assertThat(row.getCell(3).numericCellValue).isEqualTo(995.0)
        assertThat(listOf("E4", "F4").map(sheet::calculate)).containsExactly(8.0, 12.0)
    }

    @Test
    fun `a class or a configuration can say how the report looks`() {
        val byClass = reopen(reports { report(cities, City::class.java) }.createWorkbook())
        val configuration = AnnotatedReportConfiguration(City::class.java)
        val byConfiguration = reopen(reports { report(cities, configuration) }.createWorkbook())

        assertThat(byClass.getSheetAt(0).contents()).isEqualTo(byConfiguration.getSheetAt(0).contents()).isNotEmpty()
    }

    @Test
    fun `the Java API adds to the same workbook`() {
        val workbook = reopen(reports { report(cities); generator.applyReport(listOf(Order("a", 1, "b", Cents(1))), Order::class.java) }.createWorkbook())

        assertThat(workbook.getSheet("Orders")).isNotNull()
        assertThat(workbook.numberOfSheets).isEqualTo(2)
    }
}
