package com.wesleyhome.poi.examples.website.kotlin

import com.wesleyhome.poi.api.report.ColumnType
import com.wesleyhome.poi.api.report.annotations.Report
import com.wesleyhome.poi.api.report.annotations.ReportColumn
import com.wesleyhome.poi.examples.website.DemoOrders
import com.wesleyhome.poi.kotlin.workbook
import java.nio.file.Path
import java.time.LocalDate

object PlainReport {
    // website:start
    @Report(title = "January orders")
    data class Order(
        @ReportColumn(columnHeader = "Product")
        val product: String,
        @ReportColumn(columnHeader = "Ordered")
        val ordered: LocalDate,
        @ReportColumn(columnHeader = "Quantity")
        val quantity: Int,
        @ReportColumn(columnHeader = "Price",
            columnType = ColumnType.CURRENCY)
        val price: Double
    )
    // website:end

    fun writeTo(file: Path) {
        val orders = DemoOrders.of(::Order)
        // website:start
        workbook { report(orders) }.writeTo(file)
        // website:end
    }
}
