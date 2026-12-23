package com.wesleyhome.poi.examples.kotlin

import com.wesleyhome.poi.api.Banding
import com.wesleyhome.poi.api.DefaultTableConfiguration
import com.wesleyhome.poi.api.PrintSetup
import com.wesleyhome.poi.api.TableStyle
import com.wesleyhome.poi.api.TotalsRowFunction
import com.wesleyhome.poi.api.Validation
import com.wesleyhome.poi.api.WorkbookGenerator
import com.wesleyhome.poi.api.WorkbookType
import com.wesleyhome.poi.api.report.AnnotatedReportConfiguration
import com.wesleyhome.poi.api.report.ColumnType
import com.wesleyhome.poi.api.report.annotations.CalculatedColumn
import com.wesleyhome.poi.api.report.annotations.Report
import com.wesleyhome.poi.api.report.annotations.ReportColumn
import com.wesleyhome.poi.kotlin.CellRef
import com.wesleyhome.poi.kotlin.rgb
import com.wesleyhome.poi.kotlin.workbook
import org.apache.poi.ss.usermodel.BorderStyle
import org.apache.poi.ss.usermodel.HorizontalAlignment
import org.apache.poi.ss.usermodel.IndexedColors
import org.apache.poi.ss.usermodel.PaperSize
import java.nio.file.Path
import java.time.DayOfWeek
import java.time.LocalDate
import java.time.LocalDateTime
import java.time.YearMonth

/** Writes one workbook for each function below. */
fun writeKotlinExamples(directory: Path) {
    val events = generateSequence(1) { it + 1 }.take(20_000).map { Event(LocalDateTime.of(2026, 1, 1, 0, 0).plusMinutes(it.toLong()), "Event $it") }
    val workbooks = mapOf(
        "invoice" to invoice(listOf(Item("Desk", 1, 450.0), Item("Lamp", 2, 38.0), Item("Chair", 1, 90.0)), discount = 0.1),
        "sales" to sales(listOf(Sale("North", LocalDate.of(2026, 1, 5), 12, 100.0), Sale("South", LocalDate.of(2026, 1, 9), 19, 50.0))),
        "timesheet" to timesheet(listOf("Ada", "Grace", "Linus")),
        "budget" to budget(mapOf("January" to listOf("Rent" to 1000, "Power" to 200), "February" to listOf("Rent" to 900)), rate = 0.92),
        "status" to status(mapOf("Shop" to true, "Mail" to false, "Search" to null)),
        "calendar" to calendar(YearMonth.of(2026, 12)),
        "streamed-table" to readings((1..5000).map { it * 37 % 1000 }),
        "java-api" to mixed(),
        "streamed-rows" to log(events),
        "table-of-streamed-rows" to logTable(events),
        "streamed-report" to eventReport(events),
    )
    for ((name, workbook) in workbooks) workbook.writeTo(directory.resolve("kotlin-$name.xlsx"))
    val orders = listOf(Order("A 1", "Ada", 3, 19.99), Order("A 2", null, 1, 249.0))
    orders(orders, listOf(Customer("Ada", "London"), Customer("Grace", null))).writeTo(directory.resolve("kotlin-reports.xlsx"))
    writeSales(directory.resolve("kotlin-quick-start.xlsx"))
    println("Wrote the examples in Kotlin")
}

data class Item(val name: String, val quantity: Int, val price: Double)

/** An invoice: merged cells, and formulas that use the cells before them. */
fun invoice(items: List<Item>, discount: Double?): WorkbookGenerator = workbook {
    val title = style("title") { bold(); fontSize(20); fontColor(rgb("#1F4E79")) }
    val head = style("head") { bold(); background(rgb("#DDEBF7")) }
    val sum = style("sum") { bold(); format("#,##0.00"); borderTop(BorderStyle.THIN) }

    sheet("Invoice") {
        row { height(30); cell("Invoice 2026-017", title) { span(4) } }
        row { cell(LocalDate.of(2026, 12, 22)) { align(HorizontalAlignment.LEFT) } }
        skipRows()
        row { cells("Item", "Quantity", "Price", "Amount", styles = listOf(head)) }

        val amounts = mutableListOf<CellRef>()
        for (item in items) {
            row {
                cell(item.name) { width(30) }
                val quantity = cell(item.quantity)
                val price = cell(item.price) { format("#,##0.00") }
                amounts += formula("$quantity*$price") { format("#,##0.00") }
            }
        }

        val net: CellRef
        row(from = "C") {
            cell("Net", sum)
            net = formula("SUM(${amounts.first()..amounts.last()})", sum)
        }
        if (discount != null) {
            row(from = "C") {
                cell("After discount")
                formula("$net*(1-$discount)") { format("#,##0.00") }
            }
        }
    }
}

data class Sale(val region: String, val date: LocalDate, val units: Int, val price: Double)

/** A styled table with totals and a formula in every row. */
fun sales(sales: List<Sale>): WorkbookGenerator = workbook {
    sheet("Sales") {
        row { cell("January sales") { bold(); fontSize(16) } }
        skipRows()
        table("Sales", TableStyle.TABLE_STYLE_MEDIUM_2) {
            header("Region", "Date", "Units", "Price", "Amount")
            for (sale in sales) {
                row {
                    cell(sale.region)
                    cell(sale.date)
                    cell(sale.units)
                    cell(sale.price) { currency() }
                    formula("[@Units]*[@Price]") { currency() }
                }
            }
            totals("Total") {
                sum("Units")
                sum("Amount")
                formula("Price", "SUM([Amount])/SUM([Units])")
            }
        }
        row { cell("Prices without tax") { italic() } }
        cell("H1", "Best sale")
        autosize()
    }
}

@Report(sheetName = "Orders", title = "Open orders", tableName = "Orders", freezeHeader = true)
@CalculatedColumn(
    header = "AMOUNT", formula = "[@QUANTITY]*[@[UNIT PRICE]]",
    columnType = ColumnType.CURRENCY, totalFunction = TotalsRowFunction.SUM,
)
@CalculatedColumn(header = "TAX", formula = "[@AMOUNT]*0.07", columnType = ColumnType.CURRENCY)
data class Order(
    @ReportColumn(columnType = ColumnType.URL, urlFormattingText = "https://example.com/orders/${ReportColumn.THIS}")
    val id: String,
    @ReportColumn val customer: String?,
    @ReportColumn val quantity: Int,
    @ReportColumn(columnType = ColumnType.CURRENCY) val unitPrice: Double,
    val internalNote: String = "",
)

data class Customer(val name: String, val city: String?)

/** Reports on data classes, one with annotations and one without, next to a sheet that uses them. */
fun orders(orders: List<Order>, customers: List<Customer>): WorkbookGenerator = workbook {
    report(orders)
    // Formulas need the name of the table. An annotation such as the one of Order is simpler, if you can change the class.
    report(customers, object : AnnotatedReportConfiguration<Customer>(Customer::class.java) {
        override fun getTableConfiguration() = DefaultTableConfiguration(TableStyle.TABLE_STYLE_MEDIUM_2).withName("Customers")
    })
    sheet("Orders") {
        skipRows()
        row { cell("Prices without shipping") { italic() } }
    }
    sheet("Summary") {
        row { cell("Orders"); formula("ROWS(Orders)") }
        row { cell("Customers"); formula("ROWS(Customers)") }
        row { cell("Dollars"); formula("SUM(Orders[AMOUNT])") { currency() } }
    }
}

/** A form: dropdowns, rules for what can be entered, and how it prints. */
fun timesheet(people: List<String>): WorkbookGenerator = workbook {
    val head = style("head") { bold(); wrap(); background(IndexedColors.PALE_BLUE) }

    val names = mutableListOf<CellRef>()
    sheet("Lists") {
        for (person in people) row { names += cell(person) }
    }
    sheet("Hours") {
        row { cells("Person", "Day", "Hours", "Kind of work", styles = listOf(head)) { width(18) } }
        freeze(rows = 1)
        validation("A2:A200", Validation.listFrom((names.first()..names.last()).absolute))
        validation("B2:B200", Validation.date().atLeast(LocalDate.of(2026, 1, 1)))
        validation("C2:C200", Validation.decimal().between(0.25, 12).withError("Hours", "Enter 0.25 to 12 hours."))
        validation("D2:D200", Validation.list("Project", "Support", "Vacation").refusingBlanks())
        banding("A1:D200", Banding.rows(rgb("#F2F2F2")).skippingHeaderRows(1))
        print(landscape = true) {
            paper(PaperSize.A4_PAPER)
            fitToWidth()
            repeatRows(1..1)
            footer(left = "Timesheet", right = "Page &P of &N")
        }
    }
}

/** Sheets that refer to each other. */
fun budget(months: Map<String, List<Pair<String, Int>>>, rate: Double): WorkbookGenerator = workbook {
    val spent = LinkedHashMap<String, String>()
    for ((month, costs) in months) {
        sheet("Costs $month") {
            table(month.uppercase()) {
                header("What", "Dollars")
                for ((what, dollars) in costs) row { cells(what, dollars) }
                totals("Total") { sum("Dollars") }
            }
        }
        spent[month] = "SUM(${month.uppercase()}[Dollars])"
    }
    val euros: CellRef
    sheet("Settings") {
        row { cell("Euros for a dollar"); euros = cell(rate) }
    }
    sheet("Summary") {
        row { cells("Month", "Dollars", "Euros") { bold() } }
        for ((month, formula) in spent) {
            row {
                cell(month)
                val dollars = formula(formula)
                formula("$dollars*$euros") { format("[$€] #,##0") }
            }
        }
    }
}

/** Named styles that build on each other, and what counts when they meet. */
fun status(services: Map<String, Boolean?>): WorkbookGenerator = workbook {
    val base = style("base") { fontSize(12); align(HorizontalAlignment.CENTER) }
    val ok = style("ok", basedOn = base) { background(rgb("#C6EFCE")) }
    val down = style("down", basedOn = base) { background(rgb("#FFC7CE")); bold() }
    val note = style("note") { italic() }

    sheet("Status") {
        for ((service, up) in services) {
            row {
                cell(service)
                when (up) {
                    true -> cell("up", ok)
                    false -> cell("down", down)
                    null -> cell("unknown", base, note)
                }
            }
        }
    }
}

/** Loops over data in both directions. */
fun calendar(month: YearMonth): WorkbookGenerator = workbook {
    val weekend = style("weekend") { background(IndexedColors.GREY_25_PERCENT) }

    sheet(month.toString()) {
        row { cells(*DayOfWeek.entries.map { it.name.take(3) }.toTypedArray()) { bold(); width(12) } }
        val days = (1..month.lengthOfMonth()).map(month::atDay)
        for (week in days.groupBy { it.minusDays(it.dayOfWeek.value - 1L) }.values) {
            row {
                height(45)
                skip(week.first().dayOfWeek.value - 1)
                for (day in week) {
                    if (day.dayOfWeek >= DayOfWeek.SATURDAY) cell(day.dayOfMonth, weekend) else cell(day.dayOfMonth)
                }
            }
        }
    }
}

/** A table with many rows, of which POI keeps only the latest in memory. */
fun readings(values: List<Int>): WorkbookGenerator = workbook(WorkbookType.EXCEL_STREAM) {
    sheet("Summary") { row { cell("Highest"); formula("MAX(Readings[Value])") } }
    sheet("Readings") {
        table("Readings", TableStyle.TABLE_STYLE_MEDIUM_4) {
            header("Number", "Value", "Doubled")
            values.forEachIndexed { index, value -> row { cells(index + 1, value); formula("[@Value]*2") } }
            totals("Average") { average("Value"); average("Doubled") }
        }
    }
}

/** The Java API for what the DSL does not have. */
fun mixed(): WorkbookGenerator = workbook {
    sheet("Mixed") {
        row {
            cell("strange border") { generator.withLeftBorder(BorderStyle.DOUBLE, IndexedColors.RED) }
        }
        generator.withPrintSetup(PrintSetup.portrait().withScale(80))
    }
}

data class Event(val time: LocalDateTime, val text: String)

/** Many rows, which are read and written one after the other, and are never all in memory. */
fun log(events: Sequence<Event>): WorkbookGenerator = workbook(WorkbookType.EXCEL_STREAM) {
    val head = style("head") { bold() }
    sheet("Log") {
        freeze(rows = 1)
        autosize()
        row { cells("Time", "Event", styles = listOf(head)) }
        // The block runs when the workbook is written.
        streamRows(events) { event ->
            cell(event.time)
            cell(event.text)
        }
    }
}

/** The same rows in a table, which ends at the last of them, with its totals row below. */
fun logTable(events: Sequence<Event>): WorkbookGenerator = workbook(WorkbookType.EXCEL_STREAM) {
    sheet("Log") {
        autosize()
        table("Log") {
            header("Time", "Event", "Length")
            streamRows(events) { event ->
                cell(event.time)
                cell(event.text)
                formula("LEN([@Event])")
            }
            totals("Events") { count("Event"); max("Length") }
        }
    }
}

/** A report on the same events, with a sheet that uses its table. */
fun eventReport(events: Sequence<Event>): WorkbookGenerator = workbook(WorkbookType.EXCEL_STREAM) {
    streamedReport(events)
    sheet("Summary") { row { cell("Events"); formula("ROWS(Table1)") } }
}
