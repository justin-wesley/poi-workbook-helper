package com.wesleyhome.poi.kotlin

import com.wesleyhome.poi.api.report.ReportConfiguration
import com.wesleyhome.poi.api.report.ReportGenerator

/**
 * Puts one or more reports into a workbook. Call `writeTo(path)` on the result to save it.
 *
 * ```
 * reports { report(orders); report(customers) }.writeTo(Path.of("reports.xlsx"))
 * ```
 */
public fun reports(block: ReportsScope.() -> Unit): ReportGenerator {
    val generator = ReportGenerator.createNewWorkbook()
    ReportsScope(generator).block()
    return generator
}

/**
 * The reports of a workbook. Those with the same sheet name go below each other.
 *
 * @property generator the Java API, for what this one does not cover
 */
@WorkbookDsl
public class ReportsScope internal constructor(public val generator: ReportGenerator) {

    /**
     * Adds a report on a class with `@Report` and `@ReportColumn`, or on a [JvmRecord], which needs neither.
     *
     * Write `@ReportColumn val name: String` in the constructor of a data class. With `@get:ReportColumn` the columns would be
     * sorted by name instead. A column of a value class shows what is in it, or the text of the object if the property is
     * nullable. Do not use unsigned numbers for columns: large ones become negative.
     *
     * @throws IllegalArgumentException if Excel could not open the report, or an annotation is wrong
     */
    public inline fun <reified T : Any> report(records: Iterable<T>) {
        report(records, T::class.java)
    }

    /** Adds a report on this class, see the function without it. */
    public fun <T : Any> report(records: Iterable<T>, reportClass: Class<T>) {
        generator.applyReport(records, reportClass)
    }

    /** Adds a report whose columns and look the configuration describes. */
    public fun <T : Any> report(records: Iterable<T>, configuration: ReportConfiguration<T>) {
        generator.applyReport(records, configuration)
    }
}
