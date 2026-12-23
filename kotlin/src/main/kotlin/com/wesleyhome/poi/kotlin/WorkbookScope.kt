@file:OptIn(ExperimentalContracts::class)

package com.wesleyhome.poi.kotlin

import com.wesleyhome.poi.api.SheetGenerator
import com.wesleyhome.poi.api.WorkbookGenerator
import com.wesleyhome.poi.api.WorkbookType
import com.wesleyhome.poi.api.report.ReportConfiguration
import com.wesleyhome.poi.api.report.ReportGenerator
import java.util.stream.Stream
import kotlin.contracts.ExperimentalContracts
import kotlin.contracts.InvocationKind.EXACTLY_ONCE
import kotlin.contracts.contract

/** Keeps the blocks apart: inside a row, for example, the functions of the sheet around it are not in reach. */
@DslMarker
public annotation class WorkbookDsl

/**
 * Describes a workbook. Call `writeTo(path)` on the result to save it, or `createWorkbook()` for the workbook of Apache POI.
 *
 * ```
 * workbook {
 *     sheet("Sales") {
 *         row { cell("Region") { bold() }; cell("Amount") { bold() } }
 *         row { cell("North"); cell(1200) { currency() } }
 *     }
 * }.writeTo(Path.of("sales.xlsx"))
 * ```
 *
 * Positions are those that Excel shows: rows count from 1, and columns have letters.
 */
public fun workbook(type: WorkbookType = WorkbookType.EXCEL_OPEN, block: WorkbookScope.() -> Unit): WorkbookGenerator {
    contract { callsInPlace(block, EXACTLY_ONCE) }
    val generator = WorkbookGenerator.createNewWorkbook(type)
    WorkbookScope(generator).block()
    return generator
}

/**
 * The sheets, reports and named styles of a workbook.
 *
 * @property generator the Java API, for what this one does not cover
 */
@WorkbookDsl
public class WorkbookScope internal constructor(public val generator: WorkbookGenerator) {
    private val sheets = HashMap<SheetGenerator, SheetScope>()

    /** The one whose block is running, or null. */
    internal var currentSheet: SheetScope? = null
        private set

    /**
     * Defines a named style for cells of this workbook.
     *
     * @param basedOn a style whose look this one starts from
     * @throws IllegalArgumentException if there is one with this name already, also a built-in one such as `CURRENCY`
     */
    public fun style(name: String, basedOn: Style? = null, block: StyleScope.() -> Unit): Style {
        require(!generator.hasStyle(name)) { "The workbook already has a style '$name'" }
        val styler = generator.cellStyler().let { if (basedOn == null) it else it.usingStyle(nameOf(basedOn)) }
        StyleScope(styler).block()
        styler.`as`(name)
        return Style(name, this)
    }

    /**
     * Adds a sheet, or goes on below what the sheet with this name has. The result is for formulas on other sheets.
     *
     * @throws IllegalArgumentException if Excel would take the name for that of another sheet, for example because it ignores case
     */
    public fun sheet(name: String, block: SheetScope.() -> Unit): WorkbookSheet {
        contract { callsInPlace(block, EXACTLY_ONCE) }
        val generator = generator.sheet(name)
        val scope = sheets.getOrPut(generator) { SheetScope(this, generator, WorkbookSheet(name)) }
        inSheet(scope) { scope.block() }
        return scope.sheet
    }

    internal inline fun inSheet(scope: SheetScope, block: () -> Unit) {
        contract { callsInPlace(block, EXACTLY_ONCE) }
        val outer = currentSheet
        currentSheet = scope
        try {
            block()
        } finally {
            currentSheet = outer
        }
    }

    /**
     * Adds a report with a row for each of the [records], on the sheet that `@Report` names, or else one with the name of the
     * class. If the sheet has rows already, it starts below all of them, with one free row between, whatever was skipped. A
     * [sheet] block with that name goes on right below the report.
     *
     * The class can be a data class, whose columns are the properties in its constructor, or a record, or have `@Report`. As
     * soon as one property has `@ReportColumn`, only those with it are columns. Write `@ReportColumn val name: String`, because
     * with `@get:ReportColumn` the columns are sorted by name.
     *
     * An unsigned number or object of another value class in a data class needs a function with `@ReportColumn` that returns it
     * as another type.
     *
     * @throws IllegalArgumentException if Excel could not open the report, an annotation is wrong, or the workbook is an
     * [EXCEL_BIN][WorkbookType.EXCEL_BIN] one, which has no tables
     */
    // With T : Any, the compiler would infer Any for the records of a builder such as sequence { ... }.
    @Suppress("UNCHECKED_CAST")
    public inline fun <reified T> report(records: Iterable<T & Any>): Unit =
        report(records, T::class.java as Class<T & Any>)

    /** Adds a report on this class, see the function without it. */
    public fun <T : Any> report(records: Iterable<T>, reportClass: Class<T>) {
        ReportGenerator.into(generator).applyReport(records, reportClass)
    }

    /** Adds a report whose sheet, columns and look the configuration describes, see the function without it. */
    public fun <T : Any> report(records: Iterable<T>, configuration: ReportConfiguration<T>) {
        ReportGenerator.into(generator).applyReport(records, configuration)
    }

    /**
     * Adds a [report] whose records are read while the workbook is written, one after the other, and not kept. For very many records. In an
     * [EXCEL_STREAM][WorkbookType.EXCEL_STREAM] workbook, the memory does not grow with their number, except for links, which POI keeps.
     *
     * ```
     * workbook(WorkbookType.EXCEL_STREAM) { streamedReport(orders) }.writeTo(file)
     * ```
     *
     * **The records are read later**, each time that a workbook is created, by `createWorkbook()` or `writeTo(...)`, so what they come from
     * must still be open. The properties and formatters run then too. A record that cannot be written fails then, after others are written
     * already. What is wrong with the report itself still fails here, except for mistakes in an overridden `applyStyleAndValueToCell`.
     *
     * Nothing can follow on its sheet, also no other report. It can go below others, and other sheets can have more.
     *
     * Creating the workbook fails with an [IllegalStateException] if the records return the same iterator as for an earlier workbook. Other
     * sources that can be read only once are not noticed: a second workbook would then have none of the records.
     *
     * @param records must start from the beginning for each workbook
     * @throws IllegalArgumentException if Excel could not open the report, whatever its records are, an annotation is wrong, or the workbook
     * is an [EXCEL_BIN][WorkbookType.EXCEL_BIN] one, which has no tables
     * @throws IllegalStateException if the sheet has streamed rows already
     */
    @Suppress("UNCHECKED_CAST")
    public inline fun <reified T> streamedReport(records: Iterable<T & Any>): Unit =
        streamedReport(records, T::class.java as Class<T & Any>)

    /** Adds a report on this class, see the function without it. */
    public fun <T : Any> streamedReport(records: Iterable<T>, reportClass: Class<T>) {
        ReportGenerator.into(generator).applyStreamedReport(records, reportClass)
    }

    /** Adds a report whose sheet, columns and look the configuration describes, see the function without it. */
    public fun <T : Any> streamedReport(records: Iterable<T>, configuration: ReportConfiguration<T>) {
        ReportGenerator.into(generator).applyStreamedReport(records, configuration)
    }

    /** Adds a report on the records of a sequence, see the function for an [Iterable]. */
    @Suppress("UNCHECKED_CAST")
    public inline fun <reified T> streamedReport(records: Sequence<T & Any>): Unit =
        streamedReport(records.asIterable(), T::class.java as Class<T & Any>)

    /** Adds a report on the records of a sequence, see the function for an [Iterable]. */
    public fun <T : Any> streamedReport(records: Sequence<T>, configuration: ReportConfiguration<T>) {
        streamedReport(records.asIterable(), configuration)
    }

    /**
     * Adds a report on the records of a stream that has to be closed, such as the result of a database query, as [streamedReport] does.
     *
     * ```
     * streamedReportFrom({ repository.streamAll() })
     * ```
     *
     * @param streams is asked for a new stream each time that a workbook is created. It must open the source itself. The stream is closed
     * after its last record, and also if anything fails.
     */
    @Suppress("UNCHECKED_CAST")
    public inline fun <reified T> streamedReportFrom(noinline streams: () -> Stream<out T & Any>): Unit =
        streamedReportFrom(streams, T::class.java as Class<T & Any>)

    /** Adds a report on this class, see the function without it. */
    public fun <T : Any> streamedReportFrom(streams: () -> Stream<out T>, reportClass: Class<T>) {
        ReportGenerator.into(generator).applyStreamedReportFrom(streams, reportClass)
    }

    /** Adds a report whose sheet, columns and look the configuration describes, see the function without it. */
    public fun <T : Any> streamedReportFrom(streams: () -> Stream<out T>, configuration: ReportConfiguration<T>) {
        ReportGenerator.into(generator).applyStreamedReportFrom(streams, configuration)
    }

    internal fun nameOf(style: Style): String {
        require(style.workbook === this) { "The style '${style.name}' belongs to another workbook" }
        return style.name
    }
}
