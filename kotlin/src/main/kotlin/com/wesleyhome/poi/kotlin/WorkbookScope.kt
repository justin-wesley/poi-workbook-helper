@file:OptIn(ExperimentalContracts::class)

package com.wesleyhome.poi.kotlin

import com.wesleyhome.poi.api.SheetGenerator
import com.wesleyhome.poi.api.WorkbookGenerator
import com.wesleyhome.poi.api.WorkbookType
import com.wesleyhome.poi.api.report.ReportConfiguration
import com.wesleyhome.poi.api.report.ReportGenerator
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
     * @throws IllegalArgumentException if Excel could not open the report, an annotation is wrong, or the workbook is not an
     * [EXCEL_OPEN][WorkbookType.EXCEL_OPEN] one, because the others have no tables
     */
    public inline fun <reified T : Any> report(records: Iterable<T>) {
        report(records, T::class.java)
    }

    /** Adds a report on this class, see the function without it. */
    public fun <T : Any> report(records: Iterable<T>, reportClass: Class<T>) {
        ReportGenerator.into(generator).applyReport(records, reportClass)
    }

    /** Adds a report whose sheet, columns and look the configuration describes, see the function without it. */
    public fun <T : Any> report(records: Iterable<T>, configuration: ReportConfiguration<T>) {
        ReportGenerator.into(generator).applyReport(records, configuration)
    }

    internal fun nameOf(style: Style): String {
        require(style.workbook === this) { "The style '${style.name}' belongs to another workbook" }
        return style.name
    }
}
