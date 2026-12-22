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
 * Describes a workbook. Nothing is written before `writeTo` or `createWorkbook` of the result.
 */
public fun workbook(type: WorkbookType = WorkbookType.EXCEL_OPEN, block: WorkbookScope.() -> Unit): WorkbookGenerator {
    contract { callsInPlace(block, EXACTLY_ONCE) }
    val generator = WorkbookGenerator.createNewWorkbook(type)
    WorkbookScope(generator).block()
    return generator
}

/**
 * The sheets and named styles of a workbook.
 *
 * @property generator the Java API, for what this one does not cover
 */
@WorkbookDsl
public class WorkbookScope internal constructor(public val generator: WorkbookGenerator) {
    private val sheets = HashMap<SheetGenerator, SheetScope>()

    /** Defines a named style, which can build on another one. */
    public fun style(name: String, basedOn: Style? = null, block: StyleScope.() -> Unit): Style {
        val styler = generator.cellStyler().let { if (basedOn == null) it else it.usingStyle(basedOn.name) }
        StyleScope(styler).block()
        styler.`as`(name)
        return Style(name)
    }

    /** Adds a sheet, or goes on with the one of this name. The result is for formulas on other sheets. */
    public fun sheet(name: String, block: SheetScope.() -> Unit): WorkbookSheet {
        contract { callsInPlace(block, EXACTLY_ONCE) }
        val sheet = WorkbookSheet(name)
        val generator = generator.sheet(name)
        sheets.getOrPut(generator) { SheetScope(generator, sheet) }.block()
        return sheet
    }
}

/**
 * Puts one or more reports into a workbook of their own.
 */
public fun reports(block: ReportsScope.() -> Unit): ReportGenerator {
    val generator = ReportGenerator.createNewWorkbook()
    ReportsScope(generator).block()
    return generator
}

/**
 * The reports of a workbook.
 *
 * @property generator the Java API, for what this one does not cover
 */
@WorkbookDsl
public class ReportsScope internal constructor(public val generator: ReportGenerator) {

    /** Adds a report on a class with annotations, or on a [JvmRecord]. */
    public inline fun <reified T : Any> report(records: Iterable<T>) {
        generator.applyReport(records, T::class.java)
    }

    /** Adds a report. */
    public fun <T : Any> report(records: Iterable<T>, configuration: ReportConfiguration<T>) {
        generator.applyReport(records, configuration)
    }
}
