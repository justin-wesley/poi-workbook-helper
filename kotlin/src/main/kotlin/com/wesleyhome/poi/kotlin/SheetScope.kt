@file:OptIn(ExperimentalContracts::class)

package com.wesleyhome.poi.kotlin

import com.wesleyhome.poi.api.Banding
import com.wesleyhome.poi.api.CellGenerator
import com.wesleyhome.poi.api.DefaultTableConfiguration
import com.wesleyhome.poi.api.PrintSetup
import com.wesleyhome.poi.api.RowGenerator
import com.wesleyhome.poi.api.SheetGenerator
import com.wesleyhome.poi.api.TableStyle
import com.wesleyhome.poi.api.TableTotals
import com.wesleyhome.poi.api.TotalsRowFunction
import com.wesleyhome.poi.api.Validation
import org.apache.poi.ss.usermodel.PaperSize
import org.apache.poi.ss.util.CellReference
import kotlin.contracts.ExperimentalContracts
import kotlin.contracts.InvocationKind.EXACTLY_ONCE
import kotlin.contracts.contract

/**
 * A sheet. Every [row] and [table] goes below the last one, wherever other cells are.
 *
 * @property generator the Java API, for what this one does not cover. Its rows and columns count from 0.
 */
@WorkbookDsl
public class SheetScope internal constructor(public val generator: SheetGenerator, private val sheet: WorkbookSheet) {
    private var nextRow = 0

    /** Leaves rows free before the next row or table. */
    public fun skipRows(count: Int = 1) {
        require(count >= 0) { "Cannot skip $count rows" }
        nextRow += count
    }

    /** Adds a row below the last one, from the given column on. */
    public fun row(from: String = "A", block: RowScope.() -> Unit) {
        contract { callsInPlace(block, EXACTLY_ONCE) }
        RowScope(generator.row(nextRow++), from).block()
    }

    /** Writes a cell at an address such as `F1`. The next row stays where it was. */
    public fun cell(address: String, value: Any?, vararg styles: Style, block: CellScope.() -> Unit = {}): CellRef =
        generator.cell(address).havingValue(value).finish(styles, block)

    /** Adds a table below the last row, from the given column on. The next row goes below the table and its totals. */
    public fun table(name: String? = null, style: TableStyle? = null, from: String = "A", block: TableScope.() -> Unit) {
        contract { callsInPlace(block, EXACTLY_ONCE) }
        val table = TableScope(generator, nextRow, from)
        table.block()
        nextRow = table.end(DefaultTableConfiguration(style, table.totals, name))
    }

    /** Keeps rows at the top and columns on the left in view while the others scroll. */
    public fun freeze(rows: Int = 0, columns: Int = 0) {
        generator.withFrozenRows(rows).withFrozenColumns(columns)
    }

    /** Makes these columns, or all that have a value, as wide as their longest content. */
    public fun autosize(vararg columns: String) {
        if (columns.isEmpty()) generator.autosize() else generator.autosize(*columns.map(CellReference::convertColStringToIndex).toIntArray())
    }

    /** Hides columns such as `D`. */
    public fun hide(vararg columns: String) {
        columns.forEach { generator.hide(CellReference.convertColStringToIndex(it)) }
    }

    /** Colors the rows or columns of a range in turn. */
    public fun banding(range: String, banding: Banding) {
        generator.withBanding(range, banding)
    }

    /** Restricts what a user can enter in a range such as `B2:B100`. */
    public fun validation(range: String, validation: Validation) {
        generator.withValidation(range, validation)
    }

    /** Sets how Excel prints the sheet. */
    public fun print(landscape: Boolean = false, block: PrintScope.() -> Unit = {}) {
        val print = PrintScope(if (landscape) PrintSetup.landscape() else PrintSetup.portrait())
        print.block()
        generator.withPrintSetup(print.setup)
    }

    /** Returns a reference to cells of this sheet for formulas on other sheets. */
    public fun ref(range: String): String = sheet.ref(range)
}

/**
 * A row. Every cell goes after the last one.
 *
 * @property generator the Java API, for what this one does not cover. Its columns count from 0.
 */
@WorkbookDsl
public class RowScope internal constructor(public val generator: RowGenerator, from: String) {
    private var nextColumn = CellReference.convertColStringToIndex(from)

    /** The number that Excel shows, for formulas such as `"B$number*C$number"`. */
    public val number: Int get() = generator.rowNum() + 1

    /** Sets the height in points. */
    public fun height(points: Number) {
        generator.height(points.toFloat())
    }

    /** Leaves cells free before the next one. */
    public fun skip(count: Int = 1) {
        require(count >= 0) { "Cannot skip $count cells" }
        nextColumn += count
    }

    /** Adds a cell with a value, or a blank one for null. The last of the [styles] counts most, and [block] more than all of them. */
    public fun cell(value: Any?, vararg styles: Style, block: CellScope.() -> Unit = {}): CellRef =
        next { havingValue(value) }.finish(styles) { block().also { this@RowScope.nextColumn += span - 1 } }

    /** Adds a cell with a formula, with or without an equals sign in front. */
    public fun formula(formula: String, vararg styles: Style, block: CellScope.() -> Unit = {}): CellRef =
        next { withFormula(formula) }.finish(styles) { block().also { this@RowScope.nextColumn += span - 1 } }

    /** Adds a cell for each value, all with the same styles. */
    public fun cells(vararg values: Any?, styles: List<Style> = emptyList(), block: CellScope.() -> Unit = {}) {
        values.forEach { cell(it, *styles.toTypedArray(), block = block) }
    }

    private fun next(content: CellGenerator.() -> Unit): CellGenerator = generator.cell(nextColumn++).apply(content)
}

internal fun CellGenerator.finish(styles: Array<out Style>, block: CellScope.() -> Unit): CellRef {
    if (styles.isNotEmpty()) usingStyles(styles.map(Style::name))
    CellScope(this).block()
    return CellRef(cellAddress())
}

/**
 * A cell and its look.
 *
 * @property generator the Java API, for what this one does not cover
 */
@WorkbookDsl
public class CellScope internal constructor(public val generator: CellGenerator) : StyleScope(generator) {
    internal var span = 1
        private set

    /** Merges this cell with the next ones, so that it covers this many columns. */
    public fun span(columns: Int) {
        require(columns >= 1) { "A cell cannot cover $columns columns" }
        span = columns
        generator.mergeWithNextXCells(columns - 1)
    }

    /** Sets the width of the whole column in characters. */
    public fun width(characters: Number) {
        generator.cellWidth(characters.toFloat())
    }
}

/** A table: the header, then the rows, and what goes into the totals row. */
@WorkbookDsl
public class TableScope internal constructor(private val generator: SheetGenerator, private val firstRow: Int, private val from: String) {
    private var nextRow = firstRow
    private var width = 0
    internal var totals: TableTotals = TableTotals.NONE
        private set

    /** Writes the header, which must come first and have different texts. */
    public fun header(vararg headers: String, styles: List<Style> = emptyList(), block: CellScope.() -> Unit = {}) {
        check(nextRow == firstRow) { "The header must come first in a table, and only once" }
        width = headers.size
        RowScope(generator.row(nextRow++), from).cells(*headers, styles = styles, block = block)
    }

    /** Adds a row. */
    public fun row(block: RowScope.() -> Unit) {
        contract { callsInPlace(block, EXACTLY_ONCE) }
        check(nextRow > firstRow) { "A table needs a header before its rows" }
        RowScope(generator.row(nextRow++), from).block()
    }

    /** Adds a totals row below the table. */
    public fun totals(label: String? = null, block: TotalsScope.() -> Unit) {
        val scope = TotalsScope(if (label == null) TableTotals.NONE else TableTotals.labeled(label))
        scope.block()
        totals = scope.totals
    }

    /** Ends the table, and returns the row below it. */
    internal fun end(configuration: DefaultTableConfiguration): Int {
        check(width > 0) { "A table needs a header" }
        val column = CellReference.convertColStringToIndex(from)
        generator.cell(firstRow, column).startTable()
        generator.cell(nextRow - 1, column + width - 1).endTable(configuration)
        return if (configuration.totals == TableTotals.NONE) nextRow else nextRow + 1
    }
}

/** What the totals row of a table shows below its columns, which are given by their header. */
@WorkbookDsl
public class TotalsScope internal constructor(internal var totals: TableTotals) {
    /** The sum of a column. */
    public fun sum(header: String): Unit = total(header, TotalsRowFunction.SUM)

    /** The mean of a column. */
    public fun average(header: String): Unit = total(header, TotalsRowFunction.AVERAGE)

    /** Any function for a column. */
    public fun total(header: String, function: TotalsRowFunction) {
        totals = totals.with(header, function)
    }

    /** A formula of your own, such as `MAX([Amount])`. */
    public fun formula(header: String, formula: String) {
        totals = totals.withFormula(header, formula)
    }
}

/** How Excel prints a sheet. */
@WorkbookDsl
public class PrintScope internal constructor(internal var setup: PrintSetup) {
    /** Sets the size of the paper. */
    public fun paper(size: PaperSize) {
        setup = setup.withPaperSize(size)
    }

    /** Makes the print smaller if the columns would not fit on one page. */
    public fun fitToWidth() {
        setup = setup.fitToWidth()
    }

    /** Prints these rows at the top of every page, by the numbers that Excel shows. */
    public fun repeatRows(rows: IntRange) {
        setup = setup.withRepeatedRows("${rows.first}:${rows.last}")
    }

    /** Prints only this range. */
    public fun area(range: String) {
        setup = setup.withPrintArea(range)
    }

    /** Prints texts at the bottom of every page, in which `&P` is the number of the page and `&N` that of all pages. */
    public fun footer(left: String? = null, center: String? = null, right: String? = null) {
        setup = setup.withFooter(left, center, right)
    }
}
