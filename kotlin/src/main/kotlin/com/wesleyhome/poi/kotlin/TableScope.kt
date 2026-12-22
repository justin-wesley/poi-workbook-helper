@file:OptIn(ExperimentalContracts::class)

package com.wesleyhome.poi.kotlin

import com.wesleyhome.poi.api.TableConfiguration
import com.wesleyhome.poi.api.TableTotals
import com.wesleyhome.poi.api.TotalsRowFunction
import kotlin.contracts.ExperimentalContracts
import kotlin.contracts.InvocationKind.EXACTLY_ONCE
import kotlin.contracts.contract

/** A table: the header, then the rows, and what its totals row shows. */
@WorkbookDsl
public class TableScope internal constructor(private val sheet: SheetScope, private val firstRow: Int, private val firstColumn: Int) {
    private var headers: List<String> = emptyList()
    private var nextRow = firstRow
    internal var totals: TableTotals = TableTotals.NONE
        private set

    /**
     * Writes the header, which comes first.
     *
     * @throws IllegalArgumentException if there are no texts, or two that are the same to Excel, which ignores case
     */
    public fun header(vararg headers: String, styles: List<Style> = emptyList(), block: CellScope.() -> Unit = {}) {
        check(this.headers.isEmpty()) { "The table already has a header" }
        require(headers.isNotEmpty()) { "The header needs a text for each column" }
        headers.forEachIndexed { index, header ->
            require(headers.take(index).none { it.equals(header, ignoreCase = true) }) { "The table already has a column '$header'" }
        }
        this.headers = headers.asList()
        addRow().cells(this.headers, styles, block)
    }

    /**
     * Adds a row.
     *
     * @throws IllegalStateException if there is no header yet
     */
    public fun row(block: RowScope.() -> Unit) {
        contract { callsInPlace(block, EXACTLY_ONCE) }
        checkHeader()
        addRow().block()
    }

    /**
     * Adds a totals row below the table.
     *
     * @param label a text for the first column
     */
    public fun totals(label: String? = null, block: TotalsScope.() -> Unit = {}) {
        checkHeader()
        check(totals == TableTotals.NONE) { "The table already has totals" }
        val scope = TotalsScope(headers, if (label == null) TableTotals.NONE else TableTotals.labeled(label))
        scope.block()
        require(scope.totals != TableTotals.NONE) { "The totals need a label or a function for a column" }
        totals = scope.totals
    }

    private fun checkHeader() {
        check(headers.isNotEmpty()) { "The table needs its header first" }
    }

    private fun addRow(): RowScope {
        val row = nextRow++
        sheet.take(row, firstColumn, headers.size)
        return RowScope(sheet, sheet.generator.row(row), firstColumn, tableEnd = firstColumn + headers.size)
    }

    /** Ends the table, and returns the row below it. */
    internal fun end(configuration: TableConfiguration): Int {
        checkHeader()
        if (nextRow == firstRow + 1) addRow()
        val hasTotals = configuration.totals != TableTotals.NONE
        if (hasTotals) sheet.take(nextRow, firstColumn, headers.size)
        sheet.generator.cell(firstRow, firstColumn).startTable()
        sheet.generator.cell(nextRow - 1, firstColumn + headers.size - 1).endTable(configuration)
        return if (hasTotals) nextRow + 1 else nextRow
    }
}

/** What the totals row of a table shows below its columns, which are given by their header. */
@WorkbookDsl
public class TotalsScope internal constructor(private val headers: List<String>, internal var totals: TableTotals) {

    /** The sum of a column. */
    public fun sum(header: String): Unit = total(header, TotalsRowFunction.SUM)

    /** The mean of a column. */
    public fun average(header: String): Unit = total(header, TotalsRowFunction.AVERAGE)

    /** The smallest number of a column. */
    public fun min(header: String): Unit = total(header, TotalsRowFunction.MIN)

    /** The largest number of a column. */
    public fun max(header: String): Unit = total(header, TotalsRowFunction.MAX)

    /** How many cells of a column are not blank. */
    public fun count(header: String): Unit = total(header, TotalsRowFunction.COUNT)

    /** Any function for a column. */
    public fun total(header: String, function: TotalsRowFunction) {
        checkColumn(header)
        require(function != TotalsRowFunction.NONE) { "Leave out '$header' if it has no total" }
        totals = totals.with(header, function)
    }

    /** A formula of your own, such as `MAX([Amount])`. */
    public fun formula(header: String, formula: String) {
        checkColumn(header)
        totals = totals.withFormula(header, formula)
    }

    /** A text below a column. */
    public fun label(header: String, text: String) {
        checkColumn(header)
        totals = totals.withLabel(header, text)
    }

    private fun checkColumn(header: String) {
        require(headers.any { it.equals(header, ignoreCase = true) }) { "The table has no column '$header', only ${headers.joinToString()}" }
    }
}
