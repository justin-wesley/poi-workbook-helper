@file:OptIn(ExperimentalContracts::class)

package com.wesleyhome.poi.kotlin

import com.wesleyhome.poi.api.DefaultTableConfiguration
import com.wesleyhome.poi.api.TableStyle
import com.wesleyhome.poi.api.TableTotals
import com.wesleyhome.poi.api.TotalsRowFunction
import kotlin.contracts.ExperimentalContracts
import kotlin.contracts.InvocationKind.EXACTLY_ONCE
import kotlin.contracts.contract

/** A table: the header, then the rows, and what its totals row shows. */
@WorkbookDsl
public class TableScope internal constructor(private val sheet: SheetScope, private val firstRow: Int, private val firstColumn: Int) {
    private var headers: List<String> = emptyList()
    internal var nextRow = firstRow
        private set
    private var totals: TableTotals = TableTotals.NONE
    private var hasEnded = false

    /**
     * Writes the header, which comes first.
     *
     * @throws IllegalArgumentException if there are no texts, or two that are the same to Excel, which ignores case
     * for example
     */
    public fun header(vararg headers: String, styles: List<Style> = emptyList(), block: CellScope.() -> Unit = {}) {
        checkNotEnded()
        check(this.headers.isEmpty()) { "The table already has a header" }
        require(headers.isNotEmpty()) { "The header needs a text for each column" }
        headers.forEachIndexed { index, header ->
            require(headers.take(index).none { isSameHeader(it, header) }) { "The table already has a column '$header'" }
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
     * @param label a text for the first column. If that one is to have a total, use [label][TotalsScope.label] for another one.
     */
    public fun totals(label: String? = null, block: TotalsScope.() -> Unit = {}) {
        checkHeader()
        check(totals == TableTotals.NONE) { "The table already has totals" }
        val scope = TotalsScope(headers)
        if (label != null) scope.label(headers.first(), label)
        scope.block()
        require(scope.totals != TableTotals.NONE) { "The totals need a label or a function for a column" }
        totals = scope.totals
    }

    internal fun close() {
        hasEnded = true
    }

    private fun checkNotEnded() = check(!hasEnded) { "The table has ended already" }

    private fun checkHeader() {
        checkNotEnded()
        check(headers.isNotEmpty()) { "The table needs its header first" }
    }

    private fun addRow(): RowScope {
        val row = nextRow++
        sheet.takeUnmerged(row, firstColumn, headers.size)
        return RowScope(sheet, sheet.generator.row(row), firstColumn, tableEnd = firstColumn + headers.size)
    }

    internal fun end(style: TableStyle?, name: String?) {
        checkHeader()
        if (nextRow == firstRow + 1) addRow()
        val lastRow = nextRow - 1
        if (totals != TableTotals.NONE) sheet.takeUnmerged(nextRow++, firstColumn, headers.size)
        sheet.generator.withoutOpenTable {
            sheet.generator.cell(firstRow, firstColumn).startTable()
            sheet.generator.cell(lastRow, firstColumn + headers.size - 1).endTable(DefaultTableConfiguration(style, totals, name))
        }
    }
}

/** What the totals row of a table shows below its columns, which are given by their header. */
@WorkbookDsl
public class TotalsScope internal constructor(private val headers: List<String>) {
    internal var totals: TableTotals = TableTotals.NONE
        private set
    private val labeled = HashSet<Int>()
    private val calculated = HashSet<Int>()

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
        addTo(calculated, header, unless = labeled)
        require(function != TotalsRowFunction.NONE) { "Leave out '$header' if it has no total" }
        totals = totals.with(header, function)
    }

    /** A formula of your own, such as `MAX([Amount])`. */
    public fun formula(header: String, formula: String) {
        addTo(calculated, header, unless = labeled)
        totals = totals.withFormula(header, formula)
    }

    /** A text below a column. */
    public fun label(header: String, text: String) {
        addTo(labeled, header, unless = calculated)
        totals = totals.withLabel(header, text)
    }

    private fun addTo(columns: MutableSet<Int>, header: String, unless: Set<Int>) {
        val column = headers.indexOfFirst { isSameHeader(it, header) }
        require(column >= 0) { "The table has no column '$header', only ${headers.joinToString()}" }
        require(column !in unless) { "The column '$header' cannot have both a label and a total. Use label(...) with another column" }
        columns += column
    }
}
