@file:OptIn(ExperimentalContracts::class)

package com.wesleyhome.poi.kotlin

import com.wesleyhome.poi.api.Banding
import com.wesleyhome.poi.api.CellNameHelper
import com.wesleyhome.poi.api.PrintSetup
import com.wesleyhome.poi.api.RowGenerator
import com.wesleyhome.poi.api.SheetGenerator
import com.wesleyhome.poi.api.TableStyle
import com.wesleyhome.poi.api.Validation
import com.wesleyhome.poi.api.WorkbookType
import org.apache.poi.ss.SpreadsheetVersion
import java.util.BitSet
import java.util.function.BiConsumer
import java.util.stream.Stream
import kotlin.contracts.ExperimentalContracts
import kotlin.contracts.InvocationKind.EXACTLY_ONCE
import kotlin.contracts.contract

/**
 * A sheet. Every [row] and [table] goes below the last one, wherever cells with an address are.
 *
 * Reports on the same sheet count as well, and so do rows that are added through the [generator] below all others.
 *
 * @property generator the Java API, for what this one does not cover. Its rows and columns count from 0.
 */
@WorkbookDsl
public class SheetScope internal constructor(
    internal val workbook: WorkbookScope,
    public val generator: SheetGenerator,
    internal val sheet: WorkbookSheet,
) {
    /** Where the next block goes, if nothing else has added rows. See [nextRow]. */
    private var rowAfterBlocks = 0

    /** The last row with anything from these blocks, also with cells at an address. */
    private var lastOwnRow = -1
    private val limits = if (generator.workbookType == WorkbookType.EXCEL_BIN) SpreadsheetVersion.EXCEL97 else SpreadsheetVersion.EXCEL2007

    /** The columns that these blocks have taken, by the number of the row. */
    private val takenColumns = HashMap<Int, BitSet>()

    /** Leaves rows free before the next row or table. */
    public fun skipRows(count: Int = 1) {
        val row = nextRow()
        require(count in 0..limits.maxRows - row) { "Cannot skip $count rows" }
        rowAfterBlocks = row + count
    }

    /**
     * Adds a row below the last one.
     *
     * @param from the column of the first cell
     */
    public fun row(from: String = "A", block: RowScope.() -> Unit) {
        contract { callsInPlace(block, EXACTLY_ONCE) }
        val column = columnIndex(from)
        val row = nextRow()
        checkFits(row, column, 1)
        rowAfterBlocks = row + 1
        lastOwnRow = maxOf(lastOwnRow, row)
        RowScope(this, generator.row(row), column, tableEnd = null).block()
    }

    /**
     * Writes a cell at an address such as `F1`, for example next to a table. The next row goes where it would go without it.
     *
     * @throws IllegalStateException if the cell has a value, is one of several merged ones, or is in a table, also a blank one
     */
    public fun cell(address: String, value: Any?, vararg styles: Style, block: CellScope.() -> Unit = {}): CellRef {
        val content = toCellValue(value)
        return at(address).write({ havingValue(content) }, styles, block)
    }

    /** Writes a cell with a formula at an address, see [cell]. */
    public fun formula(address: String, formula: String, vararg styles: Style, block: CellScope.() -> Unit = {}): CellRef =
        at(address).write({ withFormula(formula) }, styles, block)

    private fun at(address: String): CellScope {
        val (row, column) = CellNameHelper.parse(address).let { it.row to it.column }
        // Before this cell hides the last row of a report.
        rowAfterBlocks = nextRow()
        take(row, column, 1)
        return CellScope(this, generator.cell(row, column), inTable = false)
    }

    /** Where the next block goes: below the last one, and below the rows that reports and the Java API have added. */
    private fun nextRow(): Int {
        generator.checkNotWriting("add anything else to sheet '${sheet.name}'")
        val rowBelowAll = generator.rowBelowAll
        return if (rowBelowAll > lastOwnRow + 1) maxOf(rowAfterBlocks, rowBelowAll) else rowAfterBlocks
    }

    /**
     * Adds a table below the last row. The next row goes below the table and its totals. A table without rows gets a blank one,
     * because Excel needs it.
     *
     * [EXCEL_BIN][com.wesleyhome.poi.api.WorkbookType.EXCEL_BIN] has no tables, so only the cells are written there.
     *
     * @param name for formulas such as `SUM(Sales[Amount])`
     * @param style the colors, or null for the default ones
     * @param from the column of the first cell
     */
    public fun table(name: String? = null, style: TableStyle? = null, from: String = "A", block: TableScope.() -> Unit) {
        contract { callsInPlace(block, EXACTLY_ONCE) }
        val table = TableScope(this, nextRow(), columnIndex(from))
        try {
            table.block()
            table.end(style, name)
        } finally {
            table.close()
            rowAfterBlocks = table.nextRow
        }
    }

    /**
     * Adds a row for each item, without keeping these rows in memory. For very large sheets. In an
     * [EXCEL_STREAM][WorkbookType.EXCEL_STREAM] workbook, the memory does not grow with the number of rows, except for links and
     * merged cells, which POI keeps. The other types can use this as well, but POI keeps their whole workbook in memory.
     *
     * ```
     * workbook(WorkbookType.EXCEL_STREAM) {
     *     sheet("Orders") {
     *         row { cells("Name", "Amount") }
     *         streamRows(orders) { order -> cell(order.name); cell(order.amount) { currency() } }
     *     }
     * }.writeTo(file)
     * ```
     *
     * **The [block] does not run now**, but each time that a workbook is created, by `createWorkbook()` or `writeTo(...)`. The items are
     * read then too, so what they come from must still be open. An exception of the block or the items passes through these functions.
     *
     * The block can only write its own row, and cannot define styles. What the items come from cannot change the workbook at all.
     * Nothing can come below these rows. A cell at an address must be above them. For rows in a table, use [TableScope.streamRows].
     *
     * Creating the workbook fails with an [IllegalArgumentException] if there are more items than rows left on the sheet, and with an
     * [IllegalStateException] if the items return the same iterator, or an iterator of the same stream, as for an earlier workbook.
     * Other sources that can be read only once are not noticed: a second workbook would then have none of these rows.
     *
     * @param items must start from the beginning for each workbook
     * @param from the column of the first cell
     * @throws IllegalStateException if there is a cell below already, or the sheet has streamed rows
     */
    public fun <T> streamRows(items: Iterable<T>, from: String = "A", block: RowScope.(T) -> Unit) {
        generator.streamRows(items, rowWriter(from, block))
    }

    /** Adds a row for each item of a sequence, such as the lines of a file, see the function for an [Iterable]. */
    public fun <T> streamRows(items: Sequence<T>, from: String = "A", block: RowScope.(T) -> Unit) {
        streamRows(items.asIterable(), from, block)
    }

    /**
     * Adds a row for each item of a stream that has to be closed, such as the result of a database query, as [streamRows] does.
     *
     * ```
     * streamRowsFrom({ repository.streamAll() }) { order -> cell(order.name) }
     * ```
     *
     * @param streams is asked for a new stream each time that a workbook is created. It must open the source itself, as
     * `{ Files.lines(file) }` does. With `reader::lines` of a reader that is open already, a second workbook would have none of these
     * rows. The stream is closed after its last item, and also if anything fails.
     * @param from the column of the first cell
     * @throws IllegalStateException if there is a cell below already, or the sheet has streamed rows
     */
    public fun <T> streamRowsFrom(streams: () -> Stream<out T>, from: String = "A", block: RowScope.(T) -> Unit) {
        generator.streamRowsFrom(streams, rowWriter(from, block))
    }

    private fun <T> rowWriter(from: String, block: RowScope.(T) -> Unit): BiConsumer<RowGenerator, T> {
        val column = columnIndex(from)
        return writerOf(nextRow()) { item -> RowScope(this@SheetScope, this, column, tableEnd = null).block(item) }
    }

    /** Prepares the sheet for streamed rows from this one on. */
    internal fun <T> writerOf(firstRow: Int, write: RowGenerator.(T) -> Unit): BiConsumer<RowGenerator, T> {
        val rowBelowAll = generator.rowBelowAll
        check(rowBelowAll <= firstRow) {
            "Row $rowBelowAll of sheet '${sheet.name}' has a cell already, but the rows from ${firstRow + 1} on would be streamed. Write that cell in the block of its row"
        }
        // The Java API streams right below the last row that it has.
        if (rowBelowAll < firstRow) generator.row(firstRow - 1)
        // So that nothing goes above the streamed rows by itself, wherever those of the last workbook ended.
        rowAfterBlocks = firstRow
        return BiConsumer { row, item ->
            workbook.inSheet(this) {
                try {
                    row.write(item)
                } finally {
                    // Nothing of these rows can stay in memory.
                    takenColumns.remove(row.rowNum())
                }
            }
        }
    }

    /** Keeps rows at the top and columns on the left in view while the others scroll. It replaces an earlier call. */
    public fun freeze(rows: Int = 0, columns: Int = 0) {
        generator.withFrozenRows(rows).withFrozenColumns(columns)
    }

    /**
     * Makes these columns as wide as their longest content. Without any, it does so for all columns with a value, except those
     * with a [width][CellScope.width].
     */
    public fun autosize(vararg columns: String) {
        if (columns.isEmpty()) generator.autosize() else generator.autosize(*columns.map(::columnIndex).toIntArray())
    }

    /** Hides columns such as `D`. */
    public fun hide(vararg columns: String) {
        columns.map(::columnIndex).forEach(generator::hide)
    }

    /** Colors the rows or columns of a range such as `A1:D20` in turn. A table has colors of its own. */
    public fun banding(range: String, banding: Banding) {
        generator.withBanding(range, banding)
    }

    /** Restricts what a user can enter in a range such as `B2:B100`. */
    public fun validation(range: String, validation: Validation) {
        generator.withValidation(range, validation)
    }

    /** Sets how Excel prints the sheet. It replaces an earlier setup. */
    public fun print(landscape: Boolean = false, block: PrintScope.() -> Unit = {}) {
        val print = PrintScope(if (landscape) PrintSetup.landscape() else PrintSetup.portrait())
        print.block()
        generator.withPrintSetup(print.setup)
    }

    /** Returns a reference to this sheet such as `'Year 2026'!B2:B9`, for formulas on other sheets. */
    public fun ref(range: String): String = sheet.ref(range)

    /** The address as a formula in the sheet whose block is running needs it. */
    internal fun fromCurrentSheet(address: String): String = if (workbook.currentSheet === this) address else ref(address)

    private fun columnIndex(letters: String): Int = com.wesleyhome.poi.kotlin.columnIndex(letters).also { checkFits(0, it, 1) }

    private fun checkFits(row: Int, column: Int, width: Int) {
        require(row < limits.maxRows && width <= limits.maxColumns - column) {
            "${addressOf(row, if (row < limits.maxRows) maxOf(column, limits.maxColumns) else column)} is outside the sheet, which ends at ${addressOf(limits.lastRowIndex, limits.lastColumnIndex)}"
        }
    }

    internal fun columnsFrom(column: Int) = limits.maxColumns - column

    /** Fails if one of the cells was written before, or is outside the sheet. */
    internal fun take(row: Int, column: Int, width: Int) {
        checkFits(row, column, width)
        generator.checkAboveStreamedRows(row)
        lastOwnRow = maxOf(lastOwnRow, row)
        val columns = takenColumns.getOrPut(row, ::BitSet)
        for (taken in column until column + width) {
            check(!columns[taken] && !generator.isTaken(row, taken)) { taken(row, taken) }
        }
        columns.set(column, column + width)
    }

    /** Takes cells that cannot be merged with others, because they are in a table or go under merged cells. */
    internal fun takeUnmerged(row: Int, column: Int, width: Int) {
        checkFits(row, column, width)
        for (merged in column until column + width) {
            check(!generator.startsMergedCells(row, merged)) { taken(row, merged) }
        }
        take(row, column, width)
    }

    internal fun taken(row: Int, column: Int) =
        "${addressOf(row, column)} on sheet '${sheet.name}' is taken already. Use skipRows or another address"
}
