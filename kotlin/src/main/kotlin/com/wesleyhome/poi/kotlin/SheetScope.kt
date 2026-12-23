@file:OptIn(ExperimentalContracts::class)

package com.wesleyhome.poi.kotlin

import com.wesleyhome.poi.api.Banding
import com.wesleyhome.poi.api.CellNameHelper
import com.wesleyhome.poi.api.PrintSetup
import com.wesleyhome.poi.api.SheetGenerator
import com.wesleyhome.poi.api.TableStyle
import com.wesleyhome.poi.api.Validation
import com.wesleyhome.poi.api.WorkbookType
import org.apache.poi.ss.SpreadsheetVersion
import java.util.BitSet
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
        val rowBelowAll = generator.rowBelowAll
        return if (rowBelowAll > lastOwnRow + 1) maxOf(rowAfterBlocks, rowBelowAll) else rowAfterBlocks
    }

    /**
     * Adds a table below the last row. The next row goes below the table and its totals. A table without rows gets a blank one,
     * because Excel needs it.
     *
     * Only [EXCEL_OPEN][com.wesleyhome.poi.api.WorkbookType.EXCEL_OPEN] has tables. The other types write the cells only.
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
