@file:OptIn(ExperimentalContracts::class)

package com.wesleyhome.poi.kotlin

import com.wesleyhome.poi.api.Banding
import com.wesleyhome.poi.api.DefaultTableConfiguration
import com.wesleyhome.poi.api.PrintSetup
import com.wesleyhome.poi.api.SheetGenerator
import com.wesleyhome.poi.api.TableStyle
import com.wesleyhome.poi.api.Validation
import java.util.BitSet
import kotlin.contracts.ExperimentalContracts
import kotlin.contracts.InvocationKind.EXACTLY_ONCE
import kotlin.contracts.contract

/**
 * A sheet. Every [row] and [table] goes below the last one, wherever other cells are.
 *
 * @property generator the Java API, for what this one does not cover. Its rows and columns count from 0. This one does not know
 * of rows that are added there: use [skipRows] to go on below them.
 */
@WorkbookDsl
public class SheetScope internal constructor(
    internal val workbook: WorkbookScope,
    public val generator: SheetGenerator,
    internal val sheet: WorkbookSheet,
) {
    private var nextRow = 0

    /** The columns that are taken, by the number of the row. */
    private val taken = HashMap<Int, BitSet>()

    /** Leaves rows free before the next row or table. */
    public fun skipRows(count: Int = 1) {
        require(count >= 0) { "Cannot skip $count rows" }
        nextRow += count
    }

    /**
     * Adds a row below the last one.
     *
     * @param from the column of the first cell
     */
    public fun row(from: String = "A", block: RowScope.() -> Unit) {
        contract { callsInPlace(block, EXACTLY_ONCE) }
        val column = columnIndex(from)
        RowScope(this, generator.row(nextRow++), column, tableEnd = null).block()
    }

    /**
     * Writes a cell at an address such as `F1`, for example next to a table. The next row goes where it would go without it.
     *
     * @throws IllegalStateException if there is something already
     */
    public fun cell(address: String, value: Any?, vararg styles: Style, block: CellScope.() -> Unit = {}): CellRef {
        val content = toCellValue(value)
        return at(address).write({ havingValue(content) }, styles, block)
    }

    /** Writes a cell with a formula at an address, see [cell]. */
    public fun formula(address: String, formula: String, vararg styles: Style, block: CellScope.() -> Unit = {}): CellRef =
        at(address).write({ withFormula(formula) }, styles, block)

    private fun at(address: String): CellScope {
        val generator = generator.cell(address)
        take(generator.rowNum(), generator.columnNum(), 1)
        return CellScope(this, generator, inTable = false)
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
        val table = TableScope(this, nextRow, columnIndex(from))
        table.block()
        nextRow = table.end(DefaultTableConfiguration(style, table.totals, name))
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

    /** Fails if one of the cells was written before. */
    internal fun take(row: Int, column: Int, width: Int) {
        val columns = taken.getOrPut(row, ::BitSet)
        val occupied = columns.nextSetBit(column)
        check(occupied < 0 || occupied >= column + width) {
            "${addressOf(row, occupied)} on sheet '${sheet.name}' is taken already. Use skipRows or another address"
        }
        columns.set(column, column + width)
    }
}
