package com.wesleyhome.poi.kotlin

import org.apache.poi.ss.formula.SheetNameFormatter
import org.apache.poi.ss.util.CellReference
import org.apache.poi.ss.util.WorkbookUtil

/** A named style of a workbook, from [WorkbookScope.style]. */
public class Style internal constructor(public val name: String, internal val workbook: WorkbookScope) {
    override fun toString(): String = name
}

/** A sheet of a workbook, for formulas on other sheets. */
public class WorkbookSheet internal constructor(public val name: String) {

    /**
     * Returns a reference such as `'Year 2026'!B2:B9`, with quotes if the name of the sheet needs them. A [CellRef] needs no
     * call, because its text has the sheet already.
     */
    public fun ref(range: String): String {
        require('!' !in range) { "$range names a sheet already" }
        return SheetNameFormatter.format(WorkbookUtil.createSafeSheetName(name)) + "!" + range
    }

    override fun toString(): String = name
}

/**
 * Where a cell is. Put it into the text of a formula, as in `formula("SUM($first:$last)")`: that gives `B5` in the block of its
 * own sheet, and `Costs!B5` everywhere else. So build the text where the formula goes, not in the block of another sheet.
 *
 * @property row the number that Excel shows
 * @property column the letters that Excel shows
 */
public class CellRef internal constructor(private val sheet: SheetScope, public val row: Int, public val column: String) {

    /** The address with dollar signs, such as `$B$5`. Excel does not change it when a user copies the formula. */
    public val absolute: String get() = sheet.fromCurrentSheet("$$column$$row")

    /** The address for a formula in the sheet whose block is running, with the name of its own sheet if that is another one. */
    override fun toString(): String = sheet.fromCurrentSheet("$column$row")
}

private val COLUMN = Regex("[A-Za-z]{1,3}")

/** The number of a column with these letters, counted from 0. */
internal fun columnIndex(letters: String): Int {
    require(COLUMN.matches(letters)) { "'$letters' is not a column such as B" }
    return CellReference.convertColStringToIndex(letters)
}

/** The address of a cell whose row and column count from 0. */
internal fun addressOf(row: Int, column: Int): String = CellReference.convertNumToColString(column) + (row + 1)
