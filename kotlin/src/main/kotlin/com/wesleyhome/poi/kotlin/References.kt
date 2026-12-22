package com.wesleyhome.poi.kotlin

import org.apache.poi.ss.formula.SheetNameFormatter
import org.apache.poi.ss.util.CellReference
import org.apache.poi.ss.util.WorkbookUtil

/** A named style of a workbook, from [WorkbookScope.style]. */
public class Style internal constructor(public val name: String, internal val workbook: WorkbookScope) {
    override fun toString(): String = name
}

/** A sheet of a workbook, for formulas on other sheets. If the sheet gets another name later, references keep the old one. */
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
 * Where a cell is. Put it into the text of a formula, as in `formula("$price*2")`: that gives `B5` in the block of its
 * own sheet, and `Costs!B5` everywhere else. So build the text where the formula goes, not in the block of another sheet, and
 * after the sheet has its final name.
 *
 * @property row the number that Excel shows
 * @property column the letters that Excel shows
 */
public class CellRef internal constructor(internal val sheet: SheetScope, public val row: Int, public val column: String) {

    /** The address with dollar signs, such as `$B$5`. Excel does not change it when a user copies the formula. */
    public val absolute: String get() = sheet.fromCurrentSheet("$$column$$row")

    /** The address for a formula in the sheet whose block is running, with the name of its own sheet if that is another one. */
    override fun toString(): String = sheet.fromCurrentSheet("$column$row")

    /**
     * The cells from this one to the other, as in `formula("SUM(${first..last})")`.
     *
     * @throws IllegalArgumentException if they are on different sheets
     */
    public operator fun rangeTo(last: CellRef): CellRange = CellRange(this, last)
}

/**
 * The cells between two corners, from [CellRef.rangeTo]. Its text is `B5:B9` in the block of its own sheet, and
 * `Costs!B5:B9` everywhere else. That works in formulas, and for ranges of the sheet and lists of a validation as well.
 */
public class CellRange internal constructor(public val first: CellRef, public val last: CellRef) {
    init {
        require(first.sheet === last.sheet) { "A range cannot go from sheet '${first.sheet.sheet}' to sheet '${last.sheet.sheet}'" }
    }

    /** The range with dollar signs, such as `$B$5:$B$9`. A validation needs them, or the range moves from cell to cell. */
    public val absolute: String get() = first.absolute + ":$${last.column}$${last.row}"

    /** The range for a formula in the sheet whose block is running, with the name of its own sheet if that is another one. */
    override fun toString(): String = "$first:${last.column}${last.row}"
}

private val COLUMN = Regex("[A-Za-z]{1,3}")

/** The number of a column with these letters, counted from 0. */
internal fun columnIndex(letters: String): Int {
    require(COLUMN.matches(letters)) { "'$letters' is not a column such as B" }
    return CellReference.convertColStringToIndex(letters)
}

/** The address of a cell whose row and column count from 0. */
internal fun addressOf(row: Int, column: Int): String = CellReference.convertNumToColString(column) + (row + 1)
