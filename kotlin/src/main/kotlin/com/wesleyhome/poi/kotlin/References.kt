package com.wesleyhome.poi.kotlin

import org.apache.poi.ss.formula.SheetNameFormatter
import org.apache.poi.ss.util.CellAddress
import org.apache.poi.ss.util.WorkbookUtil

/** A named style of a workbook. */
public class Style internal constructor(public val name: String)

/** A sheet of a workbook, for formulas on other sheets. */
public class WorkbookSheet internal constructor(public val name: String) {
    /** Returns a reference such as `'Year 2026'!B2:B9`, with quotes if the name of the sheet needs them. */
    public fun ref(range: String): String = SheetNameFormatter.format(WorkbookUtil.createSafeSheetName(name)) + "!" + range

    /** Returns a reference to a cell of this sheet. */
    public fun ref(cell: CellRef): String = ref(cell.toString())
}

/**
 * Where a cell is, for formulas: as a text, it is an address such as `B5`.
 *
 * @property row the number that Excel shows, so the first row is 1
 * @property column the letters that Excel shows
 */
@ConsistentCopyVisibility
public data class CellRef internal constructor(val row: Int, val column: String) {
    internal constructor(address: CellAddress) : this(address.row + 1, address.formatAsString().trimEnd { it.isDigit() })

    /** The address with dollar signs, such as `$B$5`, which stays the same when Excel copies the formula. */
    public val absolute: String get() = "$$column$$row"

    override fun toString(): String = "$column$row"
}
