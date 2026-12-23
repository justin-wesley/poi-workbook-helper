package com.wesleyhome.poi.kotlin

import com.wesleyhome.poi.api.CellGenerator
import com.wesleyhome.poi.api.SheetGenerator
import com.wesleyhome.poi.api.WorkbookGenerator
import com.wesleyhome.poi.api.internal.DefaultCellGenerator
import com.wesleyhome.poi.api.internal.DefaultSheetGenerator
import com.wesleyhome.poi.api.internal.DefaultWorkbookGenerator
import com.wesleyhome.poi.api.internal.TableHeaderRules

// All that this module uses of the internal package of the core. Both are always released together.

internal fun WorkbookGenerator.hasStyle(name: String): Boolean = (this as DefaultWorkbookGenerator).hasStyle(name)

/** The index of the row below all others, whoever added them. */
internal val SheetGenerator.rowBelowAll: Int get() = (this as DefaultSheetGenerator).nextRowNum()

/** Whether the cell has a value, is under merged ones that start on its left, or is in a table, whoever added them. */
internal fun SheetGenerator.isTaken(row: Int, column: Int): Boolean = (this as DefaultSheetGenerator).isTaken(row, column)

internal fun SheetGenerator.startsMergedCells(row: Int, column: Int): Boolean = (this as DefaultSheetGenerator).startsMergedCells(row, column)

/** How many cells on the right of this one are merged with it. */
internal val CellGenerator.mergedCells: Int get() = maxOf((this as DefaultCellGenerator).cellsToMerge, 0)

/** Fails if the row belongs to streamed rows, unless their block is running. */
internal fun SheetGenerator.checkAboveStreamedRows(row: Int): Unit = (this as DefaultSheetGenerator).checkAboveStreamedRows(row)

/** Fails while a workbook is created. [what] completes the message "it cannot ...". */
internal fun SheetGenerator.checkNotWriting(what: String): Unit = (workbook() as DefaultWorkbookGenerator).checkNotWriting(what)

/** Runs an action that starts and ends a table, and leaves none open if it fails. */
internal fun SheetGenerator.withoutOpenTable(action: () -> Unit) {
    val name = (this as DefaultSheetGenerator).givenName()
    (workbook() as DefaultWorkbookGenerator).addRowsOrNone(name) { action() }
}

/** Whether Excel takes both headers for the same. */
internal fun isSameHeader(one: String, other: String): Boolean = TableHeaderRules.toComparable(one) == TableHeaderRules.toComparable(other)
