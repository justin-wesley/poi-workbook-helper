package com.wesleyhome.poi.kotlin

import com.wesleyhome.poi.api.WorkbookGenerator
import org.apache.poi.ss.usermodel.Cell
import org.apache.poi.ss.usermodel.Sheet
import org.apache.poi.ss.usermodel.Workbook
import org.apache.poi.ss.usermodel.WorkbookFactory
import org.apache.poi.ss.util.CellReference
import org.apache.poi.xssf.usermodel.XSSFSheet
import org.apache.poi.xssf.usermodel.XSSFTable
import java.io.ByteArrayInputStream
import java.io.ByteArrayOutputStream

/** What a reader of the file gets. */
internal fun WorkbookGenerator.reopen(): Workbook = createWorkbook().use(::reopen)

internal fun reopen(workbook: Workbook): Workbook {
    val bytes = ByteArrayOutputStream().also(workbook::write).toByteArray()
    return WorkbookFactory.create(ByteArrayInputStream(bytes))
}

/** The only sheet of a workbook that has this one. */
internal fun sheetWith(block: SheetScope.() -> Unit): XSSFSheet = workbook { sheet("Test", block) }.reopen().getSheetAt(0) as XSSFSheet

/** The cell at this address, or null if the file has none. */
internal operator fun Sheet.get(address: String): Cell? = CellReference(address).let { getRow(it.row)?.getCell(it.col.toInt()) }

/** What Excel calculates for the formula at this address. */
internal fun Sheet.calculate(address: String): Double =
    workbook.creationHelper.createFormulaEvaluator().evaluate(this[address]).numberValue

/** The addresses that have something, with the text or formula in them. */
internal fun Sheet.contents(): Map<String, String> =
    flatten().filter { it.toString().isNotEmpty() }.associate { it.address.formatAsString() to it.toString() }

internal val Sheet.table: XSSFTable get() = (this as XSSFSheet).tables.single()
