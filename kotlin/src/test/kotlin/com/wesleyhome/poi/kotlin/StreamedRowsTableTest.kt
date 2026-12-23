package com.wesleyhome.poi.kotlin

import com.wesleyhome.poi.api.TableStyle
import com.wesleyhome.poi.api.WorkbookType
import org.apache.poi.ss.usermodel.Sheet
import org.apache.poi.xssf.usermodel.XSSFSheet
import org.assertj.core.api.Assertions.assertThat
import org.assertj.core.api.Assertions.assertThatExceptionOfType
import org.assertj.core.api.Assertions.assertThatIllegalArgumentException
import org.assertj.core.api.Assertions.assertThatIllegalStateException
import org.junit.jupiter.api.Test
import org.junit.jupiter.params.ParameterizedTest
import org.junit.jupiter.params.provider.EnumSource

/** Tables whose rows are written only while the workbook is created. */
class StreamedRowsTableTest {
    private data class Order(val name: String, val amount: Int)

    enum class Way { ITEMS, SEQUENCE, STREAM }

    private fun Sheet.tables() = (this as? XSSFSheet)?.tables?.map { it.ctTable.xmlText() }.orEmpty()

    private fun TableScope.streamOrders(way: Way, orders: List<Order>, block: RowScope.(Order) -> Unit) = when (way) {
        Way.ITEMS -> streamRows(orders, block)
        Way.SEQUENCE -> streamRows(orders.asSequence(), block)
        Way.STREAM -> streamRowsFrom(orders::stream, block)
    }

    @ParameterizedTest
    @EnumSource(WorkbookType::class)
    fun `are the same as with normal rows`(type: WorkbookType) {
        val either = listOf(true, false)
        for (way in Way.entries) for (empty in either) for (rowBefore in either) for (withTotals in either) {
            assertSame(type, way, empty, rowBefore, withTotals)
        }
    }

    private fun assertSame(type: WorkbookType, way: Way, empty: Boolean, rowBefore: Boolean, withTotals: Boolean) {
        val orders = if (empty) emptyList() else List(150) { Order("Order $it", it) }
        fun written(streamed: Boolean) = workbook(type) {
            val bold = style("bold") { bold() }
            sheet("Orders") {
                row { cell("All orders") }
                skipRows()
                table("Orders", TableStyle.TABLE_STYLE_MEDIUM_2, from = "B") {
                    header("Name", "Amount", "Doubled")
                    val write: RowScope.(Order) -> Unit = {
                        cell(it.name, bold)
                        val amount = cell(it.amount) { currency() }
                        formula(if (type == WorkbookType.EXCEL_BIN) "$amount*2" else "[@Amount]*2")
                    }
                    if (rowBefore) row { write(Order("First", 1)) }
                    if (streamed) streamOrders(way, orders, write) else orders.forEach { row { write(it) } }
                    if (withTotals) totals("Total") { sum("Amount"); max("Doubled") }
                }
            }
        }

        val expected = written(streamed = false).reopen().getSheet("Orders")
        val streamed = written(streamed = true)
        repeat(2) {
            val sheet = streamed.reopen().getSheet("Orders")
            assertThat(sheet.contents()).isEqualTo(expected.contents())
            assertThat(sheet.tables()).isEqualTo(expected.tables()).hasSize(if (type == WorkbookType.EXCEL_BIN) 0 else 1)
        }
    }

    private fun table(block: TableScope.() -> Unit) = sheetWith { table("Items") { block() } }

    @Test
    fun `need a header and come last`() {
        assertThatIllegalStateException().isThrownBy { table { streamRows(listOf(1)) { cell(it) } } }.withMessage("The table needs its header first")

        val last = "The table has streamed rows already. No other row can come after them, so write all items in one call"
        assertThatIllegalStateException().isThrownBy { table { header("a"); streamRows(listOf(1)) { cell(it) }; row { cell(1) } } }.withMessage(last)
        assertThatIllegalStateException().isThrownBy { table { header("a"); streamRows(listOf(1)) { cell(it) }; streamRows(listOf(1)) { cell(it) } } }
            .withMessage(last)

        for (below in listOf<SheetScope.() -> Unit>({ row { cell(1) } }, { table { header("b") } }, { streamRows(listOf(1)) { cell(it) } }, { cell("H3", 1) })) {
            assertThatIllegalStateException().isThrownBy { sheetWith { table { header("a"); streamRows(listOf(1)) { cell(it) } }; below() } }
                .withMessageContaining("sheet 'Test'")
        }
    }

    @Test
    fun `leave room for cells beside the header only`() {
        val sheet = sheetWith { cell("H1", "before"); table { header("a"); streamRows(listOf(1, 2)) { cell(it) } }; cell("I1", "after") }
        assertThat(sheet.contents()).isEqualTo(mapOf("H1" to "before", "I1" to "after", "A1" to "a", "A2" to "1.0", "A3" to "2.0"))

        assertThatIllegalStateException().isThrownBy { sheetWith { table { header("a"); streamRows(listOf(1)) { cell(it) }; this@sheetWith.cell("H2", 1) } } }
            .withMessageStartingWith("Row 2 of sheet 'Test' has a cell already")
    }

    @Test
    fun `cannot have cells outside the table or merged ones`() {
        assertThatIllegalStateException().isThrownBy { table { header("a"); streamRows(listOf(1)) { cell(it); cell(it) } } }
            .withMessage("B2 is outside the table, which has fewer headers")
        assertThatIllegalStateException().isThrownBy { table { header("a", "b"); streamRows(listOf(1)) { cell(it) { span(2) } } } }
            .withMessage("A table cannot have merged cells")
    }

    @Test
    fun `leave no table behind if it fails`() {
        workbook {
            sheet("Test") {
                assertThatIllegalArgumentException().isThrownBy { table("not a name") { header("a"); streamRows(listOf(1)) { cell(it) } } }
                assertThatExceptionOfType(NoSuchElementException::class.java).isThrownBy {
                    table { header("b"); streamRows(listOf(1)) { cell(it) }; throw NoSuchElementException() }
                }
                table("Items") { header("c"); streamRows(listOf(1)) { cell(it) } }
            }
        }.reopen().getSheet("Test").let { sheet ->
            assertThat(sheet.contents()).isEqualTo(mapOf("A1" to "a", "A2" to "b", "A3" to "c", "A4" to "1.0"))
            assertThat(sheet.tables()).hasSize(1).first().asString().contains("A3:A4")
        }
    }
}
