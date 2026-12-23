package com.wesleyhome.poi.kotlin

import com.wesleyhome.poi.api.WorkbookType
import org.assertj.core.api.Assertions.assertThat
import org.assertj.core.api.Assertions.assertThatIllegalArgumentException
import org.assertj.core.api.Assertions.assertThatIllegalStateException
import org.junit.jupiter.api.Test
import org.junit.jupiter.params.ParameterizedTest
import org.junit.jupiter.params.provider.EnumSource

/** Rows whose block runs only while the workbook is created. */
class StreamedRowsTest {
    private data class Order(val name: String, val amount: Int)

    private val orders = listOf(Order("Pen", 2), Order("Book", 9))

    @ParameterizedTest
    @EnumSource(WorkbookType::class)
    fun `rows are written below the others each time`(type: WorkbookType) {
        var calls = 0
        val workbook = workbook(type) {
            val bold = style("bold") { bold() }
            sheet("Test") {
                row { cells("Name", "Amount") }
                skipRows(2)
                streamRows(orders, from = "B") { order ->
                    calls++
                    cell(order.name, bold) { span(2) }
                    val amount = cell(order.amount)
                    formula("$amount*2")
                    skip()
                    cell(number)
                }
            }
        }
        assertThat(calls).isZero()

        repeat(2) {
            assertThat(workbook.reopen().getSheet("Test").contents()).isEqualTo(
                mapOf(
                    "A1" to "Name", "B1" to "Amount",
                    "B4" to "Pen", "D4" to "2.0", "E4" to "D4*2", "G4" to "4.0",
                    "B5" to "Book", "D5" to "9.0", "E5" to "D5*2", "G5" to "5.0",
                ),
            )
        }
        assertThat(calls).isEqualTo(4)
    }

    @Test
    fun `items can come from a sequence or a stream`() {
        var closed = 0
        val workbook = workbook {
            sheet("Sequence") { streamRows(sequenceOf(1, 2)) { cell(it) } }
            sheet("Lines") { streamRows("a\nb".lineSequence().map { it.uppercase() }) { cell(it) } }
            sheet("Stream") { streamRowsFrom({ orders.stream().onClose { closed++ } }) { cell(it.name) } }
            sheet("Java") { generator.streamRowsFrom({ orders.stream() }) { row, order -> row.nextCell().havingValue(order.name) } }
            sheet("Reference") { streamRowsFrom(orders::stream, from = "C") { order -> cell(order.name) } }
        }.reopen()

        assertThat(workbook.map { it.contents() }).containsExactly(
            mapOf("A1" to "1.0", "A2" to "2.0"), mapOf("A1" to "A", "A2" to "B"),
            mapOf("A1" to "Pen", "A2" to "Book"), mapOf("A1" to "Pen", "A2" to "Book"), mapOf("C1" to "Pen", "C2" to "Book"),
        )
        assertThat(closed).isEqualTo(1)
    }

    @Test
    fun `items that can be read only once are refused the second time`() {
        val workbook = workbook { sheet("Test") { streamRows(sequenceOf(1).constrainOnce()) { cell(it) } } }

        workbook.reopen()
        assertThatIllegalStateException().isThrownBy { workbook.createWorkbook() }
    }

    @Test
    fun `the sheet is known for references to it`() {
        var inTheBlock = ""
        lateinit var streamed: CellRef
        workbook {
            val rate: CellRef
            sheet("Rates") { row { rate = cell(2) } }
            sheet("Test") { streamRows(listOf(1)) { streamed = cell(it); inTheBlock = "$streamed $rate" } }
        }.reopen()

        assertThat(inTheBlock).isEqualTo("A1 Rates!A1")
        assertThat("$streamed").isEqualTo("Test!A1")
    }

    @Test
    fun `cells beside streamed rows are refused and those above are not`() {
        val sheet = sheetWith {
            row { cell("Name") }
            streamRows(listOf("Pen")) { cell(it) }
            cell("C1", "above")
        }
        assertThat(sheet.contents()).isEqualTo(mapOf("A1" to "Name", "C1" to "above", "A2" to "Pen"))

        assertThatIllegalStateException().isThrownBy { sheetWith { cell("H9", 1); streamRows(orders) { cell(it.name) } } }
            .withMessage("Row 9 of sheet 'Test' has a cell already, but the rows from 1 on would be streamed. Write that cell in the block of its row")
        val below = "of sheet 'Test' cannot be written, because the rows from 1 on belong to streamRows, which must come last on its sheet"
        assertThatIllegalStateException().isThrownBy { sheetWith { streamRows(orders) { cell(it.name) }; cell("H9", 1) } }.withMessage("Row 9 $below")
        assertThatIllegalStateException().isThrownBy { sheetWith { streamRows(orders) { cell(it.name) }; row { cell(1) } } }.withMessage("Row 1 $below")
        assertThatIllegalStateException().isThrownBy { sheetWith { streamRows(orders) { cell(it.name) }; table { header("a") } } }.withMessage("Row 1 $below")
        assertThatIllegalStateException().isThrownBy { sheetWith { streamRows(orders) { cell(it.name) }; streamRows(orders) { cell(it.name) } } }
            .withMessageContaining("has streamed rows already")
    }

    @Test
    fun `a report cannot go below streamed rows but streamed rows can go below a report`() {
        assertThatIllegalStateException().isThrownBy { workbook { sheet("Order") { streamRows(orders) { cell(it.name) } }; report(orders) } }
            .withMessageStartingWith("Row 1 of sheet 'Order' cannot be written")

        val sheet = workbook { report(orders); sheet("Order") { streamRows(orders) { cell(it.name) } } }.reopen().getSheet("Order")
        assertThat(sheet.contents()).containsEntry("A5", "Book").containsEntry("A6", "Pen").containsEntry("A7", "Book")
    }

    @Test
    fun `cells of a streamed row cannot be written twice or hidden`() {
        fun refused(block: RowScope.(Int) -> Unit) = assertThatIllegalStateException().isThrownBy { sheetWith { streamRows(listOf(1), block = block) } }

        refused { generator.cell(1).havingValue("java"); cell(it); cell(it) }.withMessageStartingWith("B1 on sheet 'Test' is taken already")
        refused { generator.cell(1).havingValue("java"); cell(it) { span(2) } }.withMessageStartingWith("B1 on sheet 'Test' is taken already")
        refused { generator.cell(1).mergeWithNextXCells(1); cell(it) { span(2) } }.withMessageStartingWith("B1 on sheet 'Test' is taken already")
    }

    @Test
    fun `the block cannot leave its row`() {
        for (wayOut in listOf<SheetScope.() -> Unit>({ row { cell(1) } }, { table { header("a") } }, { cell("H1", 1) }, { skipRows() })) {
            assertThatIllegalStateException().isThrownBy { sheetWith { streamRows(orders) { wayOut(this@sheetWith) } } }
                .withMessage(
                    "The function of streamRows can only write its own row, which is row 1 of sheet 'Test'. It cannot add anything else to sheet 'Test'",
                )
        }

        val other = workbook { sheet("Test") { streamRows(orders) { this@workbook.sheet("Other") { } } } }
        assertThatIllegalStateException().isThrownBy { other.createWorkbook() }
            .withMessage("The function of streamRows can only write its own row, which is row 1 of sheet 'Test'. It cannot go to the sheet 'Other'")

        lateinit var kept: RowScope
        val workbook = workbook { sheet("Test") { streamRows(listOf(1)) { cell(it); cell(2); kept = this } } }
        workbook.reopen()
        assertThatIllegalStateException().isThrownBy { kept.cell(3) }.withMessageStartingWith("Row 1 of sheet 'Test' cannot be written")
        assertThat(workbook.reopen().getSheet("Test").contents()).isEqualTo(mapOf("A1" to "1.0", "B1" to "2.0"))
    }

    @Test
    fun `the block cannot define a style`() {
        val workbook = workbook { sheet("Test") { streamRows(orders) { cell(it.name, this@workbook.style(it.name) { bold() }) } } }

        assertThatIllegalStateException().isThrownBy { workbook.createWorkbook() }.withMessageContaining("It cannot define the style 'Pen'")
    }

    @Test
    fun `the items cannot change the sheet`() {
        for (change in listOf<SheetScope.() -> Unit>({ row { cell(1) } }, { cell("H1", 1) }, { skipRows() })) {
            assertThatIllegalStateException().isThrownBy { sheetWith { streamRows(sequence { change(); yield(1) }) { cell(it) } } }
                .withMessage("Nothing can change the workbook while it is being created, so this cannot add anything else to sheet 'Test'")
        }
    }

    @Test
    fun `nothing can go below streamed rows after a workbook was created`() {
        for (below in listOf<SheetScope.() -> Unit>({ row("D") { cell("after") } }, { table { header("after") } }, { cell("A2", "after") }, { skipRows(); row { cell("after") } })) {
            workbook {
                report(orders)
                val workbook = generator
                sheet("Other") {
                    streamRows(orders) { cell(it.name) }
                    repeat(2) {
                        workbook.createWorkbook().close()
                        assertThatIllegalStateException().isThrownBy { below() }.withMessageContaining("must come last on its sheet")
                    }
                    assertThat(generator.createWorkbook().getSheet("Other").contents()).isEqualTo(mapOf("A1" to "Pen", "A2" to "Book"))
                }
            }
        }
    }

    @Test
    fun `the first column must exist`() {
        assertThatIllegalArgumentException().isThrownBy { sheetWith { streamRows(orders, from = "XFE") { cell(it.name) } } }
    }
}
