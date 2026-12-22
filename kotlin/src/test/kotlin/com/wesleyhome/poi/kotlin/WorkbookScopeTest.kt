package com.wesleyhome.poi.kotlin

import com.wesleyhome.poi.api.BuiltInStyles
import com.wesleyhome.poi.api.WorkbookType
import org.apache.poi.hssf.usermodel.HSSFWorkbook
import org.apache.poi.ss.usermodel.HorizontalAlignment
import org.apache.poi.xssf.streaming.SXSSFWorkbook
import org.assertj.core.api.Assertions.assertThat
import org.assertj.core.api.Assertions.assertThatIllegalArgumentException
import org.junit.jupiter.api.Test

class WorkbookScopeTest {

    @Test
    fun `sheets come in the order of their blocks`() {
        val workbook = workbook {
            sheet("Second") { row { cell(1) } }
            sheet("First") { row { cell(2) } }
        }.reopen()

        assertThat(workbook.map { it.sheetName }).containsExactly("Second", "First")
    }

    @Test
    fun `a sheet goes on below what it has, in the middle of another one too`() {
        val workbook = workbook {
            sheet("Log") { row { cell("one") } }
            sheet("Other") {
                row { cell("before") }
                this@workbook.sheet("Log") { row { cell("two") } }
                row { cell("after") }
            }
        }.reopen()

        assertThat(workbook.getSheet("Log").contents()).isEqualTo(mapOf("A1" to "one", "A2" to "two"))
        assertThat(workbook.getSheet("Other").contents()).isEqualTo(mapOf("A1" to "before", "A2" to "after"))
    }

    @Test
    fun `the type decides what kind of file it is`() {
        assertThat(workbook(WorkbookType.EXCEL_BIN) { sheet("A") { row { cell(1) } } }.reopen()).isInstanceOf(HSSFWorkbook::class.java)
        workbook(WorkbookType.EXCEL_STREAM) { sheet("A") { row { cell(1) } } }.createWorkbook().use {
            assertThat(it).isInstanceOf(SXSSFWorkbook::class.java)
        }
    }

    @Test
    fun `a style based on another one has the look of both`() {
        val sheet = workbook {
            val base = style("base") { bold(); fontSize(14) }
            val derived = style("derived", basedOn = base) { italic(); bold(false) }
            sheet("A") { row { cell(1, base); cell(2, derived) } }
        }.reopen().getSheet("A")

        val fonts = listOf("A1", "B1").map { sheet.workbook.getFontAt(sheet[it]!!.cellStyle.fontIndex) }
        assertThat(fonts.map { Triple(it.bold, it.italic, it.fontHeightInPoints.toInt()) })
            .containsExactly(Triple(true, false, 14), Triple(false, true, 14))
    }

    @Test
    fun `a second style with the same name is refused where it is defined`() {
        assertThatIllegalArgumentException().isThrownBy {
            workbook { style("head") { bold() }; style("head") { italic() } }
        }.withMessage("The workbook already has a style 'head'")
    }

    @Test
    fun `a style of another workbook is refused`() {
        lateinit var foreign: Style
        workbook { foreign = style("head") { bold() } }
        val message = "The style 'head' belongs to another workbook"

        assertThatIllegalArgumentException().isThrownBy { workbook { sheet("A") { row { cell(1, foreign) } } } }.withMessage(message)
        assertThatIllegalArgumentException().isThrownBy { workbook { style("b", basedOn = foreign) { } } }.withMessage(message)
        assertThat(foreign).hasToString("head")
    }

    @Test
    fun `the Java API works on the same workbook`() {
        val workbook = workbook {
            sheet("A") { row { cell(1) } }
            generator.sheet("B").cell("A1").havingValue(2)
        }.reopen()

        assertThat(workbook.getSheet("B")["A1"]!!.numericCellValue).isEqualTo(2.0)
    }

    @Test
    fun `a style that the workbook has already is refused`() {
        for (name in listOf("CURRENCY", "DATE", "WRAPPED_TEXT", "URL", BuiltInStyles.alignment(HorizontalAlignment.LEFT))) {
            assertThatIllegalArgumentException().isThrownBy { workbook { style(name) { bold() } } }.withMessage("The workbook already has a style '$name'")
        }
        assertThatIllegalArgumentException().isThrownBy {
            workbook { generator.cellStyler().withBoldFont().`as`("java"); style("java") { italic() } }
        }.withMessage("The workbook already has a style 'java'")
    }

    @Test
    fun `a style whose block failed can be defined again`() {
        val sheet = workbook {
            runCatching { style("head") { bold(); error("stop") } }
            val head = style("head") { italic() }
            sheet("A") { row { cell(1, head) } }
        }.reopen().getSheetAt(0)

        val font = sheet.workbook.getFontAt(sheet["A1"]!!.cellStyle.fontIndex)
        assertThat(listOf(font.bold, font.italic)).containsExactly(false, true)
    }
}
