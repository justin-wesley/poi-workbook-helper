package com.wesleyhome.poi.kotlin

import org.apache.poi.ss.usermodel.PageMargin
import org.apache.poi.ss.usermodel.PaperSize
import org.assertj.core.api.Assertions.assertThat
import org.assertj.core.api.Assertions.assertThatIllegalArgumentException
import org.junit.jupiter.api.Test

class PrintScopeTest {
    private fun printed(block: PrintScope.() -> Unit) = sheetWith { row { cell(1) }; print(block = block) }

    @Test
    fun `direction and paper`() {
        assertThat(sheetWith { row { cell(1) }; print(landscape = true) }.printSetup.landscape).isTrue()
        assertThat(sheetWith { row { cell(1) }; print() }.printSetup.landscape).isFalse()
        val portrait = printed { paper(PaperSize.A4_PAPER) }.printSetup
        assertThat(portrait.landscape).isFalse()
        assertThat(portrait.paperSizeEnum).isEqualTo(PaperSize.A4_PAPER)
    }

    @Test
    fun `size of the print`() {
        val wide = printed { fitToWidth() }
        assertThat(wide.fitToPage).isTrue()
        assertThat(listOf(wide.printSetup.fitWidth.toInt(), wide.printSetup.fitHeight.toInt())).containsExactly(1, 0)
        val pages = printed { fitToPages(2, 3) }.printSetup
        assertThat(listOf(pages.fitWidth.toInt(), pages.fitHeight.toInt())).containsExactly(2, 3)
        assertThat(printed { scale(80) }.printSetup.scale.toInt()).isEqualTo(80)
    }

    @Test
    fun `margins`() {
        val sheet = printed { margins(left = 1.0, right = 2.0, top = 3.0, bottom = 4.0); headerAndFooterMargins(header = 0.25, footer = 0.5) }

        assertThat(listOf(PageMargin.LEFT, PageMargin.RIGHT, PageMargin.TOP, PageMargin.BOTTOM, PageMargin.HEADER, PageMargin.FOOTER).map(sheet::getMargin))
            .containsExactly(1.0, 2.0, 3.0, 4.0, 0.25, 0.5)
    }

    @Test
    fun `area, repeated rows and columns, and lines`() {
        val sheet = printed { area("A1:D20"); repeatRows(1..2); repeatColumns("A:B"); gridlines() }

        assertThat(sheet.workbook.getPrintArea(0)).isEqualTo("Test!\$A\$1:\$D\$20")
        assertThat(sheet.repeatingRows.formatAsString()).isEqualTo("1:2")
        assertThat(sheet.repeatingColumns.formatAsString()).isEqualTo("A:B")
        assertThat(sheet.isPrintGridlines).isTrue()
        assertThatIllegalArgumentException().isThrownBy { printed { repeatRows(2..1) } }.withMessage("2..1 has no rows")
    }

    @Test
    fun `header and footer`() {
        val sheet = printed { header(left = "a", right = "c"); footer(center = "&P of &N") }

        assertThat(listOf(sheet.header.left, sheet.header.center, sheet.header.right)).containsExactly("a", "", "c")
        assertThat(listOf(sheet.footer.left, sheet.footer.center, sheet.footer.right)).containsExactly("", "&P of &N", "")
    }
}
