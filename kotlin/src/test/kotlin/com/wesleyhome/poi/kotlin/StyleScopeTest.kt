package com.wesleyhome.poi.kotlin

import com.wesleyhome.poi.api.RgbColor
import org.apache.poi.ss.usermodel.BorderStyle
import org.apache.poi.ss.usermodel.FillPatternType
import org.apache.poi.ss.usermodel.HorizontalAlignment
import org.apache.poi.ss.usermodel.IndexedColors
import org.apache.poi.xssf.usermodel.XSSFCellStyle
import org.apache.poi.xssf.usermodel.extensions.XSSFCellBorder.BorderSide
import org.assertj.core.api.Assertions.assertThat
import org.assertj.core.api.Assertions.assertThatIllegalArgumentException
import org.junit.jupiter.api.Test

class StyleScopeTest {
    private val red = rgb("#C00000")

    private fun lookOf(block: StyleScope.() -> Unit) = sheetWith { row { cell(1, block = block) } }["A1"]!!.cellStyle as XSSFCellStyle

    /** The look of a cell that turns off what its named style turned on. */
    private fun lookOf(named: StyleScope.() -> Unit, cell: StyleScope.() -> Unit) = workbook {
        val style = style("style", block = named)
        sheet("A") { row { cell(1, style, block = cell) } }
    }.reopen().getSheetAt(0)["A1"]!!.cellStyle as XSSFCellStyle

    @Test
    fun `fonts`() {
        val font = lookOf { bold(); italic(); underline(); fontSize(15); fontColor(red) }.font

        assertThat(font.bold).isTrue()
        assertThat(font.italic).isTrue()
        assertThat(font.underline.toInt()).isEqualTo(1)
        assertThat(font.fontHeightInPoints.toInt()).isEqualTo(15)
        assertThat(font.xssfColor.rgb).isEqualTo(byteArrayOf(0xC0.toByte(), 0, 0))
        assertThat(lookOf { fontColor(IndexedColors.GREEN) }.font.color).isEqualTo(IndexedColors.GREEN.index)
    }

    @Test
    fun `a cell can turn off what its style turns on`() {
        val look = lookOf({ bold(); italic(); underline(); wrap(); background(red) }) {
            bold(false); italic(false); underline(false); wrap(false); noBackground()
        }

        assertThat(look.font.bold).isFalse()
        assertThat(look.font.italic).isFalse()
        assertThat(look.font.underline.toInt()).isZero()
        assertThat(look.wrapText).isFalse()
        assertThat(look.fillPattern).isEqualTo(FillPatternType.NO_FILL)
    }

    @Test
    fun `background, alignment and wrapping`() {
        val look = lookOf { background(red); align(HorizontalAlignment.CENTER); wrap() }

        assertThat(look.fillForegroundColorColor.rgb).isEqualTo(byteArrayOf(0xC0.toByte(), 0, 0))
        assertThat(look.alignment).isEqualTo(HorizontalAlignment.CENTER)
        assertThat(look.wrapText).isTrue()
        assertThat(lookOf { background(IndexedColors.YELLOW) }.fillForegroundColor).isEqualTo(IndexedColors.YELLOW.index)
    }

    @Test
    fun `borders on each side`() {
        val sides = mapOf<BorderSide, Triple<StyleScope.() -> Unit, StyleScope.() -> Unit, StyleScope.() -> Unit>>(
            BorderSide.TOP to Triple({ borderTop(BorderStyle.THIN) }, { borderTop(BorderStyle.THIN, IndexedColors.GREEN) }, { borderTop(BorderStyle.THIN, red) }),
            BorderSide.BOTTOM to
                Triple({ borderBottom(BorderStyle.THIN) }, { borderBottom(BorderStyle.THIN, IndexedColors.GREEN) }, { borderBottom(BorderStyle.THIN, red) }),
            BorderSide.LEFT to Triple({ borderLeft(BorderStyle.THIN) }, { borderLeft(BorderStyle.THIN, IndexedColors.GREEN) }, { borderLeft(BorderStyle.THIN, red) }),
            BorderSide.RIGHT to
                Triple({ borderRight(BorderStyle.THIN) }, { borderRight(BorderStyle.THIN, IndexedColors.GREEN) }, { borderRight(BorderStyle.THIN, red) }),
        )
        for ((side, blocks) in sides) {
            val (plain, indexed, colored) = blocks.toList().map(::lookOf)
            for (look in listOf(plain, indexed, colored)) assertThat(look.sidesWithLine()).containsExactly(side)
            assertThat(indexed.getBorderColor(side).indexed).isEqualTo(IndexedColors.GREEN.index)
            assertThat(colored.getBorderColor(side).rgb).isEqualTo(byteArrayOf(0xC0.toByte(), 0, 0))
        }
    }

    @Test
    fun `borders around the cell`() {
        val all = arrayOf(BorderSide.TOP, BorderSide.BOTTOM, BorderSide.LEFT, BorderSide.RIGHT)

        assertThat(lookOf { border(BorderStyle.DOUBLE) }.sidesWithLine()).containsExactlyInAnyOrder(*all)
        val colored = lookOf { border(BorderStyle.DOUBLE, red) }
        assertThat(all.map { RgbColor.of(colored.getBorderColor(it).argbHex.drop(2)) }).containsOnly(red)
        val indexed = lookOf { border(BorderStyle.DOUBLE, IndexedColors.GREEN) }
        assertThat(all.map { indexed.getBorderColor(it).indexed }).containsOnly(IndexedColors.GREEN.index)
    }

    private fun XSSFCellStyle.sidesWithLine() = mapOf(
        BorderSide.TOP to borderTop, BorderSide.BOTTOM to borderBottom, BorderSide.LEFT to borderLeft, BorderSide.RIGHT to borderRight,
    ).filterValues { it != BorderStyle.NONE }.keys

    @Test
    fun `number formats are those of the Java API`() {
        val formats = listOf<StyleScope.() -> Unit>(
            { date() }, { dateTime() }, { integer() }, { numeric() }, { currency() }, { accounting() }, { fraction() }, { scientific() }, { zipCode() },
        ).map { lookOf(it).dataFormatString }
        val expected = workbook {
            sheet("A") {
                val row = generator.row(0)
                row.cell(0).withDateFormat()
                row.cell(1).withDateTimeFormat()
                row.cell(2).withIntegerFormat()
                row.cell(3).withNumericFormat()
                row.cell(4).withCurrencyFormat()
                row.cell(5).withAccountingFormat()
                row.cell(6).withFractionFormat()
                row.cell(7).withScientificFormat()
                row.cell(8).withZipCodeFormat()
                (0..8).forEach { row.cell(it).havingValue(1) }
            }
        }.reopen().getSheetAt(0).getRow(0).map { it.cellStyle.dataFormatString }

        assertThat(formats).isEqualTo(expected).doesNotHaveDuplicates().doesNotContain("General")
        assertThat(lookOf { format("0.0 \"kg\"") }.dataFormatString).isEqualTo("0.0 \"kg\"")
        assertThatIllegalArgumentException().isThrownBy { lookOf { format("\"open") } }
    }
}
