package com.wesleyhome.poi.kotlin

import com.wesleyhome.poi.api.RgbColor
import com.wesleyhome.poi.api.Styleable
import org.apache.poi.ss.usermodel.BorderStyle
import org.apache.poi.ss.usermodel.HorizontalAlignment
import org.apache.poi.ss.usermodel.IndexedColors

/** Returns the color of a text such as `#1F4E79`, as in HTML. */
public fun rgb(hex: String): RgbColor = RgbColor.of(hex)

/** The look of a cell or of a named style. Where two calls contradict each other, the later one counts. */
@WorkbookDsl
public open class StyleScope internal constructor(private val styleable: Styleable<*>) {

    /** Makes the text bold, or not bold whatever an earlier style says. */
    public fun bold(on: Boolean = true) {
        if (on) styleable.withBoldFont() else styleable.notBold()
    }

    /** Makes the text italic, or not italic whatever an earlier style says. */
    public fun italic(on: Boolean = true) {
        if (on) styleable.withItalicFont() else styleable.notItalic()
    }

    /** Continues long text on another line within the cell, or not whatever an earlier style says. */
    public fun wrap(on: Boolean = true) {
        if (on) styleable.withWrappedText() else styleable.withoutWrappedText()
    }

    /** Sets the height of the text in points. */
    public fun fontSize(points: Int) {
        styleable.withFontSize(points)
    }

    /** Sets the color of the text. */
    public fun fontColor(color: RgbColor) {
        styleable.withFontColor(color)
    }

    /** Sets the color of the text. */
    public fun fontColor(color: IndexedColors) {
        styleable.withFontColor(color)
    }

    /** Fills the cell with a color. */
    public fun background(color: RgbColor) {
        styleable.withBackgroundColor(color)
    }

    /** Fills the cell with a color. */
    public fun background(color: IndexedColors) {
        styleable.withBackgroundColor(color)
    }

    /** Places the text within the width of the cell. */
    public fun align(alignment: HorizontalAlignment) {
        styleable.withHorizontalAlignment(alignment)
    }

    /** Draws a line above the cell. */
    public fun borderTop(style: BorderStyle, color: IndexedColors = IndexedColors.AUTOMATIC) {
        styleable.withTopBorder(style, color)
    }

    /** Shows whole dollars. */
    public fun currency() {
        styleable.withCurrencyFormat()
    }

    /** Shows a date in the short format of the reader's region. */
    public fun date() {
        styleable.withDateFormat()
    }

    /** Shows a number or date in the notation of Excel, such as `#,##0.00 "kg"`. */
    public fun format(format: String) {
        styleable.withNumberFormat(format)
    }
}
