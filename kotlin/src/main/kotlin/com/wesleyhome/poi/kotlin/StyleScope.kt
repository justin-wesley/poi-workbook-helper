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

    /** Underlines the text, or not whatever an earlier style says. */
    public fun underline(on: Boolean = true) {
        if (on) styleable.withUnderline() else styleable.notUnderlined()
    }

    /** Continues long text on another line within the cell, or not whatever an earlier style says. */
    public fun wrap(on: Boolean = true) {
        if (on) styleable.withWrappedText() else styleable.withoutWrappedText()
    }

    /** Sets the height of the text in points, from 1 to 409. */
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

    /** Removes the background color, whatever an earlier style says. */
    public fun noBackground() {
        styleable.withNoBackgroundColor()
    }

    /** Places the text within the width of the cell. */
    public fun align(alignment: HorizontalAlignment) {
        styleable.withHorizontalAlignment(alignment)
    }

    /** Draws the same line on all four sides. */
    public fun border(style: BorderStyle, color: IndexedColors = IndexedColors.AUTOMATIC) {
        styleable.withAllBorders(style, color)
    }

    /** Draws the same line on all four sides. */
    public fun border(style: BorderStyle, color: RgbColor) {
        styleable.withAllBorders(style, color)
    }

    /** Draws a line above the cell. */
    public fun borderTop(style: BorderStyle, color: IndexedColors = IndexedColors.AUTOMATIC) {
        styleable.withTopBorder(style, color)
    }

    /** Draws a line above the cell. */
    public fun borderTop(style: BorderStyle, color: RgbColor) {
        styleable.withTopBorder(style, color)
    }

    /** Draws a line below the cell. */
    public fun borderBottom(style: BorderStyle, color: IndexedColors = IndexedColors.AUTOMATIC) {
        styleable.withBottomBorder(style, color)
    }

    /** Draws a line below the cell. */
    public fun borderBottom(style: BorderStyle, color: RgbColor) {
        styleable.withBottomBorder(style, color)
    }

    /** Draws a line on the left of the cell. */
    public fun borderLeft(style: BorderStyle, color: IndexedColors = IndexedColors.AUTOMATIC) {
        styleable.withLeftBorder(style, color)
    }

    /** Draws a line on the left of the cell. */
    public fun borderLeft(style: BorderStyle, color: RgbColor) {
        styleable.withLeftBorder(style, color)
    }

    /** Draws a line on the right of the cell. */
    public fun borderRight(style: BorderStyle, color: IndexedColors = IndexedColors.AUTOMATIC) {
        styleable.withRightBorder(style, color)
    }

    /** Draws a line on the right of the cell. */
    public fun borderRight(style: BorderStyle, color: RgbColor) {
        styleable.withRightBorder(style, color)
    }

    /** Shows a date without its time in the short format of the reader's region, such as 1/15/26. A `LocalDate` does not need this. */
    public fun date() {
        styleable.withDateFormat()
    }

    /** Shows a date and time in a short format, such as 1/15/26 1:45 PM. */
    public fun dateTime() {
        styleable.withDateTimeFormat()
    }

    /** Rounds to a whole number without separators, such as 1235. */
    public fun integer() {
        styleable.withIntegerFormat()
    }

    /** Shows two decimals and separates the thousands, such as 1,234.50. */
    public fun numeric() {
        styleable.withNumericFormat()
    }

    /** Shows whole dollars, such as $1,235, with negative amounts in parentheses. */
    public fun currency() {
        styleable.withCurrencyFormat()
    }

    /** Shows dollars and cents, with the dollar signs of a column below each other. */
    public fun accounting() {
        styleable.withAccountingFormat()
    }

    /** Shows a fraction with one digit below the line, such as 1 1/2. */
    public fun fraction() {
        styleable.withFractionFormat()
    }

    /** Shows a power of ten, such as 1.23E+03. */
    public fun scientific() {
        styleable.withScientificFormat()
    }

    /** Shows a number as a US ZIP code, with its leading zeros. */
    public fun zipCode() {
        styleable.withZipCodeFormat()
    }

    /**
     * Shows a number or date in a format of your own, in the notation of Excel, such as `#,##0.00 "kg"`. Text needs quotes.
     *
     * @throws IllegalArgumentException if Excel does not allow this format
     */
    public fun format(format: String) {
        styleable.withNumberFormat(format)
    }
}
