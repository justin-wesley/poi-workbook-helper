package com.wesleyhome.poi.api;

import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.IndexedColors;

/**
 * The styling that cells and named styles have in common. Every method adds to the styling so far, and where two of
 * them contradict each other, such as two number formats, the later one counts.
 *
 * @param <T> what the methods return: the cell or the styler that they were called on, to go on with
 */
public interface Styleable<T extends Styleable<T>> {

    /** Places the text within the width of the cell. Without this, Excel puts text on the left and numbers on the right. */
    T withHorizontalAlignment(HorizontalAlignment horizontalAlignment);

    /** Continues long text on another line within the cell. */
    T withWrappedText();

    /** Keeps the text on one line, whatever an earlier style says. */
    T withoutWrappedText();

    /** Shows a date in the short format of the reader's region, such as 1/15/26. */
    T withDateFormat();

    /** Shows a date and time in a short format, such as 1/15/26 1:45 PM. */
    T withDateTimeFormat();

    /** Rounds to a whole number without separators, such as 1235. */
    T withIntegerFormat();

    /** Shows two decimals and separates the thousands, such as 1,234.50. */
    T withNumericFormat();

    /** Shows whole dollars, such as $1,235, with negative amounts in parentheses. */
    T withCurrencyFormat();

    /** Shows dollars and cents, with the dollar signs of a column below each other. */
    T withAccountingFormat();

    /** Shows a fraction with one digit below the line, such as 1 1/2. */
    T withFractionFormat();

    /** Shows a power of ten, such as 1.23E+03. */
    T withScientificFormat();

    /** Shows a number as a US ZIP code, with its leading zeros: 01234 or 12345-6789. */
    T withZipCodeFormat();

    /**
     * Shows a number or date in a format of your own, in the notation of Excel with a point for decimals, such as
     * {@code #,##0.00 "kg"} or {@code yyyy-mm-dd}. It replaces an earlier format, and {@code General} or an empty text removes it. A
     * workbook can have 206 different ones, without those that Excel has itself such as {@code 0.00}. With more,
     * {@code createWorkbook()} fails.
     * <p>
     * Text needs quotes, because most letters mean a part of a date or are not allowed. Excel would not open a file with such a
     * mistake, so the common ones are refused here. A mistake that is not found makes the file unreadable, or in an
     * {@code .xls} file removes all formats of this kind.
     *
     * @throws IllegalArgumentException if Excel does not allow this format
     */
    T withNumberFormat(String format);

    /** Fills the cell with a color. */
    T withBackgroundColor(IndexedColors color);

    /** Fills the cell with a color. */
    T withBackgroundColor(RgbColor color);

    /** Removes the background color, whatever an earlier style says. */
    T withNoBackgroundColor();

    /** Sets the color of the text. */
    T withFontColor(IndexedColors color);

    /** Sets the color of the text. */
    T withFontColor(RgbColor color);

    /**
     * Sets the height of the text in points, from 1 to 409. Excel uses 11 by default.
     *
     * @throws IllegalArgumentException if Excel does not allow this size
     */
    T withFontSize(int fontSize);

    /** Makes the text bold. */
    T withBoldFont();

    /** Makes the text not bold, whatever an earlier style says. */
    T notBold();

    /** Makes the text italic. */
    T withItalicFont();

    /** Makes the text not italic, whatever an earlier style says. */
    T notItalic();

    /** Underlines the text. */
    T withUnderline();

    /** Removes the underline, whatever an earlier style says. */
    T notUnderlined();

    /** Draws the same line on all four sides. */
    T withAllBorders(BorderStyle borderStyle, IndexedColors color);

    /** Draws the same line on all four sides. */
    T withAllBorders(BorderStyle borderStyle, RgbColor color);

    /** Draws a line above the cell. */
    T withTopBorder(BorderStyle borderStyle, IndexedColors color);

    /** Draws a line above the cell. */
    T withTopBorder(BorderStyle borderStyle, RgbColor color);

    /** Draws a line below the cell. */
    T withBottomBorder(BorderStyle borderStyle, IndexedColors color);

    /** Draws a line below the cell. */
    T withBottomBorder(BorderStyle borderStyle, RgbColor color);

    /** Draws a line on the left of the cell. */
    T withLeftBorder(BorderStyle borderStyle, IndexedColors color);

    /** Draws a line on the left of the cell. */
    T withLeftBorder(BorderStyle borderStyle, RgbColor color);

    /** Draws a line on the right of the cell. */
    T withRightBorder(BorderStyle borderStyle, IndexedColors color);

    /** Draws a line on the right of the cell. */
    T withRightBorder(BorderStyle borderStyle, RgbColor color);
}
