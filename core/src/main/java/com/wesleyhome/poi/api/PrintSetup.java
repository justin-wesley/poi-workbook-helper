package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.internal.DefaultPrintSetup;
import org.apache.poi.ss.usermodel.PaperSize;

/**
 * How Excel prints a sheet. Every method returns a new object, and what comes later replaces the same setting from before.
 *
 * <pre>{@code
 * sheet.withPrintSetup(PrintSetup.landscape().withPaperSize(PaperSize.A4_PAPER)
 *     .fitToWidth()
 *     .withRepeatedRows("1:1")
 *     .withFooter(null, "Page &P of &N", null));
 * }</pre>
 *
 * This interface is not meant to be implemented elsewhere.
 */
public interface PrintSetup {

    /** Prints on upright pages. */
    static PrintSetup portrait() {
        return DefaultPrintSetup.of(false);
    }

    /** Prints on pages that are wider than high. */
    static PrintSetup landscape() {
        return DefaultPrintSetup.of(true);
    }

    /** Sets the size of the paper. By default Excel chooses it, and Letter in an {@code .xls} file. */
    PrintSetup withPaperSize(PaperSize paperSize);

    /** Makes the print smaller if the columns would not fit on one page, on as many pages as the rows need. */
    PrintSetup fitToWidth();

    /**
     * Makes the print smaller until it fits on this many pages side by side and below each other. 0 stands for any number, so
     * {@code fitToPages(1, 0)} is {@link #fitToWidth()}. It replaces the scale.
     *
     * @throws IllegalArgumentException if a number is not from 0 to 32767, or both are 0
     */
    PrintSetup fitToPages(int wide, int tall);

    /**
     * Prints in this percentage of the normal size. It replaces a number of pages to fit to.
     *
     * @throws IllegalArgumentException if this is not from 10 to 400
     */
    PrintSetup withScale(int percent);

    /**
     * Sets the margins in inches.
     *
     * @throws IllegalArgumentException if one is not from 0 to 49
     */
    PrintSetup withMargins(double left, double right, double top, double bottom);

    /**
     * Sets how far the header is from the top of the page, and the footer from the bottom, in inches. They are printed
     * within the top and bottom margins.
     *
     * @throws IllegalArgumentException if one is not from 0 to 49
     */
    PrintSetup withHeaderAndFooterMargins(double header, double footer);

    /**
     * Prints only this range, such as "A1:D20" or "$A$1:$D$20". It needs rows and columns, so "A:D" is refused, and so are several
     * ranges.
     */
    PrintSetup withPrintArea(String range);

    /** Prints these rows, such as "1:2", at the top of every page after the one that has them. */
    PrintSetup withRepeatedRows(String rows);

    /** Prints these columns, such as "A:B", at the left of every page after the one that has them. */
    PrintSetup withRepeatedColumns(String columns);

    /** Prints lines around all cells. */
    PrintSetup withGridlines();

    /**
     * Prints texts at the top of every page. In them {@code &P} is the number of the page, {@code &N} that of all pages,
     * {@code &D} the date, {@code &T} the time, {@code &F} the name of the file, {@code &A} that of the sheet, and
     * {@code &&} an ampersand: write {@code R&&D}, because {@code R&D} would show the date. Other codes of Excel work too.
     * A single {@code &} at the end of a text, {@code &L}, {@code &C} and {@code &R} are refused, because they would start another
     * part.
     *
     * @param left   null for nothing
     * @param center null for nothing
     * @param right  null for nothing
     * @throws IllegalArgumentException if a text has a code that is refused, or if they have more than 255 characters together, with
     *                                  two more for each text
     */
    PrintSetup withHeader(String left, String center, String right);

    /** Prints texts at the bottom of every page, see {@link #withHeader(String, String, String)}. */
    PrintSetup withFooter(String left, String center, String right);
}
