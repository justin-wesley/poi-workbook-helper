package com.wesleyhome.poi.kotlin

import com.wesleyhome.poi.api.PrintSetup
import org.apache.poi.ss.usermodel.PaperSize

/** How Excel prints a sheet. */
@WorkbookDsl
public class PrintScope internal constructor(internal var setup: PrintSetup) {

    /** Sets the size of the paper. By default Excel chooses it. */
    public fun paper(size: PaperSize) {
        setup = setup.withPaperSize(size)
    }

    /** Makes the print smaller if the columns would not fit on one page. */
    public fun fitToWidth() {
        setup = setup.fitToWidth()
    }

    /** Makes the print smaller until it fits on this many pages. 0 stands for any number. */
    public fun fitToPages(wide: Int, tall: Int) {
        setup = setup.fitToPages(wide, tall)
    }

    /** Prints in this percentage of the normal size, from 10 to 400. */
    public fun scale(percent: Int) {
        setup = setup.withScale(percent)
    }

    /** Sets the margins in inches. */
    public fun margins(left: Double, right: Double, top: Double, bottom: Double) {
        setup = setup.withMargins(left, right, top, bottom)
    }

    /** Sets how far the header is from the top of the page, and the footer from the bottom, in inches. */
    public fun headerAndFooterMargins(header: Double, footer: Double) {
        setup = setup.withHeaderAndFooterMargins(header, footer)
    }

    /** Prints only this range, such as `A1:D20`. */
    public fun area(range: String) {
        setup = setup.withPrintArea(range)
    }

    /** Prints these rows at the top of every page, by the numbers that Excel shows. */
    public fun repeatRows(rows: IntRange) {
        require(!rows.isEmpty()) { "$rows has no rows" }
        setup = setup.withRepeatedRows("${rows.first}:${rows.last}")
    }

    /** Prints columns such as `A:B` at the left of every page. */
    public fun repeatColumns(columns: String) {
        setup = setup.withRepeatedColumns(columns)
    }

    /** Prints lines around all cells. */
    public fun gridlines() {
        setup = setup.withGridlines()
    }

    /**
     * Prints texts at the top of every page. In them `&P` is the number of the page, `&N` that of all pages, `&D` the date, `&F`
     * the name of the file, `&A` that of the sheet, and `&&` an ampersand.
     */
    public fun header(left: String? = null, center: String? = null, right: String? = null) {
        setup = setup.withHeader(left, center, right)
    }

    /** Prints texts at the bottom of every page, see [header]. */
    public fun footer(left: String? = null, center: String? = null, right: String? = null) {
        setup = setup.withFooter(left, center, right)
    }
}
