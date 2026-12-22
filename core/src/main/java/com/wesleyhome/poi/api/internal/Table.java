package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.TableConfiguration;
import org.apache.poi.ss.util.CellRangeAddress;

/**
 * A finished table of a sheet.
 *
 * @param number counts the tables of the workbook in the order in which they were added
 * @param range  the header and the data
 * @param totals the row below that, or null if there is none
 */
record Table(int number, CellRangeAddress range, TableConfiguration configuration, TotalsRow totals) {

    /** The table with these two cells as opposite corners. */
    static Table between(CellGenerator start, CellGenerator end, int number, TableConfiguration configuration) {
        CellRangeAddress range = new CellRangeAddress(Math.min(start.rowNum(), end.rowNum()), Math.max(start.rowNum(), end.rowNum()),
            Math.min(start.columnNum(), end.columnNum()), Math.max(start.columnNum(), end.columnNum()));
        return new Table(number, range, configuration, null);
    }

    Table withTotals(TotalsRow totals) {
        return new Table(number, range, configuration, totals);
    }

    CellRangeAddress rangeWithTotals() {
        return totals == null ? range
            : new CellRangeAddress(range.getFirstRow(), totals.rowNum(), range.getFirstColumn(), range.getLastColumn());
    }

    String name() {
        return "Table" + number;
    }
}
