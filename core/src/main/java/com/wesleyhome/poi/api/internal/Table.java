package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.TableConfiguration;
import org.apache.poi.ss.util.CellRangeAddress;

/**
 * A finished table of a sheet.
 *
 * @param number counts the tables of the workbook in the order in which they were added
 * @param name   the name that was chosen for it, or null
 * @param range  the header and the data
 * @param totals the row below that, or null if there is none
 */
record Table(int number, String name, CellRangeAddress range, TableConfiguration configuration, TotalsRow totals) {

    /** The table with these two cells as opposite corners. */
    static Table between(CellGenerator start, CellGenerator end, int number, TableConfiguration configuration) {
        CellRangeAddress range = new CellRangeAddress(Math.min(start.rowNum(), end.rowNum()), Math.max(start.rowNum(), end.rowNum()),
            Math.min(start.columnNum(), end.columnNum()), Math.max(start.columnNum(), end.columnNum()));
        return new Table(number, configuration.getTableName(), range, configuration, null);
    }

    /** The same table with another last row of data, and its totals below that. */
    Table endingAt(int lastRow) {
        CellRangeAddress newRange = new CellRangeAddress(range.getFirstRow(), lastRow, range.getFirstColumn(), range.getLastColumn());
        return new Table(number, name, newRange, configuration, totals == null ? null : new TotalsRow(lastRow + 1, totals.totals()));
    }

    Table withTotals(TotalsRow totals) {
        return new Table(number, name, range, configuration, totals);
    }

    CellRangeAddress rangeWithTotals() {
        return totals == null ? range
            : new CellRangeAddress(range.getFirstRow(), totals.rowNum(), range.getFirstColumn(), range.getLastColumn());
    }

    boolean hasData(int rowNum) {
        return rowNum > range.getFirstRow() && rowNum <= range.getLastRow();
    }
}
