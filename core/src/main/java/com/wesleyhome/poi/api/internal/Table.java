package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.TableConfiguration;
import org.apache.poi.ss.util.CellRangeAddress;

/**
 * A finished table of a sheet.
 *
 * @param number counts the tables of the workbook in the order in which they were added
 */
record Table(int number, CellRangeAddress range, TableConfiguration configuration) {

    /** The table with these two cells as opposite corners. */
    static Table between(CellGenerator start, CellGenerator end, int number, TableConfiguration configuration) {
        CellRangeAddress range = new CellRangeAddress(Math.min(start.rowNum(), end.rowNum()), Math.max(start.rowNum(), end.rowNum()),
            Math.min(start.columnNum(), end.columnNum()), Math.max(start.columnNum(), end.columnNum()));
        return new Table(number, range, configuration);
    }

    String name() {
        return "Table" + number;
    }
}
