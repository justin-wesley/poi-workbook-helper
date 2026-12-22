package com.wesleyhome.poi.api;

/** How a table looks, and what is in its totals row. */
public interface TableConfiguration {

    /** The colors of the table, or null for the default ones. */
    TableStyle getTableStyle();

    /** What the totals row shows. By default there is none. */
    default TableTotals getTotals() {
        return TableTotals.NONE;
    }
}
