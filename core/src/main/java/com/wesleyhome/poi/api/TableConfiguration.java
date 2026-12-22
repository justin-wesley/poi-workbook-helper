package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.report.annotations.TotalsRowFunction;

import java.util.List;

/** How a table looks, and what is in its totals row. */
public interface TableConfiguration {

    /** The colors of the table, or null for the default ones. */
    TableStyle getTableStyle();

    /** What the totals row shows. By default there is none. */
    default TableTotals getTotals() {
        return TableTotals.NONE;
    }

    /** The functions of the columns of a report. Only {@link #getTotals()} decides what is written. */
    default List<TotalsRowFunction> getTotalRowFunctions() {
        return List.of();
    }
}
