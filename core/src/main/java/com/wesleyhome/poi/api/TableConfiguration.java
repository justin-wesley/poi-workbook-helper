package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.report.annotations.TotalsRowFunction;

import java.util.List;

/** How a table looks. */
public interface TableConfiguration {

    /** The colors of the table, or null for the default ones. */
    TableStyle getTableStyle();

    /** One function for each column. They are not written to the workbook yet. */
    default List<TotalsRowFunction> getTotalRowFunctions() {
        return List.of();
    }
}
