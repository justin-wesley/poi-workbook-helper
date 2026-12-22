package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.report.annotations.TotalsRowFunction;

import java.util.List;

/** How a table looks, what it is called, and what is in its totals row. */
public interface TableConfiguration {

    /** The colors of the table, or null for the default ones. */
    TableStyle getTableStyle();

    /**
     * The name of the table for formulas such as {@code SUM(Sales[Amount])}, or null for the next free one of Table1, Table2
     * and so on. It starts with a letter, contains only letters, digits, underscores and periods, and cannot look like a
     * cell, such as Q1. Upper and lower case are the same.
     */
    default String getTableName() {
        return null;
    }

    /** What the totals row shows. By default there is none. */
    default TableTotals getTotals() {
        return TableTotals.NONE;
    }

    /** The functions of the columns of a report. Only {@link #getTotals()} decides what is written. */
    default List<TotalsRowFunction> getTotalRowFunctions() {
        return List.of();
    }
}
