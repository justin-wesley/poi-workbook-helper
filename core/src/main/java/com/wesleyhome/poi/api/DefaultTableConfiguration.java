package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.report.annotations.TotalsRowFunction;

import java.util.List;

/**
 * How a table looks.
 *
 * @param tableStyle         the colors, or null for the default ones
 * @param totalsRowFunctions one function for each column. They are not written to the workbook yet.
 */
public record DefaultTableConfiguration(TableStyle tableStyle, List<TotalsRowFunction> totalsRowFunctions) implements TableConfiguration {

    /** Copies the list. */
    public DefaultTableConfiguration {
        totalsRowFunctions = List.copyOf(totalsRowFunctions);
    }

    /** A table without functions for totals. */
    public DefaultTableConfiguration(TableStyle tableStyle) {
        this(tableStyle, List.of());
    }

    @Override
    public TableStyle getTableStyle() {
        return tableStyle;
    }

    @Override
    public List<TotalsRowFunction> getTotalRowFunctions() {
        return totalsRowFunctions;
    }
}
