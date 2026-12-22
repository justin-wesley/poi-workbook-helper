package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.report.annotations.TotalsRowFunction;

import java.util.List;
import java.util.Objects;

/**
 * How a table looks, and what is in its totals row.
 *
 * @param tableStyle the colors, or null for the default ones
 * @param totals     what the totals row shows, or {@link TableTotals#NONE} for a table without one
 */
public record DefaultTableConfiguration(TableStyle tableStyle, TableTotals totals) implements TableConfiguration {

    /** Refuses null instead of {@link TableTotals#NONE}. */
    public DefaultTableConfiguration {
        Objects.requireNonNull(totals, "totals");
    }

    /** A table without a totals row. */
    public DefaultTableConfiguration(TableStyle tableStyle) {
        this(tableStyle, TableTotals.NONE);
    }

    /** A table with a totals row that has one function for each column from the left. */
    public DefaultTableConfiguration(TableStyle tableStyle, List<TotalsRowFunction> totalsRowFunctions) {
        this(tableStyle, TableTotals.of(totalsRowFunctions));
    }

    @Override
    public TableStyle getTableStyle() {
        return tableStyle;
    }

    @Override
    public TableTotals getTotals() {
        return totals;
    }
}
