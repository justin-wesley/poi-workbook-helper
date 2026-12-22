package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.report.annotations.TotalsRowFunction;

import java.util.List;
import java.util.Objects;

/**
 * How a table looks, what it is called, and what is in its totals row.
 *
 * <pre>{@code sheet.endTable(new DefaultTableConfiguration(TableStyle.TABLE_STYLE_MEDIUM_2).withName("Sales"));}</pre>
 *
 * @param tableStyle the colors, or null for the default ones
 * @param totals     what the totals row shows, or {@link TableTotals#NONE} for a table without one
 * @param tableName  the name for formulas, or null for one like Table1, see {@link TableConfiguration#getTableName()}
 */
public record DefaultTableConfiguration(TableStyle tableStyle, TableTotals totals, String tableName) implements TableConfiguration {

    /** Refuses null instead of {@link TableTotals#NONE}. */
    public DefaultTableConfiguration {
        Objects.requireNonNull(totals, "totals");
    }

    /** A table without a name of its own. */
    public DefaultTableConfiguration(TableStyle tableStyle, TableTotals totals) {
        this(tableStyle, totals, null);
    }

    /** A table without a totals row. */
    public DefaultTableConfiguration(TableStyle tableStyle) {
        this(tableStyle, TableTotals.NONE);
    }

    /** A table with a totals row that has one function for each column from the left. */
    public DefaultTableConfiguration(TableStyle tableStyle, List<TotalsRowFunction> totalsRowFunctions) {
        this(tableStyle, TableTotals.of(totalsRowFunctions));
    }

    /** The same with this name, see {@link TableConfiguration#getTableName()}. */
    public DefaultTableConfiguration withName(String name) {
        return new DefaultTableConfiguration(tableStyle, totals, name);
    }

    /** The same with this totals row. */
    public DefaultTableConfiguration withTotals(TableTotals totals) {
        return new DefaultTableConfiguration(tableStyle, totals, tableName);
    }

    @Override
    public TableStyle getTableStyle() {
        return tableStyle;
    }

    @Override
    public TableTotals getTotals() {
        return totals;
    }

    @Override
    public String getTableName() {
        return tableName;
    }
}
