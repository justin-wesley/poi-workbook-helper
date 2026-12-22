package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.internal.DefaultTableTotals;
import com.wesleyhome.poi.api.report.annotations.TotalsRowFunction;

import java.util.List;

/**
 * What the totals row shows, which is a row of its own below the data of a table. Every method returns a new object.
 * Columns are given by their header, or by their position in the table, which counts from 0. What comes later for a column
 * replaces what it had, but a label and a calculation for the same column are refused when the table ends.
 *
 * <pre>{@code sheet.endTable(TableStyle.TABLE_STYLE_MEDIUM_2, TableTotals.labeled("Total").with("Amount", TotalsRowFunction.SUM));}</pre>
 *
 * This interface is not meant to be implemented elsewhere.
 */
public interface TableTotals {

    /** No totals row. */
    TableTotals NONE = new DefaultTableTotals(List.of());

    /** A totals row with this text in its first column. */
    static TableTotals labeled(String text) {
        return NONE.withLabel(0, text);
    }

    /** A totals row with one function for each column from the left. */
    static TableTotals of(List<TotalsRowFunction> functions) {
        TableTotals totals = NONE;
        for (int position = 0; position < functions.size(); position++) {
            totals = totals.with(position, functions.get(position));
        }
        return totals;
    }

    /** Applies the function to the values of a column. Like in Excel, it leaves out rows that a filter hides. */
    TableTotals with(String header, TotalsRowFunction function);

    /** Applies the function to the values of a column, see {@link #with(String, TotalsRowFunction)}. */
    TableTotals with(int position, TotalsRowFunction function);

    /** Puts a text below a column. */
    TableTotals withLabel(String header, String text);

    /** Puts a text below a column. */
    TableTotals withLabel(int position, String text);

    /** Puts a formula of your own below a column, such as {@code MAX([Amount])}. */
    TableTotals withFormula(String header, String formula);

    /** Puts a formula of your own below a column. */
    TableTotals withFormula(int position, String formula);
}
