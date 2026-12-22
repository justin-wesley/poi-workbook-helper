package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.internal.TableHeaderRules;
import com.wesleyhome.poi.api.report.annotations.TotalsRowFunction;

import java.util.ArrayList;
import java.util.List;
import java.util.Objects;
import java.util.SortedMap;
import java.util.TreeMap;

/**
 * What the totals row shows, which is a row of its own below the data of a table. Every method returns a new object.
 * Columns are given by their header, or by their position in the table, which counts from 0.
 *
 * <pre>{@code sheet.endTable(TableStyle.TABLE_STYLE_MEDIUM_2, TableTotals.labeled("Total").with("Amount", TotalsRowFunction.SUM));}</pre>
 *
 * @param entries what was asked for, where a later entry replaces an earlier one for the same column
 */
public record TableTotals(List<Entry> entries) {

    /** No totals row. */
    public static final TableTotals NONE = new TableTotals(List.of());

    /** Copies the list. */
    public TableTotals {
        entries = List.copyOf(entries);
    }

    /** A totals row with this text in its first column. */
    public static TableTotals labeled(String text) {
        return NONE.withLabel(0, text);
    }

    /** A totals row with one function for each column from the left. */
    public static TableTotals of(List<TotalsRowFunction> functions) {
        TableTotals totals = NONE;
        for (int position = 0; position < functions.size(); position++) {
            totals = totals.with(position, functions.get(position));
        }
        return totals;
    }

    /** Applies the function to the values of a column. Like in Excel, it leaves out rows that a filter hides. */
    public TableTotals with(String header, TotalsRowFunction function) {
        return with(Entry.of(header, Total.of(function)));
    }

    /** Applies the function to the values of a column, see {@link #with(String, TotalsRowFunction)}. */
    public TableTotals with(int position, TotalsRowFunction function) {
        return with(new Entry(null, position, Total.of(function)));
    }

    /** Puts a text below a column. */
    public TableTotals withLabel(String header, String text) {
        return with(Entry.of(header, Total.ofLabel(text)));
    }

    /** Puts a text below a column. */
    public TableTotals withLabel(int position, String text) {
        return with(new Entry(null, position, Total.ofLabel(text)));
    }

    /** Puts a formula of your own below a column. */
    public TableTotals withFormula(String header, String formula) {
        return with(Entry.of(header, Total.ofFormula(formula)));
    }

    /** Puts a formula of your own below a column. */
    public TableTotals withFormula(int position, String formula) {
        return with(new Entry(null, position, Total.ofFormula(formula)));
    }

    private TableTotals with(Entry entry) {
        List<Entry> more = new ArrayList<>(entries);
        more.add(entry);
        return new TableTotals(more);
    }

    /**
     * Returns what goes below which column of a table with these headers.
     *
     * @throws IllegalArgumentException if the table does not have one of the columns
     */
    public SortedMap<Integer, Total> resolve(List<String> headers) {
        SortedMap<Integer, Total> totals = new TreeMap<>();
        for (Entry entry : entries) {
            int position = entry.header() == null ? entry.position() : positionOf(entry.header(), headers);
            if (position < 0 || position >= headers.size()) {
                throw new IllegalArgumentException(String.format("There is no column at position %d for the totals row: the table has %d columns, which count from 0",
                    position, headers.size()));
            }
            if (entry.total().function() == TotalsRowFunction.NONE) {
                totals.remove(position);
            } else {
                totals.put(position, entry.total());
            }
        }
        return totals;
    }

    private static int positionOf(String header, List<String> headers) {
        List<String> comparable = headers.stream().map(TableHeaderRules::toComparable).toList();
        int position = comparable.indexOf(TableHeaderRules.toComparable(header));
        if (position < 0) {
            throw new IllegalArgumentException(String.format("There is no column '%s' for the totals row: the table has %s",
                header, String.join(", ", headers)));
        }
        return position;
    }

    /**
     * What is asked for one column.
     *
     * @param header   the header of the column, or null if the position counts
     * @param position the position of the column, if there is no header
     * @param total    what goes below the column
     */
    public record Entry(String header, int position, Total total) {

        private static Entry of(String header, Total total) {
            return new Entry(Objects.requireNonNull(header, "header"), -1, total);
        }
    }

    /**
     * What goes below one column. Only one of the components is not null.
     *
     * @param label    a text
     * @param function a function of the values of the column
     * @param formula  any other formula, without an equals sign in front of it
     */
    public record Total(String label, TotalsRowFunction function, String formula) {

        /** A text. */
        public static Total ofLabel(String label) {
            return new Total(Objects.requireNonNull(label, "label"), null, null);
        }

        /** A function of the values of the column. */
        public static Total of(TotalsRowFunction function) {
            return new Total(null, Objects.requireNonNull(function, "function"), null);
        }

        /** A formula, with or without an equals sign in front of it. */
        public static Total ofFormula(String formula) {
            return new Total(null, null, formula.startsWith("=") ? formula.substring(1) : formula);
        }
    }
}
