package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.TableTotals;
import com.wesleyhome.poi.api.report.annotations.TotalsRowFunction;

import java.util.ArrayList;
import java.util.List;
import java.util.Objects;
import java.util.SortedMap;
import java.util.TreeMap;

/**
 * What was asked for in a totals row.
 *
 * @param entries where a later entry replaces an earlier one for the same column
 */
public record DefaultTableTotals(List<Entry> entries) implements TableTotals {

    public DefaultTableTotals {
        entries = List.copyOf(entries);
    }

    /**
     * What is asked for one column.
     *
     * @param header   the header of the column, or null if the position counts
     * @param position the position of the column, if there is no header
     * @param total    what goes below the column
     */
    record Entry(String header, int position, Total total) {

        static Entry of(String header, Total total) {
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
    record Total(String label, TotalsRowFunction function, String formula) {

        static Total ofLabel(String label) {
            return new Total(Objects.requireNonNull(label, "label"), null, null);
        }

        static Total of(TotalsRowFunction function) {
            return new Total(null, Objects.requireNonNull(function, "function"), null);
        }

        static Total ofFormula(String formula) {
            return new Total(null, null, formula.startsWith("=") ? formula.substring(1) : formula);
        }
    }

    @Override
    public TableTotals with(String header, TotalsRowFunction function) {
        return with(Entry.of(header, Total.of(function)));
    }

    @Override
    public TableTotals with(int position, TotalsRowFunction function) {
        return with(new Entry(null, position, Total.of(function)));
    }

    @Override
    public TableTotals withLabel(String header, String text) {
        return with(Entry.of(header, Total.ofLabel(text)));
    }

    @Override
    public TableTotals withLabel(int position, String text) {
        return with(new Entry(null, position, Total.ofLabel(text)));
    }

    @Override
    public TableTotals withFormula(String header, String formula) {
        return with(Entry.of(header, Total.ofFormula(formula)));
    }

    @Override
    public TableTotals withFormula(int position, String formula) {
        return with(new Entry(null, position, Total.ofFormula(formula)));
    }

    private TableTotals with(Entry entry) {
        List<Entry> more = new ArrayList<>(entries);
        more.add(entry);
        return new DefaultTableTotals(more);
    }

    /**
     * Returns what goes below which column of a table with these headers.
     *
     * @throws IllegalArgumentException if the table does not have one of the columns, or one is to show two things
     */
    SortedMap<Integer, Total> resolve(List<String> headers) {
        SortedMap<Integer, Total> totals = new TreeMap<>();
        for (Entry entry : entries) {
            int position = entry.header() == null ? entry.position() : positionOf(entry.header(), headers);
            if (position < 0 || position >= headers.size()) {
                throw new IllegalArgumentException(String.format("There is no column at position %d for the totals row: the table has %d columns, which count from 0",
                    position, headers.size()));
            }
            if (entry.total().function() == TotalsRowFunction.NONE) {
                totals.remove(position);
                continue;
            }
            Total before = totals.put(position, entry.total());
            if (before != null && (before.label() == null) != (entry.total().label() == null)) {
                throw new IllegalArgumentException(String.format("The totals row cannot show both the label '%s' and a calculation below '%s'. "
                    + "Use withLabel to put the label below another column",
                    before.label() == null ? entry.total().label() : before.label(), headers.get(position)));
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
}
