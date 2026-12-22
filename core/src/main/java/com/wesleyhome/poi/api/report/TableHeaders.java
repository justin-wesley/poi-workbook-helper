package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.internal.TableHeaderRules;

import java.util.*;

/** The headers of a report's table. Excel does not open a file with a table header that breaks one of these rules. */
final class TableHeaders {

    private TableHeaders() {
    }

    /**
     * The header of every column in the table's range, including the gaps between the report's columns. A gap or an
     * empty header gets the name that Excel itself would give it.
     */
    static <T> NavigableMap<Integer, String> of(NavigableMap<Integer, ColumnConfiguration<T>> columns, List<String> texts) {
        if (texts.size() < columns.size()) {
            throw new IllegalArgumentException(String.format("columnHeaders() returned %d headers for %d displayed columns", texts.size(), columns.size()));
        }
        NavigableMap<Integer, String> headers = new TreeMap<>();
        Map<String, Integer> used = new HashMap<>();
        Iterator<String> text = texts.iterator();
        columns.forEach((columnNum, column) -> {
            String header = text.next();
            if (header == null || header.isEmpty()) {
                return;
            }
            check(header, column);
            Integer other = used.put(TableHeaderRules.toComparable(header), columnNum);
            if (other != null) {
                if (column instanceof FormulaColumn) {
                    throw new IllegalArgumentException(String.format("The header '%s' of a calculated column is the same to Excel as that of '%s'%s. Set a different one",
                        header, columns.get(other).getPropertyName(), differInCase(header, headers.get(other)) ? ", which ignores case" : ""));
                }
                throw new IllegalArgumentException(String.format("Column header '%s' of property '%s' is the same to Excel as that of '%s'%s. Set a different columnHeader on one of them%s",
                    header, column.getPropertyName(), columns.get(other).getPropertyName(), differInCase(header, headers.get(other)) ? ", which ignores case" : "",
                    column instanceof AnnotatedColumn<T> annotated && annotated.isWithoutAnnotation() ? ", and add @ReportColumn to every other component that is to stay a column" : ""));
            }
            headers.put(columnNum, header);
        });
        for (int columnNum = columns.firstKey(); columnNum <= columns.lastKey(); columnNum++) {
            if (!headers.containsKey(columnNum)) {
                int suffix = columnNum - columns.firstKey() + 1;
                while (used.containsKey(TableHeaderRules.toComparable("Column" + suffix))) {
                    suffix++;
                }
                headers.put(columnNum, "Column" + suffix);
                used.put(TableHeaderRules.toComparable("Column" + suffix), columnNum);
            }
        }
        return headers;
    }

    private static boolean differInCase(String header, String other) {
        return !header.equals(other) && toCapitals(header).equals(toCapitals(other));
    }

    private static String toCapitals(String header) {
        // To lower case first, because the capital ẞ has no other upper case.
        return header.toLowerCase(Locale.ROOT).toUpperCase(Locale.ROOT);
    }

    private static void check(String header, ColumnConfiguration<?> column) {
        TableHeaderRules.problemOf(header).ifPresent(problem -> {
            throw new IllegalArgumentException(String.format("Column header '%s' of property '%s' %s", header, column.getPropertyName(), problem));
        });
    }
}
