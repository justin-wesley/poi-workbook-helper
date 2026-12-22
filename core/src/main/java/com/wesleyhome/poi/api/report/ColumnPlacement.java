package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.util.CellReference;

import java.util.Collection;
import java.util.NavigableMap;
import java.util.TreeMap;
import java.util.regex.Pattern;

/** Finds the sheet column of every report column. */
final class ColumnPlacement {
    private static final int LAST_COLUMN = SpreadsheetVersion.EXCEL2007.getLastColumnIndex();
    private static final Pattern LETTERS = Pattern.compile("[A-Za-z]{1,3}");

    private ColumnPlacement() {
    }

    static boolean hasIdentifier(ColumnConfiguration<?> column) {
        return !ReportColumn.NULL.equals(column.getColumn());
    }

    static int columnNumber(ColumnConfiguration<?> column) {
        String identifier = column.getColumn();
        // The letters are checked first, because the conversion accepts and overflows on almost anything.
        int columnNum = identifier != null && LETTERS.matcher(identifier).matches() ? CellReference.convertColStringToIndex(identifier) : -1;
        if (columnNum < 0 || columnNum > LAST_COLUMN) {
            throw new IllegalArgumentException(String.format("The identifier '%s' of property '%s' is not a column from A to XFD",
                identifier, column.getPropertyName()));
        }
        return columnNum;
    }

    /** The columns by their number, with those that have no identifier after the others in the order given. */
    static <C extends ColumnConfiguration<?>> NavigableMap<Integer, C> place(Collection<C> columns) {
        NavigableMap<Integer, C> placed = new TreeMap<>();
        for (C column : columns) {
            if (hasIdentifier(column)) {
                C other = placed.put(columnNumber(column), column);
                if (other != null) {
                    throw new IllegalArgumentException(String.format("Column identifier '%s' is used by both '%s' and '%s'",
                        column.getColumn(), other.getPropertyName(), column.getPropertyName()));
                }
            }
        }
        for (C column : columns) {
            if (!hasIdentifier(column)) {
                int columnNum = placed.isEmpty() ? 0 : placed.lastKey() + 1;
                if (columnNum > LAST_COLUMN) {
                    throw new IllegalArgumentException(String.format("There is no column left for property '%s' after XFD", column.getPropertyName()));
                }
                placed.put(columnNum, column);
            }
        }
        return placed;
    }
}
