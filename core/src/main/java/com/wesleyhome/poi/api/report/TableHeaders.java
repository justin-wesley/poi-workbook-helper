package com.wesleyhome.poi.api.report;

import java.text.Normalizer;
import java.util.*;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/** The headers of a report's table. Excel does not open a file with a table header that breaks one of these rules. */
final class TableHeaders {
    private static final int MAX_LENGTH = 255;
    private static final Pattern REFUSED_CHARACTER = Pattern.compile("[\\x00-\\x1F\\uFFFE\\uFFFF&&[^\\t\\n\\r]]");
    /** How the file format writes characters that XML does not allow, which it reads back in any text. */
    private static final Pattern ESCAPED_CHARACTER = Pattern.compile("_x([0-9A-Fa-f]{4})_");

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
        Map<String, ColumnConfiguration<T>> used = new HashMap<>();
        Iterator<String> text = texts.iterator();
        columns.forEach((columnNum, column) -> {
            String header = text.next();
            if (header == null || header.isEmpty()) {
                return;
            }
            check(header, column);
            ColumnConfiguration<T> other = used.put(toComparable(header), column);
            if (other != null) {
                throw new IllegalArgumentException(String.format("Column header '%s' of property '%s' is the same to Excel as that of '%s', which ignores case",
                    header, column.getPropertyName(), other.getPropertyName()));
            }
            headers.put(columnNum, header);
        });
        for (int columnNum = columns.firstKey(); columnNum <= columns.lastKey(); columnNum++) {
            if (!headers.containsKey(columnNum)) {
                int suffix = columnNum - columns.firstKey() + 1;
                while (used.containsKey(toComparable("Column" + suffix))) {
                    suffix++;
                }
                headers.put(columnNum, "Column" + suffix);
                used.put(toComparable("Column" + suffix), null);
            }
        }
        return headers;
    }

    private static void check(String header, ColumnConfiguration<?> column) {
        if (header.length() > MAX_LENGTH) {
            throw new IllegalArgumentException(String.format("Column header '%s' of property '%s' has more than %d characters",
                header, column.getPropertyName(), MAX_LENGTH));
        }
        if (REFUSED_CHARACTER.matcher(header).find()) {
            throw new IllegalArgumentException(String.format("Column header '%s' of property '%s' has a character that Excel does not allow",
                header, column.getPropertyName()));
        }
    }

    /** Equal for headers that Excel takes for the same, such as "Straße" and "STRASSE". */
    private static String toComparable(String header) {
        String text = ESCAPED_CHARACTER.matcher(header)
            .replaceAll(escaped -> Matcher.quoteReplacement(String.valueOf((char) Integer.parseInt(escaped.group(1), 16))));
        // To lower case first, because the capital ẞ has no other upper case.
        return Normalizer.normalize(text, Normalizer.Form.NFC).toLowerCase(Locale.ROOT).toUpperCase(Locale.ROOT);
    }
}
