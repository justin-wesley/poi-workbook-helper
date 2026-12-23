package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.WorkbookType;
import com.wesleyhome.poi.api.internal.WrittenTables.NamedTable;

import java.util.ArrayList;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Optional;
import java.util.regex.Pattern;
import java.util.stream.Collectors;
import java.util.stream.Stream;

/**
 * A formula that refers to tables by name. POI cannot read all such references, and none to a table that it did not create
 * yet, so they are checked here.
 *
 * @param written     the formula for the file, with every reference in the long form that the file format demands, but not escaped
 * @param withoutRefs the formula with a cell in place of each reference, which POI can check
 * @param relative    whether it also refers to rows by a number that would be another one in the next row
 */
record TableFormula(String written, String withoutRefs, boolean relative) {
    private static final String ANY_CELL = "$A$1";
    private static final Pattern SPECIAL_IN_REFERENCE = Pattern.compile("[\\[\\]#'@]");
    private static final Pattern RELATIVE_ROW = Pattern.compile("(?<![\\w$.])(\\$?[A-Za-z]{1,3}\\d+(?![\\w(!.])|\\d+:)|:\\d+");
    /** What follows the first sheet of several, as in Jan:Mar!A1. */
    private static final Pattern MORE_SHEETS = Pattern.compile(":('[^']*'|[^\\s!'(),:]+)!");
    private static final String AFTER_REFERENCE = " \t\r\n+-*/^&=<>%,;:)}";
    private static final String THIS_ROW = "#This Row";
    private static final Map<String, String> PARTS = Map.of("#all", "#All", "#data", "#Data", "#headers", "#Headers", "#totals", "#Totals",
        "#this row", THIS_ROW);
    /** In the order in which Excel writes them. */
    private static final List<List<String>> COMBINED_PARTS = List.of(List.of("#Headers", "#Data"), List.of("#Data", "#Totals"));

    /**
     * Returns the formula, or nothing if it does not refer to a table.
     *
     * @throws IllegalArgumentException if a reference is wrong, or if the workbook has no tables
     */
    static Optional<TableFormula> of(String formula, DefaultCellGenerator cell, WrittenTables tables) {
        return new Reader(formula, cell, tables).read();
    }

    /** A reference to the data of a column. */
    static String referenceTo(String tableName, String header) {
        return tableName + "[" + single(bracketed(header), header) + "]";
    }

    private static String bracketed(String header) {
        return "[" + SPECIAL_IN_REFERENCE.matcher(header).replaceAll("'$0") + "]";
    }

    /** Leaves out the brackets around the only column, unless Excel would ignore spaces that belong to its header. */
    private static String single(String bracketed, String header) {
        return header.equals(header.strip()) ? bracketed.substring(1, bracketed.length() - 1) : bracketed;
    }

    /** Goes through a formula from left to right. */
    private static final class Reader {
        private final String formula;
        private final DefaultCellGenerator cell;
        private final WrittenTables tables;
        private final StringBuilder written = new StringBuilder();
        private final StringBuilder withoutRefs = new StringBuilder();
        private int position;
        private boolean found;

        Reader(String formula, DefaultCellGenerator cell, WrittenTables tables) {
            this.formula = formula;
            this.cell = cell;
            this.tables = tables;
        }

        Optional<TableFormula> read() {
            while (position < formula.length()) {
                char c = formula.charAt(position);
                if (c == '"' || c == '\'') {
                    // A doubled quote inside looks like the start of another text, which makes no difference here.
                    int end = formula.indexOf(c, position + 1);
                    copyTo(end < 0 ? formula.length() : end + 1);
                } else if (c == '[') {
                    readBrackets();
                } else if (TableNameRules.isPart(c)) {
                    readName();
                } else {
                    copyTo(position + 1);
                }
            }
            if (!found) {
                return Optional.empty();
            }
            // Texts and names of sheets can make this true by mistake, which only leaves out a hint for Excel.
            boolean relative = RELATIVE_ROW.matcher(withoutRefs).find();
            return Optional.of(new TableFormula(written.toString(), withoutRefs.toString(), relative));
        }

        private void copyTo(int end) {
            written.append(formula, position, end);
            withoutRefs.append(formula, position, end);
            position = end;
        }

        private char charAt(int index) {
            return index >= 0 && index < formula.length() ? formula.charAt(index) : ' ';
        }

        /** Without a name in front of them, brackets are another workbook, or the table that the cell is in. */
        private void readBrackets() {
            int end = endOfBrackets(formula, position);
            char next = charAt(end + 1);
            if (end < 0 || next == '!' || TableNameRules.isPart(next)) {
                copyTo(end < 0 ? formula.length() : end + 1);
                return;
            }
            checkHasTables();
            NamedTable own = ownTable();
            if (own == null) {
                throw problem("refers to " + formula.substring(position, end + 1) + " without a table, but the cell is not in one");
            }
            addReference(own, formula.substring(position + 1, end), end + 1);
        }

        private NamedTable ownTable() {
            Table table = ((DefaultSheetGenerator) cell.sheet()).tableAt(cell.rowNum(), cell.columnNum());
            return table == null ? null : tables.get(table);
        }

        private void readName() {
            int end = position;
            while (end < formula.length() && TableNameRules.isPart(formula.charAt(end))) {
                end++;
            }
            String name = formula.substring(position, end);
            char next = charAt(end);
            if (charAt(position - 1) == '!') {
                // Belongs to a sheet or to another workbook, with its brackets.
                copyTo(next == '[' ? Math.max(endOfBrackets(formula, end), end) + 1 : end);
            } else if (next == '[') {
                readReference(name, end);
            } else if (tables.find(name) != null && next != '(' && next != '!' && !MORE_SHEETS.matcher(formula).region(end, formula.length()).lookingAt()) {
                checkHasTables();
                addReference(tables.find(name), "", end);
            } else {
                copyTo(end);
            }
        }

        private void readReference(String name, int start) {
            checkHasTables();
            NamedTable table = tables.find(name);
            if (table == null) {
                throw problem("refers to the table " + name + ", which the workbook does not have");
            }
            int end = endOfBrackets(formula, start);
            if (end < 0) {
                throw problem("has a bracket that is not closed");
            }
            addReference(table, formula.substring(start + 1, end), end + 1);
        }

        private void checkHasTables() {
            if (tables.workbookType() == WorkbookType.EXCEL_BIN) {
                throw problem(String.format("refers to a table, but %s writes no tables. Refer to cells such as A2:A9, or use %s or %s",
                    tables.workbookType(), WorkbookType.EXCEL_OPEN, WorkbookType.EXCEL_STREAM));
            }
        }

        private void addReference(NamedTable table, String content, int end) {
            if (charAt(position - 1) == '$' || AFTER_REFERENCE.indexOf(charAt(end)) < 0) {
                throw problem("has something right next to the reference " + formula.substring(position, end));
            }
            written.append(table.name()).append('[').append(contentFor(table, content)).append(']');
            withoutRefs.append(ANY_CELL);
            position = end;
            found = true;
        }

        private String contentFor(NamedTable table, String content) {
            String text = content.strip();
            if (text.startsWith("@")) {
                String columns = text.substring(1).strip();
                return columns.startsWith("[") ? contentFor(table, List.of(THIS_ROW), brackets(columns, false))
                    : contentFor(table, List.of(THIS_ROW), columns.isEmpty() ? List.of() : List.of(columns));
            }
            if (text.startsWith("[")) {
                List<String> all = brackets(text, true);
                List<String> parts = all.stream().filter(part -> part.startsWith("#")).toList();
                return contentFor(table, parts, all.subList(parts.size(), all.size()));
            }
            if (text.startsWith("#")) {
                return contentFor(table, List.of(text), List.of());
            }
            return contentFor(table, List.of(), text.isEmpty() ? List.of() : List.of(content));
        }

        /** Returns what is in each pair of brackets: parts of the table separated by commas, then a column, or two with a colon. */
        private List<String> brackets(String text, boolean withParts) {
            List<String> contents = new ArrayList<>();
            boolean inParts = withParts;
            int columns = 0;
            int start = 0;
            while (true) {
                int end = charIn(text, start) == '[' ? endOfBrackets(text, start) : -1;
                if (end < 0) {
                    throw unreadable(text);
                }
                String content = text.substring(start + 1, end);
                boolean part = content.startsWith("#");
                if (part && !inParts) {
                    throw unreadable(text);
                }
                contents.add(content);
                columns += part ? 0 : 1;
                int next = skipSpaces(text, end + 1);
                if (next == text.length()) {
                    return contents;
                }
                if (text.charAt(next) != (part ? ',' : ':') || columns == 2) {
                    throw unreadable(text);
                }
                inParts = part;
                start = skipSpaces(text, next + 1);
            }
        }

        private static char charIn(String text, int index) {
            return index < text.length() ? text.charAt(index) : ' ';
        }

        private static int skipSpaces(String text, int index) {
            int next = index;
            while (next < text.length() && Character.isWhitespace(text.charAt(next))) {
                next++;
            }
            return next;
        }

        private String contentFor(NamedTable table, List<String> givenParts, List<String> givenColumns) {
            List<String> parts = inOrder(givenParts.stream().map(part -> partOf(table, part)).toList());
            List<String> headers = givenColumns.stream().map(column -> headerOf(table, column)).toList();
            if (parts.isEmpty() && headers.size() == 1) {
                return single(bracketed(headers.get(0)), headers.get(0));
            }
            if (parts.size() == 1 && headers.isEmpty()) {
                return parts.get(0);
            }
            String columns = headers.stream().map(TableFormula::bracketed).collect(Collectors.joining(":"));
            return Stream.concat(parts.stream().map(part -> "[" + part + "]"), Stream.of(columns))
                .filter(each -> !each.isEmpty())
                .collect(Collectors.joining(","));
        }

        private List<String> inOrder(List<String> parts) {
            if (parts.size() < 2) {
                return parts;
            }
            return COMBINED_PARTS.stream()
                .filter(combined -> combined.size() == parts.size() && parts.containsAll(combined))
                .findFirst()
                .orElseThrow(() -> problem("cannot combine " + String.join(" and ", parts)));
        }

        private String partOf(NamedTable table, String given) {
            String part = PARTS.get(given.strip().toLowerCase(Locale.ROOT));
            if (part == null) {
                throw problem(String.format("refers to %s, which is not a part of a table. Write '# for a header with a #", given));
            }
            if (part.equals("#Totals") && table.table().totals() == null) {
                throw problem("refers to the totals row of " + table.name() + ", which has none");
            }
            if (part.equals(THIS_ROW) && !(cell.sheet() == table.sheet() && table.table().hasData(cell.rowNum()))) {
                throw problem("refers to its own row of " + table.name() + ", which has no data there");
            }
            return part;
        }

        private String headerOf(NamedTable table, String column) {
            String name = unescaped(column);
            String header = table.headers().get(TableHeaderRules.toComparable(name));
            if (header == null) {
                header = table.headers().get(TableHeaderRules.toComparable(name.strip()));
            }
            if (header == null) {
                throw problem(String.format("refers to the column '%s' of %s, which has %s", name, table.name(), String.join(", ", table.headers().values())));
            }
            return header;
        }

        private static String unescaped(String column) {
            return column.replaceAll("(?s)'(.)", "$1");
        }

        /** Returns the position of the bracket that closes the one at the start, or -1. */
        private static int endOfBrackets(String text, int start) {
            int depth = 0;
            for (int i = start; i < text.length(); i++) {
                char c = text.charAt(i);
                if (c == '\'') {
                    i++;
                } else if (c == '[') {
                    depth++;
                } else if (c == ']' && --depth == 0) {
                    return i;
                }
            }
            return -1;
        }

        private IllegalArgumentException unreadable(String text) {
            return problem("has a reference that cannot be read: [" + text + "]");
        }

        private IllegalArgumentException problem(String problem) {
            return new IllegalArgumentException(String.format("The formula '%s' in cell %s on sheet '%s' %s", formula, cell.cellAddress(), cell.sheet(), problem));
        }
    }
}
