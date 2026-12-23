package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.WorkbookType;

import java.util.ArrayList;
import java.util.Comparator;
import java.util.HashMap;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;

/** The tables of a workbook while it is written, with the names that they get. */
final class WrittenTables {
    private final WorkbookType workbookType;
    private final Map<Table, NamedTable> byTable = new HashMap<>();
    /** By {@link SheetNames#toComparable}. */
    private final Map<String, NamedTable> byName = new HashMap<>();

    /** A table with its name. */
    static final class NamedTable {
        private final String name;
        private final DefaultSheetGenerator sheet;
        private final Map<String, String> headers;
        private Table table;

        private NamedTable(String name, DefaultSheetGenerator sheet, Table table, Map<String, String> headers) {
            this.name = name;
            this.sheet = sheet;
            this.table = table;
            this.headers = headers;
        }

        String name() {
            return name;
        }

        DefaultSheetGenerator sheet() {
            return sheet;
        }

        /** As long as streamed rows are being written, their table goes on to the end of the sheet. */
        Table table() {
            return table;
        }

        /** The headers by {@link TableHeaderRules#toComparable}, from left to right. */
        Map<String, String> headers() {
            return headers;
        }

        /** Comes after the last streamed row. The generator keeps its table, because the next workbook can have other rows. */
        void endAt(int lastRow) {
            table = table.endingAt(lastRow);
        }
    }

    WrittenTables(WorkbookType workbookType, List<DefaultSheetGenerator> sheets) {
        this.workbookType = workbookType;
        Map<Table, DefaultSheetGenerator> unnamed = new HashMap<>();
        for (DefaultSheetGenerator sheet : sheets) {
            for (Table table : sheet.tables()) {
                if (table.name() == null) {
                    unnamed.put(table, sheet);
                } else {
                    add(table.name(), sheet, table);
                }
            }
        }
        List<Table> inOrder = new ArrayList<>(unnamed.keySet());
        inOrder.sort(Comparator.comparingInt(Table::number));
        int number = 1;
        for (Table table : inOrder) {
            while (byName.containsKey(SheetNames.toComparable("Table" + number))) {
                number++;
            }
            add("Table" + number, unnamed.get(table), table);
        }
    }

    private void add(String name, DefaultSheetGenerator sheet, Table table) {
        Map<String, String> headers = new LinkedHashMap<>();
        sheet.headersOf(table).forEach(header -> headers.put(TableHeaderRules.toComparable(header), header));
        NamedTable named = new NamedTable(name, sheet, table, headers);
        byTable.put(table, named);
        byName.put(SheetNames.toComparable(name), named);
    }

    WorkbookType workbookType() {
        return workbookType;
    }

    NamedTable get(Table table) {
        return byTable.get(table);
    }

    /** Returns the table with this name, or null. */
    NamedTable find(String name) {
        return byName.get(SheetNames.toComparable(name));
    }
}
