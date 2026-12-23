package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.*;
import com.wesleyhome.poi.api.internal.DefaultTableTotals.Total;
import com.wesleyhome.poi.api.internal.StreamedRows.Wording;
import com.wesleyhome.poi.api.TotalsRowFunction;
import org.apache.poi.hssf.usermodel.HSSFSheet;
import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.formula.FormulaParseException;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellAddress;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.WorkbookUtil;

import java.util.*;
import java.util.concurrent.atomic.AtomicInteger;
import java.util.function.BiConsumer;
import java.util.function.Consumer;
import java.util.function.Supplier;
import java.util.stream.Stream;

public class DefaultSheetGenerator implements SheetGenerator {
    /** Excel refuses to open a file with more links on one sheet. */
    private static final int MAX_HYPERLINKS = 65_530;
    private final DefaultWorkbookGenerator workbookGenerator;
    private String givenName;
    /** The given name without anything that Excel does not allow. */
    private String sheetName;
    private RowGenerator workingRow;
    private int startRowNum = 0;
    private final SortedMap<Integer, DefaultRowGenerator> rows;
    private final Set<Integer> autosizeColumns = new TreeSet<>();
    private boolean autosizeAll;
    private final Set<Integer> hiddenColumns = new TreeSet<>();
    /** Only for the workbook that is being written. */
    private final Set<Integer> columnsHiddenByStreamedRows = new TreeSet<>();
    /** Only for the workbook that is being written. */
    private final Set<Integer> columnsAutosizedByStreamedRows = new TreeSet<>();
    private final List<Table> tables = new ArrayList<>();
    private final List<Band> bands = new ArrayList<>();
    private final Map<CellRangeAddress, DefaultValidation> validations = new LinkedHashMap<>();
    private DefaultPrintSetup printSetup;
    private int frozenRows;
    private int frozenColumns;
    /** Those below all other rows, or null. */
    private StreamedRows<?> streamedRows;
    /** The start of the table that was open when the streamed rows were added, or null. */
    private CellGenerator streamedTableStart;
    /** The table with the streamed rows, which is as long as it can get, or null. */
    private Table streamedTable;
    private int hyperlinkCount;
    /** Of the workbook that is being written. */
    private WrittenTables writtenTables;

    private record Band(CellRangeAddress range, DefaultBanding banding) {
    }

    DefaultSheetGenerator(DefaultWorkbookGenerator workbookGenerator, String givenName) {
        this.workbookGenerator = workbookGenerator;
        setName(givenName);
        this.rows = new TreeMap<>();
    }

    @Override
    public SheetGenerator withSheetName(String sheetName) {
        workbookGenerator.checkNotWriting("rename a sheet");
        workbookGenerator.moveToName(this, sheetName);
        setName(sheetName);
        return this;
    }

    private void setName(String givenName) {
        this.givenName = givenName;
        this.sheetName = WorkbookUtil.createSafeSheetName(givenName);
    }

    public String givenName() {
        return givenName;
    }

    /** Says whether no row was created yet. */
    public boolean isEmpty() {
        return rows.isEmpty() && streamedRows == null;
    }

    @Override
    public SheetGenerator withStartRow(int rowNum) {
        workbookGenerator.checkNotWriting("change the start row");
        if (!isEmpty()) {
            throw new IllegalArgumentException("Rows have already been generated. This must be called before any rows are created");
        }
        startRowNum = rowNum;
        return this;
    }

    @Override
    public Workbook createWorkbook() {
        return workbookGenerator.createWorkbook();
    }

    @Override
    public WorkbookGenerator workbook() {
        return this.workbookGenerator;
    }

    @Override
    public SheetGenerator sheet(String sheetName) {
        return workbookGenerator.sheet(sheetName);
    }

    @Override
    public SheetGenerator sheet() {
        return this;
    }

    @Override
    public RowGenerator row(int rowNum) {
        if (workbookGenerator.isWriting()) {
            DefaultRowGenerator streamed = streamedRow();
            if (streamed != null && streamed.rowNum() == rowNum) {
                return streamed;
            }
            workbookGenerator.checkNotWriting(String.format("go to row %d of sheet '%s'", rowNum + 1, sheetName));
        }
        checkAboveStreamedRows(rowNum);
        return workingRow = rows.computeIfAbsent(rowNum, rn -> new DefaultRowGenerator(this, rn));
    }

    @Override
    public <T> SheetGenerator streamRows(Iterable<T> items, BiConsumer<RowGenerator, ? super T> writeRow) {
        return streamRows(new StreamedRows.Items<>(items, workbookGenerator.usedIterators(), Wording.ITEMS), writeRow, Wording.ITEMS, Set.of());
    }

    @Override
    public <T> SheetGenerator streamRowsFrom(Supplier<? extends Stream<? extends T>> streams, BiConsumer<RowGenerator, ? super T> writeRow) {
        return streamRows(new StreamedRows.Streams<T>(streams, Wording.ITEMS), writeRow, Wording.ITEMS, Set.of());
    }

    /**
     * Streams the rows of a report, with the named styles that its rows have now.
     *
     * @param columns those with a cell if there are no records
     */
    public <T> void streamRecords(Iterable<T> records, BiConsumer<RowGenerator, ? super T> writeRow, Set<Integer> columns) {
        streamRows(new StreamedRows.Items<>(records, workbookGenerator.usedIterators(), Wording.RECORDS), writeRow, Wording.RECORDS, columns);
    }

    /** Does the same as {@link #streamRecords} with a stream for each workbook. */
    public <T> void streamRecordsFrom(Supplier<? extends Stream<? extends T>> streams, BiConsumer<RowGenerator, ? super T> writeRow, Set<Integer> columns) {
        streamRows(new StreamedRows.Streams<T>(streams, Wording.RECORDS), writeRow, Wording.RECORDS, columns);
    }

    private <T> SheetGenerator streamRows(StreamedRows.Source<T> source, BiConsumer<RowGenerator, ? super T> writeRow, Wording wording, Set<Integer> blankColumns) {
        Objects.requireNonNull(writeRow, "writeRow");
        workbookGenerator.checkNotWriting("stream other rows");
        CellGenerator tableStart = workbookGenerator.tableStart();
        if (tableStart != null && tableStart.sheet() != this) {
            workbookGenerator.checkNoOpenTable("streamRows on sheet '" + sheetName + "'");
        }
        if (streamedRows != null) {
            throw new IllegalStateException(String.format("The sheet '%s' has streamed rows already. Nothing can come after them, so write all items in one call", sheetName));
        }
        streamedRows = new StreamedRows<>(nextRowNum(), source, writeRow, workbookGenerator.cellStyleManager(), wording, blankColumns);
        streamedTableStart = tableStart;
        return this;
    }

    /** Says whether the table that starts at this cell contains the streamed rows. */
    boolean streamsInto(CellGenerator tableStart) {
        return streamedTableStart == tableStart && streamedTable == null;
    }

    /** Fails if nothing can be added to the sheet, because its last rows are not known before the workbook is written. */
    public void checkCanAddRows() {
        checkAboveStreamedRows(nextRowNum());
    }

    /** Fails for a row that only {@link #streamRows} can write, unless its function is running. */
    public void checkAboveStreamedRows(int rowNum) {
        if (streamedRows != null && streamedRow() == null && rowNum >= streamedRows.firstRow()) {
            throw new IllegalStateException(String.format("Row %d of sheet '%s' cannot be written, because the rows from %d on belong to %s, "
                + "which must come last on its sheet", rowNum + 1, sheetName, streamedRows.firstRow() + 1, streamedRows.wording().owner));
        }
    }

    int lastHeaderColumn(CellGenerator tableStart) {
        return rows.get(tableStart.rowNum()).lastValueFrom(tableStart.columnNum());
    }

    /** @param table a table that ends at a row above the streamed ones */
    void addStreamedTable(Table table) {
        int lastRow = version().getLastRowIndex();
        // The blank row of a table without items needs room as well.
        Table untilStreamed = table.endingAt(Math.max(streamedRows.firstRow() - 1, table.range().getFirstRow() + 1));
        SortedMap<Integer, Total> totals = resolveTotals(table);
        if (!totals.isEmpty()) {
            checkTotalsFit(untilStreamed, totals);
        }
        if (untilStreamed.range().getLastRow() > lastRow) {
            throw invalidTable(table, String.format("needs a row below its header, but row %d is the last one", lastRow + 1));
        }
        streamedTable = totals.isEmpty() ? table.endingAt(lastRow)
            : table.endingAt(lastRow - 1).withTotals(new TotalsRow(lastRow, totals));
        tables.add(streamedTable);
    }

    private SortedMap<Integer, Total> resolveTotals(Table table) {
        SortedMap<Integer, Total> totals = new TreeMap<>();
        ((DefaultTableTotals) table.configuration().getTotals()).resolve(headersOf(table))
            .forEach((position, total) -> totals.put(table.range().getFirstColumn() + position, total));
        return totals;
    }

    private void checkTotalsFit(Table table, SortedMap<Integer, Total> totals) {
        int lastRow = version().getLastRowIndex();
        if (table.range().getLastRow() >= lastRow) {
            throw invalidTable(table, String.format("needs a row below it for its totals, but row %d is the last one", lastRow + 1));
        }
        if (getWorkbookType() != WorkbookType.EXCEL_BIN) {
            totals.forEach((column, total) -> Optional.ofNullable(total.label()).flatMap(TableHeaderRules::problemOfLabel).ifPresent(problem -> {
                throw invalidTable(table, String.format("cannot have the label below '%s', which %s",
                    headersOf(table).get(column - table.range().getFirstColumn()), problem));
            }));
        }
    }

    void addTable(Table table) {
        CellRangeAddress range = table.range();
        SortedMap<Integer, Total> totals = resolveTotals(table);
        if (totals.isEmpty()) {
            tables.add(table);
            return;
        }
        checkHasData(table);
        checkTotalsFit(table, totals);
        TotalsRow totalsRow = new TotalsRow(range.getLastRow() + 1, totals);
        checkAboveStreamedRows(totalsRow.rowNum());
        for (int column = range.getFirstColumn(); column <= range.getLastColumn(); column++) {
            DefaultCellGenerator below = existingCell(totalsRow.rowNum(), column);
            if (below != null && below.hasValue()) {
                throw new IllegalStateException(String.format("The totals row of the table %s on sheet '%s' would replace what is in %s",
                    range.formatAsString(), sheetName, below.cellAddress()));
            }
        }
        // Not row(...), which would make it the current row.
        DefaultRowGenerator row = rows.computeIfAbsent(totalsRow.rowNum(), rowNum -> new DefaultRowGenerator(this, rowNum));
        fillTotalsRow(row, range, totals);
        tables.add(table.withTotals(totalsRow));
    }

    private static void fillTotalsRow(DefaultRowGenerator row, CellRangeAddress range, SortedMap<Integer, Total> totals) {
        totals.forEach((column, total) -> {
            String content = TotalsRow.contentOf(total, range, column);
            if (total.label() != null) {
                row.cell(column).havingValue(content);
            } else {
                row.cell(column).withFormula(content);
            }
        });
    }

    List<Table> tables() {
        return tables;
    }

    /**
     * Says whether the cell has a value, is under merged cells that start on its left, or is in a table, where it can be blank. The
     * first of several merged cells is not taken before it has a value.
     */
    public boolean isTaken(int rowNum, int columnNum) {
        DefaultRowGenerator row = existingRow(rowNum);
        return row != null && row.isTaken(columnNum) || tableAt(rowNum, columnNum) != null;
    }

    /** Says whether the cell is the first of several merged ones. */
    public boolean startsMergedCells(int rowNum, int columnNum) {
        DefaultCellGenerator cell = existingCell(rowNum, columnNum);
        return cell != null && cell.getCellsToMerge() > 0;
    }

    /** Returns the table with this cell, also in its totals row, or null. */
    Table tableAt(int rowNum, int columnNum) {
        return tables.stream().filter(table -> table.rangeWithTotals().isInRange(rowNum, columnNum)).findFirst().orElse(null);
    }

    List<String> headersOf(Table table) {
        List<String> headers = new ArrayList<>();
        for (int column = table.range().getFirstColumn(); column <= table.range().getLastColumn(); column++) {
            DefaultCellGenerator header = existingCell(table.range().getFirstRow(), column);
            headers.add(header == null ? "" : header.text());
        }
        return headers;
    }

    /** Returns the cell, or null if it was not created yet. */
    private DefaultCellGenerator existingCell(int rowNum, int columnNum) {
        DefaultRowGenerator row = existingRow(rowNum);
        return row == null ? null : row.existingCell(columnNum);
    }

    private DefaultRowGenerator existingRow(int rowNum) {
        DefaultRowGenerator streamed = streamedRow();
        return streamed != null && streamed.rowNum() == rowNum ? streamed : rows.get(rowNum);
    }

    /** The row of this sheet whose function is running, or null. */
    private DefaultRowGenerator streamedRow() {
        DefaultRowGenerator streamed = workbookGenerator.streamedRow();
        return streamed != null && streamed.sheet() == this ? streamed : null;
    }

    @Override
    public RowGenerator row() {
        if (this.workingRow == null) {
            return nextRow();
        }
        return this.workingRow;
    }

    @Override
    public RowGenerator nextRow() {
        workbookGenerator.checkNotWriting("add another row");
        return row(nextRowNum());
    }

    /** Returns what removes the rows from {@link #nextRowNum()} on, with their tables, that are created after this call. */
    Runnable undoOfNewRows() {
        int firstNewRow = nextRowNum();
        RowGenerator rowBefore = workingRow;
        Set<Integer> autosizedBefore = Set.copyOf(autosizeColumns);
        StreamedRows<?> streamedBefore = streamedRows;
        CellGenerator streamedTableStartBefore = streamedTableStart;
        Table streamedTableBefore = streamedTable;
        return () -> {
            streamedRows = streamedBefore;
            streamedTableStart = streamedTableStartBefore;
            streamedTable = streamedTableBefore;
            rows.tailMap(firstNewRow).clear();
            tables.removeIf(table -> table.range().getFirstRow() >= firstNewRow);
            workingRow = rowBefore;
            autosizeColumns.retainAll(autosizedBefore);
        };
    }

    /** Returns the number of the row that {@link #nextRow()} creates. */
    public int nextRowNum() {
        if (rows.isEmpty()) {
            return startRowNum;
        }
        return rows.lastKey() + 1;
    }

    @Override
    public CellGenerator nextCell() {
        if (workingRow == null) {
            return nextRow().nextCell();
        }
        return workingRow.nextCell();
    }

    @Override
    public CellGenerator cell(int rowNum, int columnNumber) {
        return row(rowNum).cell(columnNumber);
    }

    @Override
    public CellGenerator cell() {
        return this.row().cell();
    }

    @Override
    public CellStyler cellStyler() {
        return this.workbookGenerator.cellStyler();
    }

    @Override
    public SheetGenerator autosize(int... columnNums) {
        for (int columnNum : columnNums) {
            // A streamed row can only ask for a column that is measured anyway.
            if (streamedRow() != null && (autosizeAll || autosizeColumns.contains(columnNum))) {
                this.columnsAutosizedByStreamedRows.add(columnNum);
            } else {
                checkCanAutosize();
                this.autosizeColumns.add(columnNum);
            }
        }
        return this;
    }

    @Override
    public SheetGenerator autosize() {
        if (!autosizeAll) {
            checkCanAutosize();
            this.autosizeAll = true;
        }
        return this;
    }

    private void checkCanAutosize() {
        workbookGenerator.checkNotWriting("autosize a column. Call autosize on the sheet before");
    }

    /** The columns to autosize, which streamed rows can still add to. */
    private final class AutosizedColumns {
        private final Set<Integer> columns = new TreeSet<>(autosizeColumns);
        private final Set<Integer> columnsWithWidth = new HashSet<>();
        /** Also those with a width, because a later streamed row can still ask for them. */
        private final Set<Integer> measured = new HashSet<>(autosizeColumns);

        void addThoseOf(Collection<DefaultRowGenerator> rows) {
            if (autosizeAll) {
                rows.forEach(row -> row.collectColumns(columns, columnsWithWidth));
                if (streamedRows != null) {
                    measured.addAll(columnsWithWidth);
                }
                columns.removeAll(columnsWithWidth);
                columns.addAll(autosizeColumns);
                columns.addAll(columnsAutosizedByStreamedRows);
                measured.addAll(columns);
            }
        }
    }

    @Override
    public SheetGenerator withBanding(String range, Banding banding) {
        workbookGenerator.checkNotWriting("add banding");
        Objects.requireNonNull(range, "range");
        Objects.requireNonNull(banding, "banding");
        CellRangeAddress cells = parseRangeOfSheet(range);
        DefaultBanding given = (DefaultBanding) banding;
        bands.add(new Band(given.withoutHeaders(cells), given));
        return this;
    }

    @Override
    public SheetGenerator withValidation(String range, Validation validation) {
        workbookGenerator.checkNotWriting("add a validation");
        Objects.requireNonNull(range, "range");
        DefaultValidation given = (DefaultValidation) Objects.requireNonNull(validation, "validation");
        CellRangeAddress cells = parseRangeOfSheet(range);
        validations.keySet().stream().filter(other -> cells.intersects(other) && !cells.equals(other)).findFirst().ifPresent(other -> {
            throw new IllegalArgumentException(String.format("The range %s overlaps %s, which has a validation already", range, other.formatAsString()));
        });
        validations.put(cells, given);
        return this;
    }

    @Override
    public SheetGenerator withPrintSetup(PrintSetup printSetup) {
        workbookGenerator.checkNotWriting("change the print setup");
        DefaultPrintSetup given = (DefaultPrintSetup) Objects.requireNonNull(printSetup, "printSetup");
        given.ranges().forEach(range -> checkFits(range, range.formatAsString()));
        this.printSetup = given;
        return this;
    }

    private CellRangeAddress parseRangeOfSheet(String range) {
        CellRangeAddress cells = parseRange(range);
        checkFits(cells, range);
        return cells;
    }

    private void checkFits(CellRangeAddress cells, String range) {
        SpreadsheetVersion version = version();
        if (cells.getLastRow() > version.getLastRowIndex() || cells.getLastColumn() > version.getLastColumnIndex()) {
            throw new IllegalArgumentException(String.format("The range %s is larger than a sheet of %s, which ends at %s", range, getWorkbookType(),
                new CellAddress(version.getLastRowIndex(), version.getLastColumnIndex())));
        }
    }

    static CellRangeAddress parseRange(String range) {
        String[] corners = range.split(":", -1);
        try {
            CellAddress first = CellNameHelper.parse(corners[0]);
            CellAddress last = CellNameHelper.parse(corners[corners.length - 1]);
            if (corners.length <= 2) {
                return new CellRangeAddress(Math.min(first.getRow(), last.getRow()), Math.max(first.getRow(), last.getRow()),
                    Math.min(first.getColumn(), last.getColumn()), Math.max(first.getColumn(), last.getColumn()));
            }
        } catch (IllegalArgumentException e) {
            // The message below shows the whole range.
        }
        throw new IllegalArgumentException(String.format("'%s' is not a range such as A2:D20", range));
    }

    @Override
    public SheetGenerator withFrozenRows(int rows) {
        workbookGenerator.checkNotWriting("freeze rows");
        // An .xls file has the number as a short, and Excel shows none of the rows with a larger one.
        checkCanFreeze(rows, getWorkbookType() == WorkbookType.EXCEL_BIN ? Short.MAX_VALUE : version().getLastRowIndex(), "rows");
        this.frozenRows = rows;
        return this;
    }

    @Override
    public SheetGenerator withFrozenColumns(int columns) {
        workbookGenerator.checkNotWriting("freeze columns");
        checkCanFreeze(columns, version().getLastColumnIndex(), "columns");
        this.frozenColumns = columns;
        return this;
    }

    private void checkCanFreeze(int count, int max, String what) {
        if (count < 0 || count > max) {
            throw new IllegalArgumentException(String.format("Cannot freeze %d %s: a sheet of %s can have 0 to %d frozen %s",
                count, what, getWorkbookType(), max, what));
        }
    }

    private SpreadsheetVersion version() {
        return getWorkbookType() == WorkbookType.EXCEL_BIN ? SpreadsheetVersion.EXCEL97 : SpreadsheetVersion.EXCEL2007;
    }

    @Override
    public SheetGenerator hide(int columnNum) {
        if (streamedRow() != null) {
            this.columnsHiddenByStreamedRows.add(columnNum);
        } else {
            workbookGenerator.checkNotWriting("hide a column of sheet '" + sheetName + "'");
            this.hiddenColumns.add(columnNum);
        }
        return this;
    }

    @Override
    public int rowNum() {
        if (workingRow == null) {
            throw new IllegalStateException("There is no current row on sheet '" + sheetName + "' yet");
        }
        return workingRow.rowNum();
    }

    @Override
    public int columnNum() {
        if (workingRow == null) {
            throw new IllegalStateException("There is no current cell on sheet '" + sheetName + "' yet");
        }
        return workingRow.columnNum();
    }

    @Override
    public CellGenerator startTable() {
        return cell().startTable();
    }

    @Override
    public CellGenerator endTable(TableConfiguration tableConfiguration) {
        workbookGenerator.checkTableCanEndOn(this);
        return row().endTable(tableConfiguration);
    }


    @Override
    public WorkbookType getWorkbookType() {
        return this.workbookGenerator.getWorkbookType();
    }


    Sheet createSheet(Workbook workbook) {
        return workbook.createSheet(sheetName);
    }

    void applySheet(Sheet sheet, WrittenTables writtenTables) {
        this.writtenTables = writtenTables;
        hyperlinkCount = 0;
        columnsHiddenByStreamedRows.clear();
        columnsAutosizedByStreamedRows.clear();
        AutosizedColumns autosized = new AutosizedColumns();
        autosized.addThoseOf(rows.values());
        ColumnSizer columnSizer = new ColumnSizer(autosized.measured);
        List<Table> tablesWithTotals = tables.stream().filter(table -> table.totals() != null).toList();
        tablesWithTotals.stream().filter(table -> table != streamedTable).forEach(this::inheritFormats);
        List<TotalsRow.Calculation> calculations = tablesWithTotals.stream().map(table -> new TotalsRow.Calculation(writtenTables.get(table))).toList();
        List<TableWriter> tableWriters = getWorkbookType() == WorkbookType.EXCEL_BIN ? List.of()
            : tables.stream().map(table -> new TableWriter(this, table, writtenTables)).toList();
        Consumer<DefaultRowGenerator> writeRow = row -> {
            Row written = row.applyRow(sheet);
            calculations.forEach(calculation -> calculation.readOrFill(written));
            tableWriters.forEach(tableWriter -> tableWriter.add(row, written));
            // Last, because the results can be the widest of their columns.
            row.measure(written, columnSizer);
        };
        rows.values().forEach(writeRow);
        if (streamedRows != null) {
            writeStreamedRows(streamedRows, row -> {
                autosized.addThoseOf(List.of(row));
                writeRow.accept(row);
            });
        }
        columnSizer.apply(sheet, autosized.columns);
        bands.forEach(band -> band.banding().applyTo(sheet, band.range()));
        hiddenColumns.forEach(colNum -> sheet.setColumnHidden(colNum, true));
        columnsHiddenByStreamedRows.forEach(colNum -> sheet.setColumnHidden(colNum, true));
        if (frozenRows > 0 || frozenColumns > 0) {
            sheet.createFreezePane(frozenColumns, frozenRows);
        }
        tableWriters.forEach(tableWriter -> tableWriter.createOn(sheet));
        if (sheet instanceof HSSFSheet) {
            ArrayConstants.correct((HSSFSheet) sheet);
        }
    }

    /** Generates one row after the other, and keeps none of them, except for the last value above each total. */
    private <T> void writeStreamedRows(StreamedRows<T> streamed, Consumer<DefaultRowGenerator> finishedRow) {
        RowGenerator rowBefore = workingRow;
        int lastRow = streamedTable == null ? version().getLastRowIndex() : streamedTable.range().getLastRow();
        AtomicInteger nextRow = new AtomicInteger(streamed.firstRow());
        Map<Integer, DefaultCellGenerator> lastValues = new HashMap<>();
        try {
            streamed.source().forEach(item -> {
                if (nextRow.get() > lastRow) {
                    throw new IllegalArgumentException(String.format("%s than fit on sheet '%s', which ends at row %d%s", streamed.wording().tooMany, sheetName,
                        version().getLastRowIndex() + 1, lastRow < version().getLastRowIndex() ? " and needs that one for the totals" : ""));
                }
                DefaultRowGenerator row = new DefaultRowGenerator(this, nextRow.getAndIncrement(), streamed);
                workingRow = row;
                workbookGenerator.writeStreamedRow(row, () -> streamed.writeRow().accept(row, item));
                finishedRow.accept(row);
                noteLastValues(row, lastValues);
            });
            if (streamedTable != null) {
                endStreamedTable(nextRow.get(), lastValues, finishedRow);
            }
        } finally {
            workingRow = rowBefore;
        }
    }

    /** Notes the cells that {@link #lastValue} would find: those with a value, or else that of the first row below the header. */
    private void noteLastValues(DefaultRowGenerator row, Map<Integer, DefaultCellGenerator> lastValues) {
        if (streamedTable == null || streamedTable.totals() == null) {
            return;
        }
        boolean isFirst = row.rowNum() == streamedTable.range().getFirstRow() + 1;
        for (Integer column : streamedTable.totals().totals().keySet()) {
            DefaultCellGenerator cell = row.existingCell(column);
            if (cell != null && (isFirst || cell.hasValue())) {
                lastValues.put(column, cell);
            }
        }
    }

    /** Adds what comes after the items: a blank row if the table has no other, and the totals. */
    private void endStreamedTable(int nextRow, Map<Integer, DefaultCellGenerator> lastValues, Consumer<DefaultRowGenerator> finishedRow) {
        CellRangeAddress range = streamedTable.range();
        int lastRow = nextRow - 1;
        if (lastRow == range.getFirstRow()) {
            lastRow++;
            writeOwnRow(lastRow, row -> {
                streamedRows.blankColumns().forEach(row::cell);
                row.cell(range.getLastColumn());
            }, finishedRow);
        }
        WrittenTables.NamedTable named = writtenTables.get(streamedTable);
        named.endAt(lastRow);
        Table table = named.table();
        if (table.totals() != null) {
            writeOwnRow(table.totals().rowNum(), row -> {
                fillTotalsRow(row, table.range(), table.totals().totals());
                table.totals().totals().forEach((column, total) -> inheritFormat(row.existingCell(column), total,
                    Optional.ofNullable(lastValues.get(column)).orElseGet(() -> lastValue(table, column, streamedRows.firstRow() - 1))));
            }, finishedRow);
        }
    }

    private void writeOwnRow(int rowNum, Consumer<DefaultRowGenerator> content, Consumer<DefaultRowGenerator> finishedRow) {
        DefaultRowGenerator row = new DefaultRowGenerator(this, rowNum, streamedRows);
        workbookGenerator.writeStreamedRow(row, () -> content.accept(row));
        finishedRow.accept(row);
    }

    /** Needs all sheets, because the formulas can refer to them. */
    void applyValidations(Workbook workbook) {
        validations.forEach((range, validation) -> validation.applyTo(workbook.getSheet(sheetName), range));
    }

    static void applyPrintSetups(List<DefaultSheetGenerator> sheets, Workbook workbook) {
        List<DefaultSheetGenerator> printed = sheets.stream().filter(sheet -> sheet.printSetup != null).toList();
        printed.forEach(sheet -> sheet.printSetup.applyTo(workbook.getSheet(sheet.sheetName)));
        printed.forEach(sheet -> sheet.printSetup.applyPrintAreaTo(workbook.getSheet(sheet.sheetName)));
    }

    void applyFormula(Cell cell, DefaultCellGenerator generator) {
        Optional<TableFormula> tableFormula = TableFormula.of(generator.text(), generator, writtenTables);
        String text = EscapedText.in(cell.getSheet().getWorkbook(), generator.text());
        if (getWorkbookType() != WorkbookType.EXCEL_BIN) {
            refuse(generator, tableFormula.map(FormulaLength::problemOf).orElseGet(() -> FormulaLength.problemOf(generator.text())));
        }
        try {
            String checkable = tableFormula.map(TableFormula::withoutRefs).orElseGet(generator::text);
            if (cell.getSheet().getWorkbook() instanceof StreamedWorkbook streamed) {
                streamed.checkFormula(cell, checkable);
            }
            cell.setCellFormula(checkable);
        } catch (FormulaParseException | IllegalArgumentException | IllegalStateException e) {
            // POI would quote the formula without its references to tables, which nobody has written.
            String reason = tableFormula.isPresent() ? "" : ": " + e.getMessage();
            throw new IllegalArgumentException(String.format("The formula '%s' in cell %s on sheet '%s' cannot be read%s", generator.text(),
                generator.cellAddress(), sheetName, reason), e);
        }
        if (cell.getSheet() instanceof HSSFSheet) {
            refuse(generator, FormulaLength.problemOf(generator.text(), (HSSFSheet) cell.getSheet()));
        }
        if (tableFormula.isPresent()) {
            EscapedText.setFormula(cell, EscapedText.escape(tableFormula.get().written()));
        } else if (!text.equals(generator.text())) {
            // Not before, because POI would not find a sheet with an escaped name.
            EscapedText.setFormula(cell, text);
        }
    }

    private void refuse(DefaultCellGenerator generator, Optional<String> problem) {
        problem.ifPresent(text -> {
            throw new IllegalArgumentException(String.format("The formula '%s' in cell %s on sheet '%s' %s",
                LinkAddressRules.abbreviate(generator.text()), generator.cellAddress(), sheetName, text));
        });
    }

    private void inheritFormats(Table table) {
        table.totals().totals().forEach((column, total) ->
            inheritFormat(existingCell(table.totals().rowNum(), column), total, lastValue(table, column, table.range().getLastRow())));
    }

    /** Shows a total like the last value of its column, unless it is not a value of the same kind. */
    private static void inheritFormat(DefaultCellGenerator cell, Total total, DefaultCellGenerator last) {
        boolean otherKind = last == null || total.label() != null || total.function() == TotalsRowFunction.COUNT
            || total.function() == TotalsRowFunction.STD_DEV && last.hasDate();
        cell.inheritFormat(otherKind ? null : last.numberFormat());
    }

    /** Returns the lowest cell of the table with a value, down to this row, or else its top cell below the header, or null. */
    private DefaultCellGenerator lastValue(Table table, int column, int lastRow) {
        DefaultCellGenerator last = null;
        for (int rowNum = lastRow; rowNum > table.range().getFirstRow() && (last == null || !last.hasValue()); rowNum--) {
            last = existingCell(rowNum, column);
        }
        return last;
    }

    /** Counts one more link, and returns whether the sheet can still hold it. */
    boolean addHyperlink() {
        return ++hyperlinkCount <= MAX_HYPERLINKS;
    }

    /** The exception for a cell that nobody could see, or for merged cells that start under others. */
    RuntimeException hiddenCell(DefaultCellGenerator cell, DefaultCellGenerator merged) {
        CellRangeAddress range = merged.mergedCells();
        if (getWorkbookType() != WorkbookType.EXCEL_BIN) {
            for (Table table : tables) {
                if (table.rangeWithTotals().intersects(range)) {
                    return mergedCellsIn(table == streamedTable ? table.endingAt(range.getLastRow()) : table, range);
                }
            }
        }
        if (cell.getCellsToMerge() > 0) {
            return new IllegalStateException(String.format("The merged cells %s and %s on sheet '%s' overlap. Merge fewer cells",
                range.formatAsString(), cell.mergedCells().formatAsString(), sheetName));
        }
        return new IllegalStateException(String.format("The value in %s on sheet '%s' would be hidden under the merged cells %s, but formulas would still use it. "
            + "Remove it, or merge fewer cells", cell.cellAddress(), sheetName, range.formatAsString()));
    }

    IllegalArgumentException mergedCellsIn(Table table, CellRangeAddress merged) {
        return invalidTable(table, "cannot contain the merged cells " + merged.formatAsString());
    }

    void checkHasData(Table table) {
        if (table.range().getFirstRow() == table.range().getLastRow()) {
            throw invalidTable(table, "needs at least one row below its header");
        }
    }

    /** Excel would show what the table says about its totals row, and not what is in the cells. */
    void checkTotals(Table table) {
        if (streamedRows != null && table.totals().rowNum() >= streamedRows.firstRow()) {
            // Nothing else could write there.
            return;
        }
        for (int column = table.range().getFirstColumn(); column <= table.range().getLastColumn(); column++) {
            Total total = table.totals().totals().get(column);
            DefaultCellGenerator cell = existingCell(table.totals().rowNum(), column);
            boolean asExpected = total == null ? cell == null || !cell.hasValue()
                : cell.contains(TotalsRow.contentOf(total, table.range(), column), total.label() == null);
            if (!asExpected) {
                throw invalidTable(table, String.format("has a totals row, so %s cannot have another value", cell.cellAddress()));
            }
        }
    }

    IllegalArgumentException invalidTable(Table table, String problem) {
        return new IllegalArgumentException(String.format("The table %s on sheet '%s' %s", table.rangeWithTotals().formatAsString(), sheetName, problem));
    }

    @Override
    public String toString() {
        return this.sheetName;
    }
}
