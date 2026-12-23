package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.*;
import com.wesleyhome.poi.api.internal.DefaultTableTotals.Total;
import com.wesleyhome.poi.api.TotalsRowFunction;
import org.apache.poi.hssf.usermodel.HSSFSheet;
import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.formula.FormulaParseException;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellAddress;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.ss.util.WorkbookUtil;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFTable;
import org.apache.poi.xssf.usermodel.XSSFTableStyleInfo;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTTableColumn;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.STTotalsRowFunction;

import java.util.*;
import java.util.function.BiConsumer;
import java.util.function.Consumer;
import java.util.function.Supplier;
import java.util.stream.IntStream;
import java.util.stream.Stream;

public class DefaultSheetGenerator implements SheetGenerator {
    /** Excel refuses to open a file with more links on one sheet. */
    private static final int MAX_HYPERLINKS = 65_530;
    /** The default of {@link com.wesleyhome.poi.api.report.annotations.Report#tableStyle()} as well. */
    private static final TableStyle DEFAULT_TABLE_STYLE = TableStyle.TABLE_STYLE_MEDIUM_6;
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
        return streamRows(new StreamedRows.Items<>(items, workbookGenerator.usedIterators()), writeRow);
    }

    @Override
    public <T> SheetGenerator streamRowsFrom(Supplier<? extends Stream<? extends T>> streams, BiConsumer<RowGenerator, ? super T> writeRow) {
        return streamRows(new StreamedRows.Streams<T>(streams), writeRow);
    }

    private <T> SheetGenerator streamRows(StreamedRows.Source<T> source, BiConsumer<RowGenerator, ? super T> writeRow) {
        Objects.requireNonNull(writeRow, "writeRow");
        workbookGenerator.checkNotWriting("stream other rows");
        workbookGenerator.checkNoOpenTable("streamRows");
        if (streamedRows != null) {
            throw new IllegalStateException(String.format("The sheet '%s' has streamed rows already. Nothing can come after them, so write all items in one call", sheetName));
        }
        streamedRows = new StreamedRows<>(nextRowNum(), source, writeRow);
        return this;
    }

    /** Fails if nothing can be added to the sheet, because its last rows are not known before the workbook is written. */
    public void checkCanAddRows() {
        checkAboveStreamedRows(nextRowNum());
    }

    /** Fails for a row that only {@link #streamRows} can write, unless its function is running. */
    public void checkAboveStreamedRows(int rowNum) {
        if (streamedRows != null && streamedRow() == null && rowNum >= streamedRows.firstRow()) {
            throw new IllegalStateException(String.format("Row %d of sheet '%s' cannot be written, because the rows from %d on belong to streamRows, "
                + "which must come last on its sheet", rowNum + 1, sheetName, streamedRows.firstRow() + 1));
        }
    }

    int lastHeaderColumn(CellGenerator tableStart) {
        return rows.get(tableStart.rowNum()).lastValueFrom(tableStart.columnNum());
    }

    void addTable(Table table) {
        CellRangeAddress range = table.range();
        SortedMap<Integer, Total> totals = new TreeMap<>();
        List<String> headers = headersOf(table);
        ((DefaultTableTotals) table.configuration().getTotals()).resolve(headers)
            .forEach((position, total) -> totals.put(range.getFirstColumn() + position, total));
        if (totals.isEmpty()) {
            tables.add(table);
            return;
        }
        checkHasData(table);
        int lastRow = version().getLastRowIndex();
        if (range.getLastRow() == lastRow) {
            throw invalidTable(table, String.format("needs a row below it for its totals, but row %d is the last one", lastRow + 1));
        }
        if (getWorkbookType() == WorkbookType.EXCEL_OPEN) {
            totals.forEach((column, total) -> Optional.ofNullable(total.label()).flatMap(TableHeaderRules::problemOfLabel).ifPresent(problem -> {
                throw invalidTable(table, String.format("cannot have the label below '%s', which %s", headers.get(column - range.getFirstColumn()), problem));
            }));
        }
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
        totals.forEach((column, total) -> {
            String content = TotalsRow.contentOf(total, range, column);
            if (total.label() != null) {
                row.cell(column).havingValue(content);
            } else {
                row.cell(column).withFormula(content);
            }
        });
        tables.add(table.withTotals(totalsRow));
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
        return () -> {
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
        workbookGenerator.checkNotWriting("autosize a column. Call autosize before streamRows");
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
        tablesWithTotals.forEach(this::inheritFormats);
        List<TotalsRow.Calculation> calculations = tablesWithTotals.stream().map(TotalsRow.Calculation::new).toList();
        for (DefaultRowGenerator row : rows.values()) {
            Row written = row.applyRow(sheet);
            calculations.forEach(calculation -> calculation.readOrFill(written));
            // Last, because the results can be the widest of their columns.
            row.measure(written, columnSizer);
        }
        if (streamedRows != null) {
            writeStreamedRows(streamedRows, row -> {
                autosized.addThoseOf(List.of(row));
                row.measure(row.applyRow(sheet), columnSizer);
            });
        }
        columnSizer.apply(sheet, autosized.columns);
        bands.forEach(band -> band.banding().applyTo(sheet, band.range()));
        hiddenColumns.forEach(colNum -> sheet.setColumnHidden(colNum, true));
        columnsHiddenByStreamedRows.forEach(colNum -> sheet.setColumnHidden(colNum, true));
        if (frozenRows > 0 || frozenColumns > 0) {
            sheet.createFreezePane(frozenColumns, frozenRows);
        }
        if (getWorkbookType() == WorkbookType.EXCEL_OPEN) {
            tables.forEach(table -> createTable((XSSFSheet) sheet, table));
        }
        if (sheet instanceof HSSFSheet) {
            ArrayConstants.correct((HSSFSheet) sheet);
        }
    }

    /** Generates one row after the other, and keeps none of them. */
    private <T> void writeStreamedRows(StreamedRows<T> streamed, Consumer<DefaultRowGenerator> finishedRow) {
        RowGenerator rowBefore = workingRow;
        int lastRow = version().getLastRowIndex();
        PrimitiveIterator.OfInt rowNums = IntStream.rangeClosed(streamed.firstRow(), lastRow).iterator();
        try {
            streamed.source().forEach(item -> {
                if (!rowNums.hasNext()) {
                    throw new IllegalArgumentException(String.format("streamRows has more items than fit on sheet '%s', which ends at row %d", sheetName, lastRow + 1));
                }
                DefaultRowGenerator row = new DefaultRowGenerator(this, rowNums.nextInt(), true);
                workingRow = row;
                workbookGenerator.writeStreamedRow(row, () -> streamed.writeRow().accept(row, item));
                finishedRow.accept(row);
            });
        } finally {
            workingRow = rowBefore;
        }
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
            cell.setCellFormula(tableFormula.map(TableFormula::withoutRefs).orElseGet(generator::text));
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
            setFormula((XSSFCell) cell, EscapedText.escape(tableFormula.get().written()));
        } else if (!text.equals(generator.text())) {
            // Not before, because POI would not find a sheet with an escaped name.
            if (cell instanceof XSSFCell) {
                setFormula((XSSFCell) cell, text);
            } else {
                cell.setCellFormula(text);
            }
        }
    }

    private void refuse(DefaultCellGenerator generator, Optional<String> problem) {
        problem.ifPresent(text -> {
            throw new IllegalArgumentException(String.format("The formula '%s' in cell %s on sheet '%s' %s",
                LinkAddressRules.abbreviate(generator.text()), generator.cellAddress(), sheetName, text));
        });
    }

    /** Shows a total like the last value of its column, unless it is not a value of the same kind. */
    private void inheritFormats(Table table) {
        table.totals().totals().forEach((column, total) -> {
            DefaultCellGenerator last = null;
            for (int rowNum = table.range().getLastRow(); rowNum > table.range().getFirstRow() && (last == null || !last.hasValue()); rowNum--) {
                last = existingCell(rowNum, column);
            }
            boolean otherKind = last == null || total.label() != null || total.function() == TotalsRowFunction.COUNT
                || total.function() == TotalsRowFunction.STD_DEV && last.hasDate();
            existingCell(table.totals().rowNum(), column).inheritFormat(otherKind ? null : last.numberFormat());
        });
    }

    /** Counts one more link, and returns whether the sheet can still hold it. */
    boolean addHyperlink() {
        return ++hyperlinkCount <= MAX_HYPERLINKS;
    }

    /** Excel refuses, or offers to repair, a file with a table that breaks one of these rules. */
    private void checkTable(XSSFSheet sheet, Table table) {
        checkHasData(table);
        CellRangeAddress range = table.rangeWithTotals();
        for (XSSFTable other : sheet.getTables()) {
            CellRangeAddress otherRange = CellRangeAddress.valueOf(other.getArea().formatAsString());
            if (range.intersects(otherRange)) {
                throw invalidTable(table, "overlaps the table " + otherRange.formatAsString());
            }
        }
        for (CellRangeAddress merged : sheet.getMergedRegions()) {
            if (range.intersects(merged)) {
                throw mergedCellsIn(table, merged);
            }
        }
        Set<String> headers = new HashSet<>();
        Row headerRow = sheet.getRow(range.getFirstRow());
        for (int columnNum = range.getFirstColumn(); columnNum <= range.getLastColumn(); columnNum++) {
            Cell cell = headerRow.getCell(columnNum);
            CellAddress address = new CellAddress(range.getFirstRow(), columnNum);
            if (cell == null || cell.getCellType() != CellType.STRING || cell.getStringCellValue().isEmpty()) {
                throw invalidTable(table, "needs a text as the header in " + address);
            }
            String header = cell.getStringCellValue();
            TableHeaderRules.problemOf(header).ifPresent(problem -> {
                throw invalidTable(table, String.format("cannot have the header in %s, which %s", address, problem));
            });
            if (!headers.add(TableHeaderRules.toComparable(header))) {
                throw invalidTable(table, String.format("has two columns with the same header, ignoring case: %s is '%s'", address, header));
            }
        }
    }

    /** The exception for a cell that nobody could see, or for merged cells that start under others. */
    RuntimeException hiddenCell(DefaultCellGenerator cell, DefaultCellGenerator merged) {
        CellRangeAddress range = merged.mergedCells();
        if (getWorkbookType() == WorkbookType.EXCEL_OPEN) {
            for (Table table : tables) {
                if (table.rangeWithTotals().intersects(range)) {
                    return mergedCellsIn(table, range);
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

    private IllegalArgumentException mergedCellsIn(Table table, CellRangeAddress merged) {
        return invalidTable(table, "cannot contain the merged cells " + merged.formatAsString());
    }

    private void checkHasData(Table table) {
        if (table.range().getFirstRow() == table.range().getLastRow()) {
            throw invalidTable(table, "needs at least one row below its header");
        }
    }

    /** Excel would show what the table says about its totals row, and not what is in the cells. */
    private void checkTotals(Table table) {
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

    private IllegalArgumentException invalidTable(Table table, String problem) {
        return new IllegalArgumentException(String.format("The table %s on sheet '%s' %s", table.rangeWithTotals().formatAsString(), sheetName, problem));
    }

    private void createTable(XSSFSheet sheet, Table table) {
        checkTable(sheet, table);
        CellRangeAddress range = table.rangeWithTotals();
        XSSFTable written = sheet.createTable(sheet.getWorkbook().getCreationHelper().createAreaReference(
            new CellReference(range.getFirstRow(), range.getFirstColumn()), new CellReference(range.getLastRow(), range.getLastColumn())));
        written.getCTTable().addNewAutoFilter().setRef(table.range().formatAsString());
        String name = EscapedText.escape(writtenTables.get(table).name());
        written.setName(name);
        written.setDisplayName(name);
        writeCalculatedColumns(written, table);
        if (table.totals() != null) {
            checkTotals(table);
            writeTotals(written, table, name);
        }
        TableStyle tableStyle = Objects.requireNonNullElse(table.configuration().getTableStyle(), DEFAULT_TABLE_STYLE);
        written.setStyleName(tableStyle.toString());
        if (tableStyle == TableStyle.NONE) {
            // Leaves a style info without a name, which is how Excel itself writes a table without a style.
            written.setStyleName(null);
        }
        XSSFTableStyleInfo style = (XSSFTableStyleInfo) written.getStyle();
        style.setShowColumnStripes(false);
        style.setShowRowStripes(true);
        style.setFirstColumn(false);
        style.setLastColumn(false);
    }

    /** Lets Excel fill a column in new rows, if every row has the same formula for it that refers to a table. */
    private void writeCalculatedColumns(XSSFTable written, Table table) {
        CellRangeAddress range = table.range();
        for (int column = range.getFirstColumn(); column <= range.getLastColumn(); column++) {
            DefaultCellGenerator first = existingCell(range.getFirstRow() + 1, column);
            if (first == null || !first.contains(first.text(), true)) {
                continue;
            }
            Optional<TableFormula> formula = TableFormula.of(first.text(), first, writtenTables);
            if (formula.isPresent() && !formula.get().relative() && hasFormulaInEveryRow(table, column, first.text())) {
                written.getCTTable().getTableColumns().getTableColumnArray(column - range.getFirstColumn())
                    .addNewCalculatedColumnFormula().setStringValue(EscapedText.escape(formula.get().written()));
            }
        }
    }

    private boolean hasFormulaInEveryRow(Table table, int column, String formula) {
        return IntStream.rangeClosed(table.range().getFirstRow() + 1, table.range().getLastRow())
            .mapToObj(rowNum -> existingCell(rowNum, column))
            .allMatch(cell -> cell != null && cell.contains(formula, true));
    }

    /** Tells the table what its totals row shows, and lets the formulas refer to the table as Excel does. */
    private static void writeTotals(XSSFTable written, Table table, String name) {
        written.getCTTable().setTotalsRowCount(1);
        int firstColumn = table.range().getFirstColumn();
        Row row = written.getXSSFSheet().getRow(table.totals().rowNum());
        table.totals().totals().forEach((column, total) -> {
            CTTableColumn description = written.getCTTable().getTableColumns().getTableColumnArray(column - firstColumn);
            if (total.label() != null) {
                description.setTotalsRowLabel(EscapedText.escape(total.label()));
            } else if (total.formula() != null) {
                description.setTotalsRowFunction(STTotalsRowFunction.CUSTOM);
                description.addNewTotalsRowFormula().setStringValue(row.getCell(column).getCellFormula());
            } else if (row.getCell(column).getCellType() == CellType.FORMULA) {
                // Blank if there is nothing to calculate.
                description.setTotalsRowFunction(TotalsRowFunctions.toFileFormat(total.function()));
                String header = written.getColumns().get(column - firstColumn).getName();
                setFormula((XSSFCell) row.getCell(column), TotalsRowFunctions.toFormula(total.function(),
                    TableFormula.referenceTo(name, header)));
            }
        });
    }

    /** Without the check of POI, which does not know the names of all columns. */
    private static void setFormula(XSSFCell cell, String formula) {
        XSSFWorkbook workbook = cell.getSheet().getWorkbook();
        workbook.setCellFormulaValidation(false);
        try {
            cell.setCellFormula(formula);
        } finally {
            workbook.setCellFormulaValidation(true);
        }
    }

    @Override
    public String toString() {
        return this.sheetName;
    }
}
