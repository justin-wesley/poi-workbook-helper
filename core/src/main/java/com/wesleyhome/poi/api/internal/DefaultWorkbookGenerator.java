package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.*;
import org.apache.poi.hssf.usermodel.HSSFFormulaEvaluator;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.FormulaEvaluator;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.WorkbookUtil;
import org.apache.poi.xssf.streaming.SXSSFFormulaEvaluator;
import org.apache.poi.xssf.usermodel.XSSFFormulaEvaluator;

import java.io.IOException;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.HashSet;
import java.util.List;
import java.util.Map;
import java.util.Optional;
import java.util.Set;
import java.util.function.Consumer;
import java.util.stream.Collectors;

public class DefaultWorkbookGenerator implements WorkbookGenerator {

    private static final String DEFAULT_SHEET_NAME = "Sheet1";

    private final WorkbookType workbookType;
    private final List<DefaultSheetGenerator> sheets = new ArrayList<>();
    /** By {@link SheetNames#toComparable}. */
    private final Map<String, DefaultSheetGenerator> sheetsByName = new HashMap<>();
    private DefaultSheetGenerator workingSheet;
    /** For new rows. Each row keeps the one that it started with. */
    private CellStyleManager cellStyleManager = new CellStyleManager(this::checkNotWriting);
    /** The cell where the open table was started, or null if no table is open. */
    private CellGenerator tableStart;
    private int tableCount;
    /** Whether {@link #createWorkbook()} is running. */
    private boolean writing;
    /** The row whose function is running, see {@link SheetGenerator#streamRows}, or null. */
    private DefaultRowGenerator streamedRow;
    private final StreamedRows.UsedIterators usedIterators = new StreamedRows.UsedIterators();
    /** By {@link SheetNames#toComparable}. */
    private final Set<String> chosenTableNames = new HashSet<>();

    public DefaultWorkbookGenerator(WorkbookType workbookType) {
        this.workbookType = workbookType;
        createBuiltinStyles(cellStyler());
    }

    /**
     * Runs an action whose rows can use the named styles of the workbook, but define their own. {@link #cellStyler()} defines
     * styles for these rows meanwhile.
     *
     * @param owner what the styles belong to, for messages, such as "report"
     */
    public void inStyleScope(String owner, Runnable action) {
        checkNotWriting("write a " + owner);
        CellStyleManager outer = cellStyleManager;
        cellStyleManager = outer.newScope(owner);
        try {
            action.run();
        } finally {
            cellStyleManager = outer;
        }
    }

    /** Says whether {@link #cellStyler()} knows the named style. */
    public boolean hasStyle(String styleName) {
        return cellStyleManager.getStyle(styleName) != null;
    }

    private static void createBuiltinStyles(CellStyler cellStyler) {
        cellStyler.reset()
            .withAccountingFormat()
            .as(BuiltInStyles.ACCOUNTING)
            .reset()
            .withCurrencyFormat()
            .as(BuiltInStyles.CURRENCY)
            .reset()
            .withDateTimeFormat()
            .as(BuiltInStyles.DATE_TIME)
            .reset()
            .withDateFormat()
            .as(BuiltInStyles.DATE)
            .reset()
            .withIntegerFormat()
            .as(BuiltInStyles.INTEGER)
            .reset()
            .withNoBackgroundColor()
            .as(BuiltInStyles.NO_BACKGROUND_COLOR)
            .reset()
            .withNumericFormat()
            .as(BuiltInStyles.NUMERIC)
            .reset()
            .withWrappedText()
            .as(BuiltInStyles.WRAPPED_TEXT)
            .reset()
            .withBoldFont()
            .as(BuiltInStyles.BOLD)
            .reset()
            .withZipCodeFormat()
            .as(BuiltInStyles.ZIP)
            .reset()
            .withUnderline()
            .withFontColor(IndexedColors.BLUE)
            .as(BuiltInStyles.URL)
            .reset()
            .withFractionFormat()
            .as(BuiltInStyles.FRACTION)
            .reset()
            .withScientificFormat()
            .as(BuiltInStyles.SCI_NOTATION)
            .reset()
            .applyEach(HorizontalAlignment.values(), (cs, ha) -> cs.withHorizontalAlignment(ha).as(BuiltInStyles.alignment(ha)));
    }

    @Override
    public WorkbookGenerator generateStyles(Consumer<CellStyler> cellStyler) {
        cellStyler.accept(cellStyler());
        return this;
    }

    @Override
    public CellStyler cellStyler() {
        return new DefaultCellStyler(cellStyleManager);
    }

    CellStyleManager cellStyleManager() {
        return cellStyleManager;
    }

    @Override
    public WorkbookGenerator workbook() {
        return this;
    }


    /** Finds the sheet that has the same name as this one in Excel. */
    public Optional<DefaultSheetGenerator> existingSheet(String sheetName) {
        return Optional.ofNullable(sheetsByName.get(comparable(sheetName)));
    }

    @Override
    public DefaultSheetGenerator sheet(String sheetName) {
        checkNotWriting("go to the sheet '" + sheetName + "'");
        DefaultSheetGenerator sheet = sheetsByName.get(comparable(sheetName));
        if (sheet == null) {
            sheet = new DefaultSheetGenerator(this, sheetName);
            sheets.add(sheet);
            sheetsByName.put(comparable(sheetName), sheet);
        } else if (!sheet.givenName().equals(sheetName)) {
            throw sameName(sheet, sheetName);
        }
        return workingSheet = sheet;
    }

    /**
     * Goes to the sheet and runs an action that adds rows below its last one. If the action fails, these rows are removed
     * again, and so is the sheet if it is new. The current sheet, row and cell are the same as before then.
     */
    public void addRowsOrNone(String sheetName, Consumer<DefaultSheetGenerator> action) {
        DefaultSheetGenerator sheetBefore = workingSheet;
        int sheetCount = sheets.size();
        DefaultSheetGenerator sheet = sheet(sheetName);
        boolean isNew = sheets.size() > sheetCount;
        Runnable undo = sheet.undoOfNewRows();
        try {
            action.accept(sheet);
        } catch (Throwable e) {
            undo.run();
            if (isNew) {
                sheets.remove(sheet);
                sheetsByName.values().remove(sheet);
            }
            workingSheet = sheetBefore;
            tableStart = null;
            throw e;
        }
    }

    /** Checks the name before the sheet takes it, so that a refused name changes nothing. */
    void moveToName(DefaultSheetGenerator sheet, String givenName) {
        String newName = comparable(givenName);
        DefaultSheetGenerator other = sheetsByName.get(newName);
        if (other != null && other != sheet) {
            throw sameName(other, givenName);
        }
        sheetsByName.remove(comparable(sheet.givenName()));
        sheetsByName.put(newName, sheet);
    }

    private static String comparable(String givenName) {
        return SheetNames.toComparable(WorkbookUtil.createSafeSheetName(givenName));
    }

    private static IllegalArgumentException sameName(DefaultSheetGenerator sheet, String givenName) {
        return new IllegalArgumentException(String.format(
            "The sheets '%s' and '%s' would have the same name in Excel, which ignores case and invisible characters: '%s'", sheet.givenName(), givenName, sheet));
    }

    @Override
    public SheetGenerator sheet() {
        if(workingSheet == null) {
            return sheet(DEFAULT_SHEET_NAME);
        }
        return workingSheet;
    }

    @Override
    public Workbook createWorkbook() {
        checkNotWriting("create another workbook");
        checkNoOpenTable("createWorkbook");
        writing = true;
        try {
            return writeWorkbook();
        } finally {
            writing = false;
            cellStyleManager.finishWorkbook();
        }
    }

    private Workbook writeWorkbook() {
        // Excel cannot open a file without a sheet. The generator must not keep this one, or it would join later sheets.
        List<DefaultSheetGenerator> writtenSheets = sheets.isEmpty() ? List.of(new DefaultSheetGenerator(this, DEFAULT_SHEET_NAME)) : sheets;
        Workbook workbook = createNewWorkbook();

        try {
            WrittenTables tables = new WrittenTables(workbookType, writtenSheets);
            // All of them before any formula, because an .xls file cannot refer to a sheet that is not there yet.
            List<Sheet> created = writtenSheets.stream().map(sheet -> sheet.createSheet(workbook)).toList();
            for (int i = 0; i < created.size(); i++) {
                writtenSheets.get(i).applySheet(created.get(i), tables);
            }
            writtenSheets.forEach(sheet -> sheet.applyValidations(workbook));
            DefaultSheetGenerator.applyPrintSetups(writtenSheets, workbook);
            EscapedText.escapeSheetNames(workbook);
        } catch (Throwable e) {
            // Deletes the temporary files of a streamed workbook.
            try {
                workbook.close();
            } catch (IOException closing) {
                e.addSuppressed(closing);
            }
            throw e;
        }
        return workbook;
    }

    private Workbook createNewWorkbook() {
        switch (this.workbookType) {
            case EXCEL_BIN:
                return new HSSFWorkbook();
            case EXCEL_STREAM:
                return EscapedText.newStreamedWorkbook();
            default:
                return EscapedText.newWorkbook();
        }
    }

    @Override
    public WorkbookType getWorkbookType() {
        return workbookType;
    }

    @Override
    public RowGenerator nextRow() {
        return sheet().nextRow();
    }

    @Override
    public RowGenerator row() {
        return sheet().row();
    }

    @Override
    public RowGenerator row(int rowNum) {
        return sheet().row(rowNum);
    }

    @Override
    public CellGenerator nextCell() {
        return sheet().nextCell();
    }

    @Override
    public CellGenerator cell() {
        return sheet().cell();
    }

    @Override
    public CellGenerator cell(int rowNumber, int columnNumber) {
        return sheet().cell(rowNumber, columnNumber);
    }

    @Override
    public int rowNum() {
        if (workingSheet == null) {
            throw new IllegalStateException("There is no current row: the workbook has no sheet yet");
        }
        return workingSheet.rowNum();
    }

    @Override
    public int columnNum() {
        if (workingSheet == null) {
            throw new IllegalStateException("There is no current cell: the workbook has no sheet yet");
        }
        return workingSheet.columnNum();
    }

    @Override
    public String toString() {
        return this.sheets.stream().map(Object::toString).collect(Collectors.joining(","));
    }

    @Override
    public CellGenerator startTable() {
        return sheet().startTable();
    }

    @Override
    public CellGenerator endTable(TableConfiguration tableConfiguration) {
        return sheet().endTable(tableConfiguration);
    }

    // EXCEL_BIN has no tables, and leaves them out when the sheet is written.
    CellGenerator startTable(CellGenerator cell) {
        checkNotWriting("start a table");
        if (tableStart != null) {
            throw new IllegalStateException("A table is already open: call endTable before the next startTable");
        }
        tableStart = cell;
        return cell;
    }

    CellGenerator endTable(CellGenerator cell, TableConfiguration tableConfiguration) {
        checkTableCanEndOn(cell.sheet());
        Table table = Table.between(tableStart, cell, tableCount + 1, tableConfiguration);
        checkTableName(table.name());
        DefaultSheetGenerator sheet = (DefaultSheetGenerator) cell.sheet();
        if (sheet.streamsInto(tableStart)) {
            sheet.addStreamedTable(table);
        } else {
            sheet.addTable(table);
        }
        if (table.name() != null) {
            chosenTableNames.add(SheetNames.toComparable(table.name()));
        }
        tableCount++;
        tableStart = null;
        return cell;
    }

    /** Refuses a name that no further table can have. Null stands for one without a chosen name. */
    public void checkTableName(String name) {
        if (name == null) {
            return;
        }
        TableNameRules.check(name);
        if (chosenTableNames.contains(SheetNames.toComparable(name))) {
            throw new IllegalArgumentException(String.format("The workbook already has a table '%s', and Excel ignores case", name));
        }
    }

    /** Refuses a method that would come between the start and the end of a table. */
    public void checkNoOpenTable(String method) {
        if (tableStart != null) {
            throw new IllegalStateException(String.format("The table on sheet '%s' is still open: call endTable before %s", tableStart.sheet(), method));
        }
    }

    /** Runs the function that writes this row. */
    void writeStreamedRow(DefaultRowGenerator row, Runnable function) {
        CellStyleManager outer = cellStyleManager;
        streamedRow = row;
        cellStyleManager = row.cellStyleManager();
        try {
            function.run();
        } finally {
            cellStyleManager = outer;
            streamedRow = null;
        }
    }

    StreamedRows.UsedIterators usedIterators() {
        return usedIterators;
    }

    boolean isWriting() {
        return writing;
    }

    DefaultRowGenerator streamedRow() {
        return streamedRow;
    }

    /**
     * Refuses changes while a workbook is created, which would be lost, or only be in the next one. What generates streamed rows runs then, and
     * so does the {@code toString()} of values.
     *
     * @param what completes the message "it cannot ..."
     */
    public void checkNotWriting(String what) {
        if (streamedRow != null) {
            throw new IllegalStateException(String.format("%s can only write its own row, which is row %d of sheet '%s'. It cannot %s",
                streamedRow.streamed().wording().writer, streamedRow.rowNum() + 1, streamedRow.sheet(), what));
        }
        if (writing) {
            throw new IllegalStateException("Nothing can change the workbook while it is being created, so this cannot " + what);
        }
    }

    /** Refuses changes to a row that is written already. */
    void checkCanChange(DefaultRowGenerator row) {
        if (row == streamedRow) {
            return;
        }
        // Every change of a cell comes here, so nothing is formatted before it is needed.
        if (writing) {
            checkNotWriting(String.format("change row %d of sheet '%s'", row.rowNum() + 1, row.sheet()));
        }
        if (row.streamed() != null) {
            throw new IllegalStateException(String.format("Row %d of sheet '%s' is written already. It can only be changed %s",
                row.rowNum() + 1, row.sheet(), row.streamed().wording().whenChangeable));
        }
    }

    CellGenerator tableStart() {
        return tableStart;
    }

    void checkTableCanEndOn(SheetGenerator sheet) {
        if (tableStart == null) {
            throw new IllegalStateException("There is no open table: call startTable before endTable");
        }
        if (sheet != tableStart.sheet()) {
            throw new IllegalStateException(String.format("The open table was started on sheet '%s' but would end on sheet '%s'", tableStart.sheet(), sheet));
        }
    }
}
