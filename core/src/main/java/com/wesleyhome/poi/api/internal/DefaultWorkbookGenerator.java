package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.*;
import org.apache.poi.hssf.usermodel.HSSFFormulaEvaluator;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.FormulaEvaluator;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.WorkbookUtil;
import org.apache.poi.xssf.streaming.SXSSFFormulaEvaluator;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;
import org.apache.poi.xssf.usermodel.XSSFFormulaEvaluator;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.IOException;
import java.util.Collection;
import java.util.HashMap;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.function.Consumer;
import java.util.stream.Collectors;

public class DefaultWorkbookGenerator implements WorkbookGenerator {

    public interface BuiltinStyles {
        String ACCOUNTING = "ACCOUNTING";
        String CURRENCY = "CURRENCY";
        String DATE_TIME = "DATE_TIME";
        String INTEGER = "INTEGER";
        String NO_BACKGROUND_COLOR = "NO_BACKGROUND_COLOR";
        String NUMERIC = "NUMERIC";
        String WRAPPED_TEXT = "WRAPPED_TEXT";
        String BOLD = "BOLD";
        String DATE = "DATE";
        String ZIP = "ZIP";
        String URL = "URL";
        String FRACTION = "FRACTION";
        String SCI_NOTATION = "SCI_NOTATION";

        static String alignName(HorizontalAlignment ha) {
            return ha.name()+"_H_ALIGN";
        }
    }

    private static final String DEFAULT_SHEET_NAME = "Sheet1";

    private final WorkbookType workbookType;
    private Map<String, DefaultSheetGenerator> sheets;
    /** The names as they were given, by the names that Excel allows. */
    private final Map<String, String> givenSheetNames = new HashMap<>();
    private DefaultSheetGenerator workingSheet;
    private final CellStyleManager cellStyleManager = new CellStyleManager();
    private CellStyler cellStyler;
    private Table currentTable;
    private SheetGenerator currentTableSheet;
    private int tableCount;
    private Map<DefaultSheetGenerator, Map<Table, TableConfiguration>> tables;

    public DefaultWorkbookGenerator(WorkbookType workbookType) {
        this.workbookType = workbookType;
        sheets = new LinkedHashMap<>();
        tables = new HashMap<>();
        this.cellStyler = createBuiltinStyles(new DefaultCellStyler(cellStyleManager));
    }

    /** Creates the {@link BuiltinStyles}, in place of any styles with these names. */
    public static CellStyler createBuiltinStyles(CellStyler cellStyler) {
        return cellStyler.reset()
            .withAccountingFormat()
            .as(BuiltinStyles.ACCOUNTING)
            .reset()
            .withCurrencyFormat()
            .as(BuiltinStyles.CURRENCY)
            .reset()
            .withDateTimeFormat()
            .as(BuiltinStyles.DATE_TIME)
            .reset()
            .withDateFormat()
            .as((BuiltinStyles.DATE))
            .reset()
            .withIntegerFormat()
            .as(BuiltinStyles.INTEGER)
            .reset()
            .withNoBackgroundColor()
            .as(BuiltinStyles.NO_BACKGROUND_COLOR)
            .reset()
            .withNumericFormat()
            .as(BuiltinStyles.NUMERIC)
            .reset()
            .withWrappedText()
            .as(BuiltinStyles.WRAPPED_TEXT)
            .reset()
            .withBoldFont()
            .as(BuiltinStyles.BOLD)
            .reset()
            .withZipCodeFormat()
            .as(BuiltinStyles.ZIP)
            .reset()
            .withUnderline()
            .withFontColor(IndexedColors.BLUE)
            .as(BuiltinStyles.URL)
            .reset()
            .withFractionFormat()
            .as(BuiltinStyles.FRACTION)
            .reset()
            .withScientificFormat()
            .as(BuiltinStyles.SCI_NOTATION)
            .reset()
            .applyEach(HorizontalAlignment.values(), (cs, ha)->cs.withHorizontalAlignment(ha).as(BuiltinStyles.alignName(ha)));
    }

    @Override
    public WorkbookGenerator generateStyles(Consumer<CellStyler> cellStyler) {
        cellStyler.accept(cellStyler());
        return this;
    }

    @Override
    public CellStyler cellStyler() {
        return this.cellStyler;
    }

    @Override
    public WorkbookGenerator workbook() {
        return this;
    }


    @Override
    public SheetGenerator sheet(String sheetName) {
        String safeSheetName = WorkbookUtil.createSafeSheetName(sheetName);
        String usedName = givenSheetNames.putIfAbsent(safeSheetName, sheetName);
        if (usedName != null && !usedName.equals(sheetName)) {
            throw new IllegalArgumentException(String.format("The sheets '%s' and '%s' would both be named '%s' in Excel", usedName, sheetName, safeSheetName));
        }
        return workingSheet = sheets.computeIfAbsent(safeSheetName, name->new DefaultSheetGenerator(this, name));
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
        if (currentTable != null) {
            throw new IllegalStateException(String.format("The table on sheet '%s' is still open: call endTable before createWorkbook", currentTableSheet));
        }
        // Excel cannot open a file without a sheet. The generator must not keep this one, or it would join later sheets.
        Collection<DefaultSheetGenerator> writtenSheets = sheets.isEmpty() ? List.of(new DefaultSheetGenerator(this, DEFAULT_SHEET_NAME)) : sheets.values();
        Workbook workbook = createNewWorkbook();

        try {
            writtenSheets
                .forEach(sheetGen -> sheetGen.applySheet(workbook, tables.getOrDefault(sheetGen, Map.of())));
        } catch (RuntimeException e) {
            // Deletes the temporary files of a streamed workbook.
            try {
                workbook.close();
            } catch (IOException closing) {
                e.addSuppressed(closing);
            }
            throw e;
        } finally {
            cellStyleManager.finishWorkbook();
        }
        return workbook;
    }

    private Workbook createNewWorkbook() {
        switch (this.workbookType) {
            case EXCEL_BIN:
                return new HSSFWorkbook();
            case EXCEL_STREAM:
                return new SXSSFWorkbook();
            default:
                return new XSSFWorkbook();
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
        return this.sheets.values().stream().map(Object::toString).collect(Collectors.joining(","));
    }

    @Override
    public CellGenerator startTable() {
        return sheet().startTable();
    }

    @Override
    public CellGenerator endTable(TableConfiguration tableConfiguration) {
        return sheet().endTable(tableConfiguration);
    }

    // Only EXCEL_OPEN supports tables. The other types leave them out when the sheet is written.
    CellGenerator startTable(CellGenerator cell) {
        if (currentTable != null) {
            throw new IllegalStateException("A table is already open: call endTable before the next startTable");
        }
        currentTable = new Table(cell);
        currentTableSheet = cell.sheet();
        return cell;
    }

    CellGenerator endTable(CellGenerator cell, TableConfiguration tableConfiguration) {
        checkTableCanEndOn(cell.sheet());
        currentTable.setEndCell(cell);
        currentTable.setNumber(++tableCount);
        tables.computeIfAbsent((DefaultSheetGenerator) cell.sheet(), s -> new LinkedHashMap<>())
            .put(currentTable, tableConfiguration);
        currentTable = null;
        currentTableSheet = null;
        return cell;
    }

    int startRowOfOpenTable() {
        return currentTable.getStartRow();
    }

    void checkTableCanEndOn(SheetGenerator sheet) {
        if (currentTable == null) {
            throw new IllegalStateException("There is no open table: call startTable before endTable");
        }
        if (sheet != currentTableSheet) {
            throw new IllegalStateException(String.format("The open table was started on sheet '%s' but would end on sheet '%s'", currentTableSheet, sheet));
        }
    }
}
