package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.*;
import com.wesleyhome.poi.api.report.annotations.TotalsRowFunction;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.streaming.SXSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFTable;
import org.apache.poi.xssf.usermodel.XSSFTableStyleInfo;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTTable;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTTableStyleInfo;

import java.util.*;
import java.util.concurrent.atomic.AtomicInteger;

public class DefaultSheetGenerator implements SheetGenerator {
    private static final int MAX_COLUMN_WIDTH = 255 * 256;
    private final WorkbookGenerator workbookGenerator;
    private String sheetName;
    private RowGenerator workingRow;
    private int startRowNum = 0;
    private final SortedMap<Integer, DefaultRowGenerator> rows;
    private Set<Integer> autosizeColumns;
    private Set<Integer> hiddenColumns;

    public DefaultSheetGenerator(WorkbookGenerator workbookGenerator, String sheetName) {
        this.workbookGenerator = workbookGenerator;
        this.sheetName = sheetName;
        this.rows = new TreeMap<>();
        this.autosizeColumns = new TreeSet<>();
        this.hiddenColumns = new TreeSet<>();
    }

    @Override
    public SheetGenerator withSheetName(String sheetName) {
        this.sheetName = sheetName;
        return this;
    }

    @Override
    public SheetGenerator withStartRow(int rowNum) {
        if (!rows.isEmpty()) {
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
        return workingRow = rows.computeIfAbsent(rowNum, rn -> new DefaultRowGenerator(this, rn));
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
        return row(getNextRowNum());
    }

    private int getNextRowNum() {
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
    public SheetGenerator autosize(int columnNum) {
        this.autosizeColumns.add(columnNum);
        return this;
    }

    @Override
    public SheetGenerator hide(int columnNum) {
        this.hiddenColumns.add(columnNum);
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
        ((DefaultWorkbookGenerator) workbookGenerator).checkTableCanEndOn(this);
        return cell().endTable(tableConfiguration);
    }


    @Override
    public WorkbookType getWorkbookType() {
        return this.workbookGenerator.getWorkbookType();
    }


    public void applySheet(Workbook workbook, Map<Table, TableConfiguration> tables, AtomicInteger tableCount) {
        Sheet sheet = workbook.createSheet(this.sheetName);
        if (sheet instanceof SXSSFSheet) {
            // A streamed sheet can only measure the rows that are written after this.
            ((SXSSFSheet) sheet).trackColumnsForAutoSizing(autosizeColumns);
        }
        rows.values()
            .forEach(rowGen -> rowGen.applyRow(sheet));
        autosizeColumns.forEach(colNum -> autosize(sheet, colNum));
        hiddenColumns.forEach(colNum -> sheet.setColumnHidden(colNum, true));
        if (!tables.isEmpty()) {
            switch (getWorkbookType()) {
                case EXCEL_OPEN:
                    XSSFSheet xssfSheet = (XSSFSheet) sheet;
                    createTable(xssfSheet, tables, tableCount);
                    break;
                case EXCEL_STREAM:
                default:
                    break;
            }
        }
    }

    private static void autosize(Sheet sheet, int colNum) {
        sheet.autoSizeColumn(colNum, true);
        // POI measures about 10% narrower than Excel. The two characters are for dates, which Excel may show with a
        // four-digit year where POI measures two.
        int width = sheet.getColumnWidth(colNum) * 11 / 10 + 2 * 256;
        sheet.setColumnWidth(colNum, Math.min(width, MAX_COLUMN_WIDTH));
    }

    private void createTable(XSSFSheet xssfSheet, Map<Table, TableConfiguration> tables, AtomicInteger tableCount) {
        tables.forEach(((table1, tableConfiguration) -> {
            if (!table1.hasRowsBelowHeader()) {
                throw new IllegalArgumentException("The table on sheet '" + sheetName + "' needs at least one row below its header");
            }
            TableStyle tableStyle = tableConfiguration.getTableStyle();
            boolean hasTotalRow = tableConfiguration.getTotalRowFunctions()
                .stream()
                .anyMatch(f-> !TotalsRowFunction.F_NONE.equals(f));
            XSSFTable table = xssfSheet.createTable(table1.getAreaReference(false, xssfSheet.getWorkbook()));
            CTTable ctTable = table.getCTTable();
            ctTable.addNewAutoFilter();
//            if (hasTotalRow) {
//                ctTable.setTotalsRowCount(1L);
//                ctTable.setTotalsRowShown(true);
//                CTTableColumns tableColumns = ctTable.getTableColumns();
//                List<CTTableColumn> tableColumnList = tableColumns.getTableColumnList();
//                ListIterator<CTTableColumn> itr = tableColumnList.listIterator();
//                List<TotalsRowFunction> totalRowFunctions = this.tableConfiguration.getTotalRowFunctions();
//                while (itr.hasNext()) {
//                    TotalsRowFunction function = totalRowFunctions.get(itr.nextIndex());
//                    CTTableColumn column = itr.next();
//                    if (!TotalsRowFunction.F_NONE.equals(function)) {
//                        column.setTotalsRowFunction(function.getFunctionEnum());
//                        column.setT
//                    }
//                }
//            }
            table.setName("Table" + tableCount.getAndIncrement());
            table.setDisplayName(table.getName());
            CTTableStyleInfo tableStyleInfo = ctTable.addNewTableStyleInfo();
            // Excel itself writes a table without a style as a style info without a name.
            if (tableStyle != TableStyle.NONE) {
                tableStyleInfo.setName(tableStyle.toString());
            }
            XSSFTableStyleInfo style = (XSSFTableStyleInfo) table.getStyle();
            style.setShowColumnStripes(false);
            style.setShowRowStripes(true);
            style.setFirstColumn(false);
            style.setLastColumn(false);
            style.setShowRowStripes(true);
        }));

    }

    @Override
    public String toString() {
        return this.sheetName;
    }
}
