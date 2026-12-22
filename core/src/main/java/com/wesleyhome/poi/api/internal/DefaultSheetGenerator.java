package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.*;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellAddress;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.streaming.SXSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFTable;
import org.apache.poi.xssf.usermodel.XSSFTableStyleInfo;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTTable;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTTableStyleInfo;

import java.util.*;

public class DefaultSheetGenerator implements SheetGenerator {
    private static final int MAX_COLUMN_WIDTH = 255 * 256;
    /** Excel refuses to open a file with more links on one sheet. */
    private static final int MAX_HYPERLINKS = 65_530;
    /** The default of {@link com.wesleyhome.poi.api.report.annotations.Report#tableStyle()} as well. */
    private static final TableStyle DEFAULT_TABLE_STYLE = TableStyle.TABLE_STYLE_MEDIUM_6;
    private final WorkbookGenerator workbookGenerator;
    private String sheetName;
    private RowGenerator workingRow;
    private int startRowNum = 0;
    private final SortedMap<Integer, DefaultRowGenerator> rows;
    private Set<Integer> autosizeColumns;
    private Set<Integer> hiddenColumns;
    private int hyperlinkCount;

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

    int lastHeaderColumn(Table table) {
        return rows.get(table.getStartRow()).lastValueFrom(table.getStartCol());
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
        return row().endTable(tableConfiguration);
    }


    @Override
    public WorkbookType getWorkbookType() {
        return this.workbookGenerator.getWorkbookType();
    }


    public void applySheet(Workbook workbook, Map<Table, TableConfiguration> tables) {
        Sheet sheet = workbook.createSheet(this.sheetName);
        hyperlinkCount = 0;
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
                    createTable(xssfSheet, tables);
                    break;
                case EXCEL_STREAM:
                default:
                    break;
            }
        }
    }

    /** Counts one more link, and returns whether the sheet can still hold it. */
    boolean addHyperlink() {
        return ++hyperlinkCount <= MAX_HYPERLINKS;
    }

    private static void autosize(Sheet sheet, int colNum) {
        sheet.autoSizeColumn(colNum, true);
        // POI measures about 10% narrower than Excel. The two characters are for dates, which Excel may show with a
        // four-digit year where POI measures two.
        int width = sheet.getColumnWidth(colNum) * 11 / 10 + 2 * 256;
        sheet.setColumnWidth(colNum, Math.min(width, MAX_COLUMN_WIDTH));
    }

    /** Excel refuses, or offers to repair, a file with a table that breaks one of these rules. */
    private void checkTable(XSSFSheet sheet, Table table) {
        if (!table.hasRowsBelowHeader()) {
            throw invalidTable(table, "needs at least one row below its header");
        }
        CellRangeAddress range = table.getRange();
        for (XSSFTable other : sheet.getTables()) {
            CellRangeAddress otherRange = CellRangeAddress.valueOf(other.getArea().formatAsString());
            if (range.intersects(otherRange)) {
                throw invalidTable(table, "overlaps the table " + otherRange.formatAsString());
            }
        }
        for (CellRangeAddress merged : sheet.getMergedRegions()) {
            if (range.intersects(merged)) {
                throw invalidTable(table, "cannot contain the merged cells " + merged.formatAsString());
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
            // Not getStringCellValue, which decodes escape sequences that the file will contain.
            String header = ((XSSFCell) cell).getRichStringCellValue().getCTRst().getT();
            TableHeaderRules.problemOf(header).ifPresent(problem -> {
                throw invalidTable(table, String.format("cannot have the header in %s, which %s", address, problem));
            });
            if (!headers.add(TableHeaderRules.toComparable(header))) {
                throw invalidTable(table, String.format("has two columns with the same header, ignoring case: %s is '%s'", address, header));
            }
        }
    }

    private IllegalArgumentException invalidTable(Table table, String problem) {
        return new IllegalArgumentException(String.format("The table %s on sheet '%s' %s", table.getRange().formatAsString(), sheetName, problem));
    }

    private void createTable(XSSFSheet xssfSheet, Map<Table, TableConfiguration> tables) {
        tables.forEach(((table1, tableConfiguration) -> {
            checkTable(xssfSheet, table1);
            TableStyle tableStyle = Objects.requireNonNullElse(tableConfiguration.getTableStyle(), DEFAULT_TABLE_STYLE);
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
            table.setName(table1.getName());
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
        }));

    }

    @Override
    public String toString() {
        return this.sheetName;
    }
}
