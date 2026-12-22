package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.*;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellAddress;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.ss.util.WorkbookUtil;
import org.apache.poi.xssf.streaming.SXSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFTable;
import org.apache.poi.xssf.usermodel.XSSFTableStyleInfo;

import java.util.*;

public class DefaultSheetGenerator implements SheetGenerator {
    private static final int MAX_COLUMN_WIDTH = 255 * 256;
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
    private final List<Table> tables = new ArrayList<>();
    private int hyperlinkCount;

    DefaultSheetGenerator(DefaultWorkbookGenerator workbookGenerator, String givenName) {
        this.workbookGenerator = workbookGenerator;
        setName(givenName);
        this.rows = new TreeMap<>();
    }

    @Override
    public SheetGenerator withSheetName(String sheetName) {
        workbookGenerator.moveToName(this, sheetName);
        setName(sheetName);
        return this;
    }

    private void setName(String givenName) {
        this.givenName = givenName;
        this.sheetName = WorkbookUtil.createSafeSheetName(givenName);
    }

    String givenName() {
        return givenName;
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

    int lastHeaderColumn(CellGenerator tableStart) {
        return rows.get(tableStart.rowNum()).lastValueFrom(tableStart.columnNum());
    }

    void addTable(Table table) {
        tables.add(table);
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
    public SheetGenerator autosize(int... columnNums) {
        for (int columnNum : columnNums) {
            this.autosizeColumns.add(columnNum);
        }
        return this;
    }

    @Override
    public SheetGenerator autosize() {
        this.autosizeAll = true;
        return this;
    }

    private Set<Integer> columnsToAutosize() {
        if (!autosizeAll) {
            return autosizeColumns;
        }
        Set<Integer> columns = new TreeSet<>();
        Set<Integer> columnsWithWidth = new HashSet<>();
        rows.values().forEach(row -> row.collectColumns(columns, columnsWithWidth));
        columns.removeAll(columnsWithWidth);
        columns.addAll(autosizeColumns);
        return columns;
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
        workbookGenerator.checkTableCanEndOn(this);
        return row().endTable(tableConfiguration);
    }


    @Override
    public WorkbookType getWorkbookType() {
        return this.workbookGenerator.getWorkbookType();
    }


    void applySheet(Workbook workbook) {
        Sheet sheet = workbook.createSheet(this.sheetName);
        hyperlinkCount = 0;
        Set<Integer> columnsToAutosize = columnsToAutosize();
        if (sheet instanceof SXSSFSheet) {
            // A streamed sheet can only measure the rows that are written after this.
            ((SXSSFSheet) sheet).trackColumnsForAutoSizing(columnsToAutosize);
        }
        rows.values()
            .forEach(rowGen -> rowGen.applyRow(sheet));
        columnsToAutosize.forEach(colNum -> autosize(sheet, colNum));
        hiddenColumns.forEach(colNum -> sheet.setColumnHidden(colNum, true));
        if (getWorkbookType() == WorkbookType.EXCEL_OPEN) {
            tables.forEach(table -> createTable((XSSFSheet) sheet, table));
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
        if (table.range().getFirstRow() == table.range().getLastRow()) {
            throw invalidTable(table, "needs at least one row below its header");
        }
        CellRangeAddress range = table.range();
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
        return new IllegalArgumentException(String.format("The table %s on sheet '%s' %s", table.range().formatAsString(), sheetName, problem));
    }

    private void createTable(XSSFSheet sheet, Table table) {
        checkTable(sheet, table);
        CellRangeAddress range = table.range();
        XSSFTable written = sheet.createTable(sheet.getWorkbook().getCreationHelper().createAreaReference(
            new CellReference(range.getFirstRow(), range.getFirstColumn()), new CellReference(range.getLastRow(), range.getLastColumn())));
        written.getCTTable().addNewAutoFilter();
        written.setName(table.name());
        written.setDisplayName(table.name());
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

    @Override
    public String toString() {
        return this.sheetName;
    }
}
