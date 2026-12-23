package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.*;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;

import java.util.NavigableMap;
import java.util.Set;
import java.util.TreeMap;
import java.util.stream.Collectors;

public class DefaultRowGenerator implements RowGenerator {
    private final SheetGenerator sheetGenerator;
    private final int rowNum;
    private final StreamedRows<?> streamed;
    private final CellStyleManager cellStyleManager;
    private Float rowHeight;
    private CellGenerator workingCell;
    private NavigableMap<Integer, DefaultCellGenerator> cells;
    private int startColumn;
    private int mostCellsToMerge;

    public DefaultRowGenerator(SheetGenerator sheetGenerator, int rowNum) {
        this(sheetGenerator, rowNum, null);
    }

    /** @param streamed what the row belongs to if it is only used while the workbook is written, see {@link SheetGenerator#streamRows}, or null */
    DefaultRowGenerator(SheetGenerator sheetGenerator, int rowNum, StreamedRows<?> streamed) {
        this.sheetGenerator = sheetGenerator;
        this.rowNum = rowNum;
        this.streamed = streamed;
        this.cellStyleManager = streamed == null ? ((DefaultWorkbookGenerator) sheetGenerator.workbook()).cellStyleManager() : streamed.styles();
        this.cells = new TreeMap<>();
        this.startColumn = 0;
    }

    /** Returns the streamed rows that this one belongs to, or null. */
    StreamedRows<?> streamed() {
        return streamed;
    }

    /** Fails if a change would be lost, because the row is written already. */
    void checkCanChange() {
        ((DefaultWorkbookGenerator) workbook()).checkCanChange(this);
    }

    /** The named styles for the cells of this row. */
    CellStyleManager cellStyleManager() {
        return cellStyleManager;
    }

    @Override
    public RowGenerator withStartColumn(int columnNum) {
        checkCanChange();
        if (!cells.isEmpty()) {
            throw new IllegalArgumentException("Must call this before creating cells");
        }
        this.startColumn = columnNum;
        return this;
    }

    @Override
    public int rowNum() {
        return this.rowNum;
    }

    @Override
    public int columnNum() {
        if (this.workingCell == null) {
            throw new IllegalStateException("There is no current cell in row " + (rowNum + 1) + " yet");
        }
        return this.workingCell.columnNum();
    }

    @Override
    public Workbook createWorkbook() {
        return sheetGenerator.createWorkbook();
    }

    @Override
    public WorkbookGenerator workbook() {
        return this.sheetGenerator.workbook();
    }

    @Override
    public SheetGenerator sheet() {
        return sheetGenerator;
    }

    @Override
    public SheetGenerator sheet(String sheetName) {
        return sheetGenerator.sheet(sheetName);
    }

    @Override
    public RowGenerator nextRow() {
        return sheetGenerator.nextRow();
    }

    @Override
    public RowGenerator row(int rowNum) {
        return sheetGenerator.row(rowNum);
    }

    @Override
    public RowGenerator row() {
        return this;
    }

    @Override
    public CellGenerator nextCell() {
        return cell(getNextColumnNum());
    }

    @Override
    public CellGenerator cell() {
        return this.workingCell == null ? nextCell() : this.workingCell;
    }

    private int getNextColumnNum() {
        if (cells.isEmpty()) {
            return startColumn;
        }
        DefaultCellGenerator last = (DefaultCellGenerator)this.workingCell;
        int columnNum = last.columnNum();
        int cellsToMerge = last.getCellsToMerge();
        return columnNum + cellsToMerge + 1;
    }

    @Override
    public CellGenerator cell(int rowNum, int columnNumber) {
        return this.sheetGenerator.cell(rowNum, columnNumber);
    }

    @Override
    public CellGenerator cell(int columnNum) {
        checkCanChange();
        DefaultCellGenerator cell = cells.computeIfAbsent(columnNum, colNum-> new DefaultCellGenerator(this, colNum));
        this.workingCell = cell;
        return cell;
    }

    @Override
    public CellStyler cellStyler() {
        return new DefaultCellStyler(cellStyleManager);
    }

    /** The last of the cells with a value that follow each other without a gap, starting at the column. */
    int lastValueFrom(int columnNum) {
        int last = columnNum;
        while (cells.containsKey(last + 1) && cells.get(last + 1).hasValue()) {
            last++;
        }
        return last;
    }

    void noteMergedCells(int cellsToMerge) {
        mostCellsToMerge = Math.max(mostCellsToMerge, cellsToMerge);
    }

    /** Says whether the cell has a value, or merged cells that start on its left cover it. */
    boolean isTaken(int columnNum) {
        DefaultCellGenerator cell = cells.get(columnNum);
        if (cell != null && cell.hasValue()) {
            return true;
        }
        // Looking through all cells on the left for each cell of a long row would take too long.
        return cells.subMap(columnNum - mostCellsToMerge, columnNum).values().stream().anyMatch(left -> left.lastColumn() >= columnNum);
    }

    /** Returns the cell, or null if it was not created yet. */
    DefaultCellGenerator existingCell(int columnNum) {
        return cells.get(columnNum);
    }

    /** Adds the columns in which this row has something to see, and those for which it sets the width. */
    void collectColumns(Set<Integer> withValue, Set<Integer> withWidth) {
        for (DefaultCellGenerator cell : cells.values()) {
            if (cell.hasValue()) {
                for (int column = cell.columnNum(); column <= cell.columnNum() + cell.getCellsToMerge(); column++) {
                    withValue.add(column);
                }
            }
            if (cell.hasWidth()) {
                withWidth.add(cell.columnNum());
            }
        }
    }

    Row applyRow(Sheet sheet) {
        Row row = sheet.createRow(this.rowNum);
        if (this.rowHeight != null) {
            row.setHeightInPoints(this.rowHeight);
        }
        cells.forEach((colNum, cellGen) -> cellGen.applyCell(row));
        mergeCells(row);
        return row;
    }

    private void mergeCells(Row row) {
        DefaultCellGenerator merged = null;
        for (DefaultCellGenerator cell : cells.values()) {
            // Blank cells are fine, for example for a border.
            if (merged != null && cell.columnNum() <= merged.lastColumn() && (cell.getCellsToMerge() > 0 || cell.hasText())) {
                throw ((DefaultSheetGenerator) sheetGenerator).hiddenCell(cell, merged);
            }
            if (cell.getCellsToMerge() > 0) {
                cell.applyMerge(row);
                merged = cell;
            }
        }
    }

    /** Takes the finished row into account for the widths of the columns. */
    void measure(Row row, ColumnSizer columnSizer) {
        cells.forEach((columnNum, cell) -> columnSizer.add(row.getCell(columnNum), cell.getCellsToMerge()));
    }

    @Override
    public RowGenerator height(float rowHeight) {
        checkCanChange();
        this.rowHeight = rowHeight;
        return this;
    }

    @Override
    public CellGenerator startTable() {
        return cell().startTable();
    }

    @Override
    public CellGenerator endTable(TableConfiguration tableConfiguration) {
        DefaultWorkbookGenerator workbook = (DefaultWorkbookGenerator) workbook();
        DefaultSheetGenerator sheet = (DefaultSheetGenerator) sheetGenerator;
        workbook.checkTableCanEndOn(sheet);
        CellGenerator tableStart = workbook.tableStart();
        if (sheet.streamsInto(tableStart)) {
            // The cells of the streamed rows are not known yet.
            return sheet.cell(tableStart.rowNum(), sheet.lastHeaderColumn(tableStart)).endTable(tableConfiguration);
        }
        if (cells.isEmpty()) {
            // A table without any records still has all the columns of its header.
            return cell(sheet.lastHeaderColumn(tableStart)).endTable(tableConfiguration);
        }
        return cell().endTable(tableConfiguration);
    }

    @Override
    public WorkbookType getWorkbookType() {
        return this.sheetGenerator.getWorkbookType();
    }

    @Override
    public String toString() {
        return this.cells.values().stream().map(Object::toString).collect(Collectors.joining(","));
    }
}
