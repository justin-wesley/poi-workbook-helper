package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.SheetGenerator;
import lombok.Data;
import lombok.EqualsAndHashCode;
import lombok.ToString;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.AreaReference;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellReference;

import java.util.stream.Stream;

@EqualsAndHashCode
@ToString
public class Table {
    private int startRow;
    private int startCol;
    private int endRow;
    private int endCol;

    /** Tables are named by their number, in the order in which they were added to the workbook. */
    private int number;

    public Table(CellGenerator currentCell) {
        this.startRow = currentCell.rowNum();
        this.startCol = currentCell.columnNum();
    }

    public void setEndCell(CellGenerator cell) {
        this.endRow = cell.rowNum();
        this.endCol = cell.columnNum();
    }

    int getStartRow() {
        return startRow;
    }

    int getStartCol() {
        return startCol;
    }

    public boolean isValid() {
        return Stream.of(startRow, startCol, endRow, endCol).allMatch(i->i>=0);
    }

    void setNumber(int number) {
        this.number = number;
    }

    String getName() {
        return "Table" + number;
    }

    /** The cells of the table, whichever of its corners it was started and ended at. */
    CellRangeAddress getRange() {
        return new CellRangeAddress(Math.min(startRow, endRow), Math.max(startRow, endRow),
            Math.min(startCol, endCol), Math.max(startCol, endCol));
    }

    boolean hasRowsBelowHeader() {
        return endRow != startRow;
    }

    public AreaReference getAreaReference(boolean withTotalRow, Workbook wb) {
        CellRangeAddress range = getRange();
        int lastRow = withTotalRow ? range.getLastRow() + 1 : range.getLastRow();
        return wb.getCreationHelper().createAreaReference(
            new CellReference(range.getFirstRow(), range.getFirstColumn()), new CellReference(lastRow, range.getLastColumn()));
    }
}
