package com.wesleyhome.poi.api.creator;

import com.wesleyhome.poi.api.*;
import com.wesleyhome.poi.api.internal.WorkbookWriter;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellAddress;
import org.apache.poi.ss.util.CellRangeAddress;

import java.io.IOException;
import java.io.OutputStream;
import java.nio.file.Path;

/**
 * What can be done from anywhere in a workbook: from the workbook itself, and from its sheets, rows and cells. Each of
 * them has a current position, which moves to whatever was last created or addressed. Row and column numbers count from
 * 0, and names such as "B3" are those that Excel shows.
 */
public interface WorkbookCreator {

    /**
     * Creates the workbook with everything that was generated so far. The caller closes it. For a file that needs
     * nothing more from POI, {@link #writeTo(Path)} is shorter.
     *
     * <p>Until it is complete, nothing can change what it is created from. The {@code toString()} of a value cannot even go to a sheet, row or
     * cell of this workbook, and throws an {@link IllegalStateException} if it does.
     */
    Workbook createWorkbook();

    /**
     * Creates the workbook and saves it, in place of any file that is there. If anything fails, that file stays as it
     * was. Until the new one is complete, it has a temporary name in the same directory.
     *
     * <p>The new file has the permissions and the group of the old one, but not its owner or access control list. If you may
     * not give it that group, no group has access. If the old file has other names through hard links, these keep the old
     * content. Two threads must not save to the same file at the same time.
     *
     * @throws IOException if the directory does not exist, the disk is full, or the file is open in a program that locks it,
     *                     such as Excel
     */
    default void writeTo(Path file) throws IOException {
        WorkbookWriter.write(createWorkbook(), file);
    }

    /**
     * Creates the workbook and writes it to the stream, which stays open.
     *
     * @throws IOException if writing to the stream fails
     */
    default void writeTo(OutputStream out) throws IOException {
        WorkbookWriter.write(createWorkbook(), out);
    }

    /** Goes to the workbook. */
    WorkbookGenerator workbook();

    /** Goes to the sheet that this row or cell is on. From the workbook, goes to the current sheet, or to a new "Sheet1". */
    SheetGenerator sheet();

    /**
     * Goes to the sheet with this name, and creates it if necessary. Characters that Excel does not allow become spaces,
     * and names are cut off after 31 characters.
     *
     * @throws IllegalArgumentException if a sheet with a different name would then have the same one to Excel, which ignores case for
     *                                  example
     */
    SheetGenerator sheet(String sheetName);

    /** Goes to the row below the last row of this sheet, whichever row is the current one. */
    RowGenerator nextRow();

    /** Goes to the row of this cell, or to the current row of this sheet, which is a new one if there is none. */
    RowGenerator row();

    /** Goes to this row of the sheet, and creates it if necessary. */
    RowGenerator row(int rowNum);

    /** Goes to the cell after the current cell of the row, which is the one that was last created or addressed. */
    CellGenerator nextCell();

    /** Goes to the current cell of this row, sheet or workbook, which is a new one if there is none. */
    CellGenerator cell();

    /** Goes to this cell of the sheet, and creates it if necessary. */
    CellGenerator cell(int rowNum, int columnNumber);

    /**
     * Returns the number of this or the current row, counted from 0.
     *
     * @throws IllegalStateException if there is no current row
     */
    int rowNum();

    /**
     * Returns the column number of this or the current cell, counted from 0.
     *
     * @throws IllegalStateException if there is no current cell
     */
    int columnNum();

    /** Starts a table at this cell, or at the current cell of this row, sheet or workbook. */
    CellGenerator startTable();

    /**
     * Ends the open table at this cell, or at the current cell of this row, sheet or workbook. The start and the end are
     * two opposite corners, and the top row holds the headers, which must be different texts. Creating the workbook
     * fails for a table that Excel could not open.
     *
     * <p>A table that was open during {@link com.wesleyhome.poi.api.SheetGenerator#streamRows streamRows} ends at the last of these rows.
     */
    CellGenerator endTable(TableConfiguration tableConfiguration);

    /** Ends the open table like {@link #endTable(TableConfiguration)}, with these colors. */
    default CellGenerator endTable(TableStyle tableStyle) {
        return endTable(new DefaultTableConfiguration(tableStyle));
    }

    /**
     * Ends the open table like {@link #endTable(TableConfiguration)}, with these colors, and with a totals row below this
     * cell. The headers must have been written before. The next row that is created goes below the totals row, whose cells
     * can be reached by their address, for example to style them. File formats without tables get the row as well.
     *
     * <p>The file has the values of the functions, unless they depend on formulas. These show as 0 or nothing until a
     * program such as Excel calculates them. Creating the workbook fails if the totals row was overwritten, but not with
     * {@link WorkbookType#EXCEL_BIN}.
     *
     * @throws IllegalArgumentException if the table has no such column, no row below its header or no room for its totals,
     *                                  or if Excel could not open a file with one of the labels
     * @throws IllegalStateException if there are values already where the totals row goes
     */
    default CellGenerator endTable(TableStyle tableStyle, TableTotals totals) {
        return endTable(new DefaultTableConfiguration(tableStyle, totals));
    }

    /**
     * Goes to the cell with a name like "B3", and creates it if necessary.
     *
     * @throws IllegalArgumentException if this is not the name of a cell between A1 and XFD1048576
     */
    default CellGenerator cell(String cellName){
        CellAddress address = CellNameHelper.parse(cellName);
        return cell(address.getRow(), address.getColumn());
    }

    /**
     * Returns a new styler without any styling, to define named styles for the whole workbook. It does not style this
     * cell or row.
     */
    CellStyler cellStyler();

    /** Returns the name of a range, such as "A1:C3", for use in a formula. */
    static String formatCellRange(CellRangeAddress cellRangeAddress) {
        CellAddress first = new CellAddress(cellRangeAddress.getFirstRow(), cellRangeAddress.getFirstColumn());
        CellAddress last = new CellAddress(cellRangeAddress.getLastRow(), cellRangeAddress.getLastColumn());
        return String.format("%s:%s", first.formatAsString(), last.formatAsString());
    }

    /** Returns the file format that the workbook was started with. */
    WorkbookType getWorkbookType();
}
