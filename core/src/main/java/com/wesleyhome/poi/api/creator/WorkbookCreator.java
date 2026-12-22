package com.wesleyhome.poi.api.creator;

import com.wesleyhome.poi.api.*;
import com.wesleyhome.poi.api.internal.WorkbookWriter;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellAddress;
import org.apache.poi.ss.util.CellRangeAddress;

import java.io.IOException;
import java.io.OutputStream;
import java.nio.file.Path;

public interface WorkbookCreator {

    /**
     * Creates the workbook with everything that was generated so far. The caller closes it. For a file that needs
     * nothing more from POI, {@link #writeTo(Path)} is shorter.
     */
    Workbook createWorkbook();

    /**
     * Creates the workbook and saves it, in place of any file that is there. If the workbook cannot be created, the
     * file stays as it was, and if it cannot be written completely, it is deleted.
     */
    default void writeTo(Path file) throws IOException {
        WorkbookWriter.write(createWorkbook(), file);
    }

    /** Creates the workbook and writes it to the stream, which stays open. */
    default void writeTo(OutputStream out) throws IOException {
        WorkbookWriter.write(createWorkbook(), out);
    }

    WorkbookGenerator workbook();

    SheetGenerator sheet();

    /**
     * Goes to the sheet with this name, and creates it if necessary. Characters that Excel does not allow become spaces,
     * and names are cut off after 31 characters.
     *
     * @throws IllegalArgumentException if a sheet with a different name would then get the same one, ignoring case
     */
    SheetGenerator sheet(String sheetName);

    /** Goes to the row below the last row of this sheet, whichever row is the current one. */
    RowGenerator nextRow();

    RowGenerator row();

    RowGenerator row(int rowNum);

    /** Goes to the cell after the current cell of the row, which is the one that was last created or addressed. */
    CellGenerator nextCell();

    CellGenerator cell();

    CellGenerator cell(int rowNum, int columnNumber);

    int rowNum();

    int columnNum();

    /** Starts a table at this cell, or at the current cell of this row, sheet or workbook. */
    CellGenerator startTable();

    /**
     * Ends the open table at this cell, or at the current cell of this row, sheet or workbook. The start and the end are
     * two opposite corners, and the top row holds the headers, which must be different texts. Creating the workbook
     * fails for a table that Excel could not open.
     */
    CellGenerator endTable(TableConfiguration tableConfiguration);

    /** Ends the open table like {@link #endTable(TableConfiguration)}, with these colors. */
    default CellGenerator endTable(TableStyle tableStyle) {
        return endTable(new DefaultTableConfiguration(tableStyle));
    }

    default CellGenerator cell(String cellName){
        CellAddress address = CellNameHelper.parse(cellName);
        return cell(address.getRow(), address.getColumn());
    }

    /** The styler for the named styles, which the whole workbook shares. It does not style this cell or row. */
    CellStyler cellStyler();

    static String formatCellRange(CellRangeAddress cellRangeAddress) {
        CellAddress first = new CellAddress(cellRangeAddress.getFirstRow(), cellRangeAddress.getFirstColumn());
        CellAddress last = new CellAddress(cellRangeAddress.getLastRow(), cellRangeAddress.getLastColumn());
        return String.format("%s:%s", first.formatAsString(), last.formatAsString());
    }

    WorkbookType getWorkbookType();

}
