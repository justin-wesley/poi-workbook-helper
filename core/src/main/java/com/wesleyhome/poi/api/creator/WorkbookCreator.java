package com.wesleyhome.poi.api.creator;

import com.wesleyhome.poi.api.*;
import com.wesleyhome.poi.api.TableConfiguration;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellAddress;
import org.apache.poi.ss.util.CellRangeAddress;

import java.util.function.Consumer;

public interface WorkbookCreator {

    Workbook createWorkbook();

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
