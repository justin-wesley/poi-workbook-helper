package com.wesleyhome.poi.api.creator;

import com.wesleyhome.poi.api.*;
import com.wesleyhome.poi.api.internal.TableConfiguration;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellAddress;
import org.apache.poi.ss.util.CellRangeAddress;

import java.util.function.Consumer;

public interface WorkbookCreator {

    Workbook createWorkbook();

    WorkbookGenerator workbook();

    SheetGenerator sheet();

    SheetGenerator sheet(String sheetName);

    RowGenerator nextRow();

    RowGenerator row();

    RowGenerator row(int rowNum);

    CellGenerator nextCell();

    CellGenerator cell();

    CellGenerator cell(int rowNum, int columnNumber);

    int rowNum();

    int columnNum();

    CellGenerator startTable();

    CellGenerator endTable(TableConfiguration tableConfiguration);

    default CellGenerator cell(String cellName){
        CellAddress address = CellNameHelper.parse(cellName);
        return cell(address.getRow(), address.getColumn());
    }

    CellStyler cellStyler();

    static String formatCellRange(CellRangeAddress cellRangeAddress) {
        CellAddress first = new CellAddress(cellRangeAddress.getFirstRow(), cellRangeAddress.getFirstColumn());
        CellAddress last = new CellAddress(cellRangeAddress.getLastRow(), cellRangeAddress.getLastColumn());
        return String.format("%s:%s", first.formatAsString(), last.formatAsString());
    }

    WorkbookType getWorkbookType();

}
