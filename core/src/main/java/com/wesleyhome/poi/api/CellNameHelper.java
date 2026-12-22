package com.wesleyhome.poi.api;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.util.CellAddress;

import java.util.regex.Matcher;
import java.util.regex.Pattern;

import static org.apache.poi.ss.SpreadsheetVersion.EXCEL2007;
import static org.apache.poi.ss.util.CellReference.convertColStringToIndex;

/** Finds cells by the names that Excel shows, such as "B3". */
public final class CellNameHelper {

    // Without leading zeros the row has at most seven digits, so it always fits into an int.
    private static final Pattern CELL_PATTERN = Pattern.compile("([A-Za-z]{1,3})0*([1-9]\\d{0,6})");

    private CellNameHelper() {
    }

    /**
     * Returns the cell with a name like "B3", or null if the sheet does not contain that cell or its row.
     *
     * @throws IllegalArgumentException if this is not the name of a cell between A1 and XFD1048576
     */
    public static Cell convertToCell(Sheet sheet, String cellCoordinates){
        CellAddress address = parse(cellCoordinates);
        Row row = sheet.getRow(address.getRow());
        return row == null ? null : row.getCell(address.getColumn());
    }

    /**
     * Returns the position of the cell with a name like "B3".
     *
     * @throws IllegalArgumentException if this is not the name of a cell between A1 and XFD1048576
     */
    public static CellAddress parse(String cellName) {
        Matcher matcher = CELL_PATTERN.matcher(cellName);
        if (matcher.matches()) {
            int columnNum = convertColStringToIndex(matcher.group(1));
            int rowNum = Integer.parseInt(matcher.group(2)) - 1;
            if (columnNum <= EXCEL2007.getLastColumnIndex() && rowNum <= EXCEL2007.getLastRowIndex()) {
                return new CellAddress(rowNum, columnNum);
            }
        }
        throw new IllegalArgumentException(String.format("%s is not a valid Cell Reference Name", cellName));
    }
}
