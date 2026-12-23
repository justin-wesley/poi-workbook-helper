package com.wesleyhome.poi.api;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFTable;

import java.util.ArrayList;
import java.util.List;

/** Compares workbooks that were written in different ways. */
final class WorkbookDescription {
    private WorkbookDescription() {
    }

    /** Everything about tables and cells, one line for each. */
    static List<String> describe(Workbook workbook) {
        List<String> lines = new ArrayList<>();
        for (Sheet sheet : workbook) {
            lines.add(sheet.getSheetName());
            if (sheet instanceof XSSFSheet xssf) {
                for (XSSFTable table : xssf.getTables()) {
                    lines.add(table.getCTTable().xmlText());
                }
            }
            for (Row row : sheet) {
                for (Cell cell : row) {
                    lines.add(cell.getAddress() + " " + describe(cell) + " " + cell.getCellStyle().getDataFormatString() + " " + sheet.getColumnWidth(cell.getColumnIndex()));
                }
            }
        }
        return lines;
    }

    private static String describe(Cell cell) {
        if (cell.getCellType() == CellType.FORMULA) {
            return "=" + cell.getCellFormula() + " -> " + cell.getNumericCellValue();
        }
        return cell.getCellType() == CellType.STRING ? "'" + cell.getStringCellValue() + "'" : cell.getCellType() + " " + cell;
    }
}
