package com.wesleyhome.poi.api;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFTable;

import java.util.ArrayList;
import java.util.List;

/** Compares workbooks that were written in different ways. */
public final class WorkbookDescription {
    private WorkbookDescription() {
    }

    /** Everything about tables and cells, one line for each. */
    public static List<String> describe(Workbook workbook) {
        List<String> lines = new ArrayList<>();
        for (Sheet sheet : workbook) {
            lines.add(sheet.getSheetName());
            if (sheet instanceof XSSFSheet xssf) {
                for (XSSFTable table : xssf.getTables()) {
                    lines.add(table.getCTTable().xmlText());
                }
            }
            lines.add("merged " + sheet.getMergedRegions() + ", frozen " + (sheet.getPaneInformation() == null ? 0 : sheet.getPaneInformation().getHorizontalSplitPosition()));
            for (Row row : sheet) {
                for (Cell cell : row) {
                    lines.add(cell.getAddress() + " " + describe(cell) + " " + describeLook(cell) + " " + sheet.getColumnWidth(cell.getColumnIndex())
                        + (cell.getHyperlink() == null ? "" : " to " + cell.getHyperlink().getAddress()));
                }
            }
        }
        return lines;
    }

    private static String describeLook(Cell cell) {
        CellStyle style = cell.getCellStyle();
        Font font = cell.getSheet().getWorkbook().getFontAt(style.getFontIndex());
        return String.format("%s font %d%s%s color %d fill %d", style.getDataFormatString(), font.getFontHeightInPoints(), font.getBold() ? " bold" : "",
            font.getItalic() ? " italic" : "", font.getColor(), style.getFillForegroundColor());
    }

    private static String describe(Cell cell) {
        if (cell.getCellType() == CellType.FORMULA) {
            return "=" + cell.getCellFormula() + " -> " + cell.getNumericCellValue();
        }
        return cell.getCellType() == CellType.STRING ? "'" + cell.getStringCellValue() + "'" : cell.getCellType() + " " + cell;
    }
}
