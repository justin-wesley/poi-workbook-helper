package com.wesleyhome.poi.api.internal;

import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ooxml.POIXMLDocumentPart;
import org.apache.poi.ooxml.POIXMLRelation;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.streaming.SXSSFCell;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFFactory;
import org.apache.poi.xssf.usermodel.XSSFName;
import org.apache.poi.xssf.usermodel.XSSFRelation;
import org.apache.poi.xssf.usermodel.XSSFRichTextString;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFTable;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTSheet;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTTableColumn;

import java.util.regex.Pattern;

/** A text as an .xlsx file has it, where _x0041_ stands for the letter A. This holds for names and formulas, too. */
final class EscapedText {
    private static final String BEFORE_CODE = "_x";
    /** The underscore that would start the code of a character. */
    private static final Pattern START_OF_CODE = Pattern.compile("_(?=x[0-9A-Fa-f]{4}_)");

    private EscapedText() {
    }

    static String escape(String text) {
        return text.contains(BEFORE_CODE) ? START_OF_CODE.matcher(text).replaceAll("_x005F_") : text;
    }

    /** Returns the text as it is for an .xls file, which has no such codes. */
    static String in(Workbook workbook, String text) {
        return workbook instanceof HSSFWorkbook ? text : escape(text);
    }

    /** Creates a workbook that escapes the texts of its cells and the headers of its tables. POI does not do the latter. */
    static XSSFWorkbook newWorkbook() {
        XSSFWorkbook workbook = new XSSFWorkbook(new TableFactory());
        workbook.setEscapeLiteralUnicodeSequences(true);
        return workbook;
    }

    static SXSSFWorkbook newStreamedWorkbook() {
        SXSSFWorkbook workbook = new StreamedWorkbook();
        workbook.setEscapeLiteralUnicodeSequences(true);
        return workbook;
    }

    /** @param text null for none */
    static void setText(Cell cell, String text) {
        if (cell instanceof SXSSFCell && text != null && text.contains(BEFORE_CODE)) {
            // Such a cell takes the codes in a plain text for characters when it is asked for a rich text, as POI does to measure it.
            cell.setCellValue(new XSSFRichTextString(escape(text)));
        } else {
            cell.setCellValue(text);
        }
    }

    /** Sets the formula as it is, because POI cannot check one with escaped names, or with a table that it does not know yet. */
    static void setFormula(Cell cell, String formula) {
        if (!(cell instanceof XSSFCell)) {
            cell.setCellFormula(formula);
            return;
        }
        XSSFWorkbook workbook = (XSSFWorkbook) cell.getSheet().getWorkbook();
        workbook.setCellFormulaValidation(false);
        try {
            cell.setCellFormula(formula);
        } finally {
            workbook.setCellFormulaValidation(true);
        }
    }

    /** Returns the name that a column of a table has in the file if this is its header. */
    static String columnName(String header) {
        return escape(header).replace("\n", "_x000a_").replace("\r", "_x000d_");
    }

    /** Comes last, because POI does not find a sheet by its name any more. */
    static void escapeSheetNames(Workbook workbook) {
        if (workbook instanceof HSSFWorkbook) {
            return;
        }
        XSSFWorkbook file = workbook instanceof SXSSFWorkbook streamed ? streamed.getXSSFWorkbook() : (XSSFWorkbook) workbook;
        for (CTSheet sheet : file.getCTWorkbook().getSheets().getSheetArray()) {
            sheet.setName(escape(sheet.getName()));
        }
        for (XSSFName name : file.getAllNames()) {
            name.setRefersToFormula(escape(name.getRefersToFormula()));
        }
    }

    private static final class TableFactory extends XSSFFactory {
        @Override
        public POIXMLDocumentPart newDocumentPart(POIXMLRelation relation) {
            return relation == XSSFRelation.TABLE ? new Table() : super.newDocumentPart(relation);
        }
    }

    private static final class Table extends XSSFTable {
        /** POI calls this again when it writes the file. */
        @Override
        public void updateHeaders() {
            super.updateHeaders();
            if (getStartCellReference() == null) {
                return;
            }
            XSSFRow row = getXSSFSheet().getRow(getStartRowIndex());
            int column = getStartColIndex();
            for (CTTableColumn description : getCTTable().getTableColumns().getTableColumnArray()) {
                XSSFCell header = row == null ? null : row.getCell(column);
                // A table that a user adds with POI can get its cells later. POI refuses or converts other types.
                if (header != null && header.getCellType() == CellType.STRING) {
                    description.setName(columnName(header.getStringCellValue()));
                }
                column++;
            }
        }
    }
}
