package com.wesleyhome.poi.api.report;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFTable;
import org.apache.poi.xssf.usermodel.XSSFTableColumn;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.util.ArrayList;
import java.util.List;

import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;

/** Generates reports and reads them back from the saved file. */
final class ReportSheets {

    private ReportSheets() {
    }

    static XSSFWorkbook generate(ReportGenerator generator) {
        return (XSSFWorkbook) saveAndReopen(generator.createWorkbook());
    }

    static <T> XSSFSheet sheetOf(ReportConfiguration<T> configuration, List<T> records) {
        return generate(ReportGenerator.createNewWorkbook().applyReport(records, configuration)).getSheetAt(0);
    }

    @SafeVarargs
    static <T> XSSFSheet sheetOf(Class<T> reportClass, T... records) {
        return sheetOf(new AnnotatedReportConfiguration<>(reportClass), List.of(records));
    }

    static Cell cell(XSSFSheet sheet, String reference) {
        CellReference cell = new CellReference(reference);
        return sheet.getRow(cell.getRow()).getCell(cell.getCol());
    }

    static String text(XSSFSheet sheet, String reference) {
        return new DataFormatter().formatCellValue(cell(sheet, reference));
    }

    /** The displayed text of every cell in a row, given its number in Excel. */
    static List<String> rowTexts(XSSFSheet sheet, int rowNumber) {
        List<String> texts = new ArrayList<>();
        sheet.getRow(rowNumber - 1).forEach(cell -> texts.add(new DataFormatter().formatCellValue(cell)));
        return texts;
    }

    static String format(XSSFSheet sheet, String reference) {
        return cell(sheet, reference).getCellStyle().getDataFormatString();
    }

    static Font font(XSSFSheet sheet, String reference) {
        return sheet.getWorkbook().getFontAt(cell(sheet, reference).getCellStyle().getFontIndex());
    }

    static XSSFTable table(XSSFSheet sheet) {
        assertThat(sheet.getTables()).hasSize(1);
        return sheet.getTables().get(0);
    }

    static String area(XSSFTable table) {
        return table.getArea().formatAsString();
    }

    /** The column names in the table definition, which Excel requires to equal the header cells. */
    static List<String> headers(XSSFSheet sheet) {
        XSSFTable table = table(sheet);
        List<String> names = table.getColumns().stream().map(XSSFTableColumn::getName).toList();
        for (int i = 0; i < names.size(); i++) {
            Cell header = sheet.getRow(table.getStartRowIndex()).getCell(table.getStartColIndex() + i);
            assertThat(header.getStringCellValue()).isEqualTo(names.get(i));
        }
        return names;
    }
}
