package com.wesleyhome.poi.api;

import org.apache.poi.ss.usermodel.*;
import org.junit.jupiter.api.Test;

import java.time.LocalDate;
import java.time.LocalDateTime;
import java.util.List;

import static com.wesleyhome.poi.api.CellNameHelper.convertToCell;
import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;

class CellStyleTest {

    @Test
    void appliesANamedStyle() {
        Workbook workbook = saveAndReopen(WorkbookGenerator.createNewWorkbook()
            .generateStyles(styles -> styles.reset()
                .withBackgroundColor(IndexedColors.DARK_BLUE)
                .withFontColor(IndexedColors.WHITE)
                .withFontSize(14)
                .withBoldFont()
                .withItalicFont()
                .withHorizontalAlignment(HorizontalAlignment.CENTER)
                .withWrappedText()
                .withAllBorders(BorderStyle.THIN, IndexedColors.RED)
                .as("CellStyleTest.heading"))
            .sheet().nextCell().havingValue("Heading").usingStyle("CellStyleTest.heading")
            .createWorkbook());

        CellStyle style = convertToCell(workbook.getSheetAt(0), "A1").getCellStyle();
        assertThat(style.getFillPattern()).isEqualTo(FillPatternType.SOLID_FOREGROUND);
        assertThat(style.getFillForegroundColor()).isEqualTo(IndexedColors.DARK_BLUE.getIndex());
        assertThat(style.getAlignment()).isEqualTo(HorizontalAlignment.CENTER);
        assertThat(style.getWrapText()).isTrue();
        assertThat(style.getBorderTop()).isEqualTo(BorderStyle.THIN);
        assertThat(style.getBorderBottom()).isEqualTo(BorderStyle.THIN);
        assertThat(style.getBorderLeft()).isEqualTo(BorderStyle.THIN);
        assertThat(style.getBorderRight()).isEqualTo(BorderStyle.THIN);
        assertThat(style.getTopBorderColor()).isEqualTo(IndexedColors.RED.getIndex());

        Font font = workbook.getFontAt(style.getFontIndex());
        assertThat(font.getColor()).isEqualTo(IndexedColors.WHITE.getIndex());
        assertThat(font.getFontHeightInPoints()).isEqualTo((short) 14);
        assertThat(font.getBold()).isTrue();
        assertThat(font.getItalic()).isTrue();
    }

    @Test
    void appliesTheBuiltInNumberFormats() {
        Sheet sheet = saveAndReopen(WorkbookGenerator.createSheet()
            .nextCell().havingValue(1).withIntegerFormat()
            .nextCell().havingValue(1).withNumericStyle()
            .nextCell().havingValue(1).withCurrencyFormat()
            .nextCell().havingValue(1).withAccountingFormat()
            .nextCell().havingValue(LocalDate.of(2026, 1, 15)).withDateFormat()
            .nextCell().havingValue(LocalDateTime.of(2026, 1, 15, 13, 45)).withDateTimeFormat()
            .createWorkbook()).getSheetAt(0);

        assertThat(formatOf(sheet, "A1")).isEqualTo("0");
        assertThat(formatOf(sheet, "B1")).isEqualTo("#,##0.00");
        assertThat(formatOf(sheet, "C1")).isEqualTo("\"$\"#,##0_);(\"$\"#,##0)");
        assertThat(formatOf(sheet, "D1")).startsWith("_(\"$\"* #,##0.00_)");
        assertThat(formatOf(sheet, "E1")).isEqualTo("m/d/yy");
        assertThat(formatOf(sheet, "F1")).isEqualTo("m/d/yy h:mm AM/PM");
    }

    @Test
    void combinesSeveralNamedStyles() {
        Sheet sheet = saveAndReopen(WorkbookGenerator.createSheet()
            .nextCell().havingValue(1).usingStyles("CURRENCY", "WRAPPED_TEXT", "CENTER_H_ALIGN")
            .nextCell().havingValue(1).usingStyle("CURRENCY").usingStyles(List.of())
            .createWorkbook()).getSheetAt(0);

        CellStyle style = convertToCell(sheet, "A1").getCellStyle();
        assertThat(style.getDataFormatString()).contains("$");
        assertThat(style.getWrapText()).isTrue();
        assertThat(style.getAlignment()).isEqualTo(HorizontalAlignment.CENTER);
        assertThat(formatOf(sheet, "B1")).isEqualTo("General");
    }

    @Test
    void sharesOneStyleBetweenCellsThatLookTheSame() {
        Sheet sheet = saveAndReopen(WorkbookGenerator.createSheet()
            .nextCell().havingValue(1).withCurrencyFormat()
            .nextCell().havingValue(2).withCurrencyFormat()
            .createWorkbook()).getSheetAt(0);

        assertThat(convertToCell(sheet, "A1").getCellStyle().getIndex())
            .isEqualTo(convertToCell(sheet, "B1").getCellStyle().getIndex());
    }

    private static String formatOf(Sheet sheet, String cell) {
        return convertToCell(sheet, cell).getCellStyle().getDataFormatString();
    }
}
