package com.wesleyhome.poi.api;

import org.apache.poi.ss.usermodel.*;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.Arguments;
import org.junit.jupiter.params.provider.MethodSource;

import java.lang.reflect.Field;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.util.ArrayList;
import java.util.List;

import static com.wesleyhome.poi.api.CellNameHelper.convertToCell;
import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.junit.jupiter.params.provider.Arguments.arguments;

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
            .nextCell().havingValue(1).withNumericFormat()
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

    static List<Arguments> builtInStyles() {
        List<Arguments> styles = new ArrayList<>(List.of(
            // name, format, bold, underlined, blue, wrapped, alignment
            arguments("ACCOUNTING", "_(\"$\"* #,##0.00_);_(\"$\"* (#,##0.00);_(\"$\"* \"-\"??_);_(@_)", false, false, false, false, HorizontalAlignment.GENERAL),
            arguments("CURRENCY", "\"$\"#,##0_);(\"$\"#,##0)", false, false, false, false, HorizontalAlignment.GENERAL),
            arguments("DATE_TIME", "m/d/yy h:mm AM/PM", false, false, false, false, HorizontalAlignment.GENERAL),
            arguments("DATE", "m/d/yy", false, false, false, false, HorizontalAlignment.GENERAL),
            arguments("INTEGER", "0", false, false, false, false, HorizontalAlignment.GENERAL),
            arguments("NUMERIC", "#,##0.00", false, false, false, false, HorizontalAlignment.GENERAL),
            arguments("ZIP", "[<=99999]00000;00000-0000", false, false, false, false, HorizontalAlignment.GENERAL),
            arguments("FRACTION", "# ?/?", false, false, false, false, HorizontalAlignment.GENERAL),
            arguments("SCI_NOTATION", "0.00E+00", false, false, false, false, HorizontalAlignment.GENERAL),
            arguments("BOLD", "General", true, false, false, false, HorizontalAlignment.GENERAL),
            arguments("URL", "General", false, true, true, false, HorizontalAlignment.GENERAL),
            arguments("WRAPPED_TEXT", "General", false, false, false, true, HorizontalAlignment.GENERAL),
            arguments("NO_BACKGROUND_COLOR", "General", false, false, false, false, HorizontalAlignment.GENERAL)));
        for (HorizontalAlignment alignment : HorizontalAlignment.values()) {
            styles.add(arguments(BuiltInStyles.alignment(alignment), "General", false, false, false, false, alignment));
        }
        return styles;
    }

    @ParameterizedTest
    @MethodSource("builtInStyles")
    void providesBuiltInStyles(String name, String format, boolean bold, boolean underlined, boolean blue,
                               boolean wrapped, HorizontalAlignment alignment) {
        Workbook workbook = saveAndReopen(WorkbookGenerator.createSheet().nextCell().usingStyle(name).createWorkbook());

        CellStyle style = convertToCell(workbook.getSheetAt(0), "A1").getCellStyle();
        Font font = workbook.getFontAt(style.getFontIndex());
        assertThat(style.getDataFormatString()).isEqualTo(format);
        assertThat(font.getBold()).isEqualTo(bold);
        assertThat(font.getUnderline()).isEqualTo(underlined ? Font.U_SINGLE : Font.U_NONE);
        assertThat(font.getColor() == IndexedColors.BLUE.getIndex()).isEqualTo(blue);
        assertThat(style.getWrapText()).isEqualTo(wrapped);
        assertThat(style.getAlignment()).isEqualTo(alignment);
        assertThat(style.getFillPattern()).isEqualTo(FillPatternType.NO_FILL);
    }

    @Test
    void namesEveryBuiltInStyle() throws IllegalAccessException {
        List<Object> names = new ArrayList<>();
        for (Field constant : BuiltInStyles.class.getFields()) {
            assertThat(constant.get(null)).isEqualTo(constant.getName());
            names.add(constant.get(null));
        }
        for (HorizontalAlignment alignment : HorizontalAlignment.values()) {
            names.add(alignment + "_H_ALIGN");
        }

        assertThat(builtInStyles()).extracting(style -> style.get()[0]).containsExactlyInAnyOrderElementsOf(names);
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
