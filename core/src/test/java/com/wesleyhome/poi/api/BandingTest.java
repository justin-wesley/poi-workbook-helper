package com.wesleyhome.poi.api;

import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.ss.util.CellUtil;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.EnumSource;
import org.junit.jupiter.params.provider.ValueSource;

import java.util.List;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;
import static org.assertj.core.api.Assertions.assertThatNullPointerException;

class BandingTest {

    private static final RgbColor BLUE = RgbColor.of("#0000FF");
    private static final RgbColor RED = RgbColor.of("#FF0000");

    private static Sheet banded(WorkbookType type, String range, Banding banding) {
        SheetGenerator sheet = WorkbookGenerator.createSheet(type, "Data");
        for (int row = 0; row < 6; row++) {
            sheet.nextRow().generateCells(List.of(1, 2, 3, 4), CellGenerator::havingValue);
        }
        return saveAndReopen(sheet.withBanding(range, banding).createWorkbook()).getSheetAt(0);
    }

    /** Returns a line for each row, with R for red, B for blue, and a dot for a cell without a band. */
    private static String colorsOf(Sheet sheet) {
        StringBuilder colors = new StringBuilder();
        for (int row = 0; row < 6; row++) {
            for (int column = 0; column < 4; column++) {
                colors.append(colorOf(sheet, row, column));
            }
            colors.append(' ');
        }
        return colors.toString().strip();
    }

    private static String colorOf(Sheet sheet, int row, int column) {
        SheetConditionalFormatting all = sheet.getSheetConditionalFormatting();
        for (int i = 0; i < all.getNumConditionalFormattings(); i++) {
            ConditionalFormatting formatting = all.getConditionalFormattingAt(i);
            for (int rule = 0; rule < formatting.getNumberOfRules() && formatting.getFormattingRanges()[0].isInRange(row, column); rule++) {
                if (isTrueFor(formatting.getRule(rule).getFormula1(), sheet, row, column)) {
                    return letterOf(sheet.getWorkbook(), formatting.getRule(rule).getPatternFormatting());
                }
            }
        }
        return ".";
    }

    /** The evaluator that POI has for this does not move the relative references of a range such as B$2:B2. */
    private static boolean isTrueFor(String formula, Sheet sheet, int row, int column) {
        String moved = Pattern.compile(":([$A-Z0-9]+)").matcher(formula).replaceAll(match -> {
            CellReference end = new CellReference(match.group(1));
            return Matcher.quoteReplacement(":" + new CellReference(end.isRowAbsolute() ? end.getRow() : row, end.isColAbsolute() ? end.getCol() : column,
                true, true).formatAsString());
        });
        Cell cell = CellUtil.getCell(CellUtil.getRow(row, sheet), column);
        cell.setCellFormula(moved);
        return sheet.getWorkbook().getCreationHelper().createFormulaEvaluator().evaluate(cell).getBooleanValue();
    }

    private static String letterOf(Workbook workbook, PatternFormatting pattern) {
        assertThat(pattern.getFillPattern()).isEqualTo(PatternFormatting.SOLID_FOREGROUND);
        String color;
        if (workbook instanceof HSSFWorkbook) {
            short[] triplet = ((HSSFWorkbook) workbook).getCustomPalette().getColor(pattern.getFillBackgroundColor()).getTriplet();
            color = String.format("%02X%02X%02X", triplet[0], triplet[1], triplet[2]);
        } else {
            color = ((ExtendedColor) pattern.getFillBackgroundColorColor()).getARGBHex().substring(2);
        }
        return color.equals("FF0000") ? "R" : color.equals("0000FF") ? "B" : color;
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void colorsRowsInTurn(WorkbookType type) {
        assertThat(colorsOf(banded(type, "B2:C5", Banding.rows(BLUE, RED)))).isEqualTo(".... .BB. .RR. .BB. .RR. ....");
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void colorsColumnsInTurn(WorkbookType type) {
        assertThat(colorsOf(banded(type, "B2:D4", Banding.columns(BLUE, RED)))).isEqualTo(".... .BRB .BRB .BRB .... ....");
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void leavesEveryOtherBandAloneWithOneColor(WorkbookType type) {
        assertThat(colorsOf(banded(type, "A1:B4", Banding.rows(BLUE)))).isEqualTo("BB.. .... BB.. .... .... ....");
        assertThat(colorsOf(banded(type, "A1:C2", Banding.columns(BLUE)))).isEqualTo("B.B. B.B. .... .... .... ....");
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void takesIndexedColors(WorkbookType type) {
        Banding[] bandings = {Banding.rows(IndexedColors.BLUE), Banding.rows(IndexedColors.BLUE, IndexedColors.RED),
            Banding.columns(IndexedColors.BLUE), Banding.columns(IndexedColors.BLUE, IndexedColors.RED)};
        for (Banding banding : bandings) {
            Sheet sheet = banded(type, "A1:B2", banding);

            PatternFormatting first = sheet.getSheetConditionalFormatting().getConditionalFormattingAt(0).getRule(0).getPatternFormatting();
            assertThat(first.getFillBackgroundColor()).isEqualTo(IndexedColors.BLUE.getIndex());
        }
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void leavesOutHeaderRows(WorkbookType type) {
        assertThat(colorsOf(banded(type, "A1:B5", Banding.rows(BLUE, RED).skippingHeaderRows(2)))).isEqualTo(".... .... BB.. RR.. BB.. ....");
        assertThat(colorsOf(banded(type, "A1:B3", Banding.columns(BLUE, RED).skippingHeaderRows(1)))).isEqualTo(".... BR.. BR.. .... .... ....");
    }

    /** Excel moves these references along with the cells, also if the first row or column is deleted. */
    @Test
    void countsFromTheStartOfTheRange() {
        assertThat(formulasOf(banded(WorkbookType.EXCEL_OPEN, "B2:C5", Banding.rows(BLUE, RED))))
            .containsExactly("MOD(ROWS(B$2:B2),2)=1", "MOD(ROWS(B$2:B2),2)=0");
        assertThat(formulasOf(banded(WorkbookType.EXCEL_OPEN, "B2:C5", Banding.columns(BLUE, RED))))
            .containsExactly("MOD(COLUMNS($B2:B2),2)=1", "MOD(COLUMNS($B2:B2),2)=0");
    }

    private static List<String> formulasOf(Sheet sheet) {
        ConditionalFormatting formatting = sheet.getSheetConditionalFormatting().getConditionalFormattingAt(0);
        return List.of(formatting.getRule(0).getFormula1(), formatting.getRule(1).getFormula1());
    }

    @ParameterizedTest
    @ValueSource(strings = {"A1:B4", "b4:a1", "A4:B1", "B1:A4"})
    void takesTheCornersInAnyOrder(String range) {
        assertThat(colorsOf(banded(WorkbookType.EXCEL_OPEN, range, Banding.rows(BLUE)))).isEqualTo("BB.. .... BB.. .... .... ....");
    }

    @Test
    void canBeUsedForSeveralRanges() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data").withBanding("A1:A2", Banding.rows(BLUE)).withBanding("C1", Banding.rows(RED));

        assertThat(colorsOf(sheet.createWorkbook().getSheetAt(0))).startsWith("B.R. ....");
    }

    @ParameterizedTest
    @ValueSource(strings = {"", "A", "A1:", "A1:B2:C3", "A:B", "$A$1:B2", "A1:XFE1"})
    void needsARange(String range) {
        assertThatIllegalArgumentException().isThrownBy(() -> WorkbookGenerator.createSheet().withBanding(range, Banding.rows(BLUE)))
            .withMessage("'%s' is not a range such as A2:D20", range);
    }

    @Test
    void staysWithinTheSheet() {
        SheetGenerator sheet = WorkbookGenerator.createSheet(WorkbookType.EXCEL_BIN);

        for (String range : List.of("A1:IW1", "A1:A65537")) {
            assertThatIllegalArgumentException().isThrownBy(() -> sheet.withBanding(range, Banding.rows(BLUE)))
                .withMessage("The range %s is larger than a sheet of EXCEL_BIN, which ends at IV65536", range);
        }
        sheet.withBanding("A1:IV65536", Banding.rows(BLUE)).createWorkbook();
    }

    @Test
    void needsRowsBelowTheHeaderRows() {
        SheetGenerator sheet = WorkbookGenerator.createSheet();

        assertThatIllegalArgumentException().isThrownBy(() -> sheet.withBanding("A5:B6", Banding.rows(BLUE).skippingHeaderRows(2)))
            .withMessage("The range A5:B6 has no row below its 2 header rows");
        assertThat(Banding.rows(BLUE).skippingHeaderRows(0)).isEqualTo(Banding.rows(BLUE));
        assertThatIllegalArgumentException().isThrownBy(() -> Banding.rows(BLUE).skippingHeaderRows(-1))
            .withMessage("The number of header rows cannot be negative: -1");
    }

    @Test
    void namesTheArgumentThatIsMissing() {
        SheetGenerator sheet = WorkbookGenerator.createSheet();

        assertThatNullPointerException().isThrownBy(() -> sheet.withBanding(null, Banding.rows(BLUE))).withMessage("range");
        assertThatNullPointerException().isThrownBy(() -> sheet.withBanding("A1:B2", null)).withMessage("banding");
    }

    @Test
    void needsColors() {
        assertThatNullPointerException().isThrownBy(() -> Banding.rows((RgbColor) null));
        assertThatNullPointerException().isThrownBy(() -> Banding.columns(IndexedColors.BLUE, null));
    }
}
