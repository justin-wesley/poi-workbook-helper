package com.wesleyhome.poi.api;

import com.wesleyhome.test.jupiter.annotations.GeneratedParametersTest;
import com.wesleyhome.test.jupiter.annotations.StringSource;
import org.apache.poi.hssf.usermodel.HSSFCellStyle;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFCellStyle;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.xssf.usermodel.XSSFColor;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.EnumSource;
import org.junit.jupiter.params.provider.NullSource;
import org.junit.jupiter.params.provider.ValueSource;

import java.io.IOException;
import java.util.List;
import java.util.function.Consumer;

import static com.wesleyhome.poi.api.CellNameHelper.convertToCell;
import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;

class RgbColorTest {

    private static final RgbColor NAVY = RgbColor.of("#1F4E79");
    private static final RgbColor GOLD = RgbColor.of("#FFC000");
    private static final RgbColor TEAL = RgbColor.of("#008B8B");

    @Test
    void isTheSameHoweverItIsWritten() {
        assertThat(RgbColor.of(0x1F4E79)).isEqualTo(new RgbColor(31, 78, 121)).isEqualTo(NAVY)
            .isEqualTo(RgbColor.of("1f4e79")).hasToString("#1F4E79");
        assertThat(RgbColor.of(0)).isEqualTo(new RgbColor(0, 0, 0)).hasToString("#000000");
        assertThat(RgbColor.of(0xFFFFFF)).isEqualTo(new RgbColor(255, 255, 255)).hasToString("#FFFFFF");
    }

    @ParameterizedTest
    @ValueSource(ints = {-1, 0x1000000, 0xFF1F4E79})
    void refusesNumbersThatHaveMoreThanThreeComponents(int rgb) {
        assertThatIllegalArgumentException().isThrownBy(() -> RgbColor.of(rgb)).withMessageContaining("0xFFFFFF");
    }

    @ParameterizedTest
    @NullSource
    @ValueSource(strings = {"", "#", "red", "#1F4E7", "#1F4E790", "#FF1F4E79", "##1F4E7", "#+F4E79", "#GGGGGG", " #1F4E79"})
    void refusesOtherTexts(String text) {
        assertThatIllegalArgumentException().isThrownBy(() -> RgbColor.of(text)).withMessageContaining("'" + text + "'")
            .withMessageContaining("#1F4E79");
    }

    @ParameterizedTest
    @CsvSource({"-1, 0, 0, red", "0, 256, 0, green", "0, 0, 1000, blue"})
    void refusesComponentsOutOfRange(int red, int green, int blue, String name) {
        assertThatIllegalArgumentException().isThrownBy(() -> new RgbColor(red, green, blue)).withMessageContaining(name);
    }

    @ParameterizedTest
    @EnumSource(value = WorkbookType.class, names = "EXCEL_BIN", mode = EnumSource.Mode.EXCLUDE)
    void colorsEverythingThatCanHaveAColor(WorkbookType type) {
        SheetGenerator generator = WorkbookGenerator.createSheet(type);
        generator.nextCell().withBackgroundColor(NAVY).withFontColor(GOLD).withAllBorders(BorderStyle.THIN, TEAL);
        generator.nextCell().withTopBorder(BorderStyle.THIN, NAVY).withBottomBorder(BorderStyle.THIN, GOLD)
            .withLeftBorder(BorderStyle.THIN, TEAL).withRightBorder(BorderStyle.THIN, IndexedColors.RED);

        Sheet sheet = saveAndReopen(generator.createWorkbook()).getSheetAt(0);

        XSSFCellStyle all = style(sheet, "A1");
        assertThat(all.getFillPattern()).isEqualTo(FillPatternType.SOLID_FOREGROUND);
        assertThat(all.getFillForegroundXSSFColor()).satisfies(is(NAVY));
        assertThat(all.getFont().getXSSFColor()).satisfies(is(GOLD));
        assertThat(List.of(all.getTopBorderXSSFColor(), all.getBottomBorderXSSFColor(), all.getLeftBorderXSSFColor(),
            all.getRightBorderXSSFColor())).allSatisfy(is(TEAL));
        XSSFCellStyle each = style(sheet, "B1");
        assertThat(each.getTopBorderXSSFColor()).satisfies(is(NAVY));
        assertThat(each.getBottomBorderXSSFColor()).satisfies(is(GOLD));
        assertThat(each.getLeftBorderXSSFColor()).satisfies(is(TEAL));
        assertThat(each.getRightBorderColor()).isEqualTo(IndexedColors.RED.getIndex());
    }

    /** The nearest of the 56 colors that the old format has. */
    @ParameterizedTest
    @CsvSource({"#1F4E79, 003366", "#FF0000, FF0000", "#FE0101, FF0000", "#FEFEFE, FFFFFF", "#010101, 000000", "#FFC000, FFCC00",
        "#00B050, 339966", "#C00000, 800000", "#A00050, 800080", "#5B9BD5, 33CCCC"})
    void becomesTheNearestColorInAnXlsFile(String color, String written) {
        SheetGenerator generator = WorkbookGenerator.createSheet(WorkbookType.EXCEL_BIN);
        RgbColor rgb = RgbColor.of(color);
        generator.nextCell().withBackgroundColor(rgb).withFontColor(rgb).withAllBorders(BorderStyle.THIN, rgb);

        HSSFWorkbook workbook = (HSSFWorkbook) saveAndReopen(generator.createWorkbook());

        HSSFCellStyle style = (HSSFCellStyle) convertToCell(workbook.getSheetAt(0), "A1").getCellStyle();
        for (short index : new short[]{style.getFillForegroundColor(), style.getFont(workbook).getColor(), style.getTopBorderColor(),
            style.getBottomBorderColor(), style.getLeftBorderColor(), style.getRightBorderColor()}) {
            short[] triplet = workbook.getCustomPalette().getColor(index).getTriplet();
            assertThat(String.format("%02X%02X%02X", triplet[0], triplet[1], triplet[2])).isEqualTo(written);
        }
    }

    /** POI compares every new fill with all others, so another one for each step would take a multiple of the time. */
    @Test
    void addsOneFillForEachBackground() {
        SheetGenerator generator = WorkbookGenerator.createSheet();
        for (int i = 0; i < 100; i++) {
            generator.nextCell().withBackgroundColor(RgbColor.of(i));
        }

        XSSFWorkbook workbook = (XSSFWorkbook) generator.createWorkbook();

        // Two of these are in every file, and one is solid without a color.
        assertThat(workbook.getStylesSource().getFills()).hasSize(103);
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void needsOneStyleForCellsOfTheSameColor(WorkbookType type) {
        SheetGenerator generator = WorkbookGenerator.createSheet(type);
        generator.cellStyler().withBackgroundColor(RgbColor.of(0x1F4E79)).withFontColor(GOLD).as("navy");
        for (int i = 0; i < 100; i++) {
            generator.nextCell().withFontColor(RgbColor.of("#FFC000")).withBackgroundColor(new RgbColor(31, 78, 121));
        }
        generator.nextCell().usingStyle("navy");

        Row row = saveAndReopen(generator.createWorkbook()).getSheetAt(0).getRow(0);

        assertThat(row).extracting(cell -> cell.getCellStyle().getIndex()).containsOnly(row.getCell(0).getCellStyle().getIndex());
    }

    /** Both of them are written as the same color. */
    @Test
    void sharesStylesWithTheIndexedColorInAnXlsFile() {
        SheetGenerator generator = WorkbookGenerator.createSheet(WorkbookType.EXCEL_BIN);
        generator.nextCell().withBackgroundColor(RgbColor.of(0xFF0000));
        generator.nextCell().withBackgroundColor(IndexedColors.RED);

        Row row = generator.createWorkbook().getSheetAt(0).getRow(0);

        assertThat(row.getCell(0).getCellStyle().getIndex()).isEqualTo(row.getCell(1).getCellStyle().getIndex());
    }

    @Test
    void goesOnlyToTheCellsAtTheEdgeOfARange() throws IOException {
        SheetGenerator generator = WorkbookGenerator.createSheet();
        generator.cellStyler().withAllBorders(BorderStyle.THIN, NAVY).as("box");
        try (Workbook workbook = generator.createWorkbook()) {
            Sheet sheet = workbook.getSheetAt(0);
            generator.cellStyler().applyCellStyle(CellRangeAddress.valueOf("B2:E5"), sheet, "box");

            assertThat(sheet.getRow(2)).extracting(cell -> cell.getAddress().formatAsString()).containsExactly("B3", "E3");
            assertThat(sheet.getRow(1)).hasSize(4);
            assertThat(sheet.getRow(4)).hasSize(4);
        }
    }

    @Test
    void isRemovedByNull() {
        CellGenerator cell = WorkbookGenerator.createSheet().nextCell().withBackgroundColor(NAVY).withFontColor(NAVY)
            .withAllBorders(BorderStyle.THIN, NAVY);
        cell.withBackgroundColor((RgbColor) null).withFontColor((RgbColor) null).withAllBorders(BorderStyle.THIN, (RgbColor) null);

        XSSFCellStyle style = style(saveAndReopen(cell.createWorkbook()).getSheetAt(0), "A1");

        assertThat(style.getFillPattern()).isEqualTo(FillPatternType.NO_FILL);
        assertThat(style.getFont().getXSSFColor()).isNotEqualTo(new XSSFColor(new byte[]{0x1F, 0x4E, 0x79}));
        assertThat(style.getBorderTop()).isEqualTo(BorderStyle.THIN);
        assertThat(style.getTopBorderXSSFColor()).isNull();
    }

    @GeneratedParametersTest
    void replacesAnIndexedColorAndTheOtherWayAround(@StringSource(values = {"background", "font", "border"}) String part, boolean rgbLast) {
        CellGenerator cell = WorkbookGenerator.createSheet().nextCell();
        for (boolean rgb : new boolean[]{!rgbLast, rgbLast}) {
            switch (part) {
                case "background" -> cell = rgb ? cell.withBackgroundColor(NAVY) : cell.withBackgroundColor(IndexedColors.RED);
                case "font" -> cell = rgb ? cell.withFontColor(NAVY) : cell.withFontColor(IndexedColors.RED);
                default -> cell = rgb ? cell.withTopBorder(BorderStyle.THIN, NAVY) : cell.withTopBorder(BorderStyle.THIN, IndexedColors.RED);
            }
        }

        XSSFCellStyle style = style(saveAndReopen(cell.createWorkbook()).getSheetAt(0), "A1");

        XSSFColor color = switch (part) {
            case "background" -> style.getFillForegroundXSSFColor();
            case "font" -> style.getFont().getXSSFColor();
            default -> style.getTopBorderXSSFColor();
        };
        assertThat(color.isIndexed()).isEqualTo(!rgbLast);
        assertThat(color).satisfies(is(rgbLast ? NAVY : RgbColor.of(0xFF0000)));
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void colorsTheBordersOfARangeAndKeepsTheRestOfItsCells(WorkbookType type) throws IOException {
        SheetGenerator generator = WorkbookGenerator.createSheet(type);
        generator.nextCell().withBackgroundColor(GOLD);
        generator.cell("C3").withBackgroundColor(GOLD);
        generator.cellStyler().withAllBorders(BorderStyle.THIN, NAVY).withLeftBorder(BorderStyle.DOUBLE, TEAL).as("box");
        try (Workbook workbook = generator.createWorkbook()) {
            Sheet sheet = workbook.getSheetAt(0);
            CellRangeAddress range = CellRangeAddress.valueOf("B2:C3");
            generator.cellStyler().applyCellStyle(range, sheet, "box");
            int styles = workbook.getNumCellStyles();
            generator.cellStyler().applyCellStyle(range, sheet, "box");
            assertThat(workbook.getNumCellStyles()).as("styles after the same call again").isEqualTo(styles);

            CellStyle bottomLeft = convertToCell(sheet, "B3").getCellStyle();
            CellStyle bottomRight = convertToCell(sheet, "C3").getCellStyle();
            assertThat(bottomLeft.getBorderTop()).isEqualTo(BorderStyle.NONE);
            assertThat(bottomLeft.getBorderLeft()).isEqualTo(BorderStyle.DOUBLE);
            assertThat(bottomLeft.getBorderBottom()).isEqualTo(BorderStyle.THIN);
            assertThat(bottomLeft.getBorderRight()).isEqualTo(BorderStyle.NONE);
            assertThat(bottomRight.getBorderRight()).isEqualTo(BorderStyle.THIN);
            assertThat(bottomRight.getFillPattern()).isEqualTo(FillPatternType.SOLID_FOREGROUND);
            if (type != WorkbookType.EXCEL_BIN) {
                assertThat(((XSSFCellStyle) bottomLeft).getLeftBorderXSSFColor()).satisfies(is(TEAL));
                assertThat(((XSSFCellStyle) bottomLeft).getBottomBorderXSSFColor()).satisfies(is(NAVY));
                assertThat(((XSSFCellStyle) bottomRight).getFillForegroundXSSFColor()).satisfies(is(GOLD));
            }
        }
    }


    private static XSSFCellStyle style(Sheet sheet, String cell) {
        return (XSSFCellStyle) convertToCell(sheet, cell).getCellStyle();
    }

    private static Consumer<XSSFColor> is(RgbColor color) {
        return actual -> assertThat(actual.getARGBHex()).isEqualTo("FF" + color.toString().substring(1));
    }
}
