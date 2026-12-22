package com.wesleyhome.poi.api;

import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFCellStyle;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

import java.io.IOException;
import java.lang.ref.Reference;
import java.lang.ref.WeakReference;
import java.util.ArrayList;
import java.util.List;
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;
import java.util.concurrent.Future;
import java.util.function.Consumer;

import static com.wesleyhome.poi.api.CellNameHelper.convertToCell;
import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;

class NamedStyleTest {

    @Test
    void belongsToItsOwnWorkbook() {
        SheetGenerator red = sheetWith(styles -> styles.withBackgroundColor(IndexedColors.RED).as("shared"));
        SheetGenerator blue = sheetWith(styles -> styles.withBackgroundColor(IndexedColors.BLUE).as("shared"));
        SheetGenerator none = WorkbookGenerator.createSheet();

        assertThat(style(red, "shared").getFillForegroundColor()).isEqualTo(IndexedColors.RED.getIndex());
        assertThat(style(blue, "shared").getFillForegroundColor()).isEqualTo(IndexedColors.BLUE.getIndex());
        assertThat(style(none, "shared").getFillPattern()).isEqualTo(FillPatternType.NO_FILL);
    }

    @Test
    void canBeUsedByWorkbooksBuiltAtTheSameTime() throws Exception {
        ExecutorService executor = Executors.newFixedThreadPool(8);
        try {
            List<Future<Short>> colors = new ArrayList<>();
            for (int i = 0; i < 200; i++) {
                IndexedColors color = i % 2 == 0 ? IndexedColors.RED : IndexedColors.BLUE;
                colors.add(executor.submit(() ->
                    style(sheetWith(styles -> styles.withBackgroundColor(color).as("shared")), "shared")
                        .getFillForegroundColor()));
            }
            for (int i = 0; i < colors.size(); i++) {
                assertThat(colors.get(i).get())
                    .isEqualTo((i % 2 == 0 ? IndexedColors.RED : IndexedColors.BLUE).getIndex());
            }
        } finally {
            executor.shutdownNow();
        }
    }

    @Test
    void doesNotKeepTheCreatedWorkbookInMemory() throws InterruptedException {
        SheetGenerator generator = WorkbookGenerator.createSheet().nextCell().havingValue(1).sheet();
        WeakReference<Workbook> workbook = new WeakReference<>(generator.createWorkbook());

        for (int i = 0; i < 50 && workbook.get() != null; i++) {
            System.gc();
            Thread.sleep(20);
        }

        assertThat(workbook.get()).isNull();
        Reference.reachabilityFence(generator);
    }

    @Test
    void canBeUsedForSeveralWorkbooksFromOneGenerator() {
        SheetGenerator generator = sheetWith(styles -> styles.withBackgroundColor(IndexedColors.RED).as("red"));
        generator.nextCell().usingStyle("red");

        for (int i = 0; i < 2; i++) {
            Sheet sheet = saveAndReopen(generator.createWorkbook()).getSheetAt(0);
            assertThat(convertToCell(sheet, "A1").getCellStyle().getFillForegroundColor())
                .isEqualTo(IndexedColors.RED.getIndex());
        }
    }

    @Test
    void canBeDefinedAfterTheCellThatUsesIt() {
        SheetGenerator generator = WorkbookGenerator.createSheet().nextCell().usingStyle("late").sheet();
        generator.workbook().generateStyles(styles -> styles.withBackgroundColor(IndexedColors.RED).as("late"));

        Sheet sheet = saveAndReopen(generator.createWorkbook()).getSheetAt(0);
        assertThat(convertToCell(sheet, "A1").getCellStyle().getFillForegroundColor())
            .isEqualTo(IndexedColors.RED.getIndex());
    }

    @Test
    void addsToTheStyleItContinuesFrom() {
        SheetGenerator generator = sheetWith(styles -> styles
            .withBoldFont().as("base")
            .withBackgroundColor(IndexedColors.RED).as("red"));

        CellStyle style = style(generator, "red_base");
        assertThat(style.getFillForegroundColor()).isEqualTo(IndexedColors.RED.getIndex());
        assertThat(font(style).getBold()).isTrue();
        assertThat(style(generator, "base").getFillPattern()).isEqualTo(FillPatternType.NO_FILL);
    }

    @Test
    void isNotRenamedByAStyleThatIsBasedOnIt() {
        SheetGenerator generator = sheetWith(styles -> styles.withBoldFont().as("base"));
        generator.cellStyler().usingStyle("base").as("first");
        generator.cellStyler().usingStyle("base").as("second");

        assertThat(generator.cellStyler().usingStyle("base").name()).isEqualTo("base");
        assertThat(font(style(generator, "second_base")).getBold()).isTrue();
    }

    @Test
    void keepsWhatALaterStyleDoesNotSet() {
        SheetGenerator generator = sheetWith(styles -> styles
            .withBoldFont().withItalicFont().withUnderline().withWrappedText().withIntegerFormat()
            .withHorizontalAlignment(HorizontalAlignment.CENTER).as("everything")
            .reset().withBackgroundColor(IndexedColors.RED).as("red"));

        CellStyle style = style(generator, "everything", "red");
        assertThat(style.getFillForegroundColor()).isEqualTo(IndexedColors.RED.getIndex());
        assertThat(style.getWrapText()).isTrue();
        assertThat(style.getAlignment()).isEqualTo(HorizontalAlignment.CENTER);
        assertThat(style.getDataFormatString()).isEqualTo("0");
        assertThat(font(style).getBold()).isTrue();
        assertThat(font(style).getItalic()).isTrue();
        assertThat(font(style).getUnderline()).isEqualTo(Font.U_SINGLE);
    }

    @Test
    void takesWhatALaterStyleTurnsOff() {
        SheetGenerator generator = sheetWith(styles -> styles
            .withBoldFont().withWrappedText().withBackgroundColor(IndexedColors.RED).as("on")
            .reset().notBold().withoutWrappedText().withNoBackgroundColor().as("off")
            .reset().withBackgroundColor(IndexedColors.BLUE).as("blue"));

        CellStyle off = style(generator, "on", "off");
        assertThat(font(off).getBold()).isFalse();
        assertThat(off.getWrapText()).isFalse();
        assertThat(off.getFillPattern()).isEqualTo(FillPatternType.NO_FILL);
        assertThat(style(generator, "on", "off", "blue").getFillForegroundColor())
            .isEqualTo(IndexedColors.BLUE.getIndex());
    }

    @Test
    void takesTheFormatOfTheLaterStyle() {
        SheetGenerator generator = WorkbookGenerator.createSheet();

        // INTEGER is one of Excel's numbered formats, DATE_TIME a format string.
        assertThat(style(generator, "INTEGER", "DATE_TIME").getDataFormatString()).isEqualTo("m/d/yy h:mm AM/PM");
        assertThat(style(generator, "DATE_TIME", "INTEGER").getDataFormatString()).isEqualTo("0");
    }

    @Test
    void replacesAFormatThatWasAlreadySet() {
        SheetGenerator generator = sheetWith(styles -> styles
            .withDateTimeFormat().withIntegerFormat().as("number")
            .reset().withIntegerFormat().withZipCodeFormat().as("text"));

        assertThat(style(generator, "number").getDataFormatString()).isEqualTo("0");
        assertThat(style(generator, "text").getDataFormatString()).isEqualTo("[<=99999]00000;00000-0000");
    }

    @Test
    void appliesUnderlineOnItsOwn() {
        SheetGenerator generator = sheetWith(styles -> styles.withUnderline().as("underlined"));

        assertThat(font(style(generator, "underlined")).getUnderline()).isEqualTo(Font.U_SINGLE);
    }

    @Test
    void providesEveryNumberFormat() {
        SheetGenerator generator = sheetWith(styles -> styles
            .withDateFormat().as("date")
            .reset().withDateTimeFormat().as("dateTime")
            .reset().withIntegerFormat().as("integer")
            .reset().withNumericFormat().as("numeric")
            .reset().withCurrencyFormat().as("currency")
            .reset().withAccountingFormat().as("accounting")
            .reset().withZipCodeFormat().as("zip"));

        assertThat(style(generator, "date").getDataFormatString()).isEqualTo("m/d/yy");
        assertThat(style(generator, "dateTime").getDataFormatString()).isEqualTo("m/d/yy h:mm AM/PM");
        assertThat(style(generator, "integer").getDataFormatString()).isEqualTo("0");
        assertThat(style(generator, "numeric").getDataFormatString()).isEqualTo("#,##0.00");
        assertThat(style(generator, "currency").getDataFormatString()).isEqualTo("\"$\"#,##0_);(\"$\"#,##0)");
        assertThat(style(generator, "accounting").getDataFormatString()).startsWith("_(\"$\"* #,##0.00_)");
        assertThat(style(generator, "zip").getDataFormatString()).isEqualTo("[<=99999]00000;00000-0000");
    }

    @Test
    void setsBordersOneByOne() {
        SheetGenerator generator = sheetWith(styles -> styles
            .withTopBorder(BorderStyle.THIN, IndexedColors.RED)
            .withBottomBorder(BorderStyle.THICK, IndexedColors.BLUE)
            .withLeftBorder(BorderStyle.DASHED, IndexedColors.GREEN)
            .withRightBorder(BorderStyle.DOUBLE, IndexedColors.BLACK).as("box"));

        CellStyle style = style(generator, "box");
        assertThat(style.getBorderTop()).isEqualTo(BorderStyle.THIN);
        assertThat(style.getBorderBottom()).isEqualTo(BorderStyle.THICK);
        assertThat(style.getBorderLeft()).isEqualTo(BorderStyle.DASHED);
        assertThat(style.getBorderRight()).isEqualTo(BorderStyle.DOUBLE);
        assertThat(style.getBottomBorderColor()).isEqualTo(IndexedColors.BLUE.getIndex());
    }

    @Test
    void createsAStyleForEachValueOfAListOrArray() {
        SheetGenerator generator = sheetWith(styles -> styles
            .applyEach(List.of(IndexedColors.RED, IndexedColors.BLUE),
                (style, color) -> style.withBackgroundColor(color).as(color.name()))
            .applyEach(new Integer[]{8, 20}, (style, size) -> style.withFontSize(size).as("size" + size)));

        assertThat(style(generator, "RED").getFillForegroundColor()).isEqualTo(IndexedColors.RED.getIndex());
        assertThat(style(generator, "BLUE").getFillForegroundColor()).isEqualTo(IndexedColors.BLUE.getIndex());
        assertThat(font(style(generator, "size8")).getFontHeightInPoints()).isEqualTo((short) 8);
        assertThat(font(style(generator, "size20")).getFontHeightInPoints()).isEqualTo((short) 20);
    }

    @Test
    void appliesStylingOnlyWhenTheConditionHolds() {
        SheetGenerator generator = sheetWith(styles -> styles
            .applyIf(true, CellStyler::withBoldFont)
            .applyIf(false, CellStyler::withItalicFont)
            .applyIf(s -> true, CellStyler::withUnderline)
            .applyIf(s -> false, CellStyler::withWrappedText).as("conditional"));

        CellStyle style = style(generator, "conditional");
        assertThat(font(style).getBold()).isTrue();
        assertThat(font(style).getItalic()).isFalse();
        assertThat(font(style).getUnderline()).isEqualTo(Font.U_SINGLE);
        assertThat(style.getWrapText()).isFalse();
    }

    @Test
    void savesAMergeOfTwoStylesUnderBothNames() {
        SheetGenerator generator = sheetWith(styles -> styles
            .withBoldFont().as("bold")
            .reset().withBackgroundColor(IndexedColors.RED).as("red"));
        CellStyler styler = generator.cellStyler();

        CellStyler merged = styler.usingStyle("bold").mergeWith(styler.usingStyle("red"));

        CellStyle style = style(generator, merged.name());
        assertThat(merged.name()).isEqualTo("red_bold");
        assertThat(font(style).getBold()).isTrue();
        assertThat(style.getFillForegroundColor()).isEqualTo(IndexedColors.RED.getIndex());
    }

    @Test
    void isLeftAloneByChangesMadeAfterItWasFrozen() {
        CellStyler frozen = WorkbookGenerator.createNewWorkbook().cellStyler().reset().withBoldFont().immutable();

        CellStyler changed = frozen.withItalicFont();

        assertThat(frozen.getCellStyle().isItalic()).isFalse();
        assertThat(changed.getCellStyle().isItalic()).isTrue();
        assertThat(changed.getCellStyle().isBold()).isTrue();
    }

    @Test
    void canBeAppliedToCellsOfAnyPoiWorkbook() throws IOException {
        CellStyler styler = WorkbookGenerator.createNewWorkbook().cellStyler().reset();
        styler.withBackgroundColor(IndexedColors.RED).withAllBorders(BorderStyle.THIN, IndexedColors.BLACK).as("box");

        try (XSSFWorkbook workbook = new XSSFWorkbook()) {
            Sheet sheet = workbook.createSheet();
            Cell cell = sheet.createRow(0).createCell(0);
            styler.applyCellStyle(cell, "box");
            styler.applyCellStyle(CellRangeAddress.valueOf("A2:B3"), sheet, "box");

            assertThat(cell.getCellStyle().getFillForegroundColor()).isEqualTo(IndexedColors.RED.getIndex());
            assertThat(cell.getCellStyle().getBorderRight()).isEqualTo(BorderStyle.THIN);
            assertThat(convertToCell(sheet, "A2").getCellStyle().getBorderTop()).isEqualTo(BorderStyle.THIN);
            assertThat(convertToCell(sheet, "B3").getCellStyle().getBorderBottom()).isEqualTo(BorderStyle.THIN);
        }
    }

    @Test
    void doesNotPutItsBordersOnMergedCellsWithoutBorders() {
        SheetGenerator generator = sheetWith(styles -> styles
            .withBackgroundColor(IndexedColors.RED).as("red")
            .withAllBorders(BorderStyle.THIN, IndexedColors.BLACK).as("bordered"));
        generator.row(0).nextCell().usingStyle("bordered_red").mergeWithNextXCells(1);
        generator.row(1).nextCell().usingStyle("red").mergeWithNextXCells(1);
        generator.row(2).nextCell().usingStyle("bordered_red");

        Sheet sheet = saveAndReopen(generator.createWorkbook()).getSheetAt(0);
        assertThat(convertToCell(sheet, "A2").getCellStyle().getBorderTop()).isEqualTo(BorderStyle.NONE);
        assertThat(convertToCell(sheet, "A3").getCellStyle().getBorderTop()).isEqualTo(BorderStyle.THIN);
    }

    private static SheetGenerator sheetWith(Consumer<CellStyler> styles) {
        return WorkbookGenerator.createNewWorkbook().generateStyles(root -> styles.accept(root.reset())).sheet();
    }

    /** The style a cell has in the saved workbook when it uses the named styles, in that order. */
    private static CellStyle style(SheetGenerator generator, String... names) {
        CellGenerator cell = generator.nextCell().usingStyles(List.of(names));
        String address = cell.cellAddress().formatAsString();
        return convertToCell(saveAndReopen(generator.createWorkbook()).getSheetAt(0), address).getCellStyle();
    }

    private static Font font(CellStyle style) {
        return ((XSSFCellStyle) style).getFont();
    }
}
