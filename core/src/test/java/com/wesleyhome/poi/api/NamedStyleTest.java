package com.wesleyhome.poi.api;

import com.wesleyhome.test.jupiter.annotations.GeneratedParametersTest;
import com.wesleyhome.test.jupiter.annotations.GenerationStrategy;
import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFCellStyle;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.EnumSource;

import java.io.IOException;
import java.lang.ref.Reference;
import java.lang.ref.WeakReference;
import java.util.ArrayList;
import java.util.List;
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;
import java.util.concurrent.Future;
import java.util.function.Consumer;
import java.util.function.UnaryOperator;

import static com.wesleyhome.poi.api.CellNameHelper.convertToCell;
import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;

class NamedStyleTest {

    @Test
    void belongsToItsOwnWorkbook() {
        SheetGenerator red = sheetWith(styles -> styles.withBackgroundColor(IndexedColors.RED).as("shared"));
        SheetGenerator blue = sheetWith(styles -> styles.withBackgroundColor(IndexedColors.BLUE).as("shared"));
        CellStyler none = WorkbookGenerator.createNewWorkbook().cellStyler();

        assertThat(style(red, "shared").getFillForegroundColor()).isEqualTo(IndexedColors.RED.getIndex());
        assertThat(style(blue, "shared").getFillForegroundColor()).isEqualTo(IndexedColors.BLUE.getIndex());
        assertThatIllegalArgumentException().isThrownBy(() -> none.usingStyle("shared")).withMessageContaining("'shared'");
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

        CellStyle style = style(generator, "red");
        assertThat(style.getFillForegroundColor()).isEqualTo(IndexedColors.RED.getIndex());
        assertThat(font(style).getBold()).isTrue();
        assertThat(style(generator, "base").getFillPattern()).isEqualTo(FillPatternType.NO_FILL);
    }

    @Test
    void canBeTheStartOfSeveralStyles() {
        SheetGenerator generator = WorkbookGenerator.createSheet();
        CellStyler styles = generator.cellStyler();
        styles.withBoldFont().as("saved");
        styles.usingStyle("saved").withItalicFont().as("italic");
        styles.usingStyle("saved").withUnderline().as("underlined");

        assertThat(font(style(generator, "italic")).getBold()).isTrue();
        assertThat(font(style(generator, "italic")).getUnderline()).isEqualTo(Font.U_NONE);
        assertThat(font(style(generator, "underlined")).getItalic()).isFalse();
        assertThat(font(style(generator, "underlined")).getBold()).isTrue();
        assertThat(font(style(generator, "saved")).getItalic()).isFalse();
    }

    /** Which of two merged styles set something. */
    enum SetBy {
        NEITHER, EARLIER, LATER, BOTH;

        boolean earlier() {
            return this == EARLIER || this == BOTH;
        }

        boolean later() {
            return this == LATER || this == BOTH;
        }
    }

    @GeneratedParametersTest(strategy = GenerationStrategy.PAIRWISE)
    void hasWhatEitherOfTwoMergedStylesSets(SetBy bold, SetBy italic, SetBy underline, SetBy wrap, SetBy center) {
        SheetGenerator generator = sheetWith(styles -> styles
            .applyIf(bold.earlier(), CellStyler::withBoldFont)
            .applyIf(italic.earlier(), CellStyler::withItalicFont)
            .applyIf(underline.earlier(), CellStyler::withUnderline)
            .applyIf(wrap.earlier(), CellStyler::withWrappedText)
            .applyIf(center.earlier(), s -> s.withHorizontalAlignment(HorizontalAlignment.CENTER)).as("earlier")
            .reset()
            .applyIf(bold.later(), CellStyler::withBoldFont)
            .applyIf(italic.later(), CellStyler::withItalicFont)
            .applyIf(underline.later(), CellStyler::withUnderline)
            .applyIf(wrap.later(), CellStyler::withWrappedText)
            .applyIf(center.later(), s -> s.withHorizontalAlignment(HorizontalAlignment.CENTER)).as("later"));

        CellStyle style = style(generator, "earlier", "later");

        assertThat(font(style).getBold()).isEqualTo(bold != SetBy.NEITHER);
        assertThat(font(style).getItalic()).isEqualTo(italic != SetBy.NEITHER);
        assertThat(font(style).getUnderline()).isEqualTo(underline != SetBy.NEITHER ? Font.U_SINGLE : Font.U_NONE);
        assertThat(style.getWrapText()).isEqualTo(wrap != SetBy.NEITHER);
        assertThat(style.getAlignment())
            .isEqualTo(center != SetBy.NEITHER ? HorizontalAlignment.CENTER : HorizontalAlignment.GENERAL);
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

    enum Format {
        DATE(CellStyler::withDateFormat, "m/d/yy"),
        DATE_TIME(CellStyler::withDateTimeFormat, "m/d/yy h:mm AM/PM"),
        INTEGER(CellStyler::withIntegerFormat, "0"),
        NUMERIC(CellStyler::withNumericFormat, "#,##0.00"),
        CURRENCY(CellStyler::withCurrencyFormat, "\"$\"#,##0_);(\"$\"#,##0)"),
        ACCOUNTING(CellStyler::withAccountingFormat,
            "_(\"$\"* #,##0.00_);_(\"$\"* (#,##0.00);_(\"$\"* \"-\"??_);_(@_)"),
        ZIP(CellStyler::withZipCodeFormat, "[<=99999]00000;00000-0000");

        final UnaryOperator<CellStyler> setter;
        final String excelFormat;

        Format(UnaryOperator<CellStyler> setter, String excelFormat) {
            this.setter = setter;
            this.excelFormat = excelFormat;
        }
    }

    @GeneratedParametersTest
    void writesEveryNumberFormatInEveryKindOfWorkbook(WorkbookType type, Format format) {
        SheetGenerator generator = WorkbookGenerator.createSheet(type);
        format.setter.apply(generator.cellStyler().reset()).as("format");

        assertThat(style(generator, "format").getDataFormatString()).isEqualTo(format.excelFormat);
    }

    // POI knows some formats by number and others by their text, so each pair may take another path.
    @GeneratedParametersTest
    void takesTheLaterOfTwoNumberFormats(Format earlier, Format later) {
        SheetGenerator generator = sheetWith(styles -> later.setter.apply(earlier.setter.apply(styles)).as("replaced"));

        assertThat(style(generator, "replaced").getDataFormatString()).isEqualTo(later.excelFormat);
        assertThat(style(generator, earlier.name(), later.name()).getDataFormatString()).isEqualTo(later.excelFormat);
    }
    @Test
    void appliesUnderlineOnItsOwn() {
        SheetGenerator generator = sheetWith(styles -> styles.withUnderline().as("underlined"));

        assertThat(font(style(generator, "underlined")).getUnderline()).isEqualTo(Font.U_SINGLE);
    }

    @Test
    void createsAStyleForEachValueOfAListOrArray() {
        SheetGenerator generator = sheetWith(styles -> styles
            .applyEach(List.of(IndexedColors.RED, IndexedColors.BLUE),
                (style, color) -> style.withBackgroundColor(color).as(color.name()))
            .applyEach(new Integer[]{8, 20}, (style, size) -> style.withFontSize(size).as("size" + size))
            .withItalicFont().as("after"));

        assertThat(style(generator, "RED").getFillForegroundColor()).isEqualTo(IndexedColors.RED.getIndex());
        assertThat(style(generator, "BLUE").getFillForegroundColor()).isEqualTo(IndexedColors.BLUE.getIndex());
        assertThat(font(style(generator, "size8")).getFontHeightInPoints()).isEqualTo((short) 8);
        assertThat(font(style(generator, "size20")).getFontHeightInPoints()).isEqualTo((short) 20);
        assertThat(font(style(generator, "after")).getItalic()).isTrue();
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
    void isNotDefinedOrChangedByMergingStyles() {
        SheetGenerator generator = sheetWith(styles -> styles
            .withBackgroundColor(IndexedColors.GREEN).as("red_bold")
            .reset().withBoldFont().as("bold")
            .reset().withBackgroundColor(IndexedColors.RED).as("red"));
        CellStyler styles = generator.cellStyler();

        styles.usingStyle("bold").mergeWith(styles.usingStyle("red"));
        styles.reset().withItalicFont().mergeWith(styles.usingStyle("bold"));
        styles.usingStyles(List.of("bold", "red"));

        CellStyle both = style(generator, "bold", "red");
        assertThat(font(both).getBold()).isTrue();
        assertThat(both.getFillForegroundColor()).isEqualTo(IndexedColors.RED.getIndex());
        assertThat(style(generator, "red_bold").getFillForegroundColor()).isEqualTo(IndexedColors.GREEN.getIndex());
        assertThat(font(style(generator, "red_bold")).getBold()).isFalse();
        assertThat(font(style(generator, "bold")).getItalic()).isFalse();
        assertThat(style(generator, "bold").getFillPattern()).isEqualTo(FillPatternType.NO_FILL);
    }

    @Test
    void canBeMadeFromAMergeOfStyles() {
        SheetGenerator generator = sheetWith(styles -> styles
            .withBoldFont().as("bold")
            .reset().withBackgroundColor(IndexedColors.RED).as("red"));
        CellStyler styles = generator.cellStyler();

        styles.usingStyle("bold").mergeWith(styles.usingStyle("red")).withItalicFont().as("merged");
        styles.usingStyles(List.of("bold", "red")).withUnderline().as("combined");
        styles.usingStyles("bold", "red").as("both");

        for (String name : List.of("merged", "combined", "both")) {
            assertThat(font(style(generator, name)).getBold()).isTrue();
            assertThat(style(generator, name).getFillForegroundColor()).isEqualTo(IndexedColors.RED.getIndex());
        }
        assertThat(font(style(generator, "merged")).getItalic()).isTrue();
        assertThat(font(style(generator, "combined")).getUnderline()).isEqualTo(Font.U_SINGLE);
        assertThat(font(style(generator, "bold")).getItalic()).isFalse();
    }

    @Test
    void isLeftAloneByChangesMadeAfterItWasSaved() {
        SheetGenerator generator = WorkbookGenerator.createSheet();
        CellStyler styler = generator.cellStyler();
        styler.withBoldFont();
        styler.as("saved");
        styler.withItalicFont();
        styler.as("changed");

        assertThat(font(style(generator, "saved")).getBold()).isTrue();
        assertThat(font(style(generator, "saved")).getItalic()).isFalse();
        assertThat(font(style(generator, "changed")).getBold()).isTrue();
        assertThat(font(style(generator, "changed")).getItalic()).isTrue();
    }

    @Test
    void canBeDefinedInSeparateStatements() {
        SheetGenerator generator = sheetWith(styles -> styles.withBackgroundColor(IndexedColors.RED).as("red"));
        CellStyler styler = generator.cellStyler();
        styler.withBoldFont();
        styler.mergeWith(styler.usingStyle("red"));
        styler.as("boldRed");
        styler.reset();
        styler.withItalicFont();
        styler.as("italic");

        assertThat(font(style(generator, "boldRed")).getBold()).isTrue();
        assertThat(style(generator, "boldRed").getFillForegroundColor()).isEqualTo(IndexedColors.RED.getIndex());
        assertThat(font(style(generator, "italic")).getItalic()).isTrue();
        assertThat(font(style(generator, "italic")).getBold()).isFalse();
        assertThat(style(generator, "italic").getFillPattern()).isEqualTo(FillPatternType.NO_FILL);
    }

    @Test
    void doesNotGetTheStylingOfAnEarlierValueOfAList() {
        SheetGenerator generator = WorkbookGenerator.createSheet();
        CellStyler styler = generator.cellStyler().withBoldFont();
        styler.applyEach(List.of(HorizontalAlignment.LEFT, HorizontalAlignment.RIGHT), (style, alignment) -> {
            if (alignment == HorizontalAlignment.LEFT) {
                style.withItalicFont();
            }
            style.withHorizontalAlignment(alignment).as(alignment.name());
        }).as("after");

        assertThat(font(style(generator, "LEFT")).getItalic()).isTrue();
        assertThat(font(style(generator, "LEFT")).getBold()).isFalse();
        assertThat(font(style(generator, "RIGHT")).getItalic()).isFalse();
        assertThat(font(style(generator, "after")).getBold()).isTrue();
        assertThat(style(generator, "after").getAlignment()).isEqualTo(HorizontalAlignment.GENERAL);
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
    void doesNotKeepAWorkbookInMemoryThatItWasAppliedToAfterwards() throws InterruptedException {
        SheetGenerator generator = sheetWith(styles -> styles.withBoldFont().as("bold"));
        generator.nextCell();
        WeakReference<Workbook> workbook = new WeakReference<>(styledAfterwards(generator));

        for (int i = 0; i < 50 && workbook.get() != null; i++) {
            System.gc();
            Thread.sleep(20);
        }

        assertThat(workbook.get()).isNull();
        Reference.reachabilityFence(generator);
    }

    private static Workbook styledAfterwards(SheetGenerator generator) {
        Workbook workbook = generator.createWorkbook();
        generator.cellStyler().applyCellStyle(convertToCell(workbook.getSheetAt(0), "A1"), "bold");
        return workbook;
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void isCreatedOnceHoweverManyCellsLookLikeIt(WorkbookType type) throws IOException {
        SheetGenerator generator = WorkbookGenerator.createSheet(type);
        generator.cellStyler().reset().withBoldFont().as("bold");
        int before = numberOfStyles(generator);
        generator.nextCell().usingStyle("bold");
        generator.nextCell().usingStyles("bold", "bold");
        generator.nextCell().withBoldFont();
        generator.nextCell().withBoldFont().withNoBackgroundColor();
        generator.nextCell().withBoldFont().withBackgroundColor(IndexedColors.RED).withNoBackgroundColor();

        try (Workbook workbook = generator.createWorkbook()) {
            Row row = workbook.getSheetAt(0).getRow(0);
            assertThat(workbook.getNumCellStyles()).isEqualTo(before + 1);
            assertThat(row).allSatisfy(cell ->
                assertThat(cell.getCellStyle().getIndex()).isEqualTo(row.getCell(0).getCellStyle().getIndex()));

            // The same style again, on a workbook that was created earlier.
            generator.cellStyler().applyCellStyle(row.createCell(9), "bold");
            generator.cellStyler().applyCellStyle(row.createCell(10), "bold");
            assertThat(workbook.getNumCellStyles()).isEqualTo(before + 1);
        }
    }

    private static int numberOfStyles(SheetGenerator generator) throws IOException {
        try (Workbook workbook = generator.createWorkbook()) {
            return workbook.getNumCellStyles();
        }
    }

    @GeneratedParametersTest
    void needsOnlyOneFontPropertyToChangeTheFont(boolean size) {
        SheetGenerator generator = sheetWith(styles -> (size ? styles.withFontSize(20)
            : styles.withFontColor(IndexedColors.RED)).as("font"));

        Font font = font(style(generator, "font"));
        assertThat(font.getFontHeightInPoints()).isEqualTo((short) (size ? 20 : 11));
        assertThat(font.getColor() == IndexedColors.RED.getIndex()).isEqualTo(!size);
    }

    @Test
    void losesItsBackgroundOnTheSameStyler() {
        SheetGenerator generator = sheetWith(styles -> styles
            .withBackgroundColor(IndexedColors.RED).withNoBackgroundColor().as("cleared")
            .reset().withNoBackgroundColor().withBackgroundColor(IndexedColors.BLUE).as("colored")
            .reset().withBackgroundColor(IndexedColors.GREEN).as("green"));

        assertThat(style(generator, "cleared").getFillPattern()).isEqualTo(FillPatternType.NO_FILL);
        assertThat(style(generator, "green", "cleared").getFillPattern()).isEqualTo(FillPatternType.NO_FILL);
        assertThat(style(generator, "green", "colored").getFillForegroundColor())
            .isEqualTo(IndexedColors.BLUE.getIndex());
    }

    @Test
    void hasNothingFromAStyleOfAnEarlierStyler() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook()
            .generateStyles(styles -> styles.withBackgroundColor(IndexedColors.RED).as("red"))
            .generateStyles(styles -> styles.withBoldFont().as("bold"));
        workbook.cellStyler().withItalicFont();
        workbook.cellStyler().withUnderline().as("underlined");
        SheetGenerator generator = workbook.sheet();

        assertThat(style(generator, "bold").getFillPattern()).isEqualTo(FillPatternType.NO_FILL);
        assertThat(font(style(generator, "bold")).getBold()).isTrue();
        assertThat(font(style(generator, "underlined")).getItalic()).isFalse();
        assertThat(font(style(generator, "underlined")).getBold()).isFalse();
    }

    @Test
    void addsUpWithinOneStyler() {
        SheetGenerator generator = WorkbookGenerator.createSheet();
        generator.workbook().generateStyles(styles -> {
            styles.withBoldFont();
            styles.withItalicFont();
            styles.as("both");
        });

        assertThat(font(style(generator, "both")).getBold()).isTrue();
        assertThat(font(style(generator, "both")).getItalic()).isTrue();
    }

    @Test
    void replacesAnEarlierStyleWithTheSameName() {
        SheetGenerator generator = sheetWith(styles -> styles
            .withBoldFont().as("style").withItalicFont().as("style"));
        assertThat(font(style(generator, "style")).getItalic()).isTrue();

        generator.cellStyler().reset().withUnderline().as("style");
        assertThat(font(style(generator, "style")).getBold()).isFalse();
    }

    @GeneratedParametersTest
    void mustExistWhenTheWorkbookIsCreated(WorkbookType type, boolean merged) {
        SheetGenerator generator = WorkbookGenerator.createSheet(type, "Report");
        generator.nextCell().usingStyle(BuiltInStyles.BOLD);
        CellGenerator cell = generator.cell("B3").usingStyles(BuiltInStyles.BOLD, "missing");
        if (merged) {
            cell.mergeWithNextXCells(1);
        }

        assertThatIllegalArgumentException().isThrownBy(generator::createWorkbook)
            .withMessageContaining("'missing'").withMessageContaining("B3").withMessageContaining("'Report'");
        generator.cellStyler().reset().withBoldFont().as("missing");
        assertThat(generator.createWorkbook()).isNotNull();
    }

    @Test
    void mustExistWhenAnotherStyleIsMadeFromIt() {
        SheetGenerator generator = WorkbookGenerator.createSheet("Report");
        CellStyler styler = generator.cellStyler();

        assertThatIllegalArgumentException().isThrownBy(() -> styler.usingStyle("missing")).withMessageContaining("'missing'");
        assertThatIllegalArgumentException().isThrownBy(() -> styler.usingStyles(List.of("BOLD", "missing")))
            .withMessageContaining("'missing'");
        assertThatIllegalArgumentException().isThrownBy(() -> generator.cell("B3").usingStyle("missing").as("other"))
            .withMessageContaining("'missing'").withMessageContaining("B3").withMessageContaining("'Report'");
    }

    @Test
    void doesNotPutItsBordersOnMergedCellsWithoutBorders() {
        SheetGenerator generator = sheetWith(styles -> styles
            .withBackgroundColor(IndexedColors.RED).as("red")
            .withAllBorders(BorderStyle.THIN, IndexedColors.BLACK).as("bordered"));
        generator.row(0).nextCell().usingStyle("bordered").mergeWithNextXCells(1);
        generator.row(1).nextCell().usingStyle("red").mergeWithNextXCells(1);
        generator.row(2).nextCell().usingStyle("bordered");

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
