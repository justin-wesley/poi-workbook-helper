package com.wesleyhome.poi.api;

import com.wesleyhome.test.jupiter.annotations.GeneratedParametersTest;
import com.wesleyhome.test.jupiter.annotations.ValuesFrom;
import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Sheet;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.EnumSource;

import java.util.List;
import java.util.function.Function;

import static com.wesleyhome.poi.api.CellNameHelper.convertToCell;
import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;

/** Styling set on a cell itself rather than through a named style. */
class InlineCellStyleTest {

    private final SheetGenerator generator = WorkbookGenerator.createNewWorkbook()
        .generateStyles(styles -> styles
            .reset().withBackgroundColor(IndexedColors.YELLOW).withBoldFont().withWrappedText().as("note"))
        .sheet();

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void appliesToThatCellOnly(WorkbookType type) {
        SheetGenerator generator = WorkbookGenerator.createSheet(type);
        generator.nextCell().havingValue("red").withBackgroundColor(IndexedColors.RED);
        generator.nextCell().havingValue("plain");
        Sheet sheet = build(generator);

        assertThat(style(sheet, "A1").getFillForegroundColor()).isEqualTo(IndexedColors.RED.getIndex());
        assertThat(style(sheet, "B1").getFillPattern()).isEqualTo(FillPatternType.NO_FILL);
    }

    @Test
    void appliesFontAndAlignment() {
        generator.nextCell().withFontColor(IndexedColors.GREEN);
        generator.nextCell().isBold();
        generator.nextCell().withHorizontalAlignment(HorizontalAlignment.RIGHT);
        Sheet sheet = build(generator);

        assertThat(font(sheet, "A1").getColor()).isEqualTo(IndexedColors.GREEN.getIndex());
        assertThat(font(sheet, "A1").getBold()).isFalse();
        assertThat(font(sheet, "B1").getBold()).isTrue();
        assertThat(style(sheet, "C1").getAlignment()).isEqualTo(HorizontalAlignment.RIGHT);
    }

    @Test
    void addsToTheNamedStyleWithoutChangingIt() {
        generator.nextCell().usingStyle("note").withFontColor(IndexedColors.RED);
        generator.nextCell().usingStyle("note");
        Sheet sheet = build(generator);

        assertThat(style(sheet, "A1").getFillForegroundColor()).isEqualTo(IndexedColors.YELLOW.getIndex());
        assertThat(font(sheet, "A1").getBold()).isTrue();
        assertThat(font(sheet, "A1").getColor()).isEqualTo(IndexedColors.RED.getIndex());
        assertThat(font(sheet, "B1").getBold()).isTrue();
        assertThat(font(sheet, "B1").getColor()).isNotEqualTo(IndexedColors.RED.getIndex());
    }

    @Test
    void turnsOffWhatTheNamedStyleTurnsOn() {
        generator.nextCell().usingStyle("note").notBold();
        generator.nextCell().usingStyle("note").withoutWrappedText();
        generator.nextCell().usingStyle("note").withNoBackgroundColor();
        Sheet sheet = build(generator);

        assertThat(font(sheet, "A1").getBold()).isFalse();
        assertThat(style(sheet, "A1").getWrapText()).isTrue();
        assertThat(style(sheet, "B1").getWrapText()).isFalse();
        assertThat(font(sheet, "B1").getBold()).isTrue();
        assertThat(style(sheet, "C1").getFillPattern()).isEqualTo(FillPatternType.NO_FILL);
        assertThat(font(sheet, "C1").getBold()).isTrue();
    }

    @Test
    void winsOverANamedStyleSetAfterwards() {
        generator.nextCell().withoutWrappedText().usingStyle("note");
        Sheet sheet = build(generator);

        assertThat(style(sheet, "A1").getWrapText()).isFalse();
        assertThat(style(sheet, "A1").getFillForegroundColor()).isEqualTo(IndexedColors.YELLOW.getIndex());
    }

    @Test
    void keepsTheNamedStyleWhenAFormatIsAdded() {
        generator.nextCell().havingValue(5).usingStyle("note").withCurrencyFormat();
        Sheet sheet = build(generator);

        assertThat(style(sheet, "A1").getDataFormatString()).contains("$");
        assertThat(style(sheet, "A1").getFillForegroundColor()).isEqualTo(IndexedColors.YELLOW.getIndex());
    }

    @Test
    void usesTheLastOfSeveralSettings() {
        generator.nextCell().withCurrencyFormat().withIntegerFormat();
        generator.nextCell().withoutWrappedText().withWrappedText();
        Sheet sheet = build(generator);

        assertThat(style(sheet, "A1").getDataFormatString()).isEqualTo("0");
        assertThat(style(sheet, "B1").getWrapText()).isTrue();
    }

    @Test
    void continuesOnTheReturnedStyler() {
        generator.nextCell().withBackgroundColor(IndexedColors.RED).withBoldFont().withFontSize(20);
        generator.nextCell().usingStyle("note").withFontColor(IndexedColors.RED).withItalicFont();
        Sheet sheet = build(generator);

        assertThat(style(sheet, "A1").getFillForegroundColor()).isEqualTo(IndexedColors.RED.getIndex());
        assertThat(font(sheet, "A1").getBold()).isTrue();
        assertThat(font(sheet, "A1").getFontHeightInPoints()).isEqualTo((short) 20);
        assertThat(font(sheet, "B1").getItalic()).isTrue();
        assertThat(font(sheet, "B1").getBold()).isTrue();
    }

    @Test
    void choosesNamedStylesOnTheReturnedStyler() {
        CellStyler styler = generator.nextCell().withFontColor(IndexedColors.RED);
        styler.usingStyle("note").withItalicFont();
        styler = generator.nextCell().withFontColor(IndexedColors.RED);
        styler.usingStyles(List.of("note", "CURRENCY")).withItalicFont();
        Sheet sheet = build(generator);

        for (String cell : List.of("A1", "B1")) {
            assertThat(style(sheet, cell).getFillForegroundColor()).isEqualTo(IndexedColors.YELLOW.getIndex());
            assertThat(font(sheet, cell).getColor()).isEqualTo(IndexedColors.RED.getIndex());
            assertThat(font(sheet, cell).getItalic()).isTrue();
        }
        assertThat(style(sheet, "B1").getDataFormatString()).contains("$");
    }

    @Test
    void mergesANamedStyleIntoTheCellWithoutChangingTheStyle() {
        generator.nextCell().withFontColor(IndexedColors.RED).mergeWith(generator.cellStyler().usingStyle("note"));
        generator.nextCell().usingStyle("note");
        Sheet sheet = build(generator);

        assertThat(font(sheet, "A1").getColor()).isEqualTo(IndexedColors.RED.getIndex());
        assertThat(font(sheet, "A1").getBold()).isTrue();
        assertThat(font(sheet, "B1").getColor()).isNotEqualTo(IndexedColors.RED.getIndex());
    }

    @Test
    void reachesTheCellAfterTheStylerWasFrozenOrSaved() {
        generator.nextCell().withBackgroundColor(IndexedColors.RED).immutable().withBoldFont();
        generator.nextCell().withBackgroundColor(IndexedColors.RED).as("alert").withBoldFont();
        generator.nextCell().usingStyle("alert");
        Sheet sheet = build(generator);

        assertThat(font(sheet, "A1").getBold()).isTrue();
        assertThat(style(sheet, "A1").getFillForegroundColor()).isEqualTo(IndexedColors.RED.getIndex());
        assertThat(font(sheet, "B1").getBold()).isTrue();
        assertThat(style(sheet, "C1").getFillForegroundColor()).isEqualTo(IndexedColors.RED.getIndex());
        assertThat(font(sheet, "C1").getBold()).isFalse();
    }

    @Test
    void savesTheWholeLookOfTheCellUnderAName() {
        CellGenerator cell = generator.nextCell().usingStyle("note");
        cell.withFontColor(IndexedColors.RED);
        assertThat(cell.as("warning")).isSameAs(cell);
        generator.nextCell().usingStyle("warning");
        Sheet sheet = build(generator);

        for (String name : List.of("A1", "B1")) {
            assertThat(style(sheet, name).getFillForegroundColor()).isEqualTo(IndexedColors.YELLOW.getIndex());
            assertThat(font(sheet, name).getColor()).isEqualTo(IndexedColors.RED.getIndex());
        }
    }

    @Test
    void isSavedUnderExactlyTheGivenName() {
        CellGenerator cell = generator.nextCell().usingStyle("note");
        cell.withFontColor(IndexedColors.RED).as("first").withItalicFont().as("second");
        cell.as("third");
        for (String name : List.of("first", "second", "third")) {
            generator.nextCell().usingStyle(name);
        }
        Sheet sheet = build(generator);

        for (String name : List.of("B1", "C1", "D1")) {
            assertThat(style(sheet, name).getFillForegroundColor()).isEqualTo(IndexedColors.YELLOW.getIndex());
            assertThat(font(sheet, name).getColor()).isEqualTo(IndexedColors.RED.getIndex());
        }
        assertThat(font(sheet, "B1").getItalic()).isFalse();
        assertThat(font(sheet, "C1").getItalic()).isTrue();
        assertThat(font(sheet, "D1").getItalic()).isTrue();
    }

    @Test
    void namesTheStyleItWasSavedAsOrTheOneItUses() {
        CellGenerator cell = generator.nextCell();
        assertThat(cell.isBold().name()).isEqualTo(cell.workbook().cellStyler().reset().name());
        assertThat(cell.usingStyle("note").isBold().name()).isEqualTo("note");
        assertThat(cell.isBold().as("saved").name()).isEqualTo("saved");
    }

    @Test
    void isClearedByResetWhichKeepsTheNamedStyle() {
        CellStyler styler = generator.nextCell().usingStyle("note").withFontColor(IndexedColors.RED);

        styler.reset().withItalicFont();

        Sheet sheet = build(generator);
        assertThat(style(sheet, "A1").getFillForegroundColor()).isEqualTo(IndexedColors.YELLOW.getIndex());
        assertThat(font(sheet, "A1").getColor()).isNotEqualTo(IndexedColors.RED.getIndex());
        assertThat(font(sheet, "A1").getItalic()).isTrue();
    }

    @Test
    void appliesEachToTheCellSoThatTheLastOneStays() {
        generator.nextCell().usingStyle("note").isBold().applyEach(List.of(IndexedColors.RED, IndexedColors.BLUE),
            (style, color) -> style.withFontColor(color).as(color.name()));
        generator.nextCell().usingStyle("RED");
        Sheet sheet = build(generator);

        assertThat(font(sheet, "A1").getColor()).isEqualTo(IndexedColors.BLUE.getIndex());
        assertThat(font(sheet, "B1").getColor()).isEqualTo(IndexedColors.RED.getIndex());
        assertThat(style(sheet, "B1").getFillForegroundColor()).isEqualTo(IndexedColors.YELLOW.getIndex());
    }

    @Test
    void doesNotChangeWithAStylerThatWasMergedIntoIt() {
        CellStyler loose = generator.cellStyler().reset().withFontColor(IndexedColors.RED);
        generator.nextCell().isBold().reset().mergeWith(loose);
        loose.withItalicFont();
        Sheet sheet = build(generator);

        assertThat(font(sheet, "A1").getColor()).isEqualTo(IndexedColors.RED.getIndex());
        assertThat(font(sheet, "A1").getItalic()).isFalse();
    }

    record Change(String name, Function<CellGenerator, CellStyler> change) {
        @Override
        public String toString() {
            return name;
        }
    }

    static List<Change> changes() {
        return List.of(
            new Change("alignment", cell -> cell.withHorizontalAlignment(HorizontalAlignment.LEFT)),
            new Change("top border", cell -> cell.withTopBorder(BorderStyle.THIN, IndexedColors.RED)),
            new Change("bottom border", cell -> cell.withBottomBorder(BorderStyle.THIN, IndexedColors.RED)),
            new Change("left border", cell -> cell.withLeftBorder(BorderStyle.THIN, IndexedColors.RED)),
            new Change("right border", cell -> cell.withRightBorder(BorderStyle.THIN, IndexedColors.RED)),
            new Change("all borders", cell -> cell.withAllBorders(BorderStyle.THIN, IndexedColors.RED)),
            new Change("background", cell -> cell.withBackgroundColor(IndexedColors.RED)),
            new Change("font color", cell -> cell.withFontColor(IndexedColors.RED)),
            new Change("bold", CellGenerator::isBold),
            new Change("not bold", CellGenerator::notBold),
            new Change("merge", cell -> cell.isBold().mergeWith(cell.cellStyler().usingStyle("DATE"))),
            new Change("reset", cell -> cell.isBold().reset()));
    }

    @GeneratedParametersTest
    void canBeContinuedAfterEveryChange(@ValuesFrom("changes") Change change) {
        change.change().apply(generator.nextCell()).withItalicFont();

        assertThat(font(build(generator), "A1").getItalic()).isTrue();
    }

    @Test
    void goesOnWithTheCellAfterChangesThatReturnIt() {
        CellGenerator cell = generator.nextCell();

        assertThat(cell.withNoBackgroundColor()).isSameAs(cell);
        assertThat(cell.withWrappedText()).isSameAs(cell);
        assertThat(cell.withoutWrappedText()).isSameAs(cell);
    }

    @Test
    void ignoresAStyleThatIsNamedLikeTheCellsAddress() {
        generator.cellStyler().reset().withBackgroundColor(IndexedColors.RED).as("A1");
        generator.nextCell().havingValue("plain");

        assertThat(style(build(generator), "A1").getFillPattern()).isEqualTo(FillPatternType.NO_FILL);
    }

    @Test
    void appliesToMergedCells() {
        CellGenerator cell = generator.nextCell().havingValue("wide").mergeWithNextXCells(2);
        cell.withAllBorders(BorderStyle.THIN, IndexedColors.RED).withBackgroundColor(IndexedColors.YELLOW);
        Sheet sheet = build(generator);

        assertThat(style(sheet, "A1").getFillForegroundColor()).isEqualTo(IndexedColors.YELLOW.getIndex());
        assertThat(style(sheet, "A1").getBorderLeft()).isEqualTo(BorderStyle.THIN);
        assertThat(style(sheet, "B1").getBorderTop()).isEqualTo(BorderStyle.THIN);
        assertThat(style(sheet, "C1").getBorderRight()).isEqualTo(BorderStyle.THIN);
        assertThat(style(sheet, "C1").getRightBorderColor()).isEqualTo(IndexedColors.RED.getIndex());
    }

    private static Sheet build(SheetGenerator generator) {
        return saveAndReopen(generator.createWorkbook()).getSheetAt(0);
    }

    private static CellStyle style(Sheet sheet, String cell) {
        return convertToCell(sheet, cell).getCellStyle();
    }

    private static Font font(Sheet sheet, String cell) {
        return sheet.getWorkbook().getFontAt(style(sheet, cell).getFontIndex());
    }
}
