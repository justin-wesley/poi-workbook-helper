package com.wesleyhome.poi.api;

import com.wesleyhome.test.jupiter.annotations.GeneratedParametersTest;
import com.wesleyhome.test.jupiter.annotations.ValuesFrom;
import com.wesleyhome.test.jupiter.annotations.number.IntSource;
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
import org.junit.jupiter.params.provider.ValueSource;

import java.lang.reflect.Method;
import java.util.Comparator;
import java.util.List;
import java.util.Map;
import java.util.stream.Stream;

import static com.wesleyhome.poi.api.CellNameHelper.convertToCell;
import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;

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
        generator.nextCell().withBoldFont();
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
    void turnsOffItalicAndUnderlineOfTheNamedStyle() {
        generator.cellStyler().withItalicFont().withUnderline().as("fancy");
        generator.nextCell().usingStyle("fancy").notItalic();
        generator.nextCell().usingStyle("fancy").notUnderlined();
        Sheet sheet = build(generator);

        assertThat(font(sheet, "A1").getItalic()).isFalse();
        assertThat(font(sheet, "A1").getUnderline()).isEqualTo(Font.U_SINGLE);
        assertThat(font(sheet, "B1").getItalic()).isTrue();
        assertThat(font(sheet, "B1").getUnderline()).isEqualTo(Font.U_NONE);
    }

    @Test
    void canBeRemovedFromACellThatKeepsItsNamedStyle() {
        CellGenerator cell = generator.nextCell().usingStyle("note").withFontColor(IndexedColors.RED).withDateFormat();

        assertThat(cell.withoutOwnStyling()).isSameAs(cell);
        generator.nextCell().usingStyle("note");
        generator.nextCell().usingStyle("note").withBoldFont().withoutOwnStyling().withItalicFont();
        Sheet sheet = build(generator);

        assertThat(style(sheet, "A1").getIndex()).isEqualTo(style(sheet, "B1").getIndex());
        assertThat(font(sheet, "C1").getItalic()).isTrue();
        assertThat(style(sheet, "C1").getFillForegroundColor()).isEqualTo(IndexedColors.YELLOW.getIndex());
    }

    @GeneratedParametersTest
    void refusesFontSizesThatExcelCannotOpen(@IntSource(values = {-1, 0, 410}) int size, boolean cell) {
        Styleable<?> target = cell ? generator.nextCell() : generator.cellStyler();

        assertThatIllegalArgumentException().isThrownBy(() -> target.withFontSize(size)).withMessageContaining(" " + size)
            .withMessageContaining("1 to 409");
    }

    @ParameterizedTest
    @ValueSource(ints = {1, 409})
    void takesTheSmallestAndTheLargestFontSize(int size) {
        generator.nextCell().withFontSize(size);

        assertThat(font(build(generator), "A1").getFontHeightInPoints()).isEqualTo((short) size);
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
    void canBeChained() {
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
    void canGoOnAfterItWasSaved() {
        generator.nextCell().withBackgroundColor(IndexedColors.RED).as("alert").withBoldFont();
        generator.nextCell().usingStyle("alert");
        Sheet sheet = build(generator);

        assertThat(font(sheet, "A1").getBold()).isTrue();
        assertThat(style(sheet, "B1").getFillForegroundColor()).isEqualTo(IndexedColors.RED.getIndex());
        assertThat(font(sheet, "B1").getBold()).isFalse();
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

    static List<Method> stylingMethods() {
        return Stream.of(Styleable.class.getMethods()).sorted(Comparator.comparing(Method::getName)).toList();
    }

    /** Calls the method with arguments that show. */
    private static Object callOn(Object target, Method method) throws ReflectiveOperationException {
        Map<Class<?>, Object> arguments = Map.of(IndexedColors.class, IndexedColors.RED, RgbColor.class, RgbColor.of(0x1F4E79), BorderStyle.class, BorderStyle.THIN,
            HorizontalAlignment.class, HorizontalAlignment.CENTER, int.class, 20, String.class, "0.0 \"kg\"");
        return method.invoke(target, Stream.of(method.getParameterTypes()).map(arguments::get).toArray());
    }

    @GeneratedParametersTest
    void looksTheSameAsANamedStyleAndGoesOnWithTheCell(@ValuesFrom("stylingMethods") Method method, boolean onTopOfAStyle)
        throws ReflectiveOperationException {
        List<String> base = onTopOfAStyle ? List.of("note") : List.of();
        ((CellStyler) callOn(generator.cellStyler().usingStyles(base), method)).as("named");
        CellGenerator cell = generator.nextCell().usingStyles(base);

        assertThat(callOn(cell, method)).isSameAs(cell);
        generator.cell("B1").usingStyle("named");
        Sheet sheet = build(generator);

        assertThat(style(sheet, "A1").getIndex()).isEqualTo(style(sheet, "B1").getIndex());
    }

    @Test
    void isFollowedByAValueOrTheNextCell() {
        generator.nextCell().withFontColor(IndexedColors.RED).withFontSize(20).havingValue("first")
            .nextCell().withAllBorders(BorderStyle.THIN, IndexedColors.RED).withItalicFont().havingValue("second")
            .nextRow().nextCell().withBoldFont().havingValue("third");
        Sheet sheet = build(generator);

        assertThat(convertToCell(sheet, "A1").getStringCellValue()).isEqualTo("first");
        assertThat(font(sheet, "A1").getColor()).isEqualTo(IndexedColors.RED.getIndex());
        assertThat(font(sheet, "A1").getFontHeightInPoints()).isEqualTo((short) 20);
        assertThat(convertToCell(sheet, "B1").getStringCellValue()).isEqualTo("second");
        assertThat(font(sheet, "B1").getItalic()).isTrue();
        assertThat(font(sheet, "A2").getBold()).isTrue();
    }

    @Test
    void followsABuiltInFormatThatTheWorkbookDefinesAnew() {
        generator.cellStyler().reset().withItalicFont().as("DATE");
        generator.nextCell().withDateFormat();

        assertThat(font(build(generator), "A1").getItalic()).isTrue();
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
