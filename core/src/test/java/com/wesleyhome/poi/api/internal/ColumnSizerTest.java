package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.Link;
import com.wesleyhome.poi.api.SheetGenerator;
import com.wesleyhome.poi.api.TableStyle;
import com.wesleyhome.poi.api.TableTotals;
import com.wesleyhome.poi.api.WorkbookGenerator;
import com.wesleyhome.poi.api.WorkbookType;
import com.wesleyhome.poi.api.internal.ColumnSizer.TextWidths;
import com.wesleyhome.poi.api.TotalsRowFunction;
import com.wesleyhome.test.jupiter.annotations.GeneratedParametersTest;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.helpers.ColumnHelper;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.EnumSource;

import java.awt.Font;
import java.lang.reflect.Proxy;
import java.time.LocalDate;
import java.util.List;
import java.util.Set;
import java.util.function.Consumer;

import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatCode;
import static org.assertj.core.api.Assertions.within;

/** Columns are as wide as POI makes them, which measures every cell. */
class ColumnSizerTest {

    /** Columns whose widest cell is not the one with the longest text, or whose text is not the value. */
    enum Column {
        WIDE_LETTERS(sheet -> texts(sheet, "WWWWWWWWWW", "iiiiiiiiiiiiiiiiiiii", "llllllllllllllllllll")),
        EQUALLY_LONG_TEXTS(sheet -> texts(sheet, "illicit", "MAMMOTH", "limited")),
        LINES(sheet -> texts(sheet, "a line\nand a much longer second line\nend", "a text that is a bit longer than each")),
        ONLY_LINE_BREAKS(sheet -> texts(sheet, "\n\n", "a")),
        /** POI writes the code of a character for these, and measures the character. */
        ESCAPED_CHARACTERS(sheet -> texts(sheet, "_x0041__x0041__x0041__x0041_", "customer name")),
        TRAILING_SPACES(sheet -> texts(sheet, "text                    ", "a longer text")),
        LARGE_FONT(sheet -> {
            texts(sheet, "the longest text in this column");
            sheet.nextRow().nextCell().havingValue("large letters").withFontSize(40);
        }),
        BOLD(sheet -> {
            texts(sheet, "the text of this column");
            sheet.nextRow().nextCell().havingValue("the text of this column").withBoldFont();
        }),
        ITALIC(sheet -> {
            texts(sheet, "short");
            sheet.nextRow().nextCell().havingValue("the text of this column").withItalicFont();
        }),
        NUMBERS(sheet -> {
            sheet.nextRow().nextCell().havingValue(1.0 / 3).withIntegerFormat();
            sheet.nextRow().nextCell().havingValue(123456789).withAccountingFormat();
            sheet.nextRow().nextCell().havingValue(-0.0000123).withScientificFormat();
            sheet.nextRow().nextCell().havingValue(-9876543).withAccountingFormat();
        }),
        DATES(sheet -> {
            for (int month = 1; month <= 12; month++) {
                sheet.nextRow().nextCell().havingValue(LocalDate.of(2026, month, 25).atTime(month, 30)).withDateTimeFormat();
            }
        }),
        BOOLEANS(sheet -> {
            sheet.nextRow().nextCell().havingValue(true);
            sheet.nextRow().nextCell().havingValue(false);
        }),
        /** POI writes these as errors, which it does not measure. */
        NOT_A_NUMBER(sheet -> {
            texts(sheet, "text");
            for (double value : new double[]{Double.NaN, Double.POSITIVE_INFINITY, Double.NEGATIVE_INFINITY}) {
                sheet.nextRow().nextCell().havingValue(value);
            }
        }),
        ONLY_NOT_A_NUMBER(sheet -> sheet.nextRow().nextCell().havingValue(Double.NaN)),
        LINKS(sheet -> sheet.nextRow().nextCell().havingValue(new Link("https://example.com", "the text of a link"))),
        TOTAL(sheet -> {
            texts(sheet, "a");
            sheet.row().cell(0).startTable();
            for (int i = 0; i < 20; i++) {
                sheet.nextRow().nextCell().havingValue(99_999_999).withAccountingFormat();
            }
            sheet.endTable(TableStyle.TABLE_STYLE_MEDIUM_2, TableTotals.of(List.of(TotalsRowFunction.SUM)));
        }),
        COMBINING_CHARACTERS(sheet -> texts(sheet, "e\u0301".repeat(20), "x".repeat(21))),
        JOINED_LETTERS(sheet -> texts(sheet, "\u0644\u0627".repeat(12), "x".repeat(12))),
        CHINESE(sheet -> texts(sheet, "\u6f22\u5b57".repeat(6), "x".repeat(16))),
        EMOJI(sheet -> texts(sheet, "\ud83d\ude00".repeat(8), "x".repeat(10))),
        HEART(sheet -> texts(sheet, "VERDICT", "Wonderful", "\u2764\uFE0F".repeat(6), "\u2764\uFE0F".repeat(3))),
        SOFT_HYPHEN(sheet -> texts(sheet, "co\u00ADop\u00ADer\u00ADa\u00ADtion", "cooperations")),
        MONGOLIAN_SELECTOR(sheet -> texts(sheet, "a\u180B\u180Cb".repeat(4), "x".repeat(10))),
        MERGED_HEARTS(sheet -> {
            texts(sheet, "short");
            sheet.nextRow().nextCell().havingValue("\u2764\uFE0F".repeat(60)).mergeWithNextXCells(2);
        }),
        MERGED(sheet -> {
            texts(sheet, "short");
            sheet.nextRow().nextCell().havingValue("0".repeat(90)).withBoldFont().mergeWithNextXCells(2);
        }),
        BELOW_MERGED(sheet -> {
            texts(sheet, "short");
            sheet.nextRow().nextCell().havingValue("0".repeat(30)).mergeWithNextXCells(1);
            sheet.row().cell(1).havingValue("0".repeat(90));
            sheet.row(5).cell(1).havingValue("0".repeat(40));
        });

        private final Consumer<SheetGenerator> cells;

        Column(Consumer<SheetGenerator> cells) {
            this.cells = cells;
        }

        private static void texts(SheetGenerator sheet, String... texts) {
            for (String text : texts) {
                sheet.nextRow().nextCell().havingValue(text);
            }
        }
    }

    @GeneratedParametersTest
    void makesAColumnAsWideAsItsWidestCell(Column column, WorkbookType type) {
        SheetGenerator generator = WorkbookGenerator.createSheet(type).autosize(0, 1, 2);
        column.cells.accept(generator);
        Sheet sheet = saveAndReopen(generator.createWorkbook()).getSheetAt(0);

        for (int columnNum = 0; columnNum < 3; columnNum++) {
            int width = sheet.getColumnWidth(columnNum);
            sheet.setColumnWidth(columnNum, sheet.getDefaultColumnWidth() * 256);
            sheet.autoSizeColumn(columnNum, true);
            // The formats round widths differently.
            assertThat(width).as("column %d", columnNum).isCloseTo(sheet.getColumnWidth(columnNum) * 11 / 10 + 512, within(2));
        }
    }

    /** A streamed sheet keeps only its last 100 rows. */
    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void measuresRowsThatWereAlreadyStreamed(WorkbookType type) {
        SheetGenerator generator = WorkbookGenerator.createSheet(type).autosize(0);
        generator.nextCell().havingValue("0".repeat(50));
        for (int i = 0; i < 300; i++) {
            generator.nextRow().nextCell().havingValue(i);
        }

        assertThat(saveAndReopen(generator.createWorkbook()).getSheetAt(0).getColumnWidth(0)).isBetween(50 * 256, 60 * 256);
    }

    /** Its result is only known to Excel, which shows ### if it does not fit. */
    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void leavesRoomForTheResultOfAFormula(WorkbookType type) {
        SheetGenerator generator = WorkbookGenerator.createSheet(type).autosize(0, 1);
        generator.nextCell().withFormula("1000*1000").withAccountingFormat();
        generator.nextCell().havingValue(1);
        generator.nextRow().nextCell().havingValue("a");

        Sheet sheet = saveAndReopen(generator.createWorkbook()).getSheetAt(0);

        assertThat(sheet.getColumnWidth(0)).isBetween(15 * 256, 16 * 256);
        assertThat(sheet.getColumnWidth(1)).isLessThan(5 * 256);
    }

    /** As POI does for the columns that it sizes, but not for those without any contents. */
    @Test
    void marksSizedColumnsInTheFile() {
        SheetGenerator generator = WorkbookGenerator.createSheet().autosize(0, 2);
        generator.nextCell().havingValue("sized");
        generator.nextCell().havingValue("not sized").cellWidth(20);
        ColumnHelper columns = ((XSSFSheet) saveAndReopen(generator.createWorkbook()).getSheetAt(0)).getColumnHelper();

        assertThat(columns.getColumn(0, false).getBestFit()).isTrue();
        assertThat(columns.getColumn(1, false).getBestFit()).isFalse();
        assertThat(columns.getColumn(2, false).getBestFit()).isFalse();
    }

    /** Loading the fonts takes time, and fails on some systems without any. */
    @Test
    void doesNotNeedFontsIfThereIsNothingToSize() {
        Sheet withoutFonts = (Sheet) Proxy.newProxyInstance(Sheet.class.getClassLoader(), new Class<?>[]{Sheet.class}, (proxy, method, arguments) -> {
            throw new AssertionError(method + " was called");
        });

        assertThatCode(() -> new ColumnSizer(Set.of()).apply(withoutFonts)).doesNotThrowAnyException();
    }

    @Test
    void addsUpOnlyCharactersThatStandAlone() {
        TextWidths widths = new TextWidths(new Font(Font.DIALOG, Font.PLAIN, 10));

        assertThat(widths.of("\u007E\u00A0\u02AF\u0370\u03D2\u03D4\u0482\u2010\u2012\u2027\u20A0\u20BF\u3041\u3096\u30A0\u30FF\u4E00\u9FFF\uAC00\uD7A3")).isFinite().isPositive();
        assertThat("\u001F\u007F\u009F\u00AD\u02B0\u02DA\u02DE\u02E5\u02E9\u0300\u036F\u03D3\u0483\u200F\u2011\u2028\u209F\u20C0\u3040\u3097\u309F\u3100\u4DFF\uA000\uABFF\uD7A4".chars())
            .allSatisfy(character -> assertThat(widths.of("a" + Character.toString(character))).isNaN());
    }

    @Test
    void ranksTextsByLengthOnASystemWithoutFonts() {
        TextWidths widths = new TextWidths(null);

        assertThat(widths.of("ab\nabcd\nabc")).isEqualTo(4);
        assertThat(widths.of("")).isZero();
    }

    @Test
    void addsUpTheWidthsOfCharacters() {
        TextWidths widths = new TextWidths(new Font(Font.DIALOG, Font.PLAIN, 10));

        assertThat(widths.of("aa")).isEqualTo(2 * widths.of("a"));
        assertThat(widths.of("W")).isGreaterThan(widths.of("i"));
    }
}
