package com.wesleyhome.poi.api;

import com.wesleyhome.test.jupiter.annotations.GeneratedParametersTest;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Sheet;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.EnumSource;

import java.time.LocalDate;
import java.util.List;
import java.util.Locale;

import static com.wesleyhome.poi.api.CellNameHelper.convertToCell;
import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;
import static org.assertj.core.api.Assertions.assertThatNullPointerException;

class NumberFormatTest {

    private static final String KG = "#,##0.00 \"kg\"";
    private static final LocalDate DATE = LocalDate.of(2026, 1, 5);

    private final SheetGenerator generator = WorkbookGenerator.createSheet();

    private static CellStyle style(Sheet sheet, String reference) {
        return convertToCell(sheet, reference).getCellStyle();
    }

    private static String format(Sheet sheet, String reference) {
        return style(sheet, reference).getDataFormatString();
    }

    private static String text(Sheet sheet, String reference) {
        return new DataFormatter(Locale.US).formatCellValue(convertToCell(sheet, reference));
    }

    private Sheet build() {
        return saveAndReopen(generator.createWorkbook()).getSheetAt(0);
    }

    @GeneratedParametersTest
    void isShownByACellAndAStyle(WorkbookType type, boolean named, boolean formatFirst) {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook(type)
            .generateStyles(styles -> styles.reset().withNumberFormat(KG).as("weight"));
        CellGenerator cell = workbook.sheet().nextCell();
        if (!formatFirst) {
            cell.havingValue(1234.5);
        }
        if (named) {
            cell.usingStyle("weight");
        } else {
            cell.withNumberFormat(KG);
        }
        if (formatFirst) {
            cell.havingValue(1234.5);
        }

        for (int i = 0; i < 2; i++) {
            Sheet sheet = saveAndReopen(workbook.createWorkbook()).getSheetAt(0);
            assertThat(format(sheet, "A1")).isEqualTo(KG);
            assertThat(text(sheet, "A1")).isEqualTo("1,234.50 kg");
        }
    }

    @Test
    void replacesAnotherFormatAndIsReplacedByALaterOne() {
        generator.cellStyler().withDateFormat().withNumberFormat("0.0").as("own last").reset().withNumberFormat("0.0").withIntegerFormat().as("own first");
        generator.nextCell().withCurrencyFormat().withNumberFormat(KG);
        generator.nextCell().withNumberFormat(KG).withNumericFormat();
        generator.nextCell().withNumberFormat(KG).withNumberFormat("0.0");
        generator.nextCell().usingStyle("own last");
        generator.nextCell().usingStyle("own first");
        generator.nextCell().withNumberFormat(KG).usingStyle("own first");
        generator.nextCell().usingStyle("own last").withNumberFormat("General");
        generator.nextCell().usingStyle("own last").withNumberFormat(KG).withoutOwnStyling();
        Sheet sheet = build();

        assertThat(format(sheet, "A1")).isEqualTo(KG);
        assertThat(format(sheet, "B1")).isEqualTo("#,##0.00");
        assertThat(format(sheet, "C1")).isEqualTo("0.0");
        assertThat(format(sheet, "D1")).isEqualTo("0.0");
        assertThat(format(sheet, "E1")).isEqualTo("0");
        assertThat(format(sheet, "F1")).isEqualTo(KG);
        assertThat(format(sheet, "G1")).isEqualTo("General");
        assertThat(format(sheet, "H1")).isEqualTo("0.0");
    }

    @Test
    void leavesTheRestOfTheStyleAndSharesIt() {
        generator.cellStyler().reset().withBackgroundColor(IndexedColors.YELLOW).as("note");
        generator.nextCell().usingStyle("note").withNumberFormat(KG).havingValue(1);
        generator.nextCell().withNumberFormat(KG).withBackgroundColor(IndexedColors.YELLOW).havingValue(2);
        Sheet sheet = build();

        assertThat(style(sheet, "A1").getFillForegroundColor()).isEqualTo(IndexedColors.YELLOW.getIndex());
        assertThat(style(sheet, "B1").getIndex()).isEqualTo(style(sheet, "A1").getIndex());
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void showsADateInAnyWay(WorkbookType type) {
        SheetGenerator generator = WorkbookGenerator.createSheet(type);
        generator.nextCell().withNumberFormat("yyyy-mm-dd").havingValue(DATE);
        generator.nextCell().havingValue(DATE).withNumberFormat("dd.mm.yyyy");
        Sheet sheet = saveAndReopen(generator.createWorkbook()).getSheetAt(0);

        assertThat(text(sheet, "A1")).isEqualTo("2026-01-05");
        assertThat(text(sheet, "B1")).isEqualTo("05.01.2026");
        assertThat(convertToCell(sheet, "A1").getLocalDateTimeCellValue()).isEqualTo(DATE.atStartOfDay());
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void makesAnAutosizedColumnWider(WorkbookType type) {
        SheetGenerator generator = WorkbookGenerator.createSheet(type);
        generator.nextCell().havingValue(1).autosize();
        generator.nextCell().havingValue(1).autosize().withNumberFormat("0 \"kilograms per hour\"");
        Sheet sheet = generator.createWorkbook().getSheetAt(0);

        assertThat(sheet.getColumnWidth(1)).isGreaterThan(20 * 256).isGreaterThan(sheet.getColumnWidth(0));
    }

    @Test
    void isThatOfATotal() {
        generator.nextCell().havingValue("Weight").startTable()
            .nextRow().nextCell().havingValue(1.5).withNumberFormat("0.0")
            .nextRow().nextCell().havingValue(2).withNumberFormat(KG);
        generator.endTable(TableStyle.NONE, TableTotals.of(List.of(TotalsRowFunction.SUM)));
        Sheet sheet = build();

        assertThat(format(sheet, "A4")).isEqualTo(KG);
    }

    @GeneratedParametersTest
    void failsAtOnceIfExcelWouldNotOpenTheFile(boolean cell) {
        Styleable<?> target = cell ? generator.nextCell() : generator.cellStyler();

        assertThatIllegalArgumentException().isThrownBy(() -> target.withNumberFormat("0 kg")).withMessage(
            "The number format '0 kg' has the letter g next to digits, where it stands for a part of a date or time. Put text in quotes, as in 0 \"kg\"");
        assertThatNullPointerException().isThrownBy(() -> target.withNumberFormat(null));
    }
}
