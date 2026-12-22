package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.DefaultTableConfiguration;
import com.wesleyhome.poi.api.Link;
import com.wesleyhome.poi.api.TableConfiguration;
import com.wesleyhome.poi.api.TableStyle;
import com.wesleyhome.poi.api.TableTotals;
import com.wesleyhome.poi.api.report.CodedColumn.CodedReport;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import com.wesleyhome.poi.api.TotalsRowFunction;
import com.wesleyhome.test.jupiter.annotations.GeneratedParametersTest;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.EnumSource;

import java.sql.Timestamp;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.util.ArrayList;
import java.util.Date;
import java.util.List;
import java.util.function.Function;

import static com.wesleyhome.poi.api.report.ReportSheets.*;
import static com.wesleyhome.poi.api.TotalsRowFunction.*;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatThrownBy;

/** The totals row of a report. */
class ReportTotalsTest {

    @Report(sheetName = "Sales", title = "")
    record Sale(@ReportColumn String product,
                @ReportColumn(totalFunction = SUM) int quantity,
                @ReportColumn(totalFunction = AVERAGE, columnType = ColumnType.ACCOUNTING) double price) {
    }

    private static final Sale[] SALES = {new Sale("Keyboard", 1000, 80), new Sale("Monitor", 234, 250.5)};

    @Test
    void writesATotalsRowBelowTheRecords() {
        XSSFSheet sheet = sheetOf(Sale.class, SALES);

        assertThat(area(table(sheet))).isEqualTo("A1:C4");
        assertThat(text(sheet, "A4")).isEqualTo("Total");
        assertThat(cell(sheet, "B4").getCellFormula()).isEqualTo("SUBTOTAL(109,Table1[QUANTITY])");
        assertThat(cell(sheet, "B4").getNumericCellValue()).isEqualTo(1234);
        assertThat(cell(sheet, "C4").getNumericCellValue()).isEqualTo(165.25);
        assertThat(format(sheet, "B4")).isEqualTo("0");
        assertThat(format(sheet, "C4")).isEqualTo(format(sheet, "C3")).contains("0.00");
    }

    @Report(sheetName = "Sales", title = "", totalsLabel = "Sum")
    record Labeled(@ReportColumn(totalFunction = SUM) int quantity, @ReportColumn(totalFunction = COUNT) String product, @ReportColumn String note) {
    }

    @Test
    void writesTheLabelInTheFirstColumnWithoutATotal() {
        assertThat(rowTotals(sheetOf(Labeled.class, new Labeled(2, "a", "x"), new Labeled(3, "b", "y")), 4)).containsExactly("5", "2", "Sum");
    }

    @Report(title = "")
    record SeveralTexts(@ReportColumn String first, @ReportColumn String second, @ReportColumn(totalFunction = SUM) int count) {
    }

    @Test
    void writesTheLabelOnlyOnce() {
        XSSFSheet sheet = sheetOf(SeveralTexts.class, new SeveralTexts("a", "b", 2));

        assertThat(rowTotals(sheet, 3)).filteredOn(text -> !text.isEmpty()).containsExactly("Total", "2");
        assertThat(text(sheet, "A3")).isEqualTo("Total");
    }

    @Report(title = "", totalsLabel = "")
    record Unlabeled(@ReportColumn String product, @ReportColumn(totalFunction = SUM) int quantity) {
    }

    @Test
    void writesNoEmptyLabel() {
        XSSFSheet sheet = sheetOf(Unlabeled.class, new Unlabeled("a", 2));

        assertThat(rowTotals(sheet, 3)).filteredOn(text -> !text.isEmpty()).containsExactly("2");
        assertThat(table(sheet).getCTTable().getTableColumns().getTableColumnArray(0).isSetTotalsRowLabel()).isFalse();
    }

    @Report(title = "")
    record OnlyTotals(@ReportColumn(totalFunction = MIN) int min, @ReportColumn(totalFunction = MAX) int max) {
    }

    @Test
    void writesNoLabelIfEveryColumnHasATotal() {
        assertThat(rowTotals(sheetOf(OnlyTotals.class, new OnlyTotals(1, 2), new OnlyTotals(3, 4)), 4)).containsExactly("1", "4");
    }

    @Report(title = "", totalsLabel = "Not used")
    record WithoutTotals(@ReportColumn String product) {
    }

    @Test
    void writesNoTotalsRowWithoutAnyFunction() {
        XSSFSheet sheet = sheetOf(WithoutTotals.class, new WithoutTotals("a"));

        assertThat(sheet.getLastRowNum()).isEqualTo(1);
        assertThat(table(sheet).getCTTable().isSetTotalsRowCount()).isFalse();
    }

    @Report(title = "")
    record Placed(@ReportColumn(display = false, totalFunction = SUM) int hidden,
                  @ReportColumn(totalFunction = SUM) int last,
                  @ReportColumn(columnIdentifier = "E", totalFunction = MAX) int right,
                  @ReportColumn(columnIdentifier = "B") String left) {
    }

    /** The columns are B, E and F, in another order than the components. */
    @Test
    void writesEachTotalBelowItsColumn() {
        XSSFSheet sheet = sheetOf(Placed.class, new Placed(100, 1, 20, "a"), new Placed(100, 2, 10, "b"));

        assertThat(area(table(sheet))).isEqualTo("B1:F4");
        assertThat(text(sheet, "B4")).isEqualTo("Total");
        assertThat(cell(sheet, "E4").getNumericCellValue()).isEqualTo(20);
        assertThat(cell(sheet, "F4").getNumericCellValue()).isEqualTo(3);
    }

    @Report(title = "")
    record AllFunctions(@ReportColumn String name, @ReportColumn(totalFunction = SUM) int sum, @ReportColumn(totalFunction = MIN) int min,
                        @ReportColumn(totalFunction = MAX) int max, @ReportColumn(totalFunction = COUNT) int count,
                        @ReportColumn(totalFunction = AVERAGE) double average, @ReportColumn(totalFunction = STD_DEV) double deviation) {
    }

    @Test
    void writesTheTotalsOfAnEmptyReport() {
        XSSFSheet sheet = sheetOf(AllFunctions.class);

        assertThat(area(table(sheet))).isEqualTo("A1:G3");
        assertThat(text(sheet, "A3")).isEqualTo("Total");
        assertThat(cell(sheet, "B3").getCellFormula()).isEqualTo("SUBTOTAL(109,Table1[SUM])");
    }

    @Test
    void leavesOutTheTotalsThatNeedValues() {
        assertThat(rowTotals(sheetOf(AllFunctions.class), 3)).filteredOn(text -> !text.isEmpty()).containsExactly("Total", "0", "0");
        assertThat(rowTotals(sheetOf(AllFunctions.class, new AllFunctions("a", 1, 2, 3, 4, 5, 6)), 3)).filteredOn(text -> !text.isEmpty())
            .containsExactly("Total", "1", "2", "3", "1", "5.00");
    }

    @Report(title = "")
    record Ratios(@ReportColumn String name, @ReportColumn(totalFunction = SUM) double ratio, @ReportColumn(totalFunction = COUNT) Double other) {
    }

    /** They are errors in Excel, and so is their sum. */
    @Test
    void writesNumbersThatAreNotFinite() {
        XSSFSheet sheet = sheetOf(Ratios.class, new Ratios("a", 0.0 / 0, 1 / 0.0), new Ratios("b", 2, null));

        assertThat(cell(sheet, "B2").getCellType()).isEqualTo(CellType.ERROR);
        assertThat(cell(sheet, "C2").getCellType()).isEqualTo(CellType.ERROR);
        assertThat(cell(sheet, "B4").getCellFormula()).isEqualTo("SUBTOTAL(109,Table1[RATIO])");
        assertThat(((XSSFCell) cell(sheet, "B4")).getCTCell().isSetV()).isFalse();
        assertThat(cell(sheet, "C4").getNumericCellValue()).isEqualTo(1);
    }

    /** The annotations still say what the totals are, because an override like this one is about the colors. */
    @Test
    void keepsTheTotalsIfOnlyTheStyleIsReplaced() {
        ReportConfiguration<Sale> report = new AnnotatedReportConfiguration<>(Sale.class) {
            @Override
            public TableConfiguration getTableConfiguration() {
                return () -> TableStyle.TABLE_STYLE_LIGHT_1;
            }
        };

        XSSFSheet sheet = sheetOf(report, List.of(SALES));

        assertThat(rowTotals(sheet, 4)).startsWith("Total", "1234");
        assertThat(table(sheet).getCTTable().getTableStyleInfo().getName()).isEqualTo("TableStyleLight1");
    }

    /** As the Javadoc of getTableConfiguration() says. */
    @Test
    void leavesOutTheTotalsIfAnOverrideAsksForNone() {
        XSSFSheet sheet = sheetOf(withTotals(TableTotals.NONE.with(0, NONE)), List.of(SALES));

        assertThat(area(table(sheet))).isEqualTo("A1:C3");
        assertThat(sheet.getLastRowNum()).isEqualTo(2);
    }

    private static ReportConfiguration<Sale> withTotals(TableTotals totals) {
        return new AnnotatedReportConfiguration<>(Sale.class) {
            @Override
            public TableConfiguration getTableConfiguration() {
                return withoutCheck(totals);
            }
        };
    }

    private static TableConfiguration withoutCheck(TableTotals totals) {
        return new TableConfiguration() {
            @Override
            public TableStyle getTableStyle() {
                return TableStyle.TABLE_STYLE_LIGHT_1;
            }

            @Override
            public TableTotals getTotals() {
                return totals;
            }
        };
    }

    @Test
    void namesTheTotalsThatAreNull() {
        ReportConfiguration<String> coded = new CodedReport(CodedColumn.at("A", "one")) {
            @Override
            public TableConfiguration getTableConfiguration() {
                return withoutCheck(null);
            }
        };

        assertThatThrownBy(() -> sheetOf(withTotals(null), List.of(SALES))).isInstanceOf(NullPointerException.class).hasMessage("totals");
        assertThatThrownBy(() -> sheetOf(coded, List.of("a"))).isInstanceOf(NullPointerException.class).hasMessage("totals");
    }

    @Test
    void replacesTheTotalsWithThoseOfAnOverride() {
        ReportConfiguration<Sale> report = new AnnotatedReportConfiguration<>(Sale.class) {
            @Override
            public TableConfiguration getTableConfiguration() {
                return new DefaultTableConfiguration(TableStyle.TABLE_STYLE_LIGHT_1, TableTotals.labeled("Largest").with(1, MAX));
            }
        };

        assertThat(rowTotals(sheetOf(report, List.of(SALES)), 4)).filteredOn(text -> !text.isEmpty()).containsExactly("Largest", "1000");
    }

    @GeneratedParametersTest
    void startsTheNextReportBelowTheTotalsRow(boolean emptyFirst) {
        ReportGenerator generator = ReportGenerator.createReport(emptyFirst ? List.of() : List.of(SALES), Sale.class)
            .applyReport(List.of(SALES), Sale.class);

        XSSFSheet sheet = generate(generator).getSheet("Sales");

        assertThat(sheet.getTables()).extracting(ReportSheets::area)
            .containsExactlyInAnyOrder(emptyFirst ? new String[]{"A1:C3", "A5:C8"} : new String[]{"A1:C4", "A6:C9"});
    }

    enum Refused {
        TEXT(new ExplicitText(1)), URL(new ExplicitUrl("a")), BOOLEAN(new ExplicitBoolean(true)), ZIP(new ExplicitZip(1)), SUM_OF_DATES(new ExplicitDate(null)),
        STRING(new DerivedString("a")), FLAG(new DerivedBoolean(true)), LINK(new DerivedLink(null)), DATE(new DerivedDate(null)), TIME(new DerivedTime(null)), OLD_DATE(new DerivedOldDate(null)), SQL_TIMESTAMP(new DerivedTimestamp(null)),
        TIMESTAMP(new ExplicitTimestamp(null)),
        ENUM(new DerivedEnum(null));

        private final Object record;

        Refused(Object record) {
            this.record = record;
        }
    }

    record ExplicitText(@ReportColumn(columnType = ColumnType.TEXT, totalFunction = SUM) int value) {
    }

    record ExplicitUrl(@ReportColumn(columnType = ColumnType.URL, totalFunction = MAX) String value) {
    }

    record ExplicitBoolean(@ReportColumn(columnType = ColumnType.BOOLEAN, totalFunction = SUM) boolean value) {
    }

    record ExplicitZip(@ReportColumn(columnType = ColumnType.ZIP, totalFunction = AVERAGE) int value) {
    }

    record ExplicitDate(@ReportColumn(columnType = ColumnType.DATE, totalFunction = SUM) LocalDate value) {
    }

    record DerivedString(@ReportColumn(totalFunction = SUM) String value) {
    }

    record DerivedBoolean(@ReportColumn(totalFunction = SUM) boolean value) {
    }

    record DerivedLink(@ReportColumn(totalFunction = MIN) Link value) {
    }

    record DerivedDate(@ReportColumn(totalFunction = SUM) LocalDate value) {
    }

    record DerivedTime(@ReportColumn(totalFunction = SUM) LocalDateTime value) {
    }

    record DerivedOldDate(@ReportColumn(totalFunction = SUM) Date value) {
    }

    record DerivedTimestamp(@ReportColumn(totalFunction = SUM) Timestamp value) {
    }

    /** Only the type of the column says that these are times. */
    record ExplicitTimestamp(@ReportColumn(columnType = ColumnType.TIMESTAMP, totalFunction = SUM) Object value) {
    }

    record DerivedEnum(@ReportColumn(totalFunction = SUM) ColumnType value) {
    }

    @ParameterizedTest
    @EnumSource
    void refusesATotalThatMakesNoSense(Refused refused) {
        assertThatThrownBy(() -> apply(refused.record)).isInstanceOf(IllegalArgumentException.class)
            .hasMessageContaining("'value'").hasMessageContaining("cannot have the total");
    }

    /** The type that the column was given, or else that of the property. */
    @Test
    void namesTheTypeThatCannotHaveTheTotal() {
        assertThatThrownBy(() -> apply(new ExplicitText(1))).hasMessage("Property 'value' cannot have the total SUM: its values are TEXT");
        assertThatThrownBy(() -> apply(new ExplicitUrl("a"))).hasMessageEndingWith("MAX: its values are URL");
        assertThatThrownBy(() -> apply(new DerivedDate(null))).hasMessageEndingWith("SUM: its values are DATE");
    }

    @SuppressWarnings("unchecked")
    private static <T> void apply(T record) {
        ReportGenerator.createReport(List.of(record), (Class<T>) record.getClass());
    }

    @Report(title = "")
    record Times(@ReportColumn(totalFunction = MAX) LocalDateTime time, @ReportColumn(totalFunction = MIN) Date date,
                 @ReportColumn(columnType = ColumnType.TIMESTAMP, totalFunction = MAX) Object typed, @ReportColumn(totalFunction = SUM) Comparable<?> any,
                 @ReportColumn(totalFunction = MAX) Timestamp timestamp) {
    }

    @Test
    void allowsTheFirstAndLastOfTimesAndTheSumOfWhatMayBeNumbers() {
        LocalDateTime early = LocalDateTime.of(2026, 1, 5, 8, 0);
        LocalDateTime late = early.plusDays(4);

        XSSFSheet sheet = sheetOf(Times.class, new Times(late, Timestamp.valueOf(late), late, 3, Timestamp.valueOf(early)),
            new Times(early, Timestamp.valueOf(early), early, 4, Timestamp.valueOf(late)));

        assertThat(cell(sheet, "A4").getLocalDateTimeCellValue()).isEqualTo(late);
        assertThat(cell(sheet, "B4").getLocalDateTimeCellValue()).isEqualTo(early);
        assertThat(cell(sheet, "C4").getLocalDateTimeCellValue()).isEqualTo(late);
        assertThat(cell(sheet, "D4").getNumericCellValue()).isEqualTo(7);
        assertThat(cell(sheet, "E4").getLocalDateTimeCellValue()).isEqualTo(late);
    }

    static class Length implements Function<String, Integer> {
        @Override
        public Integer apply(String text) {
            return text == null ? 0 : text.length();
        }
    }

    @Report(title = "")
    record Sensible(@ReportColumn(totalFunction = COUNT) String name, @ReportColumn(columnType = ColumnType.URL, totalFunction = COUNT) String url,
                    @ReportColumn(totalFunction = MAX) LocalDate latest, @ReportColumn(totalFunction = SUM, formatter = Length.class) String length,
                    @ReportColumn(totalFunction = SUM) Object number, @ReportColumn(columnType = ColumnType.FORMULA, totalFunction = SUM) String formula) {
    }

    @Test
    void allowsTotalsThatCanMakeSense() {
        XSSFSheet sheet = sheetOf(Sensible.class, new Sensible("a", "https://example.com", LocalDate.of(2026, 1, 5), "four", 5, "1+1"),
            new Sensible(null, null, LocalDate.of(2026, 1, 9), "two", 6, "2+2"));

        assertThat(rowTotals(sheet, 4)).startsWith("1", "1", "1/9/26", "7", "11");
        assertThat(cell(sheet, "F4").getCellFormula()).startsWith("SUBTOTAL(109");
    }

    private static CodedReport coded(TableTotals totals) {
        return new CodedReport(new CodedColumn("A", "name", ColumnType.DERIVED, record -> record), new CodedColumn("B", "length", ColumnType.DERIVED, String::length)) {
            @Override
            public TableConfiguration getTableConfiguration() {
                return new DefaultTableConfiguration(TableStyle.TABLE_STYLE_LIGHT_1, totals);
            }
        };
    }

    @Test
    void writesTheTotalsOfAReportWithoutAnnotations() {
        XSSFSheet sheet = sheetOf(coded(TableTotals.labeled("All").with("length", SUM)), List.of("a", "bcd"));

        assertThat(rowTotals(sheet, 4)).containsExactly("All", "4");
    }

    @Test
    void refusesATotalForAnUnknownColumnBeforeWritingAnything() {
        ReportGenerator generator = ReportGenerator.createNewWorkbook();

        assertThatThrownBy(() -> generator.applyReport(List.of("a"), coded(TableTotals.NONE.with("lenght", SUM))))
            .isInstanceOf(IllegalArgumentException.class).hasMessageContaining("'lenght'");
        assertThat(generator.createWorkbook().getSheetName(0)).isEqualTo("Sheet1");
    }

    @Test
    void addsUpWhatAnOverriddenMethodWrites() {
        ReportConfiguration<Sale> doubled = new AnnotatedReportConfiguration<>(Sale.class) {
            @Override
            public CellGenerator applyStyleAndValueToCell(CellGenerator cell, ColumnConfiguration<Sale> column, Object value) {
                return value instanceof Integer number
                    ? cell.havingValue(number * 2).withNumericFormat()
                    : super.applyStyleAndValueToCell(cell, column, value);
            }
        };

        XSSFSheet sheet = sheetOf(doubled, List.of(SALES));

        assertThat(cell(sheet, "B4").getNumericCellValue()).isEqualTo(2468);
        assertThat(format(sheet, "B4")).isEqualTo("#,##0.00");
    }

    @Test
    void refusesALabelThatExcelCouldNotOpenBeforeWritingAnything() {
        String longest = "x".repeat(16_381);
        assertThat(text(sheetOf(coded(TableTotals.labeled(longest).with(1, SUM)), List.of("a")), "A3")).isEqualTo(longest);
        ReportGenerator generator = ReportGenerator.createReport(List.of("a"), coded(TableTotals.NONE));

        for (String label : List.of(longest + "x", "a\u0001")) {
            assertThatThrownBy(() -> generator.applyReport(List.of("a"), coded(TableTotals.labeled(label).with(1, SUM))))
                .isInstanceOf(IllegalArgumentException.class).hasMessageStartingWith("The totals row of the report has a label that has ");
        }
        assertThat(generate(generator).getSheetAt(0).getLastRowNum()).isEqualTo(1);
    }

    @Test
    void refusesAFormulaThatCannotBeReadBeforeWritingAnything() {
        ReportGenerator generator = ReportGenerator.createReport(List.of("a"), coded(TableTotals.NONE.withFormula("length", "SUM(B2:B2)*2")));

        assertThatThrownBy(() -> generator.applyReport(List.of("a"), coded(TableTotals.NONE.withFormula("length", "SUM("))))
            .isInstanceOf(IllegalArgumentException.class).hasMessageContaining("totals row").hasMessageContaining("'SUM('");
        XSSFSheet sheet = generate(generator).getSheetAt(0);
        assertThat(area(table(sheet))).isEqualTo("A1:B3");
        assertThat(cell(sheet, "B3").getCellFormula()).isEqualTo("SUM(B2:B2)*2");
    }

    record Money(int cents) {
    }

    @Report(title = "")
    record Invoice(@ReportColumn String customer, @ReportColumn(totalFunction = SUM) Money amount) {
    }

    /** Only an override knows whether it writes a number. */
    @Test
    void allowsATotalOfAnyTypeIfTheReportWritesItsCellsItself() {
        ReportConfiguration<Invoice> report = new AnnotatedReportConfiguration<>(Invoice.class) {
            @Override
            public CellGenerator applyStyleAndValueToCell(CellGenerator cell, ColumnConfiguration<Invoice> column, Object value) {
                return super.applyStyleAndValueToCell(cell, column, value instanceof Money money ? money.cents() / 100.0 : value);
            }
        };

        assertThat(rowTotals(sheetOf(report, List.of(new Invoice("a", new Money(1250)), new Invoice("b", new Money(275)))), 4))
            .containsExactly("Total", "15.25");
        assertThatThrownBy(() -> sheetOf(Invoice.class, new Invoice("a", new Money(1))))
            .isInstanceOf(IllegalArgumentException.class).hasMessageContaining("'amount'");
    }

    /** What the cells show, with the results of formulas that are in the file. */
    private static List<String> rowTotals(XSSFSheet sheet, int rowNumber) {
        DataFormatter formatter = new DataFormatter();
        formatter.setUseCachedValuesForFormulaCells(true);
        List<String> texts = new ArrayList<>();
        sheet.getRow(rowNumber - 1).forEach(cell -> texts.add(formatter.formatCellValue(cell)));
        return texts;
    }
}
