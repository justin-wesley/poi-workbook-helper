package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.Link;
import com.wesleyhome.poi.api.report.annotations.CalculatedColumn;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.ValueSource;

import java.math.BigDecimal;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.util.List;
import java.util.SortedSet;

import static com.wesleyhome.poi.api.report.ReportSheets.*;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatThrownBy;

/** Records that say nothing, or little, about their report. */
class PlainRecordTest {

    record OrderLine(String product, int quantity, BigDecimal unitPrice, LocalDate ordered, LocalDateTime paidAt, boolean sent, Link homeURL) {
        /** Not a component, so not a column. */
        BigDecimal total() {
            return unitPrice.multiply(BigDecimal.valueOf(quantity));
        }
    }

    private static final OrderLine LINE = new OrderLine("Keyboard", 1200, new BigDecimal("79.5"), LocalDate.of(2026, 1, 5),
        LocalDateTime.of(2026, 1, 6, 13, 45), true, new Link("https://example.com", "Shop"));

    @Test
    void writesOneColumnForEachComponentInOrder() {
        XSSFSheet sheet = sheetOf(OrderLine.class, LINE);

        assertThat(sheet.getSheetName()).isEqualTo("Order Line");
        assertThat(rowTexts(sheet, 1)).startsWith("Order Line");
        assertThat(rowTexts(sheet, 3)).containsExactly("PRODUCT", "QUANTITY", "UNIT PRICE", "ORDERED", "PAID AT", "SENT", "HOME URL");
        assertThat(rowTexts(sheet, 4)).containsExactly("Keyboard", "1200", "79.50", "1/5/26", "1/6/26 1:45 PM", "TRUE", "Shop");
        assertThat(cell(sheet, "G4").getHyperlink().getAddress()).isEqualTo("https://example.com");
        assertThat(area(table(sheet))).isEqualTo("A3:G4");
    }

    @Test
    void writesTheHeaderWithoutAnyRecords() {
        assertThat(area(table(sheetOf(OrderLine.class)))).isEqualTo("A3:G4");
    }

    @Report(sheetName = "Names", title = "All names")
    record Titled(String name, int count) {
    }

    @Test
    void writesAllComponentsOfARecordWithOnlyAReportAnnotation() {
        XSSFSheet sheet = sheetOf(Titled.class, new Titled("a", 1));

        assertThat(sheet.getSheetName()).isEqualTo("Names");
        assertThat(text(sheet, "A1")).isEqualTo("All names");
        assertThat(headers(sheet)).containsExactly("NAME", "COUNT");
    }

    @Report
    record DefaultName(String name) {
    }

    @Test
    void keepsTheClassNameAsItIsWithAReportAnnotation() {
        assertThat(sheetOf(DefaultName.class).getSheetName()).isEqualTo("DefaultName");
    }

    record PartlyAnnotated(String secret, @ReportColumn(columnHeader = "Full name") String name) {
    }

    @Test
    void writesOnlyTheAnnotatedComponentsIfThereAreAny() {
        XSSFSheet sheet = sheetOf(PartlyAnnotated.class, new PartlyAnnotated("hidden", "Ada"));

        assertThat(sheet.getSheetName()).isEqualTo("Partly Annotated");
        assertThat(headers(sheet)).containsExactly("Full name");
    }

    record WithComputedColumn(int count, int price) {
        @ReportColumn
        int total() {
            return count * price;
        }
    }

    @Test
    void writesOnlyTheAnnotatedMethodIfThereIsOne() {
        XSSFSheet sheet = sheetOf(WithComputedColumn.class, new WithComputedColumn(2, 3));

        assertThat(headers(sheet)).containsExactly("TOTAL");
        assertThat(text(sheet, "A4")).isEqualTo("6");
    }

    record Before(int fooBar, int foo_bar, String other) {
    }

    /** Annotating only one of them, as the message says for other classes, would drop the rest. */
    @Test
    void saysHowToKeepAllColumnsIfTwoHaveTheSameHeader() {
        assertThatThrownBy(() -> sheetOf(Before.class)).isInstanceOf(IllegalArgumentException.class)
            .hasMessage("Column header 'FOO BAR' of property 'foo_bar' is the same to Excel as that of 'fooBar'. "
                + "Set a different columnHeader on one of them, and add @ReportColumn to every other component that is to stay a column");
    }

    record Annotated(@ReportColumn int fooBar, @ReportColumn int foo_bar) {
    }

    @Test
    void doesNotAskForAnnotationsThatAreThere() {
        assertThatThrownBy(() -> sheetOf(Annotated.class)).hasMessageEndingWith("Set a different columnHeader on one of them");
    }

    record After(@ReportColumn int fooBar, @ReportColumn(columnHeader = "Other foo") int foo_bar, @ReportColumn String other) {
    }

    @Test
    void keepsAllColumnsIfTheAdviceIsFollowed() {
        assertThat(headers(sheetOf(After.class))).containsExactly("FOO BAR", "Other foo", "OTHER");
    }

    record Empty() {
    }

    @Test
    void refusesARecordWithoutComponents() {
        assertThatThrownBy(() -> sheetOf(Empty.class, new Empty()))
            .isInstanceOf(IllegalArgumentException.class).hasMessageContaining("'Empty'").hasMessageContaining("no displayed columns");
    }

    static class PlainClass {
        String name = "a";
    }

    @Test
    void refusesAClassWithoutAnnotations() {
        assertThatThrownBy(() -> ReportGenerator.createReport(List.of(new PlainClass()), PlainClass.class))
            .isInstanceOf(IllegalArgumentException.class)
            .hasMessage(PlainClass.class.getName() + " needs a @Report annotation, because it is not a record or a Kotlin data class");
    }

    @Report
    @CalculatedColumn(header = "DOUBLE", formula = "[@NAME]&[@NAME]")
    static class OnlyCalculated {
        String name = "a";
    }

    @CalculatedColumn(header = "ROW", formula = "ROW()")
    record EmptyCalculated() {
    }

    /** Without this, the fields that somebody forgot to annotate would be missing without a word. */
    @ParameterizedTest
    @ValueSource(classes = {OnlyCalculated.class, EmptyCalculated.class})
    void refusesAClassWithOnlyCalculatedColumns(Class<?> reportClass) {
        assertThatThrownBy(() -> ReportGenerator.createReport(List.of(), reportClass))
            .isInstanceOf(IllegalArgumentException.class)
            .hasMessage(reportClass.getName() + " has only calculated columns. Add @ReportColumn to the fields and methods that are columns");
    }

    private record NameColumn() implements ColumnConfiguration<OnlyCalculated> {
        @Override
        public String getColumn() {
            return "B";
        }

        @Override
        public String getPropertyName() {
            return "name";
        }

        @Override
        public ColumnType getColumnType() {
            return ColumnType.TEXT;
        }

        @Override
        public boolean isDisplayed() {
            return true;
        }

        @Override
        public String getColumnHeader() {
            return "NAME";
        }

        @Override
        public Object getColumnValue(OnlyCalculated record) {
            return record.name;
        }
    }

    @Test
    void takesColumnsThatASubclassAddsToCalculatedOnes() {
        ReportConfiguration<OnlyCalculated> report = new AnnotatedReportConfiguration<>(OnlyCalculated.class) {
            @Override
            protected SortedSet<ColumnConfiguration<OnlyCalculated>> initializeColumns() {
                SortedSet<ColumnConfiguration<OnlyCalculated>> columns = super.initializeColumns();
                columns.add(new NameColumn());
                return columns;
            }
        };

        assertThat(headers(sheetOf(report, List.of(new OnlyCalculated())))).containsExactly("DOUBLE", "NAME");
    }

    @Report
    static class WithoutColumns {
        String name = "a";
    }

    @Test
    void refusesAClassWithoutAnnotatedMembers() {
        assertThatThrownBy(() -> ReportGenerator.createReport(List.of(new WithoutColumns()), WithoutColumns.class))
            .isInstanceOf(IllegalArgumentException.class).hasMessageContaining("no displayed columns");
    }
}
