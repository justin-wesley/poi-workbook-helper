package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.DefaultTableConfiguration;
import com.wesleyhome.poi.api.TableConfiguration;
import com.wesleyhome.poi.api.TableStyle;
import com.wesleyhome.poi.api.TableTotals;
import com.wesleyhome.poi.api.TotalsRowFunction;
import com.wesleyhome.poi.api.report.CodedColumn.CodedReport;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFTable;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.ValueSource;

import java.util.List;

import static com.wesleyhome.poi.api.report.ReportSheets.*;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatThrownBy;
import static org.assertj.core.api.Assertions.tuple;

/** Names of report tables, and the formulas that use them or the headers of a report. */
class ReportTableNameTest {

    @Report(sheetName = "Orders", title = "", tableName = "Orders")
    record Order(@ReportColumn String product, @ReportColumn int quantity, @ReportColumn double unitPrice) {
        @ReportColumn(columnType = ColumnType.FORMULA, totalFunction = TotalsRowFunction.SUM)
        String total() {
            return "[@quantity]*[@[Unit price]]";
        }
    }

    @Report(sheetName = "Summary", title = "")
    record Summary(@ReportColumn String label, @ReportColumn(columnType = ColumnType.FORMULA) String result) {
    }

    private static final List<Order> ORDERS = List.of(new Order("Keyboard", 3, 79.5), new Order("Monitor", 2, 249));

    @Test
    void namesTheTable() {
        assertThat(table(sheetOf(Order.class, ORDERS.toArray(Order[]::new))).getName()).isEqualTo("Orders");
        assertThat(table(sheetOf(Summary.class)).getName()).isEqualTo("Table1");
    }

    @Test
    void calculatesAColumnFromTheHeadersOfTheReport() {
        XSSFSheet sheet = sheetOf(Order.class, ORDERS.toArray(Order[]::new));

        assertThat(headers(sheet)).containsExactly("PRODUCT", "QUANTITY", "UNIT PRICE", "TOTAL");
        assertThat(cell(sheet, "D2").getCellFormula()).isEqualTo("Orders[[#This Row],[QUANTITY]]*Orders[[#This Row],[UNIT PRICE]]");
        assertThat(cell(sheet, "D4").getCellFormula()).isEqualTo("SUBTOTAL(109,Orders[TOTAL])");
        assertThat(table(sheet).getCTTable().getTableColumns().getTableColumnArray(3).getCalculatedColumnFormula().getStringValue())
            .isEqualTo("Orders[[#This Row],[QUANTITY]]*Orders[[#This Row],[UNIT PRICE]]");
    }

    @ParameterizedTest
    @ValueSource(booleans = {true, false})
    void refersToTheTableOfAnotherReport(boolean ordersFirst) {
        List<Summary> summaries = List.of(new Summary("All", "SUM(Orders[TOTAL])"), new Summary("Count", "=ROWS(orders)"));
        ReportGenerator generator = ordersFirst
            ? ReportGenerator.createReport(ORDERS, Order.class).applyReport(summaries, Summary.class)
            : ReportGenerator.createReport(summaries, Summary.class).applyReport(ORDERS, Order.class);

        XSSFSheet summary = generate(generator).getSheet("Summary");

        assertThat(cell(summary, "B2").getCellFormula()).isEqualTo("SUM(Orders[TOTAL])");
        assertThat(cell(summary, "B3").getCellFormula()).isEqualTo("ROWS(Orders[])");
    }

    @Test
    void refersToTheTableOfAnotherReportInATotal() {
        ReportConfiguration<Order> report = new AnnotatedReportConfiguration<>(Order.class) {
            @Override
            public TableConfiguration getTableConfiguration() {
                return new DefaultTableConfiguration(TableStyle.TABLE_STYLE_LIGHT_1, TableTotals.NONE.withFormula("QUANTITY", "ROWS(Orders)"));
            }
        };

        assertThat(cell(sheetOf(report, ORDERS), "B4").getCellFormula()).isEqualTo("ROWS(Orders[])");
    }

    /** Such as one of a macro or of a newer Excel. */
    @Test
    void acceptsAFunctionThatPoiDoesNotKnow() {
        assertThat(cell(sheetOf(Summary.class, new Summary("a", "MYFUNCTION(1)")), "B2").getCellFormula()).isEqualTo("MYFUNCTION(1)");
    }

    /** Whether there is such a table is only known at the end. */
    @Test
    void refusesANameThatNoTableHasWhenTheWorkbookIsCreated() {
        ReportGenerator generator = ReportGenerator.createReport(List.of(new Summary("a", "ROWS(Nothing)")), Summary.class);

        assertThatThrownBy(generator::createWorkbook).hasMessageContaining("Nothing");
    }

    @Test
    void refusesANameThatIsTakenBeforeWritingAnything() {
        ReportGenerator generator = ReportGenerator.createReport(ORDERS, Order.class);

        assertThatThrownBy(() -> generator.applyReport(ORDERS, named("ORDERS"))).isInstanceOf(IllegalArgumentException.class)
            .hasMessage("The workbook already has a table 'ORDERS', and Excel ignores case");
        XSSFWorkbook workbook = generate(generator.applyReport(ORDERS, named("Orders2")));

        assertThat(workbook.getNumberOfSheets()).isEqualTo(1);
        assertThat(workbook.getSheetAt(0).getTables()).extracting(XSSFTable::getName, ReportSheets::area)
            .containsExactlyInAnyOrder(tuple("Orders", "A1:D4"), tuple("Orders2", "A6:D9"));
    }

    @ParameterizedTest
    @ValueSource(strings = {"", "Q1", "my table"})
    void refusesAnInvalidNameBeforeWritingAnything(String name) {
        ReportGenerator generator = ReportGenerator.createNewWorkbook();

        assertThatThrownBy(() -> generator.applyReport(ORDERS, named(name))).isInstanceOf(IllegalArgumentException.class)
            .hasMessageContaining("A table cannot have the name '" + name + "'");
        assertThat(generator.createWorkbook().getSheetName(0)).isEqualTo("Sheet1");
    }

    /** Like the totals, the name does not get lost in an override that is about the colors. */
    @Test
    void keepsTheNameIfOnlyTheStyleIsReplaced() {
        ReportConfiguration<Order> report = new AnnotatedReportConfiguration<>(Order.class) {
            @Override
            public TableConfiguration getTableConfiguration() {
                return () -> TableStyle.TABLE_STYLE_LIGHT_1;
            }
        };

        XSSFTable table = table(sheetOf(report, ORDERS));

        assertThat(table.getName()).isEqualTo("Orders");
        assertThat(table.getCTTable().getTotalsRowCount()).isEqualTo(1);
    }

    @Test
    void takesTheNameOfAnOverride() {
        ReportConfiguration<Summary> report = new AnnotatedReportConfiguration<>(Summary.class) {
            @Override
            public TableConfiguration getTableConfiguration() {
                return new DefaultTableConfiguration(TableStyle.TABLE_STYLE_LIGHT_1).withName("Sales");
            }
        };

        assertThat(table(sheetOf(report, List.of(new Summary("a", "1+1")))).getName()).isEqualTo("Sales");
        assertThat(table(sheetOf(named("Other"), ORDERS)).getName()).as("instead of the annotated one").isEqualTo("Other");
    }

    @Test
    void namesTheTableOfAReportWithoutAnnotations() {
        ReportConfiguration<String> report = new CodedReport(CodedColumn.at("A", "one")) {
            @Override
            public TableConfiguration getTableConfiguration() {
                return new DefaultTableConfiguration(TableStyle.TABLE_STYLE_LIGHT_1).withName("Coded");
            }
        };

        assertThat(table(sheetOf(report, List.of("a"))).getName()).isEqualTo("Coded");
    }

    /** The annotated report with another name, and with the annotated totals. */
    private static ReportConfiguration<Order> named(String name) {
        return new AnnotatedReportConfiguration<>(Order.class) {
            @Override
            public TableConfiguration getTableConfiguration() {
                return new DefaultTableConfiguration(TableStyle.TABLE_STYLE_LIGHT_1).withName(name);
            }
        };
    }
}
