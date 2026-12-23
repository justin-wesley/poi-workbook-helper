package com.wesleyhome.poi.examples;

import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.WorkbookGenerator;
import com.wesleyhome.poi.api.report.ReportGenerator;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import com.wesleyhome.poi.examples.kotlin.KotlinExamplesKt;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Workbook;

import java.io.IOException;
import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.time.LocalDate;
import java.util.List;

/** Writes one workbook per example into the directory given as the first argument. */
public final class Examples {

    private Examples() {
    }

    public static void main(String[] args) throws IOException {
        Path directory = Files.createDirectories(Path.of(args.length > 0 ? args[0] : "."));
        // The samples in README.md.
        SalesQuickStart.write(directory.resolve("sales.xlsx"));
        OrdersQuickStart.write(directory.resolve("orders.xlsx"));
        StreamedRowsQuickStart.write(List.of(new StreamedRowsQuickStart.Order("Ada", 1200), new StreamedRowsQuickStart.Order("Grace", 950)),
            directory.resolve("streamed-orders.xlsx"));
        save(fluentWorkbook(), directory.resolve("fluent.xlsx"));
        save(annotatedReport(), directory.resolve("report.xlsx"));
        save(ValueExamples.values(), directory.resolve("values.xlsx"));
        save(ValueExamples.formulas(), directory.resolve("formulas.xlsx"));
        save(ValueExamples.addressedCells(), directory.resolve("addressed-cells.xlsx"));
        save(StyleExamples.namedStyles(), directory.resolve("named-styles.xlsx"));
        save(StyleExamples.combinedStyles(), directory.resolve("combined-styles.xlsx"));
        save(StyleExamples.inlineStyles(), directory.resolve("inline-styles.xlsx"));
        save(StyleExamples.rgbColors(), directory.resolve("rgb-colors.xlsx"));
        save(StyleExamples.numberFormats(), directory.resolve("number-formats.xlsx"));
        save(StyleExamples.styleFromACell(), directory.resolve("style-from-a-cell.xlsx"));
        save(StyleExamples.bordersAndMergedCells(), directory.resolve("borders-and-merged-cells.xlsx"));
        save(StyleExamples.stylesFromData(), directory.resolve("styles-from-data.xlsx"));
        save(LayoutExamples.startPosition(), directory.resolve("start-position.xlsx"));
        save(LayoutExamples.sizes(), directory.resolve("sizes.xlsx"));
        save(LayoutExamples.autosizedColumns(), directory.resolve("autosized-columns.xlsx"));
        save(LayoutExamples.banding(), directory.resolve("banding.xlsx"));
        save(LayoutExamples.frozenPanes(), directory.resolve("frozen-panes.xlsx"));
        save(LayoutExamples.validation(), directory.resolve("validation.xlsx"));
        save(LayoutExamples.printSetup(), directory.resolve("print-setup.xlsx"));
        save(LayoutExamples.sheetsAndRowsFromData(), directory.resolve("sheets-and-rows-from-data.xlsx"));
        save(TableExamples.table(), directory.resolve("table.xlsx"));
        save(TableExamples.twoTables(), directory.resolve("two-tables.xlsx"));
        save(TableExamples.tableWithTotals(), directory.resolve("table-with-totals.xlsx"));
        save(TableExamples.tableFormulas(), directory.resolve("table-formulas.xlsx"));
        save(TableExamples.tableWithoutStyle(), directory.resolve("table-without-style.xlsx"));
        save(TableExamples.streamedTable(), directory.resolve("streamed-table.xlsx"));
        save(TableExamples.tableOfStreamedRows(), directory.resolve("table-of-streamed-rows.xlsx"));
        save(FormatExamples.xls(), directory.resolve("old-format.xls"));
        save(FormatExamples.streaming(), directory.resolve("streaming.xlsx"));
        save(FormatExamples.streamedRows(), directory.resolve("streamed-rows.xlsx"));
        save(ReportColumnExamples.columnTypes(), directory.resolve("report-column-types.xlsx"));
        save(ReportColumnExamples.formatter(), directory.resolve("report-formatter.xlsx"));
        save(ReportColumnExamples.links(), directory.resolve("report-links.xlsx"));
        save(ReportColumnExamples.linkEscaping(), directory.resolve("report-link-escaping.xlsx"));
        save(ReportColumnExamples.columnPlacement(), directory.resolve("report-column-placement.xlsx"));
        save(ReportColumnExamples.getters(), directory.resolve("report-getters.xlsx"));
        save(ReportColumnExamples.computedColumns(), directory.resolve("report-computed-columns.xlsx"));
        save(ReportColumnExamples.records(), directory.resolve("report-records.xlsx"));
        save(ReportColumnExamples.totals(), directory.resolve("report-totals.xlsx"));
        save(ReportColumnExamples.numberFormats(), directory.resolve("report-number-formats.xlsx"));
        save(ReportColumnExamples.calculatedColumns(), directory.resolve("report-calculated-columns.xlsx"));
        save(ReportColumnExamples.plainRecords(), directory.resolve("report-plain-records.xlsx"));
        save(ReportLayoutExamples.customStyle(), directory.resolve("report-custom-style.xlsx"));
        save(ReportLayoutExamples.differentStyles(), directory.resolve("reports-with-different-styles.xlsx"));
        save(ReportLayoutExamples.withoutHeading(), directory.resolve("report-without-heading.xlsx"));
        save(ReportLayoutExamples.frozenHeader(), directory.resolve("report-frozen-header.xlsx"));
        save(ReportLayoutExamples.streamedRecords(), directory.resolve("report-of-streamed-records.xlsx"));
        save(ReportLayoutExamples.oneSheet(), directory.resolve("reports-on-one-sheet.xlsx"));
        save(ReportLayoutExamples.severalSheets(), directory.resolve("reports-on-several-sheets.xlsx"));
        save(ReportLayoutExamples.severalClasses(), directory.resolve("reports-of-several-classes.xlsx"));
        save(ReportLayoutExamples.nextToOtherSheets(), directory.resolve("report-next-to-other-sheets.xlsx"));
        save(ReportLayoutExamples.emptyReport(), directory.resolve("report-empty.xlsx"));
        KotlinExamplesKt.writeKotlinExamples(directory);
    }

    /** Builds a sheet cell by cell, with a named style for the header. */
    static Workbook fluentWorkbook() {
        return WorkbookGenerator.createNewWorkbook()
            .generateStyles(styles -> styles
                .withBackgroundColor(IndexedColors.DARK_BLUE)
                .withFontColor(IndexedColors.WHITE)
                .withBoldFont()
                .as("header"))
            .sheet("Sales")
            .generateRow(row -> row.generateCells(List.of("Region", "Total"),
                (cell, header) -> cell.havingValue(header).usingStyle("header")))
            .nextRow().generateCells(List.<Object>of("North", 1200), CellGenerator::havingValue)
            .nextRow().generateCells(List.<Object>of("South", 950), CellGenerator::havingValue)
            .nextRow().nextCell().havingValue("All")
            .nextCell().sumOfPreviousXRows(2)
            .createWorkbook();
    }

    /** Turns annotated objects into a titled Excel table. */
    static ReportGenerator annotatedReport() {
        List<Order> orders = List.of(
            new Order(1, "Keyboard", LocalDate.of(2026, 1, 5), 79.99),
            new Order(2, "Monitor", LocalDate.of(2026, 1, 9), 249.00));
        return ReportGenerator.createReport(orders, Order.class);
    }

    private static void save(ReportGenerator reports, Path path) throws IOException {
        reports.writeTo(path);
        System.out.println("Wrote " + path);
    }

    private static void save(Workbook workbook, Path path) throws IOException {
        try (workbook; OutputStream out = Files.newOutputStream(path)) {
            workbook.write(out);
        }
        System.out.println("Wrote " + path);
    }

    @Report(sheetName = "Orders", title = "January orders")
    static final class Order {
        @ReportColumn(columnIdentifier = "A")
        private final int id;
        @ReportColumn(columnIdentifier = "B")
        private final String product;
        @ReportColumn(columnIdentifier = "C")
        private final LocalDate ordered;
        @ReportColumn(columnIdentifier = "D")
        private final double price;

        Order(int id, String product, LocalDate ordered, double price) {
            this.id = id;
            this.product = product;
            this.ordered = ordered;
            this.price = price;
        }
    }
}
