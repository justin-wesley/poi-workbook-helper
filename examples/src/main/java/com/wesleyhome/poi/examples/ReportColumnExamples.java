package com.wesleyhome.poi.examples;

import com.wesleyhome.poi.api.report.ColumnType;
import com.wesleyhome.poi.api.report.ReportGenerator;
import com.wesleyhome.poi.api.report.annotations.CalculatedColumn;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import com.wesleyhome.poi.api.TotalsRowFunction;

import java.time.Duration;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.util.List;
import java.util.function.Function;

/** What {@code @ReportColumn} can do with a column. */
final class ReportColumnExamples {

    private ReportColumnExamples() {
    }

    /** Without a column type the format follows from the value; a column type chooses another one. */
    static ReportGenerator columnTypes() {
        return report(ColumnTypes.class, List.of(
            new ColumnTypes("derived", 1200L, 1999.5, 1999.5, 0.75, 602_200_000.0, 2134, 123456789, 1001,
                LocalDate.of(2026, 1, 5), LocalDateTime.of(2026, 1, 5, 14, 30), true, "19.99*3")));
    }

    @Report(sheetName = "Column types")
    record ColumnTypes(
        @ReportColumn String text,
        @ReportColumn long wholeNumber,
        @ReportColumn(columnType = ColumnType.CURRENCY) double currency,
        @ReportColumn(columnType = ColumnType.ACCOUNTING) double accounting,
        @ReportColumn(columnType = ColumnType.FRACTION) double fraction,
        @ReportColumn(columnType = ColumnType.SCI_NOTATION) double scientific,
        @ReportColumn(columnType = ColumnType.ZIP) int zip,
        @ReportColumn(columnType = ColumnType.ZIP) int zipPlusFour,
        // A number that is not a quantity: written as text, so it is not summed or right-aligned.
        @ReportColumn(columnType = ColumnType.TEXT) int account,
        @ReportColumn LocalDate date,
        @ReportColumn LocalDateTime timestamp,
        @ReportColumn boolean yesOrNo,
        @ReportColumn(columnType = ColumnType.FORMULA) String formula
    ) {
    }

    /** A formatter converts the value before it is written. Here a duration becomes a number of hours. */
    static ReportGenerator formatter() {
        return report(Shift.class, List.of(
            new Shift("Ada", Duration.ofMinutes(450)),
            new Shift("Grace", null)));
    }

    @Report(sheetName = "Shifts")
    record Shift(
        @ReportColumn String name,
        @ReportColumn(columnHeader = "Hours", formatter = Hours.class) Duration worked
    ) {
    }

    /** Formatters also receive null, so they can replace it. */
    static final class Hours implements Function<Duration, Double> {
        @Override
        public Double apply(Duration duration) {
            return duration == null ? 0 : duration.toMinutes() / 60.0;
        }
    }

    /** The address of a link can use its own text and the values of other columns, even hidden ones. */
    static ReportGenerator links() {
        return report(Issue.class, List.of(
            new Issue("apache/poi", 101, "https://github.com/apache/poi"),
            new Issue("junit-team/junit-framework", 202, "https://github.com/junit-team/junit-framework")));
    }

    @Report(sheetName = "Issues")
    record Issue(
        @ReportColumn(display = false) String project,
        // Raw, because the slash in a project is part of the path.
        @ReportColumn(columnType = ColumnType.URL,
            urlFormattingText = "https://github.com/${raw:project}/issues/" + ReportColumn.THIS) int number,
        // Without a formatting text the value is both the address and the text.
        @ReportColumn(columnType = ColumnType.URL) String home
    ) {
    }

    /**
     * A template turns a value into an address. Values are escaped, except at the very start, where they supply the
     * beginning of the address, and with "raw:", for values that contain a path or are escaped already.
     */
    static ReportGenerator linkEscaping() {
        return report(Search.class, List.of(
            new Search("C&A 100%", "https://www.bing.com/search?q=", "guides/getting started", "guides/getting%20started", "ann@example.com", "localhost:8080")));
    }

    @Report(sheetName = "Searches")
    record Search(
        // https://www.bing.com/search?q=C%26A%20100%25
        @ReportColumn(columnType = ColumnType.URL, urlFormattingText = "${engine}${this}") String term,
        @ReportColumn(display = false) String engine,
        // https://example.com/guides%2Fgetting%20started
        @ReportColumn(columnType = ColumnType.URL, urlFormattingText = "https://example.com/${this}") String escaped,
        // https://example.com/guides/getting%20started
        @ReportColumn(columnType = ColumnType.URL, urlFormattingText = "https://example.com/${raw:this}") String raw,
        // The @ of an address and the colon before a port must not be escaped.
        @ReportColumn(columnType = ColumnType.URL, urlFormattingText = "mailto:${raw:this}") String contact,
        @ReportColumn(columnType = ColumnType.URL, urlFormattingText = "http://${raw:this}/status") String server
    ) {
    }

    /**
     * Identifiers place columns. Nothing is written to column B, so the table gets a blank column there with a
     * generated header. The column without an identifier comes last, and the hidden one is left out.
     */
    static ReportGenerator columnPlacement() {
        return report(Placed.class, List.of(new Placed("last", "C", "A", "never written")));
    }

    @Report(sheetName = "Placement")
    record Placed(
        @ReportColumn String unplaced,
        @ReportColumn(columnIdentifier = "C") String third,
        @ReportColumn(columnIdentifier = "A") String first,
        @ReportColumn(display = false) String internalNote
    ) {
    }

    /** Annotated getters become columns too, after the annotated fields. */
    static ReportGenerator getters() {
        return report(Employee.class, List.of(new Employee("Ada", "Lovelace"), new Employee("Grace", "Hopper")));
    }

    @Report(sheetName = "Employees")
    static final class Employee {
        @ReportColumn
        private final String firstName;
        @ReportColumn
        private final String lastName;

        Employee(String firstName, String lastName) {
            this.firstName = firstName;
            this.lastName = lastName;
        }

        @ReportColumn(columnHeader = "Initials")
        public String getInitials() {
            return firstName.substring(0, 1) + lastName.charAt(0);
        }
    }

    /** Any method without parameters can be a column, which suits values that a record computes. */
    static ReportGenerator computedColumns() {
        return report(OrderLine.class, List.of(new OrderLine("Keyboard", 2, 79.99), new OrderLine("Monitor", 1, 249)));
    }

    @Report(sheetName = "Order lines")
    record OrderLine(@ReportColumn String product, @ReportColumn int quantity, @ReportColumn double price) {
        @ReportColumn(columnType = ColumnType.ACCOUNTING)
        double total() {
            return quantity * price;
        }
    }

    /** A record needs nothing but the annotations; its components are the columns, in order. */
    static ReportGenerator records() {
        return report(City.class, List.of(new City("Oslo", 717_000), new City("Bergen", 291_000)));
    }

    @Report(sheetName = "Cities", title = "Largest cities", description = "Population, rounded")
    record City(@ReportColumn String name, @ReportColumn int population) {
    }

    /** The totals row is written below the records. Its label goes below the first column without a total. */
    static ReportGenerator totals() {
        return report(RegionSales.class, List.of(
            new RegionSales("North", LocalDate.of(2026, 1, 5), 12, 1199.88, 0.21),
            new RegionSales("South", LocalDate.of(2026, 1, 9), 7, 899.5, 0.18),
            new RegionSales("West", LocalDate.of(2026, 1, 7), 21, 2310, 0.25)));
    }

    @Report(sheetName = "Sales by region", totalsLabel = "All regions")
    record RegionSales(
        @ReportColumn String region,
        @ReportColumn(totalFunction = TotalsRowFunction.MAX) LocalDate lastOrder,
        @ReportColumn(totalFunction = TotalsRowFunction.SUM) int orders,
        @ReportColumn(columnType = ColumnType.ACCOUNTING, totalFunction = TotalsRowFunction.SUM) double amount,
        @ReportColumn(totalFunction = TotalsRowFunction.AVERAGE) double margin
    ) {
    }

    /**
     * Calculated columns come after the components, which need no annotations. Formulas use the headers of the report,
     * ignoring case, and other reports use the name of its table.
     */
    static ReportGenerator calculatedColumns() {
        return report(PricedLine.class, List.of(
            new PricedLine("Keyboard", 3, 79.5),
            new PricedLine("Monitor", 2, 249)))
            .applyReport(List.of(
                new Figure("Total of all orders", "SUM(Orders[AMOUNT])"),
                new Figure("Number of orders", "ROWS(Orders)")), Figure.class);
    }

    @Report(sheetName = "Order lines", tableName = "Orders")
    @CalculatedColumn(header = "AMOUNT", formula = "[@QUANTITY]*[@[UNIT PRICE]]",
        columnType = ColumnType.ACCOUNTING, totalFunction = TotalsRowFunction.SUM)
    @CalculatedColumn(header = "SHARE", formula = "[@AMOUNT]/SUM([AMOUNT])", columnType = ColumnType.DECIMAL)
    record PricedLine(String product, int quantity, double unitPrice) {
    }

    @Report(sheetName = "Figures")
    record Figure(
        @ReportColumn String figure,
        @ReportColumn(columnType = ColumnType.FORMULA) String value
    ) {
    }

    /** A number format replaces the one of the column type, also in the totals row. */
    static ReportGenerator numberFormats() {
        return report(Parcel.class, List.of(
            new Parcel(LocalDate.of(2026, 1, 5), 1.25, 9.9),
            new Parcel(LocalDate.of(2026, 1, 9), 12, 24.5)));
    }

    @Report(sheetName = "Parcels")
    @CalculatedColumn(header = "PER KG", formula = "[@PRICE]/[@WEIGHT]", numberFormat = "[$€] 0.00")
    record Parcel(
        @ReportColumn(numberFormat = "yyyy-mm-dd") LocalDate sent,
        @ReportColumn(numberFormat = "0.00 \"kg\"", totalFunction = TotalsRowFunction.SUM) double weight,
        @ReportColumn(numberFormat = "[$€] 0.00", totalFunction = TotalsRowFunction.SUM) double price
    ) {
    }

    /** Without annotations, every component is a column and the sheet is called "Product Review". */
    static ReportGenerator plainRecords() {
        return report(ProductReview.class, List.of(
            new ProductReview("Keyboard", 4.5, LocalDate.of(2026, 1, 5)),
            new ProductReview("Monitor", 3.8, LocalDate.of(2026, 1, 9))));
    }

    record ProductReview(String product, double averageRating, LocalDate lastReviewed) {
    }

    private static <T> ReportGenerator report(Class<T> reportClass, List<T> rows) {
        return ReportGenerator.createReport(rows, reportClass);
    }
}
