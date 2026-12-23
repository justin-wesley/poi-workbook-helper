package com.wesleyhome.poi.examples;

import com.wesleyhome.poi.api.CellStyler;
import com.wesleyhome.poi.api.TableStyle;
import com.wesleyhome.poi.api.TotalsRowFunction;
import com.wesleyhome.poi.api.WorkbookGenerator;
import com.wesleyhome.poi.api.report.AnnotatedReportConfiguration;
import com.wesleyhome.poi.api.report.ReportGenerator;
import com.wesleyhome.poi.api.report.DefaultReportStyler;
import com.wesleyhome.poi.api.report.ReportConfiguration;
import com.wesleyhome.poi.api.report.ReportStyler;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import org.apache.poi.ss.usermodel.IndexedColors;

import java.util.List;
import java.util.stream.IntStream;

/** How reports look, and how they share a workbook. */
final class ReportLayoutExamples {

    private static final List<Sale> NORTH = List.of(new Sale("Keyboard", 12), new Sale("Monitor", 3));
    private static final List<Sale> SOUTH = List.of(new Sale("Keyboard", 7));

    private ReportLayoutExamples() {
    }

    @Report(sheetName = "Sales")
    record Sale(@ReportColumn String product, @ReportColumn int sold) {
    }

    /** A styler sets the look of the title and description, and a table style that of the table. */
    static ReportGenerator customStyle() {
        return ReportGenerator.createReport(List.of(new StyledSale("Keyboard", 12), new StyledSale("Monitor", 3)), StyledSale.class);
    }

    @Report(sheetName = "Sales", title = "Sales", description = "Units sold in January",
        styler = GreenTitle.class, tableStyle = TableStyle.TABLE_STYLE_MEDIUM_7)
    record StyledSale(@ReportColumn String product, @ReportColumn int sold) {
    }

    static final class GreenTitle implements ReportStyler {
        @Override
        public void createStyles(CellStyler styler) {
            styler.reset().withBoldFont().withFontSize(18).withFontColor(IndexedColors.GREEN).as("GREEN_TITLE");
            styler.reset().withItalicFont().withFontColor(IndexedColors.GREY_50_PERCENT).as("GREY_DESCRIPTION");
        }

        @Override
        public String getReportTitleStyleName() {
            return "GREEN_TITLE";
        }

        @Override
        public String getDescriptionStyleName() {
            return "GREY_DESCRIPTION";
        }
    }

    /** The title and the header stay in view while the records scroll. */
    static ReportGenerator frozenHeader() {
        return ReportGenerator.createReport(IntStream.rangeClosed(1, 200).mapToObj(number -> new Ticket(number, "Ticket " + number)).toList(), Ticket.class);
    }

    @Report(sheetName = "Tickets", freezeHeader = true)
    record Ticket(int number, String subject) {
    }

    /**
     * Records that are read and written one after the other, and are never all in memory. This could be a query of a database. The
     * stream is opened for each workbook, and closed after its last record.
     */
    static ReportGenerator streamedRecords() {
        return ReportGenerator.createStreamedReportFrom(() -> IntStream.rangeClosed(1, 20_000).mapToObj(day -> new Reading(day, day * 37 % 1000 / 10.0)), Reading.class);
    }

    @Report(sheetName = "Readings", freezeHeader = true)
    record Reading(@ReportColumn int number, @ReportColumn(totalFunction = TotalsRowFunction.AVERAGE) double temperature) {
    }

    /** Every report keeps the look of its own styler, also when stylers use the same style names. */
    static ReportGenerator differentStyles() {
        return ReportGenerator.createReport(NORTH, titled("North", IndexedColors.GREEN))
            .applyReport(SOUTH, titled("South", IndexedColors.ORANGE));
    }

    private static ReportConfiguration<Sale> titled(String title, IndexedColors color) {
        return new AnnotatedReportConfiguration<>(Sale.class) {
            @Override
            public String getReportTitle() {
                return title;
            }

            @Override
            protected ReportStyler initializeReportStyler() {
                return new DefaultReportStyler() {
                    @Override
                    public void createStyles(CellStyler styler) {
                        styler.reset().withBoldFont().withFontSize(18).withFontColor(color).as(REPORT_TITLE);
                    }
                };
            }
        };
    }

    /** An empty title leaves only the table. */
    static ReportGenerator withoutHeading() {
        return ReportGenerator.createReport(List.of(new PlainSale("Keyboard", 12)), PlainSale.class);
    }

    @Report(sheetName = "Sales", title = "")
    record PlainSale(@ReportColumn String product, @ReportColumn int sold) {
    }

    /** Reports with the same sheet name are stacked on that sheet. */
    static ReportGenerator oneSheet() {
        return ReportGenerator.createNewWorkbook()
            .applyReport(NORTH, sales("Sales", "North"))
            .applyReport(SOUTH, sales("Sales", "South"));
    }

    /** Reports with different sheet names get their own sheets. A later report can return to an earlier sheet. */
    static ReportGenerator severalSheets() {
        return ReportGenerator.createNewWorkbook()
            .applyReport(NORTH, sales("North", "January"))
            .applyReport(SOUTH, sales("South", "January"))
            .applyReport(NORTH, sales("North", "February"));
    }

    /** Each report in a workbook can be of another class. */
    static ReportGenerator severalClasses() {
        return ReportGenerator.createReport(NORTH, Sale.class)
            .applyReport(List.of(new Product("Keyboard", 79.99), new Product("Monitor", 249)), Product.class);
    }

    @Report(sheetName = "Products")
    record Product(@ReportColumn String name, @ReportColumn double price) {
    }

    /**
     * A report below a note, next to a sheet that was written by hand. Its formula refers to the table of the report. The note
     * is merged, because it would make the first column of the report as wide as itself.
     */
    static ReportGenerator nextToOtherSheets() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        workbook.sheet("Summary")
            .nextCell().havingValue("Units sold")
            .nextCell().withFormula("SUM(UnitsSold[SOLD])");
        workbook.sheet("Details").nextCell().havingValue("Only the shops in the north").mergeWithNextXCells(3);
        return ReportGenerator.into(workbook).applyReport(List.of(new SaleDetail("Keyboard", 12), new SaleDetail("Monitor", 3)), SaleDetail.class);
    }

    @Report(sheetName = "Details", tableName = "UnitsSold")
    record SaleDetail(@ReportColumn String product, @ReportColumn int sold) {
    }

    /** Without records the table keeps its headers and gets one blank row. */
    static ReportGenerator emptyReport() {
        return ReportGenerator.createReport(List.of(), Sale.class);
    }

    /** Overrides what the annotation says, for names known only at run time. */
    private static ReportConfiguration<Sale> sales(String sheetName, String title) {
        return new AnnotatedReportConfiguration<>(Sale.class) {
            @Override
            public String getReportSheetName() {
                return sheetName;
            }

            @Override
            public String getReportTitle() {
                return title;
            }
        };
    }
}
