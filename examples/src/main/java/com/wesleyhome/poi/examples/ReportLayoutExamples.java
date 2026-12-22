package com.wesleyhome.poi.examples;

import com.wesleyhome.poi.api.CellStyler;
import com.wesleyhome.poi.api.TableStyle;
import com.wesleyhome.poi.api.report.AnnotatedReportConfiguration;
import com.wesleyhome.poi.api.report.ReportGenerator;
import com.wesleyhome.poi.api.report.DefaultReportStyler;
import com.wesleyhome.poi.api.report.ReportConfiguration;
import com.wesleyhome.poi.api.report.ReportStyler;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Workbook;

import java.util.List;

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
    static Workbook customStyle() {
        return ReportGenerator.createReport(List.of(new StyledSale("Keyboard", 12), new StyledSale("Monitor", 3)), StyledSale.class)
            .createWorkbook();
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

    /** Every report keeps the look of its own styler, also when stylers use the same style names. */
    static Workbook differentStyles() {
        return ReportGenerator.createNewWorkbook()
            .applyReport(NORTH, titled("North", IndexedColors.GREEN))
            .applyReport(SOUTH, titled("South", IndexedColors.ORANGE))
            .createWorkbook();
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
    static Workbook withoutHeading() {
        return ReportGenerator.createReport(List.of(new PlainSale("Keyboard", 12)), PlainSale.class).createWorkbook();
    }

    @Report(sheetName = "Sales", title = "")
    record PlainSale(@ReportColumn String product, @ReportColumn int sold) {
    }

    /** Reports with the same sheet name are stacked on that sheet. */
    static Workbook oneSheet() {
        return ReportGenerator.createNewWorkbook()
            .applyReport(NORTH, sales("Sales", "North"))
            .applyReport(SOUTH, sales("Sales", "South"))
            .createWorkbook();
    }

    /** Reports with different sheet names get their own sheets. A later report can return to an earlier sheet. */
    static Workbook severalSheets() {
        return ReportGenerator.createNewWorkbook()
            .applyReport(NORTH, sales("North", "January"))
            .applyReport(SOUTH, sales("South", "January"))
            .applyReport(NORTH, sales("North", "February"))
            .createWorkbook();
    }

    /** Each report in a workbook can be of another class. */
    static Workbook severalClasses() {
        return ReportGenerator.createReport(NORTH, Sale.class)
            .applyReport(List.of(new Product("Keyboard", 79.99), new Product("Monitor", 249)), Product.class)
            .createWorkbook();
    }

    @Report(sheetName = "Products")
    record Product(@ReportColumn String name, @ReportColumn double price) {
    }

    /** Without records the table keeps its headers and gets one blank row. */
    static Workbook emptyReport() {
        return ReportGenerator.createReport(List.of(), Sale.class).createWorkbook();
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
