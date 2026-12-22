package com.wesleyhome.poi.examples;

import com.wesleyhome.poi.api.CellStyler;
import com.wesleyhome.poi.api.TableStyle;
import com.wesleyhome.poi.api.report.AnnotatedReportConfiguration;
import com.wesleyhome.poi.api.report.DefaultReportGenerator;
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
        return new DefaultReportGenerator()
            .applyReport(List.of(new StyledSale("Keyboard", 12), new StyledSale("Monitor", 3)),
                new AnnotatedReportConfiguration<>(StyledSale.class))
            .create();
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

    /** Reports with the same sheet name are stacked on that sheet. */
    static Workbook oneSheet() {
        return new DefaultReportGenerator()
            .applyReport(NORTH, sales("Sales", "North"))
            .applyReport(SOUTH, sales("Sales", "South"))
            .create();
    }

    /** Reports with different sheet names get their own sheets. A later report can return to an earlier sheet. */
    static Workbook severalSheets() {
        return new DefaultReportGenerator()
            .applyReport(NORTH, sales("North", "January"))
            .applyReport(SOUTH, sales("South", "January"))
            .applyReport(NORTH, sales("North", "February"))
            .create();
    }

    /** Without records the table keeps its headers and gets one blank row. */
    static Workbook emptyReport() {
        return new DefaultReportGenerator()
            .applyReport(List.of(), new AnnotatedReportConfiguration<>(Sale.class))
            .create();
    }

    /** Overrides what the annotation says, for names known only at run time. */
    private static ReportConfiguration<Sale> sales(String sheetName, String title) {
        return new AnnotatedReportConfiguration<>(Sale.class) {
            @Override
            protected String initializeSheetName() {
                return sheetName;
            }

            @Override
            protected String initializeReportTitle() {
                return title;
            }

            @Override
            protected String initializeReportDescription() {
                return null;
            }
        };
    }
}
