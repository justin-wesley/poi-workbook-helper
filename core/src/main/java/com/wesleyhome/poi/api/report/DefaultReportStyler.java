package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.CellStyler;

/**
 * A bold title in size 28 and an italic description in size 10. Extend this to change one of them, or to redefine a
 * built-in style such as DATE for a report.
 */
public class DefaultReportStyler implements ReportStyler {

    /** The name of the style of the title. */
    protected static final String REPORT_TITLE = "REPORT_TITLE";
    /** The name of the style of the description. */
    protected static final String REPORT_DESCRIPTION_DETAILS = "REPORT_DESCRIPTION_DETAILS";

    @Override
    public String getReportTitleStyleName() {
        return REPORT_TITLE;
    }

    @Override
    public String getDescriptionStyleName() {
        return REPORT_DESCRIPTION_DETAILS;
    }

    /**
     * Defines the styles of the title and the description. After a call to this from a subclass, the styler is still
     * without any styling, so what the subclass saves next is based on neither of them.
     */
    @Override
    public void createStyles(CellStyler cellStyler) {
        cellStyler.reset().withBoldFont().withFontSize(28).as(REPORT_TITLE);
        cellStyler.reset().withItalicFont().withFontSize(10).as(REPORT_DESCRIPTION_DETAILS);
        cellStyler.reset();
    }
}
