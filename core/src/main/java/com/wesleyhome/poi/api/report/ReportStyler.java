package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.CellStyler;

/** Defines the styles of a report. A class that is named in an annotation needs a no-argument constructor. */
public interface ReportStyler {

    /**
     * Defines named styles for this report, on top of the built-in and the default ones. Redefining a built-in style such
     * as DATE changes the cells of that type in this report only. Other reports in the workbook do not know these names,
     * and can use the same ones for other styles.
     *
     * <p>A style replaces the one of the same name entirely, with its number format. So a DATE style needs
     * {@link CellStyler#withDateFormat()} as well.
     *
     * @param cellStyler a styler without any styling. Call {@link CellStyler#reset()} before each further style.
     */
    void createStyles(CellStyler cellStyler);

    /** The name of the style of the description. */
    String getDescriptionStyleName();

    /** The name of the style of the title. */
    String getReportTitleStyleName();
}
