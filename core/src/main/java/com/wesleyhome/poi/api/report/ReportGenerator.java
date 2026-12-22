package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.report.annotations.Report;
import org.apache.poi.ss.usermodel.Workbook;

/**
 * Writes reports into one workbook. Each report is a table with an optional title and description, on the sheet that its
 * configuration names. Reports with the same sheet name go below each other.
 */
public interface ReportGenerator {

    /**
     * Writes a report on an annotated class into a new workbook. More reports can follow.
     *
     * @param data        the records, one for each row
     * @param reportClass a class or record with a {@link Report} annotation
     */
    static <T> ReportGenerator createReport(Iterable<? extends T> data, Class<T> reportClass) {
        return createNewWorkbook().applyReport(data, reportClass);
    }

    /**
     * Writes a report into a new workbook. More reports can follow.
     *
     * @param data                the records, one for each row
     * @param reportConfiguration describes the columns, the heading and the look
     */
    static <T> ReportGenerator createReport(Iterable<? extends T> data, ReportConfiguration<T> reportConfiguration) {
        return createNewWorkbook().applyReport(data, reportConfiguration);
    }

    /** Creates a generator without any reports. */
    static ReportGenerator createNewWorkbook() {
        return new DefaultReportGenerator();
    }

    /**
     * Adds a report on an annotated class.
     *
     * @param data        the records, one for each row
     * @param reportClass a class or record with a {@link Report} annotation
     * @throws IllegalArgumentException if Excel could not open the report, or an annotation is wrong. Nothing of the report
     *                                  is written then, and the generator can still be used.
     */
    default <T> ReportGenerator applyReport(Iterable<? extends T> data, Class<T> reportClass) {
        return applyReport(data, new AnnotatedReportConfiguration<>(reportClass));
    }

    /**
     * Adds a report. An exception from the caller's code, such as a formatter, leaves the generator usable as well, but
     * one from {@link ReportConfiguration#applyStyleAndValueToCell} can leave a part of the report on the sheet.
     *
     * <p>Texts that are too long and formulas that cannot be read are refused as well, but not if applyStyleAndValueToCell
     * is overridden, since it may write something else. {@link #createWorkbook()} fails for those. It is also what checks
     * formulas with a square bracket, which can refer to tables that come later.
     *
     * @param data                the records, one for each row
     * @param reportConfiguration describes the columns, the heading and the look
     * @throws IllegalArgumentException if Excel could not open the report
     */
    <T> ReportGenerator applyReport(Iterable<? extends T> data, ReportConfiguration<T> reportConfiguration);

    /** Creates the workbook with all reports. Closing it is up to the caller. */
    Workbook createWorkbook();
}
