package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.internal.WorkbookWriter;
import com.wesleyhome.poi.api.report.annotations.Report;
import org.apache.poi.ss.usermodel.Workbook;

import java.io.IOException;
import java.io.OutputStream;
import java.nio.file.Path;

/**
 * Writes reports into one workbook. Each report is a table with an optional title and description, on the sheet that its
 * configuration names. Reports with the same sheet name go below each other.
 */
public interface ReportGenerator {

    /**
     * Writes a report on an annotated class or on any record into a new workbook. More reports can follow.
     *
     * @param data        the records, one for each row
     * @param reportClass a record, or a class with a {@link Report} annotation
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
     * Adds a report on an annotated class or on any record.
     *
     * @param data        the records, one for each row
     * @param reportClass a record, or a class with a {@link Report} annotation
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

    /**
     * Creates the workbook with all reports. The caller closes it. For a file that needs nothing more from POI,
     * {@link #writeTo(Path)} is shorter.
     */
    Workbook createWorkbook();

    /**
     * Creates the workbook with all reports and saves it, in place of any file that is there. If anything fails, that file
     * stays as it was. Until the new one is complete, it has a temporary name in the same directory.
     *
     * @throws IOException if the directory does not exist, the disk is full, or the file is open in a program that locks it,
     *                     such as Excel
     */
    default void writeTo(Path file) throws IOException {
        WorkbookWriter.write(createWorkbook(), file);
    }

    /**
     * Creates the workbook with all reports and writes it to the stream, which stays open.
     *
     * @throws IOException if writing to the stream fails
     */
    default void writeTo(OutputStream out) throws IOException {
        WorkbookWriter.write(createWorkbook(), out);
    }
}
