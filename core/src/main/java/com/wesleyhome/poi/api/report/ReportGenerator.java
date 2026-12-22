package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.WorkbookGenerator;
import com.wesleyhome.poi.api.WorkbookType;
import com.wesleyhome.poi.api.internal.DefaultWorkbookGenerator;
import com.wesleyhome.poi.api.internal.WorkbookWriter;
import com.wesleyhome.poi.api.report.annotations.Report;
import org.apache.poi.ss.usermodel.Workbook;

import java.io.IOException;
import java.io.OutputStream;
import java.nio.file.Path;

/**
 * Writes reports into one workbook. Each report is a table with an optional title and description, on the sheet that its
 * configuration names. Reports with the same sheet name go below each other. For sheets and rows that are not reports in
 * the same workbook, see {@link #into}.
 */
public interface ReportGenerator {

    /**
     * Writes a report on an annotated class, or on any record or Kotlin data class, into a new workbook. More reports can follow.
     *
     * @param data        the records, one for each row
     * @param reportClass a record, a Kotlin data class, or a class with a {@link Report} annotation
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
        return into(WorkbookGenerator.createNewWorkbook());
    }

    /**
     * Creates a generator that writes its reports into this workbook, next to whatever else is in it. Both can be used in
     * turns, and it does not matter which of them creates the workbook in the end.
     *
     * <ul>
     * <li>If the workbook has a sheet with the name that a report asks for, the report starts below the last row of that sheet,
     *     with one blank row between them. A new or empty sheet starts with the report.</li>
     * <li>After a report, its sheet is the current one, so {@code workbook.nextRow()} goes to the row below it.</li>
     * <li>The table names of both must differ, and tables without a name are counted together. Formulas can refer to the
     *     tables and sheets of both.</li>
     * <li>A report finds a style by its name first among those that it defines itself, which nothing else sees, and then among
     *     those of the workbook. So a built-in style such as DATE that the workbook redefined changes the columns of the
     *     report as well. The default styles of the title and the description are the own ones of the report.</li>
     * <li>The columns of a report become as wide as the widest cell in them that is not merged, also above the report.</li>
     * </ul>
     *
     * @throws IllegalArgumentException if the workbook is not of the type {@link WorkbookType#EXCEL_OPEN}, because the others
     *                                  cannot have tables
     */
    static ReportGenerator into(WorkbookGenerator workbook) {
        return new DefaultReportGenerator((DefaultWorkbookGenerator) workbook);
    }

    /**
     * Adds a report on an annotated class, or on any record or Kotlin data class.
     *
     * @param data        the records, one for each row
     * @param reportClass a record, a Kotlin data class, or a class with a {@link Report} annotation
     * @throws IllegalArgumentException if Excel could not open the report, or an annotation is wrong. Nothing of the report
     *                                  is written then, and the generator can still be used.
     * @throws IllegalStateException if a table of the workbook is still open
     */
    default <T> ReportGenerator applyReport(Iterable<? extends T> data, Class<T> reportClass) {
        return applyReport(data, new AnnotatedReportConfiguration<>(reportClass));
    }

    /**
     * Adds a report. If the caller's code throws an exception, such as a formatter or an override of
     * {@link ReportConfiguration#applyStyleAndValueToCell}, nothing of the report is left and the generator can still be used.
     *
     * <p>Texts that are too long, formulas that cannot be read and names of styles that do not exist are not refused here if
     * applyStyleAndValueToCell is overridden, since it may write anything. {@link #createWorkbook()} fails for those, and then
     * also for everything else in the workbook. It is also what checks formulas with a square bracket, which can refer to
     * tables that come later.
     *
     * @param data                the records, one for each row
     * @param reportConfiguration describes the columns, the heading and the look
     * @throws IllegalArgumentException if Excel could not open the report
     * @throws IllegalStateException if a table of the workbook is still open
     */
    <T> ReportGenerator applyReport(Iterable<? extends T> data, ReportConfiguration<T> reportConfiguration);

    /**
     * Creates the workbook with all reports, and everything else that is in it. The caller closes it. For a file that needs nothing more from POI,
     * {@link #writeTo(Path)} is shorter.
     */
    Workbook createWorkbook();

    /**
     * Creates the workbook like {@link #createWorkbook()} and saves it, in place of any file that is there. If anything fails, that file
     * stays as it was. Until the new one is complete, it has a temporary name in the same directory.
     *
     * @throws IOException if the directory does not exist, the disk is full, or the file is open in a program that locks it,
     *                     such as Excel
     */
    default void writeTo(Path file) throws IOException {
        WorkbookWriter.write(createWorkbook(), file);
    }

    /**
     * Creates the workbook like {@link #createWorkbook()} and writes it to the stream, which stays open.
     *
     * @throws IOException if writing to the stream fails
     */
    default void writeTo(OutputStream out) throws IOException {
        WorkbookWriter.write(createWorkbook(), out);
    }
}
