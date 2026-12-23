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
import java.util.function.Supplier;
import java.util.stream.Stream;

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

    /**
     * Writes a report into a new workbook of the type {@link WorkbookType#EXCEL_STREAM}, and reads each record only while that is written,
     * see {@link #applyStreamedReport(Iterable, ReportConfiguration)}. For very many records.
     *
     * <pre>{@code
     * ReportGenerator.createStreamedReport(orders, Order.class).writeTo(file);
     * }</pre>
     *
     * @param data        the records, one for each row, which must start from the beginning for each workbook
     * @param reportClass a record, a Kotlin data class, or a class with a {@link Report} annotation
     */
    static <T> ReportGenerator createStreamedReport(Iterable<? extends T> data, Class<T> reportClass) {
        return createStreamedWorkbook().applyStreamedReport(data, reportClass);
    }

    /** Does the same as {@link #createStreamedReport(Iterable, Class)} for a report that the configuration describes. */
    static <T> ReportGenerator createStreamedReport(Iterable<? extends T> data, ReportConfiguration<T> reportConfiguration) {
        return createStreamedWorkbook().applyStreamedReport(data, reportConfiguration);
    }

    /**
     * Does the same as {@link #createStreamedReport(Iterable, Class)} for a stream that has to be closed, such as the result of a database query.
     *
     * <pre>{@code
     * ReportGenerator.createStreamedReportFrom(repository::streamAll, Order.class).writeTo(file);
     * }</pre>
     *
     * @param streams     is asked for a new stream each time that a workbook is created, see
     *                    {@link #applyStreamedReportFrom(Supplier, ReportConfiguration)}
     * @param reportClass a record, a Kotlin data class, or a class with a {@link Report} annotation
     */
    static <T> ReportGenerator createStreamedReportFrom(Supplier<? extends Stream<? extends T>> streams, Class<T> reportClass) {
        return createStreamedWorkbook().applyStreamedReportFrom(streams, reportClass);
    }

    /** Does the same as {@link #createStreamedReportFrom(Supplier, Class)} for a report that the configuration describes. */
    static <T> ReportGenerator createStreamedReportFrom(Supplier<? extends Stream<? extends T>> streams, ReportConfiguration<T> reportConfiguration) {
        return createStreamedWorkbook().applyStreamedReportFrom(streams, reportConfiguration);
    }

    private static ReportGenerator createStreamedWorkbook() {
        return into(WorkbookGenerator.createNewWorkbook(WorkbookType.EXCEL_STREAM));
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
     * @throws IllegalArgumentException if the workbook is of the type {@link WorkbookType#EXCEL_BIN}, which cannot have tables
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
     * <p>If a getter or a formatter throws one, the message of the new exception names the property and the record, and the original one is its
     * cause. It is an {@link IllegalArgumentException} or a {@link NullPointerException} if the original one is, and an
     * {@link IllegalStateException} for all others.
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

    /** Adds a report as {@link #applyStreamedReport(Iterable, ReportConfiguration)} does, on an annotated class, or on any record or Kotlin data class. */
    default <T> ReportGenerator applyStreamedReport(Iterable<? extends T> data, Class<T> reportClass) {
        return applyStreamedReport(data, new AnnotatedReportConfiguration<>(reportClass));
    }

    /**
     * Adds a report whose records are read while the workbook is written, one after the other, and not kept. For very many records. In a
     * workbook of the type {@link WorkbookType#EXCEL_STREAM}, the memory does not grow with their number, except for links, which POI
     * keeps. The other type can use this as well, but POI keeps its whole workbook in memory. The file is the same as that of
     * {@link #applyReport(Iterable, ReportConfiguration)}.
     *
     * <ul>
     * <li><strong>The records are read later</strong>, each time that a workbook is created, by {@code createWorkbook()} or {@code writeTo(...)},
     *     so what they come from must still be open. The getters, the formatters and {@link ReportConfiguration#applyStyleAndValueToCell} run
     *     then too. They can only write the row of their record, and cannot define styles.</li>
     * <li><strong>A record that cannot be written fails then</strong>, after others are written already. {@code writeTo(Path)} keeps the file
     *     that was there. What is wrong with the report itself still fails here, except for mistakes in an overridden applyStyleAndValueToCell.</li>
     * <li><strong>Nothing can follow on its sheet</strong>, also no other report. It can go below others, and other sheets can have more.</li>
     * <li>Excel takes only 65,530 links on a sheet. The values after that are written without one, as in every report.</li>
     * </ul>
     *
     * @param data                the records, one for each row, which must start from the beginning for each workbook. Creating a workbook fails with
     *                            an {@link IllegalStateException} if they return the same iterator as before. Other sources that can be read only once
     *                            are not noticed: a second workbook would then have none of the records
     * @param reportConfiguration describes the columns, the heading and the look
     * @throws IllegalArgumentException if Excel could not open the report, whatever its records are. Nothing of it is written then, and the
     *                                  generator can still be used
     * @throws IllegalStateException    if a table of the workbook is still open, or the sheet has streamed rows already
     */
    <T> ReportGenerator applyStreamedReport(Iterable<? extends T> data, ReportConfiguration<T> reportConfiguration);

    /** Adds a report as {@link #applyStreamedReportFrom(Supplier, ReportConfiguration)} does, on an annotated class, or on any record or Kotlin data class. */
    default <T> ReportGenerator applyStreamedReportFrom(Supplier<? extends Stream<? extends T>> streams, Class<T> reportClass) {
        return applyStreamedReportFrom(streams, new AnnotatedReportConfiguration<>(reportClass));
    }

    /**
     * Adds a report as {@link #applyStreamedReport(Iterable, ReportConfiguration)} does, for a stream that has to be closed, such as the result of a
     * database query.
     *
     * @param streams             is asked for a new stream each time that a workbook is created. It must open the source itself. The stream is closed
     *                            after its last record, and also if anything fails
     * @param reportConfiguration describes the columns, the heading and the look
     * @throws IllegalArgumentException if Excel could not open the report, whatever its records are
     * @throws IllegalStateException    if a table of the workbook is still open, or the sheet has streamed rows already
     */
    <T> ReportGenerator applyStreamedReportFrom(Supplier<? extends Stream<? extends T>> streams, ReportConfiguration<T> reportConfiguration);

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
