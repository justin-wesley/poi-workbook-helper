package com.wesleyhome.poi.api.report.annotations;

import com.wesleyhome.poi.api.TableStyle;
import com.wesleyhome.poi.api.report.DefaultReportStyler;
import com.wesleyhome.poi.api.report.ReportStyler;

import java.lang.annotation.*;

import static com.wesleyhome.poi.api.TableStyle.TABLE_STYLE_MEDIUM_6;

/**
 * Describes the report that a class or record stands for. Its columns are the members with {@link ReportColumn}. Records
 * can do without both: a record without this annotation goes to a sheet with its name split into words, such as "Order Line"
 * for OrderLine, and all components are columns if no member has a {@link ReportColumn}. Once one has it, every other
 * component that is to stay a column needs it too. Kotlin data classes work like records. {@link CalculatedColumn} adds columns with formulas.
 */
@Target({ElementType.TYPE})
@Retention(RetentionPolicy.RUNTIME)
@Documented
public @interface Report {

    /** Stands for a text that is not set. */
    String NULL = "__NULL__";

    /**
     * The sheet to write to, by default the simple name of the class. Excel shows at most 31 characters, and spaces for
     * characters it does not allow.
     */
    String sheetName() default NULL;

    /** The text above the table, by default the name of the sheet. Empty for a report without a title. */
    String title() default NULL;

    /** The text below the title. By default there is none. */
    String description() default NULL;

    /** Defines the styles of the title and the description, and can redefine the formats. Needs a no-argument constructor. */
    Class<? extends ReportStyler> styler() default DefaultReportStyler.class;

    /**
     * The text of the totals row, which a report has if a column sets {@link ReportColumn#totalFunction()}. It goes below the
     * first column without a total, so there is none if every column has one. Empty for a totals row without a text.
     */
    String totalsLabel() default "Total";

    /**
     * The name of the table for formulas, such as {@code SUM(Orders[TOTAL])} in another report. By default it is the next free
     * one of Table1, Table2 and so on. For the rules see {@link com.wesleyhome.poi.api.TableConfiguration#getTableName()}. Every
     * table of a workbook needs a different name, so to write this report twice, override {@code getTableConfiguration()} of
     * its {@link com.wesleyhome.poi.api.report.AnnotatedReportConfiguration}.
     */
    String tableName() default NULL;

    /**
     * Whether the header stays in view while the records scroll, together with the title and description above it. Excel can
     * freeze only the top of a sheet, so this makes the report fail if there are rows above it already. Reports that follow on the
     * same sheet scroll below this header. It replaces rows that were frozen with {@code withFrozenRows}, but not columns.
     */
    boolean freezeHeader() default false;

    /** The colors of the table. */
    TableStyle tableStyle() default TABLE_STYLE_MEDIUM_6;
}
