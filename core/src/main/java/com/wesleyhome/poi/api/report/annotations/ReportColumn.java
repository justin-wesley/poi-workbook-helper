package com.wesleyhome.poi.api.report.annotations;

import com.wesleyhome.poi.api.TotalsRowFunction;
import com.wesleyhome.poi.api.report.ColumnType;
import com.wesleyhome.poi.api.report.IdentityFormatter;

import java.lang.annotation.*;
import java.util.function.Function;

/**
 * Makes a field, a record component, or a method without parameters a column of the report. A getter stands for its
 * property, and any other method for one with its own name. When both a field and its getter are annotated, the field
 * is used. In a record without any of these, all components are columns. Once any member has one, only those members are, besides any {@link CalculatedColumn}:
 * to change one column, for example its {@link #columnHeader()} or {@link #totalFunction()}, add this to every other component
 * that is to stay a column.
 */
@Target({ElementType.FIELD, ElementType.METHOD})
@Retention(RetentionPolicy.RUNTIME)
@Documented
public @interface ReportColumn {

    /** Stands for a text that is not set. */
    String NULL = "__NULL__";
    /** Stands for the value of the column in {@link #urlFormattingText()}. */
    String THIS = "${this}";

    /**
     * The header, unique within the report ignoring case and of at most 255 characters. By default the words of
     * the property name in capitals: HOME URL for homeURL, and MAX VALUE for MAX_VALUE.
     */
    String columnHeader() default NULL;

    /**
     * The letters of the sheet column to write to, from "A" to "XFD". A gap between columns becomes a blank table column
     * with a generated header. Columns without an identifier follow the others: first the fields and record components
     * in declaration order, then the methods by property name. In both groups inherited ones come first.
     */
    String columnIdentifier() default NULL;

    /** What to write to the cells, and in which format. By default this follows from each value. */
    ColumnType columnType() default ColumnType.DERIVED;

    /**
     * A number format that replaces the one of the {@link #columnType()}, such as {@code 0.0 "kg"} or {@code yyyy-mm-dd}, see
     * {@link com.wesleyhome.poi.api.Styleable#withNumberFormat(String)}. The total of the column has it too.
     */
    String numberFormat() default NULL;

    /**
     * What the totals row shows below this column. The report has a totals row if any displayed column sets this, with the
     * {@link Report#totalsLabel()} below the first column that does not. A total has the number format of its column, and
     * leaves out rows that a filter hides.
     * <p>
     * Texts, links, booleans and ZIP codes can only be counted, and dates have no {@link TotalsRowFunction#SUM}. Anything
     * else makes the report fail, unless the type is not known because of a {@link #formatter()}, a property such as an
     * Object, or a report that overrides {@code applyStyleAndValueToCell}. The values that are no numbers are ignored then.
     * {@link TotalsRowFunction#AVERAGE}, {@link TotalsRowFunction#MIN} and {@link TotalsRowFunction#MAX} are left blank without
     * any value, as in an empty report, and {@link TotalsRowFunction#STD_DEV} with fewer than two.
     * <p>
     * A report configuration whose {@code getTableConfiguration()} returns totals of its own replaces all of these.
     */
    TotalsRowFunction totalFunction() default TotalsRowFunction.NONE;

    /**
     * Converts the property's value, which may be null, before anything else uses it: the cell, a
     * {@link ColumnType#DERIVED} type, and links that refer to this column. Needs a no-argument constructor.
     */
    Class<? extends Function<?, ?>> formatter() default IdentityFormatter.class;

    /**
     * The address of a {@link ColumnType#URL} column, whose value is the link text. Without this the value is the
     * address as well, unchanged.
     * <p>
     * In the address, {@link #THIS} stands for the value of this column and <code>${property}</code> for that of another
     * column, displayed or not. How a value is inserted depends on where it stands:
     * <ul>
     * <li>At the very start it supplies the beginning of the address, so it is inserted as it is.</li>
     * <li>Anywhere else it is escaped as part of an address: "C&amp;A 100%" becomes "C%26A%20100%25". Only letters, digits
     * and <code>- . _ ~</code> stay as they are.</li>
     * <li>As <code>${raw:property}</code> or <code>${raw:this}</code> it is inserted as it is anywhere, for a value that
     * is escaped already or that contains a path or a query. A host or a port always needs this, as in
     * <code>https://${raw:host}/x</code>, because Excel does not open a file with an escaped host.</li>
     * </ul>
     * For example, <code>${site}/search?q=${this}</code> keeps the site and escapes the search term. An address that is
     * not valid makes the report fail.
     */
    String urlFormattingText() default NULL;

    /** False for a column that only links refer to. It takes no space in the sheet. */
    boolean display() default true;
}
