package com.wesleyhome.poi.api.report.annotations;

import com.wesleyhome.poi.api.TotalsRowFunction;
import com.wesleyhome.poi.api.report.ColumnType;

import java.lang.annotation.Documented;
import java.lang.annotation.ElementType;
import java.lang.annotation.Repeatable;
import java.lang.annotation.Retention;
import java.lang.annotation.RetentionPolicy;
import java.lang.annotation.Target;

/**
 * Adds a column that Excel calculates to the report of a class or record.
 *
 * <pre>{@code
 * @CalculatedColumn(header = "AMOUNT", formula = "[@QUANTITY]*[@[UNIT PRICE]]",
 *     columnType = ColumnType.CURRENCY, totalFunction = TotalsRowFunction.SUM)
 * record Order(String product, int quantity, double unitPrice) {}
 * }</pre>
 *
 * Such columns come after all others, in the order of these annotations. Those of superclasses come first. This changes
 * nothing about the other columns: the components of a record do not need a {@link ReportColumn} because of it. Any other
 * class needs one, because a report with only calculated columns is refused.
 * <p>
 * {@code getColumnConfiguration} finds the column by its header if no property has that name, but links cannot refer to it,
 * because only Excel knows its values. A report that overrides {@code applyStyleAndValueToCell} gets the formula as the
 * value; if it passes that on to {@code super}, the formula is written. The formula of the annotation must be valid even if
 * the override writes something else.
 * <p>
 * An empty report has a blank row without the formula, and rows that are added to it in Excel do not calculate anything.
 */
@Target(ElementType.TYPE)
@Retention(RetentionPolicy.RUNTIME)
@Repeatable(CalculatedColumn.List.class)
@Documented
public @interface CalculatedColumn {

    /** The header, unique within the report ignoring case and of at most 255 characters. */
    String header();

    /**
     * The formula of every row, with or without an equals sign in front. {@code [@QUANTITY]} is the value of the column with
     * this header in the same row, ignoring case. A header with a space needs further brackets, as in
     * {@code [@[UNIT PRICE]]}. This can be another calculated column, before or after this one.
     * <p>
     * The text is the same in every row: {@code B2} is always the cell B2, and does not become B3 in the next row as when
     * filling down in Excel. Use {@code [@QUANTITY]} for a value of the same row, and {@code $F$1} for a fixed cell outside
     * the table. Other cells can be wrong after sorting. Excel continues the column in new rows only if the formula refers to
     * a table: {@code 1+1} and {@code ROW()} stay blank there.
     * <p>
     * A formula with a mistake makes the report fail, for example if there is no such column, or if columns need their own
     * values or each other's in a circle. Only simple circles such as {@code [@AMOUNT]+1} or
     * {@code SUM([AMOUNT])} are found, not those in the arguments of functions such as {@code IF} or {@code INDEX}, which may
     * not need the value, or through cells such as {@code D4}. If the formula has the
     * name of another table or a function that is wrong, {@code createWorkbook()} fails instead, because the table may be
     * added later.
     * <p>
     * Two mistakes show only in Excel. A sheet that does not exist, as in {@code Rates!A2}, becomes a link to another file
     * and {@code #REF!}. Functions that are newer than Excel 2010 need the prefix of the file format, as in
     * {@code _xlfn.IFS(...)}, and are {@code #NAME?} without it. {@code LET} works only in an
     * {@code EXCEL_STREAM} workbook, as in {@code _xlfn.LET(_xlpm.x,1,_xlpm.x+[@Price])}, and fails in {@code createWorkbook()} otherwise.
     */
    String formula();

    /**
     * The number format of the results. By default there is none. {@link ColumnType#TEXT}, {@link ColumnType#URL} and
     * {@link ColumnType#DERIVED} are refused, because they depend on a value: a formula that returns a text needs no type.
     */
    ColumnType columnType() default ColumnType.FORMULA;

    /** A number format that replaces the one of the {@link #columnType()}, see {@link ReportColumn#numberFormat()}. */
    String numberFormat() default ReportColumn.NULL;

    /** What the totals row shows below this column, see {@link ReportColumn#totalFunction()}. */
    TotalsRowFunction totalFunction() default TotalsRowFunction.NONE;

    /** Holds the annotations if there are several. */
    @Target(ElementType.TYPE)
    @Retention(RetentionPolicy.RUNTIME)
    @Documented
    @interface List {

        /** The annotations in their order. */
        CalculatedColumn[] value();
    }
}
