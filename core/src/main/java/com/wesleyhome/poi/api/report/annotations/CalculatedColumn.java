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
 * nothing about the other columns: the components of a record do not need a {@link ReportColumn} because of it.
 * <p>
 * {@code getColumnConfiguration} finds the column by its header, but links cannot refer to it, because only Excel knows its
 * values. A report that overrides {@code applyStyleAndValueToCell} gets the formula as the value; if it passes that on to
 * {@code super}, the formula is written. An empty report has only the header.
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
     * {@code [@[UNIT PRICE]]}. This can be another calculated column, before or after this one, but not the column itself.
     * <p>
     * A formula with a mistake makes the report fail, for example if there is no such column. If it refers to another table
     * or sheet, {@code createWorkbook()} fails instead, because these may be added later.
     */
    String formula();

    /**
     * The number format of the results. By default there is none. {@link ColumnType#TEXT}, {@link ColumnType#URL} and
     * {@link ColumnType#DERIVED} are refused, because they depend on a value: a formula that returns a text needs no type.
     */
    ColumnType columnType() default ColumnType.FORMULA;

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
