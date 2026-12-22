package com.wesleyhome.poi.api.report.annotations;

import com.wesleyhome.poi.api.report.ColumnType;
import com.wesleyhome.poi.api.report.IdentityFormatter;

import java.lang.annotation.*;
import java.util.function.Function;

/**
 * Makes a field, a record component, or a method without parameters a column of the report. A getter stands for its
 * property, and any other method for one with its own name. When both a field and its getter are
 * annotated, the field is used.
 */
@Target({ElementType.FIELD, ElementType.METHOD})
@Retention(RetentionPolicy.RUNTIME)
@Documented
public @interface ReportColumn {

    String NULL = "__NULL__";
    String THIS = "${this}";

    /** The header, unique within the report ignoring case. By default the property name in capitals. */
    String columnHeader() default NULL;

    /**
     * The letters of the sheet column to write to, such as "C". A gap between columns becomes a blank table column
     * with a generated header. Columns without an identifier follow the others in declaration order.
     */
    String columnIdentifier() default NULL;

    ColumnType columnType() default ColumnType.DERIVED;

    TotalsRowFunction totalFunction() default TotalsRowFunction.F_NONE;

    /**
     * Converts the property's value, which may be null, before anything else uses it: the cell, a
     * {@link ColumnType#DERIVED} type, and links that refer to this column. Needs a no-argument constructor.
     */
    Class<? extends Function<?, ?>> formatter() default IdentityFormatter.class;

    /**
     * The address of a {@link ColumnType#URL} column, whose value is the link text. {@link #THIS} stands for that
     * value, and <code>${property}</code> for the value of another column, displayed or not.
     */
    String urlFormattingText() default NULL;

    /** False for a column that only links refer to. It takes no space in the sheet. */
    boolean display() default true;
}
