package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.TotalsRowFunction;
import com.wesleyhome.poi.api.report.annotations.CalculatedColumn;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;

import java.lang.annotation.Annotation;

/** An annotation whose values a test can choose. */
record Calculated(String header, String formula, ColumnType columnType, TotalsRowFunction totalFunction) implements CalculatedColumn {

    @Override
    public String numberFormat() {
        return ReportColumn.NULL;
    }

    Calculated(String header, String formula) {
        this(header, formula, ColumnType.FORMULA, TotalsRowFunction.NONE);
    }

    @Override
    public Class<? extends Annotation> annotationType() {
        return CalculatedColumn.class;
    }
}
