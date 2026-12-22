package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.TotalsRowFunction;
import com.wesleyhome.poi.api.report.annotations.CalculatedColumn;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;

import java.util.Set;

/** The column that a {@link CalculatedColumn} annotation describes. Its value is the formula, for every record. */
final class FormulaColumn<T> implements AnnotationColumn<T> {
    private final CalculatedColumn annotation;
    private String column = ReportColumn.NULL;

    FormulaColumn(CalculatedColumn annotation) {
        this.annotation = annotation;
    }

    @Override
    public boolean isDisplayed() {
        return true;
    }

    @Override
    public String getColumnHeader() {
        return annotation.header();
    }

    @Override
    public String getPropertyName() {
        return annotation.header();
    }

    @Override
    public Object getColumnValue(T record) {
        return annotation.formula();
    }

    @Override
    public ColumnType getColumnType() {
        return annotation.columnType();
    }

    @Override
    public String getNumberFormat() {
        return ReportColumn.NULL.equals(annotation.numberFormat()) ? null : annotation.numberFormat();
    }

    @Override
    public String getColumn() {
        return column;
    }

    @Override
    public void setColumn(String column) {
        this.column = column;
    }

    @Override
    public TotalsRowFunction getTotalFunction() {
        return annotation.totalFunction();
    }

    @Override
    public void checkTotalFunction() {
        if (!AnnotationColumn.canHave(getTotalFunction(), getColumnType())) {
            throw invalid(String.format("cannot have the total %s: its values are %s", getTotalFunction(), getColumnType()));
        }
    }

    @Override
    public void check() {
        if (annotation.header().isBlank()) {
            throw new IllegalArgumentException(String.format("The calculated column with the formula '%s' needs a header", annotation.formula()));
        }
        if (annotation.formula().replaceFirst("=", "").isBlank()) {
            throw invalid("needs a formula");
        }
        switch (getColumnType()) {
            case TEXT, URL, DERIVED -> throw invalid("cannot have the type " + getColumnType() + ". Use FORMULA, or a type with a number format");
            default -> {
            }
        }
    }

    /** Refuses a formula that would make {@code createWorkbook()} fail. */
    void checkFormula(FormulaRules rules, FormulaRules.TableOfReport table) {
        String problem = rules.problemOf(annotation.formula());
        if (problem != null) {
            throw invalid(problem);
        }
        table.problemOf(annotation.formula(), ColumnPlacement.columnNumber(this)).ifPresent(message -> {
            throw invalid("is wrong. " + message);
        });
    }

    /** The columns whose values Excel needs to calculate this one. */
    Set<Integer> neededColumns(FormulaRules.TableOfReport table) {
        return table.columnsNeededFor(annotation.formula());
    }

    private IllegalArgumentException invalid(String problem) {
        return new IllegalArgumentException(String.format("The calculated column '%s' %s", annotation.header(), problem));
    }
}
