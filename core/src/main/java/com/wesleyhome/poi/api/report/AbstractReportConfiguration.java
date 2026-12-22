package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.CellStyler;
import com.wesleyhome.poi.api.Link;
import com.wesleyhome.poi.api.internal.DateKind;

import java.math.BigInteger;
import java.util.*;
import java.util.concurrent.atomic.AtomicInteger;
import java.util.concurrent.atomic.AtomicLong;

import static com.wesleyhome.poi.api.BuiltInStyles.*;

/**
 * What reports have in common: columns and styles that are created once, and the formats of the column types. Extend this
 * for a report without annotations.
 *
 * @param <T> the type of the records
 */
public abstract class AbstractReportConfiguration<T> implements ReportConfiguration<T> {
    // Volatile, because threads may share a configuration. If two of them create these at once, either result will do.
    private volatile SortedSet<ColumnConfiguration<T>> columns;
    private volatile ReportStyler reportStyler;

    /** Creates the columns when they are first needed. The result is kept. */
    protected abstract SortedSet<ColumnConfiguration<T>> initializeColumns();

    /** Creates the styler when it is first needed. The result is kept. */
    protected abstract ReportStyler initializeReportStyler();

    @Override
    public final SortedSet<ColumnConfiguration<T>> columns() {
        SortedSet<ColumnConfiguration<T>> result = columns;
        if (result == null) {
            columns = result = initializeColumns();
        }
        return result;
    }

    /** The styler of this report. */
    public final ReportStyler getReportStyler() {
        ReportStyler result = reportStyler;
        if (result == null) {
            reportStyler = result = initializeReportStyler();
        }
        return result;
    }

    @Override
    public ColumnConfiguration<T> getColumnConfiguration(String propertyName) {
        return columns()
            .stream()
            .filter(c->c.getPropertyName().equals(propertyName))
            .min(Comparator.comparing(FormulaColumn.class::isInstance))
            .orElseThrow(()->new IllegalArgumentException("Cannot find Property Name "+propertyName));
    }

    @Override
    public String getReportTitleStyleName() {
        return getReportStyler().getReportTitleStyleName();
    }

    @Override
    public String getReportDescriptionDetailStyleName() {
        return getReportStyler().getDescriptionStyleName();
    }

    @Override
    public void createStyles(CellStyler cellStyler) {
        getReportStyler().createStyles(cellStyler.reset());
    }

    /**
     * Writes the value in the number format of the column, or else of its type. An override can call this and then style the cell further, and
     * may do so depending on the value.
     */
    @Override
    public CellGenerator applyStyleAndValueToCell(CellGenerator cellGenerator, ColumnConfiguration<T> columnConfiguration, Object transformedValue) {
        ColumnType columnType = getColumnType(columnConfiguration, transformedValue);
        String styleName = styleNameOf(columnType);
        CellGenerator cell = cellGenerator.usingStyles(styleName == null ? List.of() : List.of(styleName));
        if (columnConfiguration.getNumberFormat() != null) {
            cell.withNumberFormat(columnConfiguration.getNumberFormat());
        }
        if ((columnType == ColumnType.FORMULA || columnConfiguration instanceof FormulaColumn) && transformedValue != null) {
            return cell.withFormula(transformedValue.toString());
        }
        if (columnType == ColumnType.TEXT && transformedValue != null && !(transformedValue instanceof Link)) {
            return cell.havingValue(ValueText.of(transformedValue));
        }
        return cell.havingValue(transformedValue);
    }

    private static String styleNameOf(ColumnType columnType) {
        return switch (columnType) {
            case INTEGER -> INTEGER;
            case DECIMAL -> NUMERIC;
            case CURRENCY -> CURRENCY;
            case ACCOUNTING -> ACCOUNTING;
            case FRACTION -> FRACTION;
            case SCI_NOTATION -> SCI_NOTATION;
            case ZIP -> ZIP;
            case DATE -> DATE;
            case TIMESTAMP -> DATE_TIME;
            case URL -> URL;
            case TEXT, FORMULA, BOOLEAN, DERIVED -> null;
        };
    }

    /** False if applyStyleAndValueToCell is overridden, so that a cell's content and style can depend on anything. */
    static boolean writesByColumnType(ReportConfiguration<?> reportConfiguration) {
        try {
            return reportConfiguration.getClass()
                .getMethod("applyStyleAndValueToCell", CellGenerator.class, ColumnConfiguration.class, Object.class)
                .getDeclaringClass().equals(AbstractReportConfiguration.class);
        } catch (NoSuchMethodException e) {
            throw new IllegalStateException(e);
        }
    }

    /** The type that decides how the value is styled and written, which for a derived column follows from the value. */
    static ColumnType getColumnType(ColumnConfiguration<?> columnConfiguration, Object value) {
        ColumnType columnType = columnConfiguration.getColumnType();
        if (!ColumnType.DERIVED.equals(columnType) || value == null) {
            return columnType;
        }
        DateKind dateKind = DateKind.of(value.getClass());
        if (dateKind != null) {
            return switch (dateKind) {
                case DATE -> ColumnType.DATE;
                case DATE_TIME -> ColumnType.TIMESTAMP;
                // There is no type for a time. The cell has the right format without one.
                case TIME -> ColumnType.DERIVED;
            };
        } else if (isWholeNumber(value)) {
            return ColumnType.INTEGER;
        } else if (value instanceof Number) {
            return ColumnType.DECIMAL;
        } else if (value instanceof Boolean) {
            return ColumnType.BOOLEAN;
        } else if (value instanceof Link) {
            return ColumnType.URL;
        }
        return ColumnType.TEXT;
    }

    private static boolean isWholeNumber(Object value) {
        return value instanceof Integer || value instanceof Long || value instanceof Short || value instanceof Byte
            || value instanceof BigInteger || value instanceof AtomicInteger || value instanceof AtomicLong;
    }
}
