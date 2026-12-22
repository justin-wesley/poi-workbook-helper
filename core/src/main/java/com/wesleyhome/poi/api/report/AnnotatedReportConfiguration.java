package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.internal.TableConfiguration;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import org.apache.poi.ss.util.CellReference;

import java.lang.reflect.*;
import java.util.*;

public class AnnotatedReportConfiguration<T> extends AbstractReportConfiguration<T> {
    private final Class<T> reportClass;
    private final Report reportAnnotation;

    public AnnotatedReportConfiguration(Class<T> reportClass) {
        this.reportClass = reportClass;
        reportAnnotation = this.reportClass.getAnnotation(Report.class);
        if (reportAnnotation == null) {
            throw new IllegalArgumentException(reportClass.getName() + " needs a @Report annotation");
        }
    }

    @Override
    protected String initializeReportTitle() {
        String title = reportAnnotation.title();
        return isNull(title) ? getReportSheetName() : title;
    }

    @Override
    protected String initializeSheetName() {
        String _sheetName = reportAnnotation.sheetName();
        return isNull(_sheetName) ? this.reportClass.getSimpleName() : _sheetName;
    }

    @Override
    protected String initializeReportDescription() {
        String _description = reportAnnotation.description();
        return isNull(_description) ? getReportSheetName() : _description;
    }

    private boolean isNull(String _description) {
        return Report.NULL.equals(_description);
    }

    @Override
    protected ReportStyler initializeReportStyler() {
        return ReflectionHelper.newInstance(reportAnnotation.styler());
    }

    @Override
    protected SortedSet<ColumnConfiguration<T>> initializeColumns() {
        List<AbstractAnnotatedColumnConfiguration<T, ?>> columns = getAnnotatedColumns();
        Map<Integer, AbstractAnnotatedColumnConfiguration<T, ?>> identified = new HashMap<>();
        int nextColumn = 0;
        for (AbstractAnnotatedColumnConfiguration<T, ?> column : columns) {
            String identifier = column.getColumn();
            if (ReportColumn.NULL.equals(identifier)) {
                continue;
            }
            int columnNum = CellReference.convertColStringToIndex(identifier);
            AbstractAnnotatedColumnConfiguration<T, ?> other = identified.put(columnNum, column);
            if (other != null) {
                throw new IllegalArgumentException(String.format("Column identifier '%s' is used by both '%s' and '%s'",
                    identifier, other.getPropertyName(), column.getPropertyName()));
            }
            if (column.isDisplayed()) {
                nextColumn = Math.max(nextColumn, columnNum + 1);
            }
        }
        for (AbstractAnnotatedColumnConfiguration<T, ?> column : columns) {
            if (column.isDisplayed() && ReportColumn.NULL.equals(column.getColumn())) {
                column.setColumnName(CellReference.convertNumToColString(nextColumn++));
            }
        }
        // Hidden columns are never written, but the sorted set would drop one that shares its name with another column.
        for (AbstractAnnotatedColumnConfiguration<T, ?> column : columns) {
            if (!column.isDisplayed()) {
                column.setColumnName(CellReference.convertNumToColString(nextColumn++));
            }
        }
        return new TreeSet<>(columns);
    }

    private List<AbstractAnnotatedColumnConfiguration<T, ?>> getAnnotatedColumns() {
        List<AbstractAnnotatedColumnConfiguration<T, ?>> columns = new ArrayList<>();
        for (Object member : ReflectionHelper.getAnnotatedMembers(reportClass, ReportColumn.class)) {
            columns.add(member instanceof Field
                ? new FieldColumnConfiguration<>((Field) member, this)
                : new MethodColumnConfiguration<>((Method) member, this));
        }
        return columns;
    }

    @Override
    protected TableConfiguration initializeTableConfiguration() {
        List<AnnotatedElement> annotatedMembers = new ArrayList<>(ReflectionHelper.getAnnotatedMembers(reportClass, ReportColumn.class));
        return new AnnotatedTableConfiguration(reportAnnotation, annotatedMembers);
    }
}
