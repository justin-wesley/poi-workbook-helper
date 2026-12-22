package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.internal.TableConfiguration;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import org.apache.poi.ss.util.CellReference;

import java.lang.reflect.*;
import java.util.*;
import java.util.stream.Collectors;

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
        // Hidden columns take no space, but their identifiers must be valid and unique as well.
        ColumnPlacement.place(columns.stream().filter(ColumnPlacement::hasIdentifier).collect(Collectors.toList()));
        ColumnPlacement.place(columns.stream().filter(ColumnConfiguration::isDisplayed).collect(Collectors.toList()))
            .forEach((columnNum, column) -> column.setColumnName(CellReference.convertNumToColString(columnNum)));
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
