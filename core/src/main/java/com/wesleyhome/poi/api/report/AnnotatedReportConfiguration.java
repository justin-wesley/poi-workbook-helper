package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.TableConfiguration;
import com.wesleyhome.poi.api.report.annotations.Report;
import org.apache.poi.ss.util.CellReference;

import java.util.List;
import java.util.SortedSet;
import java.util.TreeSet;
import java.util.stream.Collectors;

/**
 * The configuration that the {@link Report} and {@link com.wesleyhome.poi.api.report.annotations.ReportColumn}
 * annotations of a class describe. Override a method to replace what the annotations say, for example for a title that
 * is only known at runtime.
 *
 * @param <T> the report class
 */
public class AnnotatedReportConfiguration<T> extends AbstractReportConfiguration<T> {
    private final Class<T> reportClass;
    private final Report annotation;

    /**
     * Reads the {@link Report} annotation of the class.
     *
     * @throws IllegalArgumentException if the class has none
     */
    public AnnotatedReportConfiguration(Class<T> reportClass) {
        this.reportClass = reportClass;
        this.annotation = reportClass.getAnnotation(Report.class);
        if (annotation == null) {
            throw new IllegalArgumentException(reportClass.getName() + " needs a @Report annotation");
        }
    }

    @Override
    public String getReportSheetName() {
        return orElse(annotation.sheetName(), reportClass.getSimpleName());
    }

    /** The title of the annotation, or else the name of the sheet. */
    @Override
    public String getReportTitle() {
        return orElse(annotation.title(), getReportSheetName());
    }

    @Override
    public String getReportDescriptionDetail() {
        return orElse(annotation.description(), getReportSheetName());
    }

    private static String orElse(String value, String defaultValue) {
        return Report.NULL.equals(value) ? defaultValue : value;
    }

    @Override
    public TableConfiguration getTableConfiguration() {
        return new AnnotatedTableConfiguration(annotation.tableStyle(), AnnotatedProperty.of(reportClass).stream()
            .map(property -> property.annotation().totalFunction())
            .collect(Collectors.toList()));
    }

    @Override
    protected ReportStyler initializeReportStyler() {
        return AnnotatedColumn.newInstance(annotation.styler());
    }

    @Override
    protected SortedSet<ColumnConfiguration<T>> initializeColumns() {
        List<AnnotatedColumn<T>> columns = AnnotatedProperty.of(reportClass).stream()
            .map(property -> new AnnotatedColumn<>(property, this))
            .collect(Collectors.toList());
        // Hidden columns take no space, but their identifiers must be valid and unique as well.
        ColumnPlacement.place(columns.stream().filter(ColumnPlacement::hasIdentifier).collect(Collectors.toList()));
        ColumnPlacement.place(columns.stream().filter(ColumnConfiguration::isDisplayed).collect(Collectors.toList()))
            .forEach((columnNum, column) -> column.setColumn(CellReference.convertNumToColString(columnNum)));
        return new TreeSet<>(columns);
    }
}
