package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.DefaultTableConfiguration;
import com.wesleyhome.poi.api.TableConfiguration;
import com.wesleyhome.poi.api.TableTotals;
import com.wesleyhome.poi.api.report.annotations.CalculatedColumn;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import com.wesleyhome.poi.api.TotalsRowFunction;
import org.apache.poi.ss.util.CellReference;

import java.util.ArrayList;
import java.util.List;
import java.util.Map;
import java.util.NavigableMap;
import java.util.Objects;
import java.util.SortedSet;
import java.util.TreeSet;
import java.util.stream.Collectors;
import java.util.stream.Stream;

/**
 * The configuration that the {@link Report}, {@link ReportColumn} and {@link CalculatedColumn} annotations of a class
 * describe. A record needs none of them: without {@link Report} its sheet and title are its name, and without any
 * {@link ReportColumn} all its components are columns. Override a method to replace what the annotations say, for example for
 * a title that is only known at runtime.
 *
 * <p>A Kotlin data class works like a record. Its components are the properties in its primary constructor, also private ones, but
 * not inherited ones or those in its body. Unsigned numbers and other value classes, such as {@code Duration}, are
 * refused, because Java only sees the number or object inside. One that has a {@link ReportColumn} itself is written as that
 * inner value, so annotate a function that returns it as another type.
 *
 * @param <T> the report class
 */
public class AnnotatedReportConfiguration<T> extends AbstractReportConfiguration<T> {
    private static final Report DEFAULTS = Unannotated.class.getAnnotation(Report.class);

    private final Class<T> reportClass;
    private final Report annotation;

    /**
     * Reads the {@link Report} annotation of the class.
     *
     * @throws IllegalArgumentException if the class has none and is neither a record nor a Kotlin data class
     */
    public AnnotatedReportConfiguration(Class<T> reportClass) {
        this.reportClass = reportClass;
        Report report = reportClass.getAnnotation(Report.class);
        if (report == null && !AnnotatedProperty.hasComponents(reportClass)) {
            throw new IllegalArgumentException(reportClass.getName() + " needs a @Report annotation, because it is not a record or a Kotlin data class");
        }
        this.annotation = report == null ? DEFAULTS : report;
    }

    @Report
    private static final class Unannotated {
    }

    /** The sheet name of the annotation, or else the name of the class, split into words for a record without the annotation. */
    @Override
    public String getReportSheetName() {
        String className = reportClass.getSimpleName();
        return orElse(annotation.sheetName(), annotation == DEFAULTS ? AnnotatedProperty.splitIntoWords(className) : className);
    }

    /** The title of the annotation, or else the name of the sheet. */
    @Override
    public String getReportTitle() {
        return orElse(annotation.title(), getReportSheetName());
    }

    @Override
    public String getReportDescriptionDetail() {
        return orElse(annotation.description(), null);
    }

    @Override
    public boolean isHeaderFrozen() {
        return annotation.freezeHeader();
    }

    private static String orElse(String value, String defaultValue) {
        return Report.NULL.equals(value) ? defaultValue : value;
    }

    /**
     * The table style, the table name and the totals of the annotations. An override that returns no name or no totals, for
     * example to choose the colors at runtime, keeps those of the annotations. A name that it returns wins over that of the
     * annotation, and totals that it returns replace all of the annotated ones. {@code TableTotals.NONE.with(0,
     * TotalsRowFunction.NONE)} leaves out the totals row. To add a total with a formula, return a {@link DefaultTableConfiguration} with {@code super.getTableConfiguration().getTotals().withFormula(...)}.
     *
     * @throws IllegalArgumentException if a column cannot have its {@link ReportColumn#totalFunction()}
     */
    @Override
    public TableConfiguration getTableConfiguration() {
        return new DefaultTableConfiguration(annotation.tableStyle(), totals(), tableName());
    }

    private String tableName() {
        return orElse(annotation.tableName(), null);
    }

    /** The table configuration, which an override may have replaced, with what it lacks taken from the annotations. */
    TableConfiguration completeTableConfiguration() {
        TableConfiguration configuration = Objects.requireNonNull(getTableConfiguration(), "tableConfiguration");
        TableTotals totals = Objects.requireNonNull(configuration.getTotals(), "totals");
        return new DefaultTableConfiguration(configuration.getTableStyle(), totals.equals(TableTotals.NONE) ? totals() : totals,
            configuration.getTableName() == null ? tableName() : configuration.getTableName());
    }

    private TableTotals totals() {
        TableTotals totals = TableTotals.NONE;
        int labelPosition = -1;
        NavigableMap<Integer, ColumnConfiguration<T>> columns = ColumnPlacement.place(displayedColumns());
        for (Map.Entry<Integer, ColumnConfiguration<T>> entry : columns.entrySet()) {
            // Not the index, because gaps between the columns belong to the table.
            int position = entry.getKey() - columns.firstKey();
            if (entry.getValue() instanceof AnnotationColumn<T> column && column.getTotalFunction() != TotalsRowFunction.NONE) {
                if (writesByColumnType(this)) {
                    column.checkTotalFunction();
                }
                totals = totals.with(position, column.getTotalFunction());
            } else if (labelPosition < 0) {
                labelPosition = position;
            }
        }
        boolean hasLabel = !totals.equals(TableTotals.NONE) && labelPosition >= 0 && !annotation.totalsLabel().isEmpty();
        return hasLabel ? totals.withLabel(labelPosition, annotation.totalsLabel()) : totals;
    }

    @Override
    protected ReportStyler initializeReportStyler() {
        return AnnotatedColumn.newInstance(annotation.styler());
    }

    /** The annotations of the class, after those of its superclasses. */
    List<CalculatedColumn> calculatedColumns() {
        return AnnotatedProperty.withSuperclasses(reportClass).stream()
            .flatMap(type -> Stream.of(type.getDeclaredAnnotationsByType(CalculatedColumn.class)))
            .toList();
    }

    /** Not done when the columns are created, because a subclass can add some. */
    void checkHasOtherThanCalculatedColumns() {
        if (!columns().isEmpty() && columns().stream().allMatch(FormulaColumn.class::isInstance)) {
            throw new IllegalArgumentException(reportClass.getName() + " has only calculated columns. Add @ReportColumn to the fields and methods that are columns");
        }
    }

    @Override
    protected SortedSet<ColumnConfiguration<T>> initializeColumns() {
        List<AnnotationColumn<T>> columns = new ArrayList<>();
        AnnotatedProperty.of(reportClass).forEach(property -> columns.add(new AnnotatedColumn<>(property, this)));
        calculatedColumns().forEach(annotation -> columns.add(new FormulaColumn<>(annotation)));
        // Hidden columns take no space, but their identifiers must be valid and unique as well.
        ColumnPlacement.place(columns.stream().filter(ColumnPlacement::hasIdentifier).collect(Collectors.toList()));
        ColumnPlacement.place(columns.stream().filter(ColumnConfiguration::isDisplayed).collect(Collectors.toList()))
            .forEach((columnNum, column) -> column.setColumn(CellReference.convertNumToColString(columnNum)));
        return new TreeSet<>(columns);
    }
}
