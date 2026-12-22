package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.CellStyler;
import com.wesleyhome.poi.api.TableConfiguration;

import java.util.List;
import java.util.SortedSet;
import java.util.TreeSet;
import java.util.stream.Collectors;

/**
 * Describes a report: its columns, its heading and its look. {@link AnnotatedReportConfiguration} reads this from
 * annotations, and {@link AbstractReportConfiguration} is a start for a report without them.
 *
 * @param <T> the type of the records
 */
public interface ReportConfiguration<T> {

    /** The sheet to write to. Reports with the same sheet go below each other. */
    String getReportSheetName();

    /** The text above the table. Null or empty for a report without a title. */
    String getReportTitle();

    /** The name of the style of the title. */
    String getReportTitleStyleName();

    /** The text below the title. Null or empty for none. A description that repeats the title is left out as well. */
    String getReportDescriptionDetail();

    /** The name of the style of the description. */
    String getReportDescriptionDetailStyleName();

    /**
     * Writes a value to its cell. The names of styles are looked up when the workbook is created, so what a name stands for
     * cannot depend on the value. Use different names, or style the cell itself.
     *
     * @param cellGenerator       the cell
     * @param columnConfiguration the column of the cell
     * @param transformedValue    what {@link ColumnConfiguration#getColumnValue} returned, or null
     * @return the same cell
     */
    CellGenerator applyStyleAndValueToCell(CellGenerator cellGenerator, ColumnConfiguration<T> columnConfiguration, Object transformedValue);

    /** Defines the named styles of this report. This is called before the report is written. */
    void createStyles(CellStyler cellStyler);

    /** All columns, including the ones that are not displayed. */
    SortedSet<ColumnConfiguration<T>> columns();

    /**
     * Finds a column that a link refers to: the property with this name, or else the calculated column with this header.
     *
     * @throws IllegalArgumentException if there is no column for this property
     */
    ColumnConfiguration<T> getColumnConfiguration(String propertyName);

    /** The headers of the {@link #displayedColumns()}, in the same order. */
    default List<String> columnHeaders() {
        return displayedColumns()
            .stream()
            .map(ColumnConfiguration::getColumnHeader)
            .collect(Collectors.toList());
    }

    /** The look of the table and its totals row. A position in the totals counts from the first column of the report, including gaps. */
    TableConfiguration getTableConfiguration();

    /** Whether the header stays in view while the records scroll. This makes a report fail that is below another one. */
    default boolean isHeaderFrozen() {
        return false;
    }

    /** The columns that are written to the sheet. */
    default SortedSet<ColumnConfiguration<T>> displayedColumns() {
        return columns()
            .stream()
            .filter(ColumnConfiguration::isDisplayed)
            .collect(Collectors.toCollection(TreeSet::new));
    }
}
