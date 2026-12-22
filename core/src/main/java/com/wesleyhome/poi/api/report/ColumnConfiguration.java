package com.wesleyhome.poi.api.report;

/**
 * A column of a report.
 *
 * @param <T> the type of the records
 */
public interface ColumnConfiguration<T> extends Comparable<ColumnConfiguration<T>> {

    /** False for a column that only links refer to. It takes no space in the sheet. */
    boolean isDisplayed();

    /**
     * The header, of at most 255 characters and unique within the report ignoring case. Null or empty for a generated one
     * such as Column1.
     */
    String getColumnHeader();

    /** Reads the value of this column from a record. Null leaves the cell blank. */
    Object getColumnValue(T value);

    /**
     * The letters of the sheet column, from "A" to "XFD", or
     * {@link com.wesleyhome.poi.api.report.annotations.ReportColumn#NULL} to come after the others.
     */
    String getColumn();

    /** What to write to the cells, and in which format. */
    ColumnType getColumnType();

    /** A number format that replaces the one of the type, such as {@code 0.0 "kg"}, or null to keep that. */
    default String getNumberFormat() {
        return null;
    }

    /** The name by which links refer to this column, and which messages show. It is unique within the report. */
    String getPropertyName();

    /** Orders columns by position. Those without an identifier come last, by property name. */
    @Override
    default int compareTo(ColumnConfiguration<T> that) {
        boolean thisHasIdentifier = ColumnPlacement.hasIdentifier(this);
        boolean thatHasIdentifier = ColumnPlacement.hasIdentifier(that);
        if (thisHasIdentifier != thatHasIdentifier) {
            return thisHasIdentifier ? -1 : 1;
        }
        int byPosition = thisHasIdentifier
            ? Integer.compare(ColumnPlacement.columnNumber(this), ColumnPlacement.columnNumber(that))
            : 0;
        // Different columns must not compare as equal, or a sorted set would silently drop one of them.
        return byPosition != 0 ? byPosition : this.getPropertyName().compareTo(that.getPropertyName());
    }
}
