package com.wesleyhome.poi.api.report;

public interface ColumnConfiguration<T> extends Comparable<ColumnConfiguration<T>>{

    boolean isDisplayed();

    String getColumnHeader();

    Object getColumnValue(T value) ;

    String getColumn();

    ColumnType getColumnType();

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
