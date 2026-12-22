package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.TableStyle;
import com.wesleyhome.poi.api.internal.TableConfiguration;

import java.util.List;
import java.util.SortedSet;
import java.util.TreeSet;
import java.util.function.Function;

/** A column that is configured in code. */
record CodedColumn(String getColumn, String getPropertyName, ColumnType getColumnType, Function<String, Object> value)
    implements ColumnConfiguration<String> {

    /** A column whose values are its property name and the record. */
    static CodedColumn at(String column, String propertyName) {
        return new CodedColumn(column, propertyName, ColumnType.DERIVED, record -> propertyName + " " + record);
    }

    @Override
    public boolean isDisplayed() {
        return true;
    }

    @Override
    public String getColumnHeader() {
        return getPropertyName;
    }

    @Override
    public Object getColumnValue(String record) {
        return value.apply(record);
    }

    /** A report of such columns, without a title. */
    static class CodedReport extends AbstractReportConfiguration<String> {
        private final List<CodedColumn> columns;

        CodedReport(CodedColumn... columns) {
            this.columns = List.of(columns);
        }

        @Override
        protected String initializeSheetName() {
            return "Coded";
        }

        @Override
        protected String initializeReportTitle() {
            return null;
        }

        @Override
        protected String initializeReportDescription() {
            return null;
        }

        @Override
        protected ReportStyler initializeReportStyler() {
            return new DefaultReportStyler();
        }

        @Override
        protected SortedSet<ColumnConfiguration<String>> initializeColumns() {
            return new TreeSet<>(columns);
        }

        @Override
        protected TableConfiguration initializeTableConfiguration() {
            return () -> TableStyle.TABLE_STYLE_LIGHT_1;
        }
    }
}
