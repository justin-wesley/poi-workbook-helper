package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.Link;
import com.wesleyhome.poi.api.internal.DefaultTableTotals.Total;
import com.wesleyhome.poi.api.internal.LinkAddressRules;
import com.wesleyhome.poi.api.internal.TableHeaderRules;
import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.formula.FormulaParser;
import org.apache.poi.ss.formula.FormulaType;
import org.apache.poi.xssf.usermodel.XSSFEvaluationWorkbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.math.BigDecimal;
import java.math.BigInteger;
import java.time.temporal.Temporal;
import java.util.ArrayList;
import java.util.Collection;
import java.util.Date;
import java.util.List;

/**
 * Reads the values of all records, and refuses those that no workbook can hold. Creating the workbook would fail as well,
 * but that is too late to say which record it was.
 */
final class RecordReader<T> {
    private static final int MAX_TEXT_LENGTH = SpreadsheetVersion.EXCEL2007.getMaxTextLength();

    private final Collection<ColumnConfiguration<T>> columns;
    /** False if the report writes its cells itself, so that only it knows what they will hold. */
    private final boolean writtenByColumnType;
    /** Only there to read formulas. Null until the first one. */
    private XSSFEvaluationWorkbook formulaWorkbook;

    RecordReader(Collection<ColumnConfiguration<T>> columns, boolean writtenByColumnType) {
        this.columns = columns;
        this.writtenByColumnType = writtenByColumnType;
    }

    /** The values of each record, in the order of the columns. */
    List<Object[]> read(Iterable<? extends T> data, String sheetName, int maxRecords) {
        // An empty report needs a row below its header as well.
        if (maxRecords < 1) {
            throw new IllegalArgumentException(String.format("The report starts too low on sheet '%s', which ends at row %d",
                sheetName, SpreadsheetVersion.EXCEL2007.getMaxRows()));
        }
        List<Object[]> rows = new ArrayList<>();
        for (T record : data) {
            if (rows.size() >= maxRecords) {
                throw new IllegalArgumentException(String.format("The report has more records than fit on sheet '%s', which ends at row %d",
                    sheetName, SpreadsheetVersion.EXCEL2007.getMaxRows()));
            }
            Object[] values = new Object[columns.size()];
            int i = 0;
            for (ColumnConfiguration<T> column : columns) {
                Object value = column.getColumnValue(record);
                String problem = value == null ? null : problemOf(column, value);
                if (problem != null) {
                    throw new IllegalArgumentException(String.format("Property '%s' of record %d %s", column.getPropertyName(), rows.size() + 1, problem));
                }
                values[i++] = value;
            }
            rows.add(values);
        }
        return rows;
    }

    /** Refuses what no cell of the totals row can hold. */
    void checkTotals(Collection<Total> totals) {
        for (Total total : totals) {
            String problem = null;
            if (total.label() != null) {
                problem = TableHeaderRules.problemOfLabel(total.label()).map(text -> "has a label that " + text).orElse(null);
            } else if (total.formula() != null) {
                problem = problemOfFormula(total.formula());
            }
            if (problem != null) {
                throw new IllegalArgumentException("The totals row of the report " + problem);
            }
        }
    }

    static void checkHeading(String what, String text) {
        if (text != null && text.length() > MAX_TEXT_LENGTH) {
            throw new IllegalArgumentException("The " + what + " of the report " + tooLong(text.length()));
        }
    }

    private String problemOf(ColumnConfiguration<T> column, Object value) {
        if (value instanceof Link) {
            String address = ((Link) value).address();
            String problem = address == null || address.isEmpty() ? null : LinkAddressRules.problemOf(address).orElse(null);
            if (problem != null) {
                return "is a link that " + problem;
            }
        }
        if (!writtenByColumnType) {
            return null;
        }
        ColumnType columnType = AbstractReportConfiguration.getColumnType(column, value);
        if (columnType == ColumnType.FORMULA) {
            return problemOfFormula(value.toString());
        }
        long length = textLength(columnType, value);
        return length > MAX_TEXT_LENGTH ? tooLong(length) : null;
    }

    /** The length of the text that a cell will hold, or 0 if it is certainly short or there is none. */
    private static long textLength(ColumnType columnType, Object value) {
        if (columnType == ColumnType.TEXT && value instanceof BigDecimal) {
            return plainLength((BigDecimal) value);
        }
        if (columnType == ColumnType.TEXT && value instanceof BigInteger) {
            return plainLength(new BigDecimal((BigInteger) value));
        }
        // Other numbers and dates are short, and their texts would take longer to make than the rest of the report.
        if (value instanceof Number || value instanceof Boolean || value instanceof Temporal || value instanceof Date) {
            return 0;
        }
        String text = value.toString();
        return text == null ? 0 : text.length();
    }

    /** The length of {@link BigDecimal#toPlainString()}, which for 1E+1000000000 would not fit into the memory. */
    private static long plainLength(BigDecimal number) {
        long precision = number.precision();
        long scale = number.scale();
        long sign = number.signum() < 0 ? 1 : 0;
        if (scale > 0) {
            return sign + Math.max(precision, scale + 1) + 1;
        }
        return number.signum() == 0 ? 1 : sign + precision - scale;
    }

    private static String tooLong(long length) {
        return String.format("has %d characters, but a cell can hold only %d", length, MAX_TEXT_LENGTH);
    }

    private String problemOfFormula(String formula) {
        // Whether a table exists is only known when the workbook is created.
        if (formula.contains("[")) {
            return null;
        }
        if (formulaWorkbook == null) {
            XSSFWorkbook workbook = new XSSFWorkbook();
            workbook.createSheet();
            formulaWorkbook = XSSFEvaluationWorkbook.create(workbook);
        }
        try {
            FormulaParser.parse(formula.startsWith("=") ? formula.substring(1) : formula, formulaWorkbook, FormulaType.CELL, 0);
            return null;
        } catch (RuntimeException e) {
            // Not only FormulaParseException: a string of more than 255 characters, for one, throws something else.
            return String.format("has a formula that cannot be read: '%s'. %s", formula, e.getMessage());
        }
    }
}
