package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.internal.DefaultTableTotals.Total;
import com.wesleyhome.poi.api.TotalsRowFunction;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.util.CellRangeAddress;

import java.util.HashMap;
import java.util.Map;
import java.util.OptionalDouble;
import java.util.SortedMap;

/**
 * The row below the data of a table that sums it up.
 *
 * @param rowNum where it is on the sheet
 * @param totals what it shows, by the column of the sheet
 */
record TotalsRow(int rowNum, SortedMap<Integer, Total> totals) {

    /** What the generated cell holds, without a reference to the table, which not every file has. */
    static String contentOf(Total total, CellRangeAddress data, int column) {
        if (total.label() != null) {
            return total.label();
        }
        return total.formula() != null ? total.formula()
            : TotalsRowFunctions.toFormula(total.function(), new CellRangeAddress(data.getFirstRow() + 1, data.getLastRow(), column, column).formatAsString());
    }

    /**
     * Calculates the functions while the workbook is written, for programs that only show what is in the file, and for the
     * width of the column.
     */
    static final class Calculation {
        private final WrittenTables.NamedTable named;
        private final Map<Integer, Column> columns = new HashMap<>();

        Calculation(WrittenTables.NamedTable named) {
            this.named = named;
            named.table().totals().totals().forEach((column, total) -> {
                if (total.function() != null) {
                    columns.put(column, new Column(total.function()));
                }
            });
        }

        void readOrFill(Row row) {
            Table table = named.table();
            if (table.hasData(row.getRowNum())) {
                columns.forEach((column, values) -> values.add(row.getCell(column)));
            } else if (row.getRowNum() == table.totals().rowNum()) {
                columns.forEach((column, values) -> fill(row.getCell(column), values,
                    contentOf(table.totals().totals().get(column), table.range(), column)));
            }
        }

        private static void fill(Cell cell, Column values, String formula) {
            // The cell may have been given something else, which is reported once the table is written.
            if (cell.getCellType() != CellType.FORMULA || !cell.getCellFormula().equals(formula)) {
                return;
            }
            if (values.hasNothingToSay()) {
                cell.setBlank();
            } else {
                values.result().ifPresent(cell::setCellValue);
            }
        }
    }

    /** The values of a column, as far as they are needed. */
    private static final class Column {
        private final TotalsRowFunction function;
        private boolean formulas;
        private boolean errors;
        private int notBlank;
        private int numbers;
        private double sum;
        private double min = Double.POSITIVE_INFINITY;
        private double max = Double.NEGATIVE_INFINITY;
        private double mean;
        private double squares;

        Column(TotalsRowFunction function) {
            this.function = function;
        }

        void add(Cell cell) {
            if (cell == null || cell.getCellType() == CellType.BLANK) {
                return;
            }
            notBlank++;
            if (cell.getCellType() == CellType.FORMULA) {
                formulas = true;
            } else if (cell.getCellType() == CellType.ERROR) {
                errors = true;
            } else if (cell.getCellType() == CellType.NUMERIC) {
                double value = cell.getNumericCellValue();
                numbers++;
                sum += value;
                min = Math.min(min, value);
                max = Math.max(max, value);
                // The algorithm of Welford, which needs the values only once.
                double difference = value - mean;
                mean += difference / numbers;
                squares += difference * (value - mean);
            }
        }

        /** Whether the function has too few numbers, for which Excel would show an error, or 0 as if it were one of the values. */
        boolean hasNothingToSay() {
            return !formulas && !errors && numbers < numbersNeeded();
        }

        private int numbersNeeded() {
            return switch (function) {
                case MIN, MAX, AVERAGE -> 1;
                case STD_DEV -> 2;
                default -> 0;
            };
        }

        /** Empty if only Excel knows the result, or if it is an error. Excel ignores formulas that are a SUBTOTAL themselves. */
        OptionalDouble result() {
            if (formulas) {
                return OptionalDouble.empty();
            }
            if (function == TotalsRowFunction.COUNT) {
                return OptionalDouble.of(notBlank);
            }
            if (errors) {
                return OptionalDouble.empty();
            }
            double result = switch (function) {
                case MIN -> min;
                case MAX -> max;
                case AVERAGE -> sum / numbers;
                case STD_DEV -> Math.sqrt(squares / (numbers - 1));
                default -> sum;
            };
            return Double.isFinite(result) ? OptionalDouble.of(result) : OptionalDouble.empty();
        }
    }
}
