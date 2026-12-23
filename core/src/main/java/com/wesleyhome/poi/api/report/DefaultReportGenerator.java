package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.RowGenerator;
import com.wesleyhome.poi.api.TableConfiguration;
import com.wesleyhome.poi.api.WorkbookType;
import com.wesleyhome.poi.api.internal.DefaultSheetGenerator;
import com.wesleyhome.poi.api.internal.DefaultTableTotals;
import com.wesleyhome.poi.api.internal.DefaultTableTotals.Total;
import com.wesleyhome.poi.api.internal.DefaultWorkbookGenerator;
import com.wesleyhome.poi.api.internal.NumberFormatRules;
import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.WorkbookUtil;

import java.util.*;

final class DefaultReportGenerator implements ReportGenerator {

    private final DefaultWorkbookGenerator workbookGenerator;

    DefaultReportGenerator(DefaultWorkbookGenerator workbookGenerator) {
        if (workbookGenerator.getWorkbookType() == WorkbookType.EXCEL_BIN) {
            throw new IllegalArgumentException(String.format("A report is a table, and only a workbook of the type %s or %s can have tables, not %s",
                WorkbookType.EXCEL_OPEN, WorkbookType.EXCEL_STREAM, workbookGenerator.getWorkbookType()));
        }
        this.workbookGenerator = workbookGenerator;
    }

    @Override
    public <T> ReportGenerator applyReport(Iterable<? extends T> data, ReportConfiguration<T> reportConfiguration) {
        workbookGenerator.checkNoOpenTable("applyReport");
        // The styles of a report are its own, so that reports can use the same names for different looks.
        workbookGenerator.inStyleScope("report", () -> writeReport(data, reportConfiguration));
        return this;
    }

    private <T> void writeReport(Iterable<? extends T> data, ReportConfiguration<T> reportConfiguration) {
        // Everything that can fail on what the caller supplies comes first, so that a report that fails is not half written.
        NavigableMap<Integer, ColumnConfiguration<T>> columns = placeColumns(reportConfiguration);
        NavigableMap<Integer, String> headers = TableHeaders.of(columns, reportConfiguration.columnHeaders());
        String givenName = Objects.requireNonNullElse(reportConfiguration.getReportSheetName(), "");
        String sheetName = WorkbookUtil.createSafeSheetName(givenName);
        String title = reportConfiguration.getReportTitle();
        String titleStyleName = reportConfiguration.getReportTitleStyleName();
        String description = reportConfiguration.getReportDescriptionDetail();
        String descriptionStyleName = reportConfiguration.getReportDescriptionDetailStyleName();
        RecordReader.checkHeading("title", title);
        RecordReader.checkHeading("description", description);
        boolean hasTitle = isPresent(title);
        // A description that repeats the title says nothing.
        boolean hasDescription = isPresent(description) && !description.equals(title);
        TableConfiguration tableConfiguration = reportConfiguration instanceof AnnotatedReportConfiguration<T> annotated
            ? annotated.completeTableConfiguration()
            : Objects.requireNonNull(reportConfiguration.getTableConfiguration(), "tableConfiguration");
        workbookGenerator.checkTableName(tableConfiguration.getTableName());
        Map<Integer, Total> totals = ((DefaultTableTotals) Objects.requireNonNull(tableConfiguration.getTotals(), "totals")).resolve(List.copyOf(headers.values()));

        Optional<DefaultSheetGenerator> existingSheet = workbookGenerator.existingSheet(sheetName);
        existingSheet.ifPresent(DefaultSheetGenerator::checkCanAddRows);
        boolean isFirst = existingSheet.map(DefaultSheetGenerator::isEmpty).orElse(true);
        boolean headerFrozen = reportConfiguration.isHeaderFrozen();
        if (headerFrozen && !isFirst) {
            throw new IllegalArgumentException(String.format("The header of the report on sheet '%s' cannot be frozen, because there are rows above the report. "
                + "Write it first or to another sheet, or freeze the rows of the sheet with withFrozenRows", sheetName));
        }
        int firstRow = existingSheet.map(DefaultSheetGenerator::nextRowNum).orElse(0) + (isFirst ? 0 : 1);
        int headerRow = firstRow + (hasTitle ? 1 : 0) + (hasDescription ? 1 : 0) + (hasTitle || hasDescription ? 1 : 0);
        int lastDataRow = SpreadsheetVersion.EXCEL2007.getLastRowIndex() - (totals.isEmpty() ? 0 : 1);
        RecordReader<T> reader = new RecordReader<>(columns.values(), AbstractReportConfiguration.writesByColumnType(reportConfiguration));
        reader.checkTotals(totals.values());
        List<Object[]> rows = reader.read(Objects.requireNonNull(data, "data"), sheetName, lastDataRow - headerRow);
        checkCalculatedColumns(columns, new FormulaRules.TableOfReport(sheetName, headerRow, headers, tableConfiguration.getTableName(), totals));
        createStyles(reportConfiguration);
        if (hasTitle) {
            checkStyle("title", titleStyleName);
        }
        if (hasDescription) {
            checkStyle("description", descriptionStyleName);
        }

        // An override of applyStyleAndValueToCell can still fail.
        workbookGenerator.addRowsOrNone(existingSheet.map(DefaultSheetGenerator::givenName).orElse(givenName), sheet -> {
            RowGenerator row = sheet.row(firstRow);
            if (hasTitle) {
                row = writeHeading(row, headers, titleStyleName, title);
            }
            if (hasDescription) {
                row = writeHeading(row, headers, descriptionStyleName, description);
            }
            if (hasTitle || hasDescription) {
                row = row.nextRow();
            }
            CellGenerator firstCell = writeHeaders(row, headers, columns.keySet());
            CellGenerator lastCell = writeRows(row, rows, columns, reportConfiguration);
            firstCell.startTable();
            lastCell.endTable(tableConfiguration);
            if (headerFrozen) {
                sheet.withFrozenRows(headerRow + 1);
            }
        });
    }

    private static boolean isPresent(String text) {
        return text != null && !text.isEmpty();
    }

    @Override
    public Workbook createWorkbook() {
        return workbookGenerator.createWorkbook();
    }

    private static <T> NavigableMap<Integer, ColumnConfiguration<T>> placeColumns(ReportConfiguration<T> reportConfiguration) {
        if (reportConfiguration instanceof AnnotatedReportConfiguration<T> annotated) {
            annotated.checkHasOtherThanCalculatedColumns();
        }
        NavigableMap<Integer, ColumnConfiguration<T>> columns = ColumnPlacement.place(reportConfiguration.displayedColumns());
        if (columns.isEmpty()) {
            throw new IllegalArgumentException("The report for sheet '" + reportConfiguration.getReportSheetName() + "' has no displayed columns");
        }
        for (ColumnConfiguration<T> column : columns.values()) {
            if (column instanceof AnnotationColumn<T> annotated) {
                annotated.check();
            }
            checkNumberFormat(column);
        }
        return columns;
    }

    private static void checkNumberFormat(ColumnConfiguration<?> column) {
        Optional.ofNullable(column.getNumberFormat()).flatMap(NumberFormatRules::problemOf).ifPresent(problem -> {
            throw new IllegalArgumentException(String.format("The number format '%s' of the column '%s' %s",
                column.getNumberFormat(), column.getPropertyName(), problem));
        });
    }

    private static <T> void checkCalculatedColumns(NavigableMap<Integer, ColumnConfiguration<T>> columns, FormulaRules.TableOfReport table) {
        FormulaRules rules = new FormulaRules();
        Map<Integer, Set<Integer>> needed = new TreeMap<>();
        columns.forEach((columnNum, column) -> {
            if (column instanceof FormulaColumn<T> calculated) {
                calculated.checkFormula(rules, table);
                needed.put(columnNum, calculated.neededColumns(table));
            }
        });
        for (Integer columnNum : needed.keySet()) {
            List<String> circle = circleFrom(columnNum, columnNum, needed, new HashSet<>()).stream().map(table.headers()::get).toList();
            if (circle.size() == 1) {
                throw new IllegalArgumentException(String.format("The calculated column '%s' refers to itself, which Excel cannot calculate: '%s'",
                    circle.get(0), columns.get(columnNum).getColumnValue(null)));
            }
            if (!circle.isEmpty()) {
                throw new IllegalArgumentException(String.format("The calculated columns '%s' refer to each other in a circle, which Excel cannot calculate",
                    String.join("', '", circle)));
            }
        }
    }

    /** The columns on a way from one column to one that needs the other, or none if there is no way. */
    private static Deque<Integer> circleFrom(Integer from, Integer to, Map<Integer, Set<Integer>> needed, Set<Integer> visited) {
        Set<Integer> next = needed.getOrDefault(from, Set.of());
        if (next.contains(to)) {
            return new ArrayDeque<>(List.of(from));
        }
        for (Integer column : next) {
            Deque<Integer> way = visited.add(column) ? circleFrom(column, to, needed, visited) : new ArrayDeque<>();
            if (!way.isEmpty()) {
                way.addFirst(from);
                return way;
            }
        }
        return new ArrayDeque<>();
    }

    private void createStyles(ReportConfiguration<?> reportConfiguration) {
        new DefaultReportStyler().createStyles(workbookGenerator.cellStyler());
        reportConfiguration.createStyles(workbookGenerator.cellStyler());
    }

    private void checkStyle(String what, String styleName) {
        if (!workbookGenerator.hasStyle(styleName)) {
            throw new IllegalArgumentException(String.format("The style '%s' of the %s does not exist in this report", styleName, what));
        }
    }

    private static RowGenerator writeHeading(RowGenerator row, NavigableMap<Integer, String> headers, String styleName, String text) {
        row.cell(headers.firstKey())
            .usingStyle(styleName)
            .mergeWithNextXCells(headers.size() - 1)
            .havingValue(text);
        return row.nextRow();
    }

    private static CellGenerator writeHeaders(RowGenerator row, NavigableMap<Integer, String> headers, Set<Integer> reportColumns) {
        headers.forEach((columnNum, header) -> {
            CellGenerator cell = row.cell(columnNum).havingValue(header);
            if (reportColumns.contains(columnNum)) {
                cell.autosize();
            } else {
                // Measuring every row of up to 16,000 empty columns takes minutes. The extra is for the filter button.
                cell.cellWidth(header.length() + 4);
            }
        });
        return row.cell(headers.firstKey());
    }

    /** Writes the rows below the headers and returns the last cell. */
    private static <T> CellGenerator writeRows(RowGenerator headerRow, List<Object[]> rows, NavigableMap<Integer, ColumnConfiguration<T>> columns, ReportConfiguration<T> reportConfiguration) {
        if (rows.isEmpty()) {
            // A table needs at least one row below its header.
            RowGenerator blankRow = headerRow.nextRow();
            columns.keySet().forEach(blankRow::cell);
            return blankRow.cell(columns.lastKey());
        }
        CellGenerator cell = null;
        RowGenerator row = headerRow;
        for (Object[] values : rows) {
            row = row.nextRow();
            int i = 0;
            for (Map.Entry<Integer, ColumnConfiguration<T>> column : columns.entrySet()) {
                cell = row.cell(column.getKey());
                reportConfiguration.applyStyleAndValueToCell(cell, column.getValue(), values[i++]);
            }
        }
        return cell;
    }
}
