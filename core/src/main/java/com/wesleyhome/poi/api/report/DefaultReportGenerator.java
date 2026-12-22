package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.RowGenerator;
import com.wesleyhome.poi.api.SheetGenerator;
import com.wesleyhome.poi.api.TableConfiguration;
import com.wesleyhome.poi.api.WorkbookGenerator;
import com.wesleyhome.poi.api.internal.CellStyleSpec;
import com.wesleyhome.poi.api.internal.DefaultCellStyler;
import com.wesleyhome.poi.api.internal.DefaultWorkbookGenerator;
import com.wesleyhome.poi.api.internal.SheetNames;
import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.WorkbookUtil;

import java.util.*;

final class DefaultReportGenerator implements ReportGenerator {

    private static final String CELL_STYLE = "__REPORT_CELL__";

    private final WorkbookGenerator workbookGenerator;
    /** The names of the sheets used so far, by {@link SheetNames#toComparable}. */
    private final Map<String, String> sheetNames = new HashMap<>();
    private final Map<CellStyleSpec, String> cellStyleNames = new HashMap<>();

    DefaultReportGenerator() {
        workbookGenerator = WorkbookGenerator.createNewWorkbook();
    }

    @Override
    public <T> ReportGenerator applyReport(Iterable<? extends T> data, ReportConfiguration<T> reportConfiguration) {
        // Everything that can fail on what the caller supplies comes first, so that a report that fails is not half written.
        NavigableMap<Integer, ColumnConfiguration<T>> columns = placeColumns(reportConfiguration);
        NavigableMap<Integer, String> headers = TableHeaders.of(columns, reportConfiguration.columnHeaders());
        String sheetName = WorkbookUtil.createSafeSheetName(reportConfiguration.getReportSheetName());
        String title = reportConfiguration.getReportTitle();
        String titleStyleName = reportConfiguration.getReportTitleStyleName();
        String description = reportConfiguration.getReportDescriptionDetail();
        String descriptionStyleName = reportConfiguration.getReportDescriptionDetailStyleName();
        RecordReader.checkHeading("title", title);
        RecordReader.checkHeading("description", description);
        boolean hasTitle = isPresent(title);
        // A description that repeats the title says nothing.
        boolean hasDescription = isPresent(description) && !description.equals(title);
        TableConfiguration tableConfiguration = Objects.requireNonNull(reportConfiguration.getTableConfiguration(), "tableConfiguration");

        String comparableName = SheetNames.toComparable(sheetName);
        String usedSheetName = sheetNames.get(comparableName);
        int firstRow = usedSheetName == null ? 0 : workbookGenerator.sheet(usedSheetName).rowNum() + 2;
        int headerRow = firstRow + (hasTitle ? 1 : 0) + (hasDescription ? 1 : 0) + (hasTitle || hasDescription ? 1 : 0);
        List<Object[]> rows = new RecordReader<>(columns.values(), AbstractReportConfiguration.writesByColumnType(reportConfiguration))
            .read(Objects.requireNonNull(data, "data"), sheetName, SpreadsheetVersion.EXCEL2007.getLastRowIndex() - headerRow);
        createStyles(reportConfiguration);

        sheetNames.putIfAbsent(comparableName, sheetName);
        SheetGenerator sheet = workbookGenerator.sheet(sheetNames.get(comparableName));
        RowGenerator row = usedSheetName == null ? sheet.row() : sheet.nextRow().nextRow();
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
        return this;
    }

    private static boolean isPresent(String text) {
        return text != null && !text.isEmpty();
    }

    @Override
    public Workbook createWorkbook() {
        return workbookGenerator.createWorkbook();
    }

    private static <T> NavigableMap<Integer, ColumnConfiguration<T>> placeColumns(ReportConfiguration<T> reportConfiguration) {
        NavigableMap<Integer, ColumnConfiguration<T>> columns = ColumnPlacement.place(reportConfiguration.displayedColumns());
        if (columns.isEmpty()) {
            throw new IllegalArgumentException("The report for sheet '" + reportConfiguration.getReportSheetName() + "' has no displayed columns");
        }
        for (ColumnConfiguration<T> column : columns.values()) {
            if (column instanceof AnnotatedColumn) {
                ((AnnotatedColumn<T>) column).checkReferences();
            }
        }
        return columns;
    }

    /**
     * Starts from the built-in and the default report styles, whatever an earlier report made of them. Styles that an
     * earlier report added under names of its own remain.
     */
    private void createStyles(ReportConfiguration<?> reportConfiguration) {
        DefaultWorkbookGenerator.createBuiltinStyles(workbookGenerator.cellStyler());
        new DefaultReportStyler().createStyles(workbookGenerator.cellStyler().reset());
        workbookGenerator.generateStyles(reportConfiguration::createStyles);
    }

    private RowGenerator writeHeading(RowGenerator row, NavigableMap<Integer, String> headers, String styleName, String text) {
        CellGenerator cell = row.cell(headers.firstKey())
            .usingStyle(styleName)
            .mergeWithNextXCells(headers.size() - 1)
            .havingValue(text);
        keepStyle(cell);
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
    private <T> CellGenerator writeRows(RowGenerator headerRow, List<Object[]> rows, NavigableMap<Integer, ColumnConfiguration<T>> columns, ReportConfiguration<T> reportConfiguration) {
        if (rows.isEmpty()) {
            // A table needs at least one row below its header.
            RowGenerator blankRow = headerRow.nextRow();
            columns.keySet().forEach(blankRow::cell);
            return blankRow.cell(columns.lastKey());
        }
        CellWriter<T> cellWriter = new CellWriter<>(reportConfiguration);
        CellGenerator cell = null;
        RowGenerator row = headerRow;
        for (Object[] values : rows) {
            row = row.nextRow();
            int i = 0;
            for (Map.Entry<Integer, ColumnConfiguration<T>> column : columns.entrySet()) {
                cell = row.cell(column.getKey());
                cellWriter.write(cell, column.getValue(), values[i++]);
            }
        }
        return cell;
    }

    /**
     * Named styles are looked up when the workbook is written, by which time another report may have redefined them. So
     * this gives the look that the cell has now a name that no styler uses, and returns that name.
     */
    private String keepStyle(CellGenerator cell) {
        cell.as(CELL_STYLE);
        CellStyleSpec look = ((DefaultCellStyler) workbookGenerator.cellStyler().usingStyle(CELL_STYLE)).getCellStyle();
        String name = cellStyleNames.get(look);
        if (name == null) {
            name = CELL_STYLE + cellStyleNames.size();
            cellStyleNames.put(look, name);
            cell.as(name);
        }
        cell.usingStyle(name);
        return name;
    }

    /** Writes the values of one report. */
    private final class CellWriter<T> {
        private final ReportConfiguration<T> reportConfiguration;
        /** The kept styles, or null if the report styles its cells itself and may do so by value. */
        private final Map<ColumnType, String> styleNames;

        CellWriter(ReportConfiguration<T> reportConfiguration) {
            this.reportConfiguration = reportConfiguration;
            this.styleNames = AbstractReportConfiguration.writesByColumnType(reportConfiguration) ? new EnumMap<>(ColumnType.class) : null;
        }

        void write(CellGenerator cell, ColumnConfiguration<T> column, Object value) {
            reportConfiguration.applyStyleAndValueToCell(cell, column, value);
            if (styleNames == null) {
                keepStyle(cell);
                return;
            }
            ColumnType columnType = AbstractReportConfiguration.getColumnType(column, value);
            String styleName = styleNames.get(columnType);
            if (styleName == null) {
                styleNames.put(columnType, keepStyle(cell));
            } else {
                cell.usingStyle(styleName);
            }
        }
    }
}
