package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.RowGenerator;
import com.wesleyhome.poi.api.SheetGenerator;
import com.wesleyhome.poi.api.WorkbookGenerator;
import com.wesleyhome.poi.api.internal.ExtendedCellStyle;
import com.wesleyhome.poi.api.internal.Hyperlink;
import com.wesleyhome.poi.api.internal.TableConfiguration;
import org.apache.commons.lang3.StringUtils;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.WorkbookUtil;

import java.net.URI;
import java.net.URISyntaxException;
import java.util.*;

public class DefaultReportGenerator implements ReportGenerator {

    private static final String CELL_STYLE = "__REPORT_CELL__";

    private final WorkbookGenerator workbookGenerator;
    /** The names of the sheets used so far, by any name that Excel would take for the same one. */
    private final Map<String, String> sheetNames = new TreeMap<>(String.CASE_INSENSITIVE_ORDER);
    private final Map<ExtendedCellStyle, String> cellStyleNames = new HashMap<>();

    public DefaultReportGenerator() {
        workbookGenerator = WorkbookGenerator.createNewWorkbook();
    }

    @Override
    public <T> ReportGenerator applyReport(Iterable<T> data, ReportConfiguration<T> reportConfiguration) {
        // Everything that can fail on what the caller supplies comes first, so that a report that fails is not half written.
        NavigableMap<Integer, ColumnConfiguration<T>> columns = placeColumns(reportConfiguration);
        NavigableMap<Integer, String> headers = TableHeaders.of(columns, reportConfiguration.columnHeaders());
        String sheetName = WorkbookUtil.createSafeSheetName(reportConfiguration.getReportSheetName());
        String title = reportConfiguration.getReportTitle();
        String titleStyleName = reportConfiguration.getReportTitleStyleName();
        boolean hasDescription = reportConfiguration.hasReportDescriptionDetails();
        String description = reportConfiguration.getReportDescriptionDetail();
        String descriptionStyleName = reportConfiguration.getReportDescriptionDetailStyleName();
        TableConfiguration tableConfiguration = Objects.requireNonNull(reportConfiguration.getTableConfiguration(), "tableConfiguration");
        List<Object[]> rows = readRows(Objects.requireNonNull(data, "data"), columns.values());
        createStyles(reportConfiguration);

        String usedSheetName = sheetNames.putIfAbsent(sheetName, sheetName);
        SheetGenerator sheet = workbookGenerator.sheet(usedSheetName == null ? sheetName : usedSheetName);
        RowGenerator row = usedSheetName == null ? sheet.row() : sheet.nextRow().nextRow();
        if (!StringUtils.isEmpty(title)) {
            row = writeHeading(row, headers, titleStyleName, title);
        }
        if (hasDescription) {
            row = writeHeading(row, headers, descriptionStyleName, description);
        }
        if (!StringUtils.isEmpty(title) || hasDescription) {
            row = row.nextRow();
        }

        CellGenerator firstCell = writeHeaders(row, headers, columns.keySet());
        CellGenerator lastCell = writeRows(row, rows, columns, reportConfiguration);
        firstCell.startTable();
        lastCell.endTable(tableConfiguration);
        return this;
    }

    @Override
    public Workbook create() {
        return workbookGenerator.createWorkbook();
    }

    private static <T> NavigableMap<Integer, ColumnConfiguration<T>> placeColumns(ReportConfiguration<T> reportConfiguration) {
        NavigableMap<Integer, ColumnConfiguration<T>> columns = ColumnPlacement.place(reportConfiguration.displayedColumns());
        if (columns.isEmpty()) {
            throw new IllegalArgumentException("The report for sheet '" + reportConfiguration.getReportSheetName() + "' has no displayed columns");
        }
        for (ColumnConfiguration<T> column : columns.values()) {
            if (column instanceof AbstractAnnotatedColumnConfiguration) {
                ((AbstractAnnotatedColumnConfiguration<T, ?>) column).checkReferences();
            }
        }
        return columns;
    }

    private static <T> List<Object[]> readRows(Iterable<T> data, Collection<ColumnConfiguration<T>> columns) {
        List<Object[]> rows = new ArrayList<>();
        for (T record : data) {
            Object[] values = new Object[columns.size()];
            int i = 0;
            for (ColumnConfiguration<T> column : columns) {
                Object value = column.getColumnValue(record);
                if (value instanceof Hyperlink) {
                    checkAddress(column, ((Hyperlink) value).getUrl());
                }
                values[i++] = value;
            }
            rows.add(values);
        }
        return rows;
    }

    /** Makes the check that POI makes when the workbook is created, which is too late to say where the address came from. */
    private static void checkAddress(ColumnConfiguration<?> column, String address) {
        try {
            if (address != null) {
                new URI(address.replace(" ", "%20"));
                return;
            }
        } catch (URISyntaxException e) {
            throw invalidAddress(column, address, e);
        }
        throw invalidAddress(column, null, null);
    }

    private static IllegalArgumentException invalidAddress(ColumnConfiguration<?> column, String address, Exception cause) {
        return new IllegalArgumentException(String.format("The link of property '%s' has an invalid address: '%s'", column.getPropertyName(), address), cause);
    }

    /** Starts from the default styles, so that a styler that leaves one out does not get that of an earlier report. */
    private void createStyles(ReportConfiguration<?> reportConfiguration) {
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
        ExtendedCellStyle look = workbookGenerator.cellStyler().usingStyle(CELL_STYLE).getCellStyle();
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
            this.styleNames = AbstractReportConfiguration.stylesByColumnType(reportConfiguration) ? new EnumMap<>(ColumnType.class) : null;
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
