package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.RowGenerator;
import com.wesleyhome.poi.api.SheetGenerator;
import com.wesleyhome.poi.api.WorkbookGenerator;
import com.wesleyhome.poi.api.internal.CellStyleSpec;
import com.wesleyhome.poi.api.internal.DefaultCellStyler;
import com.wesleyhome.poi.api.internal.DefaultWorkbookGenerator;
import com.wesleyhome.poi.api.Link;
import com.wesleyhome.poi.api.internal.LinkAddressRules;
import com.wesleyhome.poi.api.internal.SheetNames;
import com.wesleyhome.poi.api.TableConfiguration;
import org.apache.commons.lang3.StringUtils;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.WorkbookUtil;

import java.util.*;

public class DefaultReportGenerator implements ReportGenerator {

    private static final String CELL_STYLE = "__REPORT_CELL__";

    private final WorkbookGenerator workbookGenerator;
    /** The names of the sheets used so far, by {@link SheetNames#toComparable}. */
    private final Map<String, String> sheetNames = new HashMap<>();
    private final Map<CellStyleSpec, String> cellStyleNames = new HashMap<>();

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

        String usedSheetName = sheetNames.putIfAbsent(SheetNames.toComparable(sheetName), sheetName);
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
                if (value instanceof Link) {
                    checkAddress(column, (Link) value);
                }
                values[i++] = value;
            }
            rows.add(values);
        }
        return rows;
    }

    /** The same check is made when the workbook is created, but that is too late to say where the address came from. */
    private static void checkAddress(ColumnConfiguration<?> column, Link link) {
        if (StringUtils.isEmpty(link.address())) {
            return;
        }
        LinkAddressRules.problemOf(link.address()).ifPresent(problem -> {
            throw new IllegalArgumentException(String.format("The link of property '%s' %s", column.getPropertyName(), problem));
        });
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
