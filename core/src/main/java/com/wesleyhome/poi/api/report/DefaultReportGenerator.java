package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.RowGenerator;
import com.wesleyhome.poi.api.SheetGenerator;
import com.wesleyhome.poi.api.WorkbookGenerator;
import com.wesleyhome.poi.api.internal.ExtendedCellStyle;
import org.apache.commons.lang3.StringUtils;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.ss.util.WorkbookUtil;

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
        NavigableMap<Integer, ColumnConfiguration<T>> columns = columnsByNumber(reportConfiguration);
        NavigableMap<Integer, String> headers = headersByNumber(columns, reportConfiguration.columnHeaders());

        workbookGenerator.generateStyles(reportConfiguration::createStyles);
        String sheetName = WorkbookUtil.createSafeSheetName(reportConfiguration.getReportSheetName());
        String usedSheetName = sheetNames.putIfAbsent(sheetName, sheetName);
        SheetGenerator sheet = workbookGenerator.sheet(usedSheetName == null ? sheetName : usedSheetName);
        RowGenerator row = usedSheetName == null ? sheet.row() : sheet.nextRow().nextRow();

        boolean hasTitle = !StringUtils.isEmpty(reportConfiguration.getReportTitle());
        boolean hasDescription = reportConfiguration.hasReportDescriptionDetails();
        if (hasTitle) {
            row = writeHeading(row, headers, reportConfiguration.getReportTitleStyleName(), reportConfiguration.getReportTitle());
        }
        if (hasDescription) {
            row = writeHeading(row, headers, reportConfiguration.getReportDescriptionDetailStyleName(), reportConfiguration.getReportDescriptionDetail());
        }
        if (hasTitle || hasDescription) {
            row = row.nextRow();
        }

        RowGenerator headerRow = row.withStartColumn(headers.firstKey());
        headers.forEach((columnNum, header) -> {
            CellGenerator cell = headerRow.nextCell();
            if (columnNum.equals(headers.firstKey())) {
                cell.startTable();
            }
            cell.autosize().havingValue(header);
        });
        Iterator<T> records = data.iterator();
        // A table needs at least one row below its header, so without records this writes a blank one.
        do {
            row = row.nextRow().withStartColumn(headers.firstKey());
            boolean hasRecord = records.hasNext();
            T record = hasRecord ? records.next() : null;
            for (Integer columnNum : headers.keySet()) {
                CellGenerator valueCell = row.nextCell();
                ColumnConfiguration<T> column = columns.get(columnNum);
                if (hasRecord && column != null) {
                    reportConfiguration.applyStyleAndValueToCell(valueCell, column, column.getColumnValue(record));
                    keepStyle(valueCell);
                }
            }
        } while (records.hasNext());
        row.endTable(reportConfiguration.getTableConfiguration());
        return this;
    }

    @Override
    public Workbook create() {
        return workbookGenerator.createWorkbook();
    }

    private static <T> NavigableMap<Integer, ColumnConfiguration<T>> columnsByNumber(ReportConfiguration<T> reportConfiguration) {
        NavigableMap<Integer, ColumnConfiguration<T>> columns = new TreeMap<>();
        for (ColumnConfiguration<T> column : reportConfiguration.displayedColumns()) {
            columns.put(CellReference.convertColStringToIndex(column.getColumn()), column);
        }
        if (columns.isEmpty()) {
            throw new IllegalArgumentException("The report for sheet '" + reportConfiguration.getReportSheetName() + "' has no displayed columns");
        }
        return columns;
    }

    /**
     * The header of every column in the table's range, including the gaps between the report's columns. Excel repairs
     * a file with a table in which a header is empty or, ignoring case, used twice, so a missing header gets the name
     * that Excel itself would give it.
     */
    private static <T> NavigableMap<Integer, String> headersByNumber(NavigableMap<Integer, ColumnConfiguration<T>> columns, List<String> columnHeaders) {
        NavigableMap<Integer, String> headers = new TreeMap<>();
        Map<String, ColumnConfiguration<T>> used = new TreeMap<>(String.CASE_INSENSITIVE_ORDER);
        Iterator<String> texts = columnHeaders.iterator();
        columns.forEach((columnNum, column) -> {
            String header = texts.next();
            if (header == null || header.isEmpty()) {
                return;
            }
            ColumnConfiguration<T> other = used.put(header, column);
            if (other != null) {
                throw new IllegalArgumentException(String.format("Column header '%s' is used by both '%s' and '%s'; headers must differ in more than case",
                    header, other.getPropertyName(), column.getPropertyName()));
            }
            headers.put(columnNum, header);
        });
        for (int columnNum = columns.firstKey(); columnNum <= columns.lastKey(); columnNum++) {
            if (!headers.containsKey(columnNum)) {
                int suffix = columnNum - columns.firstKey() + 1;
                while (used.containsKey("Column" + suffix)) {
                    suffix++;
                }
                headers.put(columnNum, "Column" + suffix);
                used.put("Column" + suffix, null);
            }
        }
        return headers;
    }

    private RowGenerator writeHeading(RowGenerator row, NavigableMap<Integer, String> headers, String styleName, String text) {
        CellGenerator cell = row.withStartColumn(headers.firstKey()).nextCell()
            .usingStyle(styleName)
            .mergeWithNextXCells(headers.size() - 1)
            .havingValue(text);
        keepStyle(cell);
        return row.nextRow();
    }

    /**
     * Named styles are looked up when the workbook is written, by which time another report may have redefined them. So
     * this gives the look that the cell has now a name that no styler uses.
     */
    private void keepStyle(CellGenerator cell) {
        cell.as(CELL_STYLE);
        ExtendedCellStyle look = workbookGenerator.cellStyler().usingStyle(CELL_STYLE).getCellStyle();
        String name = cellStyleNames.computeIfAbsent(look, style -> CELL_STYLE + cellStyleNames.size());
        cell.as(name).usingStyle(name);
    }
}
