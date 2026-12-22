package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.RowGenerator;
import com.wesleyhome.poi.api.SheetGenerator;
import com.wesleyhome.poi.api.WorkbookGenerator;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellReference;

import java.util.*;

public class DefaultReportGenerator implements ReportGenerator {

    private final WorkbookGenerator workbookGenerator;
    // Generators rather than names, because different names can become the same safe sheet name.
    private final Set<SheetGenerator> usedSheets = new HashSet<>();

    public DefaultReportGenerator() {
        workbookGenerator = WorkbookGenerator.createNewWorkbook();
    }

    @Override
    public <T> ReportGenerator applyReport(Iterable<T> data, ReportConfiguration<T> reportConfiguration) {
        NavigableMap<Integer, ColumnConfiguration<T>> columns = columnsByNumber(reportConfiguration);
        NavigableMap<Integer, String> headers = headersByNumber(columns, reportConfiguration.columnHeaders());

        workbookGenerator.generateStyles(reportConfiguration::createStyles);
        SheetGenerator sheet = workbookGenerator.sheet(reportConfiguration.getReportSheetName());
        RowGenerator row = usedSheets.add(sheet) ? sheet.row() : sheet.nextRow().nextRow();

        boolean hasTitle = reportConfiguration.getReportTitle() != null;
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

    private static RowGenerator writeHeading(RowGenerator row, NavigableMap<Integer, String> headers, String styleName, String text) {
        row.withStartColumn(headers.firstKey()).nextCell()
            .usingStyle(styleName)
            .mergeWithNextXCells(headers.size() - 1)
            .havingValue(text);
        return row.nextRow();
    }
}
