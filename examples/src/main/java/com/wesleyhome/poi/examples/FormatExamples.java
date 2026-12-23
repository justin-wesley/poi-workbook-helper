package com.wesleyhome.poi.examples;

import com.wesleyhome.poi.api.SheetGenerator;
import com.wesleyhome.poi.api.WorkbookGenerator;
import com.wesleyhome.poi.api.WorkbookType;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Workbook;

import java.time.LocalDateTime;
import java.util.List;
import java.util.stream.IntStream;

/** The file formats besides the default one. Everything works the same in each of them, but an .xls file has no tables. */
final class FormatExamples {

    private FormatExamples() {
    }

    /** The format of Excel 97 to 2003, to be saved as an .xls file. */
    static Workbook xls() {
        SheetGenerator sheet = WorkbookGenerator.createSheet(WorkbookType.EXCEL_BIN, "Old format");
        sheet.nextCell().havingValue("Saved as .xls").autosize().withBackgroundColor(IndexedColors.LIGHT_YELLOW);
        return sheet.createWorkbook();
    }

    /** An .xlsx file whose POI workbook keeps only the latest rows in memory, for large sheets. */
    static Workbook streaming() {
        SheetGenerator sheet = WorkbookGenerator.createSheet(WorkbookType.EXCEL_STREAM, "Many rows").autosize(1);
        for (int i = 1; i <= 5000; i++) {
            sheet.nextRow().nextCell().havingValue(i)
                .nextCell().havingValue("Row number " + i);
        }
        return sheet.createWorkbook();
    }

    /** Rows that are generated only while the workbook is written, and never all in memory. For very large sheets. */
    static Workbook streamedRows() {
        SheetGenerator sheet = WorkbookGenerator.createSheet(WorkbookType.EXCEL_STREAM, "Measurements").withFrozenRows(1).autosize();
        sheet.nextRow().generateCells(List.of("Number", "Time", "Celsius", "Fahrenheit"), (cell, header) -> cell.havingValue(header).withBoldFont());
        // This could be a query of a database. The stream is opened for each workbook, and closed after its last item.
        sheet.streamRowsFrom(() -> IntStream.rangeClosed(1, 20_000).boxed(), (row, number) -> row
            .nextCell().havingValue(number)
            .nextCell().havingValue(LocalDateTime.of(2026, 1, 1, 0, 0).plusMinutes(number))
            .nextCell().withNumberFormat("0.0").havingValue(20 + 5 * Math.sin(number / 230.0))
            .nextCell().withNumberFormat("0.0").withFormula("C%d*9/5+32", row.rowNum() + 1));
        return sheet.createWorkbook();
    }
}
