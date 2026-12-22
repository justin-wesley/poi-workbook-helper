package com.wesleyhome.poi.examples;

import com.wesleyhome.poi.api.SheetGenerator;
import com.wesleyhome.poi.api.WorkbookGenerator;
import com.wesleyhome.poi.api.WorkbookType;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Workbook;

/** The file formats besides the default one. Everything but tables works the same in each of them. */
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
}
