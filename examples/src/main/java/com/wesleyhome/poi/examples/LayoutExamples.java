package com.wesleyhome.poi.examples;

import com.wesleyhome.poi.api.Banding;
import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.PrintSetup;
import com.wesleyhome.poi.api.RgbColor;
import com.wesleyhome.poi.api.SheetGenerator;
import com.wesleyhome.poi.api.Validation;
import com.wesleyhome.poi.api.WorkbookGenerator;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.PaperSize;
import org.apache.poi.ss.usermodel.Workbook;

import java.time.LocalDate;
import java.util.List;
import java.util.stream.IntStream;

/** Where cells go, and how large they are. */
final class LayoutExamples {

    private LayoutExamples() {
    }

    /** Leaves two rows and one column free. The start row counts from 0, like all row numbers. */
    static Workbook startPosition() {
        return WorkbookGenerator.createSheet("Start").withStartRow(2)
            .nextRow().withStartColumn("B")
            .nextCell().havingValue("B3")
            .nextCell().havingValue("C3")
            // Each row has its own start column.
            .nextRow().withStartColumn("B")
            .nextCell().havingValue("B4")
            .createWorkbook();
    }

    /** Sizes rows and columns, and hides a column. */
    static Workbook sizes() {
        return WorkbookGenerator.createSheet("Sizes")
            .nextRow().height(30)
            .nextCell().havingValue("25 characters wide").cellWidth(25)
            .nextCell().havingValue("Column B is hidden").hide()
            .nextCell().havingValue("This column is as wide as its longest text").autosize()
            .createWorkbook();
    }

    /** Makes all columns as wide as their longest text, apart from those with a width of their own. */
    static Workbook autosizedColumns() {
        return WorkbookGenerator.createSheet("Autosized").autosize()
            .generateRow(row -> row.generateCells(List.of("City", "Country"), CellGenerator::havingValue))
            .nextRow().nextCell().havingValue("Santa Cruz de Tenerife")
            .nextCell().havingValue("Spain")
            .nextCell().havingValue("This column is narrow, so its text wraps").cellWidth(15).withWrappedText()
            .createWorkbook();
    }

    /** Colors rows in turn that are not a table. The colors stay in turn when Excel sorts or inserts rows. */
    static Workbook banding() {
        List<List<Object>> temperatures = List.of(List.of("Oslo", -4, 21), List.of("Rome", 8, 31), List.of("Cairo", 14, 35), List.of("Lima", 23, 17));
        SheetGenerator sheet = WorkbookGenerator.createSheet("Banding");
        sheet.nextRow().generateCells(List.of("City", "January", "July"), (cell, header) -> cell.havingValue(header).withBoldFont())
            .nextRow().generateRows(temperatures, (row, city) -> row.generateCells(city, CellGenerator::havingValue));
        return sheet
            .withBanding("A1:C5", Banding.rows(RgbColor.of("#DDEBF7")).skippingHeaderRows(1))
            // Two colors, from column to column.
            .withBanding("E1:H5", Banding.columns(IndexedColors.LIGHT_YELLOW, IndexedColors.LIGHT_GREEN))
            .createWorkbook();
    }

    /** Keeps the header and the names in view while the rest scrolls. */
    static Workbook frozenPanes() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Attendance").withFrozenRows(1).withFrozenColumns(1);
        sheet.nextRow().nextCell().havingValue("Name")
            .row().generateCells(IntStream.rangeClosed(1, 31).boxed().toList(), (cell, day) -> cell.havingValue("Day " + day));
        for (int person = 1; person <= 100; person++) {
            sheet.nextRow().nextCell().havingValue("Person " + person);
        }
        return sheet.createWorkbook();
    }

    /** A form that accepts only certain values, some of them from another sheet. */
    static Workbook validation() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        SheetGenerator form = workbook.sheet("Orders").autosize();
        form.nextRow().generateCells(List.of("Product", "Status", "Quantity", "Date", "Code", "Discount"), CellGenerator::havingValue);
        form.withValidation("A2:A100", Validation.listFrom("Products!$A$1:$A$3").refusingBlanks())
            .withValidation("B2:B100", Validation.list("Open", "Paid", "Closed"))
            .withValidation("C2:C100", Validation.wholeNumber().between(1, 500)
                .withPrompt("Quantity", "A whole number from 1 to 500")
                .withError("Quantity", "We ship 1 to 500 pieces."))
            .withValidation("D2:D100", Validation.date().atLeast(LocalDate.of(2026, 1, 1)))
            // Written for E2, the first cell. Excel uses E3 for the next one, and so on.
            .withValidation("E2:E100", Validation.formula("AND(LEN(E2)=5,COUNTIF($E$2:$E$100,E2)=1)")
                .withError(null, "Every code has five characters and is used only once."))
            // The user can keep a higher discount after a question.
            .withValidation("F2:F100", Validation.decimal().atMost(0.2).asWarning());
        workbook.sheet("Products").generateRows(List.of("Keyboard", "Monitor", "Mouse"), (row, product) -> row.nextCell().havingValue(product).row());
        return workbook.createWorkbook();
    }

    /** Prints every column on one page, and the header on all of them. */
    static Workbook printSetup() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Readings").withPrintSetup(PrintSetup.landscape()
            .withPaperSize(PaperSize.A4_PAPER)
            .withMargins(0.4, 0.4, 0.8, 0.8)
            .fitToWidth()
            .withRepeatedRows("1:1")
            .withGridlines()
            // A single & starts a code such as &P, the number of the page.
            .withHeader("R&&D", null, "&D")
            .withFooter(null, "Page &P of &N", null));
        sheet.nextRow().generateCells(IntStream.rangeClosed(1, 20).boxed().toList(), (cell, sensor) -> cell.havingValue("Sensor " + sensor));
        for (int minute = 0; minute < 200; minute++) {
            sheet.nextRow().generateCells(IntStream.rangeClosed(1, 20).boxed().toList(), (cell, sensor) -> cell.havingValue(sensor * 1.5));
        }
        return sheet.createWorkbook();
    }

    /** Creates a sheet for each region, a row for each month and a cell for each value. */
    static Workbook sheetsAndRowsFromData() {
        List<List<Object>> months = List.of(List.of("January", 120), List.of("February", 95));
        return WorkbookGenerator.createNewWorkbook()
            .generateSheets(List.of("North", "South"), (workbook, region) -> workbook.sheet(region)
                .generateRows(months, (row, month) -> row.generateCells(month, CellGenerator::havingValue)))
            .createWorkbook();
    }
}
