package com.wesleyhome.poi.examples;

import com.wesleyhome.poi.api.Banding;
import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.RgbColor;
import com.wesleyhome.poi.api.SheetGenerator;
import com.wesleyhome.poi.api.WorkbookGenerator;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Workbook;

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

    /** Creates a sheet for each region, a row for each month and a cell for each value. */
    static Workbook sheetsAndRowsFromData() {
        List<List<Object>> months = List.of(List.of("January", 120), List.of("February", 95));
        return WorkbookGenerator.createNewWorkbook()
            .generateSheets(List.of("North", "South"), (workbook, region) -> workbook.sheet(region)
                .generateRows(months, (row, month) -> row.generateCells(month, CellGenerator::havingValue)))
            .createWorkbook();
    }
}
