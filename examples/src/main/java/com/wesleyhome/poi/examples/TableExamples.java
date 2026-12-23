package com.wesleyhome.poi.examples;

import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.DefaultTableConfiguration;
import com.wesleyhome.poi.api.SheetGenerator;
import com.wesleyhome.poi.api.TableStyle;
import com.wesleyhome.poi.api.TableTotals;
import com.wesleyhome.poi.api.WorkbookGenerator;
import com.wesleyhome.poi.api.WorkbookType;
import com.wesleyhome.poi.api.TotalsRowFunction;
import org.apache.poi.ss.usermodel.Workbook;

import java.util.List;
import java.util.stream.IntStream;

/** Excel tables, with striped rows and filter buttons. WorkbookType.EXCEL_BIN does not have them. */
final class TableExamples {

    private TableExamples() {
    }

    /** A table goes from the cell where it is started to the cell where it is ended. */
    static Workbook table() {
        List<List<Object>> scores = List.of(List.of("Ada", 99), List.of("Grace", 97), List.of("Linus", 88));
        return WorkbookGenerator.createSheet("Scores")
            .startTable()
            .generateCells(List.of("Name", "Score"), CellGenerator::havingValue)
            .nextRow().generateRows(scores, (row, score) -> row.generateCells(score, CellGenerator::havingValue))
            .endTable(TableStyle.TABLE_STYLE_MEDIUM_2)
            .createWorkbook();
    }

    /** A sheet can hold several tables, as long as each one ends before the next one starts. */
    static Workbook twoTables() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Two tables");
        sheet.startTable().havingValue("Fruit")
            .nextRow().nextCell().havingValue("Apple")
            .nextRow().nextCell().havingValue("Pear")
            .endTable(TableStyle.TABLE_STYLE_LIGHT_9);
        // Leaves one row free between the tables.
        sheet.nextRow().nextRow().nextCell().startTable().havingValue("Vegetable")
            .nextRow().nextCell().havingValue("Carrot")
            .endTable(TableStyle.TABLE_STYLE_DARK_3);
        return sheet.createWorkbook();
    }

    /** The totals row is written below the table, and changes with its filters. */
    static Workbook tableWithTotals() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Totals");
        sheet.startTable().generateCells(List.of("Product", "Quantity", "Price"), CellGenerator::havingValue);
        sheet.nextRow().nextCell().havingValue("Keyboard").nextCell().havingValue(3).nextCell().havingValue(79.99).withNumericFormat();
        sheet.nextRow().nextCell().havingValue("Monitor").nextCell().havingValue(2).nextCell().havingValue(249).withNumericFormat();
        sheet.endTable(TableStyle.TABLE_STYLE_MEDIUM_2, TableTotals.labeled("Total")
            .with("Quantity", TotalsRowFunction.SUM)
            .with("Price", TotalsRowFunction.AVERAGE));
        // Like any other formula, one of your own can refer to cells by address.
        sheet.nextRow().nextRow().startTable().generateCells(List.of("Hours", "Rate"), CellGenerator::havingValue)
            .nextRow().generateCells(List.of(8, 95), CellGenerator::havingValue)
            .nextRow().generateCells(List.of(5, 120), CellGenerator::havingValue)
            .endTable(TableStyle.TABLE_STYLE_LIGHT_9, TableTotals.labeled("Amount").withFormula("Rate", "SUMPRODUCT(A7:A8,B7:B8)"));
        return sheet.createWorkbook();
    }

    /** Formulas can refer to a table by its name, and inside the table to the columns of their own row. */
    static Workbook tableFormulas() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        // The table may come later.
        workbook.sheet("Summary")
            .nextRow().nextCell().havingValue("Revenue").nextCell().withFormula("SUM(Sales[Amount])")
            .nextRow().nextCell().havingValue("Products").nextCell().withFormula("ROWS(Sales)");
        List<List<Object>> sales = List.of(List.of("Keyboard", 3, 79.99), List.of("Monitor", 2, 249));
        SheetGenerator sheet = workbook.sheet("Sales");
        sheet.startTable().generateCells(List.of("Product", "Quantity", "Unit price", "Amount"), CellGenerator::havingValue);
        for (List<Object> sale : sales) {
            sheet.nextRow().generateCells(sale, CellGenerator::havingValue).nextCell().withFormula("[@Quantity]*[@[Unit price]]");
        }
        sheet.endTable(new DefaultTableConfiguration(TableStyle.TABLE_STYLE_MEDIUM_2).withName("Sales"));
        return workbook.createWorkbook();
    }

    /** A table can be longer than what POI keeps in memory. The formula in the other sheet does not need the rows either. */
    static Workbook streamedTable() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook(WorkbookType.EXCEL_STREAM);
        workbook.sheet("Summary").nextCell().havingValue("Highest").nextCell().withFormula("MAX(Readings[Value])");
        SheetGenerator sheet = workbook.sheet("Readings");
        sheet.startTable().generateCells(List.of("Number", "Value", "Doubled"), CellGenerator::havingValue);
        for (int i = 1; i <= 5000; i++) {
            sheet.nextRow().generateCells(List.of(i, i * 37 % 1000), CellGenerator::havingValue).nextCell().withFormula("[@Value]*2");
        }
        sheet.endTable(new DefaultTableConfiguration(TableStyle.TABLE_STYLE_MEDIUM_4).withName("Readings")
            .withTotals(TableTotals.labeled("Average").with("Value", TotalsRowFunction.AVERAGE).with("Doubled", TotalsRowFunction.AVERAGE)));
        return workbook.createWorkbook();
    }

    /** The rows of a table can be generated while the workbook is written, so that they are never all in memory. */
    static Workbook tableOfStreamedRows() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook(WorkbookType.EXCEL_STREAM);
        workbook.sheet("Summary").nextCell().havingValue("Highest").nextCell().withFormula("MAX(Readings[Value])");
        SheetGenerator sheet = workbook.sheet("Readings").withFrozenRows(1).autosize();
        sheet.startTable().generateCells(List.of("Number", "Value", "Doubled"), CellGenerator::havingValue);
        // This could be a query of a database. The table ends at the last item, with the totals below.
        sheet.streamRowsFrom(() -> IntStream.rangeClosed(1, 20_000).boxed(), (row, number) -> row
                .nextCell().havingValue(number)
                .nextCell().withNumberFormat("0.0").havingValue(number * 37 % 1000)
                .nextCell().withFormula("[@Value]*2"))
            .endTable(new DefaultTableConfiguration(TableStyle.TABLE_STYLE_MEDIUM_4).withName("Readings")
                .withTotals(TableTotals.labeled("Average").with("Value", TotalsRowFunction.AVERAGE).with("Doubled", TotalsRowFunction.AVERAGE)));
        return workbook.createWorkbook();
    }

    /** A table can go without the colors, and keep its filter buttons. */
    static Workbook tableWithoutStyle() {
        return WorkbookGenerator.createSheet("Plain table")
            .startTable().havingValue("Fruit")
            .nextRow().nextCell().havingValue("Apple")
            .nextRow().nextCell().havingValue("Pear")
            .endTable(TableStyle.NONE)
            .createWorkbook();
    }
}
