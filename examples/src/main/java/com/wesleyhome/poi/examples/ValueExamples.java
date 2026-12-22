package com.wesleyhome.poi.examples;

import com.wesleyhome.poi.api.BuiltInStyles;
import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.Link;
import com.wesleyhome.poi.api.WorkbookGenerator;
import org.apache.poi.ss.usermodel.Workbook;

import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.LocalTime;
import java.util.List;

/** What can go into a cell. */
final class ValueExamples {

    private ValueExamples() {
    }

    /** The Java type of the value decides the type of the cell. Dates and times have a format unless you set another one. */
    static Workbook values() {
        return WorkbookGenerator.createSheet("Values")
            .nextCell().havingValue("Text").nextCell().havingValue("Hello")
            .nextRow().nextCell().havingValue("Whole number").nextCell().havingValue(42).withIntegerFormat()
            .nextRow().nextCell().havingValue("Decimal number").nextCell().havingValue(1234.5).withNumericFormat()
            .nextRow().nextCell().havingValue("Currency").nextCell().havingValue(1234).withCurrencyFormat()
            .nextRow().nextCell().havingValue("Accounting").nextCell().havingValue(-1234.5).withAccountingFormat()
            .nextRow().nextCell().havingValue("Yes or no").nextCell().havingValue(true)
            .nextRow().nextCell().havingValue("Date")
            .nextCell().havingValue(LocalDate.of(2026, 1, 15))
            .nextRow().nextCell().havingValue("Date and time")
            .nextCell().havingValue(LocalDateTime.of(2026, 1, 15, 13, 45))
            .nextRow().nextCell().havingValue("Time")
            .nextCell().havingValue(LocalTime.of(13, 45))
            .nextRow().nextCell().havingValue("Date and time in a format of your choice")
            .nextCell().havingValue(LocalDateTime.of(2026, 1, 15, 13, 45)).withDateTimeFormat()
            .nextRow().nextCell().havingValue("Link")
            .nextCell().havingValue(new Link("https://poi.apache.org", "Apache POI")).usingStyle(BuiltInStyles.URL)
            .sheet().autosize()
            .createWorkbook();
    }

    /** Formulas are written without the leading equals sign. Excel calculates them when it opens the file. */
    static Workbook formulas() {
        return WorkbookGenerator.createSheet("Formulas")
            .generateRow(row -> row.generateCells(List.of("Price", "Tax", "Total"), CellGenerator::havingValue))
            .nextRow().nextCell().havingValue(200)
            // Without arguments the formula is used as it is, so a percent sign needs no escaping.
            .nextCell().withFormula("A2*10%")
            // With arguments it is a template for String.format.
            .nextCell().withFormula("A%1$d+B%1$d", 2)
            .nextRow().nextCell().havingValue(80)
            .nextCell().withFormula("A3*10%")
            .nextCell().withFormula("A%1$d+B%1$d", 3)
            // Row 4 adds up the two rows above it.
            .cell("C4").sumOfPreviousXRows(2)
            .createWorkbook();
    }

    /** Cells can be filled in any order by their Excel name. Going on with nextCell continues beside them. */
    static Workbook addressedCells() {
        return WorkbookGenerator.createSheet("Addressed")
            .cell("C3").havingValue("C3")
            .nextCell().havingValue("D3, next to C3")
            .cell("A1").havingValue("A1, filled in last")
            .createWorkbook();
    }
}
