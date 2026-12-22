package com.wesleyhome.poi.examples;

import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.SheetGenerator;
import com.wesleyhome.poi.api.TableStyle;
import com.wesleyhome.poi.api.WorkbookGenerator;
import com.wesleyhome.poi.api.internal.DefaultTableConfiguration;
import org.apache.poi.ss.usermodel.Workbook;

import java.util.List;

/** Excel tables, with striped rows and filter buttons. Only WorkbookType.EXCEL_OPEN supports them. */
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
            .endTable(style(TableStyle.TABLE_STYLE_MEDIUM_2))
            .createWorkbook();
    }

    /** A sheet can hold several tables, as long as each one ends before the next one starts. */
    static Workbook twoTables() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Two tables");
        sheet.startTable().havingValue("Fruit")
            .nextRow().nextCell().havingValue("Apple")
            .nextRow().nextCell().havingValue("Pear")
            .endTable(style(TableStyle.TABLE_STYLE_LIGHT_9));
        // Leaves one row free between the tables.
        sheet.nextRow().nextRow().nextCell().startTable().havingValue("Vegetable")
            .nextRow().nextCell().havingValue("Carrot")
            .endTable(style(TableStyle.TABLE_STYLE_DARK_3));
        return sheet.createWorkbook();
    }

    /** A table can go without the colors, and keep its filter buttons. */
    static Workbook tableWithoutStyle() {
        return WorkbookGenerator.createSheet("Plain table")
            .startTable().havingValue("Fruit")
            .nextRow().nextCell().havingValue("Apple")
            .nextRow().nextCell().havingValue("Pear")
            .endTable(style(TableStyle.NONE))
            .createWorkbook();
    }

    private static DefaultTableConfiguration style(TableStyle style) {
        return DefaultTableConfiguration.builder().tableStyle(style).build();
    }
}
