package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.TableStyle;
import com.wesleyhome.poi.api.internal.DefaultTableTotals.Total;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.util.CellAddress;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFTable;
import org.apache.poi.xssf.usermodel.XSSFTableStyleInfo;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTTableColumn;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.STTotalsRowFunction;

import java.util.ArrayList;
import java.util.HashMap;
import java.util.HashSet;
import java.util.List;
import java.util.Map;
import java.util.Objects;
import java.util.Optional;
import java.util.Set;

/**
 * Writes a table into an .xlsx file. It sees each row right after it was written, because a streamed workbook does not have
 * the rows any more when the table is created.
 */
final class TableWriter {
    /** The default of {@link com.wesleyhome.poi.api.report.annotations.Report#tableStyle()} as well. */
    private static final TableStyle DEFAULT_TABLE_STYLE = TableStyle.TABLE_STYLE_MEDIUM_6;
    private final DefaultSheetGenerator sheet;
    private final WrittenTables.NamedTable named;
    private final WrittenTables tables;
    /** As it is in the file. */
    private final String name;
    /** From left to right, with null for a cell without a text. */
    private final List<String> headers = new ArrayList<>();
    /** What is in the totals row, by the column of the sheet. */
    private final Map<Integer, String> totalsFormulas = new HashMap<>();
    /** By the column of the sheet, as long as all rows have the same formula that refers to a table. */
    private final Map<Integer, CalculatedColumn> calculatedColumns = new HashMap<>();
    private int dataRows;

    private record CalculatedColumn(String givenFormula, TableFormula formula) {
    }

    TableWriter(DefaultSheetGenerator sheet, Table table, WrittenTables tables) {
        this.sheet = sheet;
        this.named = tables.get(table);
        this.tables = tables;
        this.name = EscapedText.escape(named.name());
    }

    private Table table() {
        return named.table();
    }

    /** Comes after the totals were calculated. */
    void add(DefaultRowGenerator row, Row written) {
        int rowNum = written.getRowNum();
        if (rowNum == table().range().getFirstRow()) {
            readHeaders(written);
        } else if (table().hasData(rowNum)) {
            compareFormulas(row);
        } else if (table().totals() != null && rowNum == table().totals().rowNum()) {
            referToTable(written);
        }
    }

    private void readHeaders(Row row) {
        for (int column = table().range().getFirstColumn(); column <= table().range().getLastColumn(); column++) {
            Cell cell = row.getCell(column);
            boolean text = cell != null && cell.getCellType() == CellType.STRING && !cell.getStringCellValue().isEmpty();
            headers.add(text ? cell.getStringCellValue() : null);
        }
    }

    private void compareFormulas(DefaultRowGenerator row) {
        dataRows++;
        if (row.rowNum() > table().range().getFirstRow() + 1) {
            calculatedColumns.entrySet().removeIf(calculated -> {
                DefaultCellGenerator cell = row.existingCell(calculated.getKey());
                return cell == null || !cell.contains(calculated.getValue().givenFormula(), true);
            });
            return;
        }
        for (int column = table().range().getFirstColumn(); column <= table().range().getLastColumn(); column++) {
            DefaultCellGenerator cell = row.existingCell(column);
            if (cell == null || !cell.contains(cell.text(), true)) {
                continue;
            }
            Optional<TableFormula> formula = TableFormula.of(cell.text(), cell, tables);
            if (formula.isPresent() && !formula.get().relative()) {
                calculatedColumns.put(column, new CalculatedColumn(cell.text(), formula.get()));
            }
        }
    }

    /** Lets the functions of the totals row refer to the table as Excel does. */
    private void referToTable(Row row) {
        table().totals().totals().forEach((column, total) -> {
            Cell cell = row.getCell(column);
            String header = headers.get(column - table().range().getFirstColumn());
            // Blank if there is nothing to calculate. What else is wrong is reported once the table is created.
            if (cell.getCellType() != CellType.FORMULA || header == null) {
                return;
            }
            if (total.function() != null) {
                EscapedText.setFormula(cell, TotalsRowFunctions.toFormula(total.function(),
                    TableFormula.referenceTo(name, EscapedText.columnName(header))));
            }
            totalsFormulas.put(column, cell.getCellFormula());
        });
    }

    /** Comes after all rows and merged cells of the sheet. */
    void createOn(Sheet written) {
        XSSFSheet file = written.getWorkbook() instanceof SXSSFWorkbook streamed
            ? streamed.getXSSFWorkbook().getSheet(written.getSheetName()) : (XSSFSheet) written;
        check(file);
        CellRangeAddress range = table().rangeWithTotals();
        XSSFTable created = file.createTable(file.getWorkbook().getCreationHelper().createAreaReference(
            new CellReference(range.getFirstRow(), range.getFirstColumn()), new CellReference(range.getLastRow(), range.getLastColumn())));
        created.getCTTable().addNewAutoFilter().setRef(table().range().formatAsString());
        created.setName(name);
        created.setDisplayName(name);
        CTTableColumn[] columns = created.getCTTable().getTableColumns().getTableColumnArray();
        for (int i = 0; i < columns.length; i++) {
            // POI takes the names from the header, but does not find it in a streamed workbook.
            columns[i].setName(EscapedText.columnName(headers.get(i)));
        }
        describeCalculatedColumns(columns);
        if (table().totals() != null) {
            created.getCTTable().setTotalsRowCount(1);
            describeTotals(columns);
        }
        setStyle(created);
    }

    /** Excel refuses, or offers to repair, a file with a table that breaks one of these rules. */
    private void check(XSSFSheet file) {
        sheet.checkHasData(table());
        CellRangeAddress range = table().rangeWithTotals();
        for (XSSFTable other : file.getTables()) {
            CellRangeAddress otherRange = CellRangeAddress.valueOf(other.getArea().formatAsString());
            if (range.intersects(otherRange)) {
                throw sheet.invalidTable(table(), "overlaps the table " + otherRange.formatAsString());
            }
        }
        for (CellRangeAddress merged : file.getMergedRegions()) {
            if (range.intersects(merged)) {
                throw sheet.mergedCellsIn(table(), merged);
            }
        }
        Set<String> different = new HashSet<>();
        for (int i = 0; i < headers.size(); i++) {
            String header = headers.get(i);
            CellAddress address = new CellAddress(range.getFirstRow(), range.getFirstColumn() + i);
            if (header == null) {
                throw sheet.invalidTable(table(), "needs a text as the header in " + address);
            }
            TableHeaderRules.problemOf(header).ifPresent(problem -> {
                throw sheet.invalidTable(table(), String.format("cannot have the header in %s, which %s", address, problem));
            });
            if (!different.add(TableHeaderRules.toComparable(header))) {
                throw sheet.invalidTable(table(), String.format("has two columns with the same header, ignoring case: %s is '%s'", address, header));
            }
        }
        if (table().totals() != null) {
            sheet.checkTotals(table());
        }
    }

    /** Lets Excel fill a column in new rows, if every row has the same formula for it that refers to a table. */
    private void describeCalculatedColumns(CTTableColumn[] columns) {
        if (dataRows == table().range().getLastRow() - table().range().getFirstRow()) {
            calculatedColumns.forEach((column, calculated) -> columns[column - table().range().getFirstColumn()]
                .addNewCalculatedColumnFormula().setStringValue(EscapedText.escape(calculated.formula().written())));
        }
    }

    /** Tells the table what its totals row shows. */
    private void describeTotals(CTTableColumn[] columns) {
        table().totals().totals().forEach((column, total) -> describeTotal(columns[column - table().range().getFirstColumn()], total, totalsFormulas.get(column)));
    }

    private static void describeTotal(CTTableColumn description, Total total, String formula) {
        if (total.label() != null) {
            description.setTotalsRowLabel(EscapedText.escape(total.label()));
        } else if (total.formula() != null) {
            description.setTotalsRowFunction(STTotalsRowFunction.CUSTOM);
            description.addNewTotalsRowFormula().setStringValue(formula);
        } else if (formula != null) {
            description.setTotalsRowFunction(TotalsRowFunctions.toFileFormat(total.function()));
        }
    }

    private void setStyle(XSSFTable created) {
        TableStyle tableStyle = Objects.requireNonNullElse(table().configuration().getTableStyle(), DEFAULT_TABLE_STYLE);
        created.setStyleName(tableStyle.toString());
        if (tableStyle == TableStyle.NONE) {
            // Leaves a style info without a name, which is how Excel itself writes a table without a style.
            created.setStyleName(null);
        }
        XSSFTableStyleInfo style = (XSSFTableStyleInfo) created.getStyle();
        style.setShowColumnStripes(false);
        style.setShowRowStripes(true);
        style.setFirstColumn(false);
        style.setLastColumn(false);
    }
}
