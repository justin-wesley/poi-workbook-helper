package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.report.ReportGenerator;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import com.wesleyhome.test.jupiter.annotations.GeneratedParametersTest;
import com.wesleyhome.test.jupiter.annotations.StringSource;
import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.AreaReference;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFTable;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.EnumSource;
import org.junit.jupiter.params.provider.ValueSource;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTTableColumn;

import java.util.List;
import java.util.stream.Stream;

import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatThrownBy;

/** An .xlsx file takes _x0041_ for the letter A, in every text and name, unless its first underscore is written as _x005F_. */
class EscapedTextsTest {

    private static final String CODE = "_x0041_";
    private static final String IN_FILE = "_x005F_x0041_";

    private static String inFile(WorkbookType type) {
        return type == WorkbookType.EXCEL_BIN ? CODE : IN_FILE;
    }

    private static String text(Sheet sheet, int row, int column) {
        return sheet.getRow(row).getCell(column).getStringCellValue();
    }

    @GeneratedParametersTest
    void areThoseOfTheUserInCells(WorkbookType type, boolean link, @StringSource(values = {
        CODE, "_x0041_x0042_", "_x005F_x0041_", "a_x000D_b", "a\nb_x000a_", "_x0041", "_X0041_", "\uD83D\uDE00_x00e9_", "a\tb"}) String text) {
        SheetGenerator sheet = WorkbookGenerator.createSheet(type);
        CellGenerator cell = sheet.nextCell();
        if (link) {
            cell.havingValue(new Link("https://example.com/_x0041_", text));
        } else {
            cell.havingValue(text);
        }
        Workbook workbook = sheet.createWorkbook();

        Cell written = workbook.getSheetAt(0).getRow(0).getCell(0);
        assertThat(written.getStringCellValue()).isEqualTo(text);
        assertThat(written.getRichStringCellValue().getString()).isEqualTo(text);
        Cell read = saveAndReopen(workbook).getSheetAt(0).getRow(0).getCell(0);
        assertThat(read.getStringCellValue()).isEqualTo(text);
        if (link) {
            assertThat(read.getHyperlink().getAddress()).isEqualTo("https://example.com/_x0041_");
        }
    }

    @ParameterizedTest
    @EnumSource(value = WorkbookType.class, names = "EXCEL_BIN", mode = EnumSource.Mode.EXCLUDE)
    void areEscapedOnceInTheFile(WorkbookType type) {
        SheetGenerator sheet = WorkbookGenerator.createSheet(type);
        sheet.nextCell().havingValue("_x0041_x0042_ a\nb");

        XSSFCell cell = (XSSFCell) saveAndReopen(sheet.createWorkbook()).getSheetAt(0).getRow(0).getCell(0);
        assertThat(cell.getRichStringCellValue().getCTRst().getT()).isEqualTo("_x005F_x0041_x005F_x0042_ a\nb");
    }

    /** Excel counts the characters that it shows. */
    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void canBeAsLongAsOthers(WorkbookType type) {
        String text = CODE.repeat(4681);
        SheetGenerator sheet = WorkbookGenerator.createSheet(type);
        sheet.nextCell().havingValue(text);

        assertThat(text).hasSize(32767);
        assertThat(text(saveAndReopen(sheet.createWorkbook()).getSheetAt(0), 0, 0)).isEqualTo(text);
    }

    public record Item(@ReportColumn(columnHeader = "_x0041_ head") String name) {
    }

    @Test
    void areThoseOfTheUserInReports() {
        Sheet sheet = saveAndReopen(ReportGenerator.createReport(List.of(new Item(CODE)), Item.class).createWorkbook()).getSheetAt(0);
        List<String> texts = Stream.iterate(0, row -> row <= sheet.getLastRowNum(), row -> row + 1)
            .filter(row -> sheet.getRow(row) != null && sheet.getRow(row).getCell(0) != null).map(row -> text(sheet, row, 0)).toList();

        assertThat(texts).endsWith("_x0041_ head", CODE);
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void areThoseOfTheUserInFormulas(WorkbookType type) {
        SheetGenerator sheet = WorkbookGenerator.createSheet(type);
        sheet.nextCell().withFormula("LEN(\"" + CODE + "\")");

        assertThat(saveAndReopen(sheet.createWorkbook()).getSheetAt(0).getRow(0).getCell(0).getCellFormula()).isEqualTo("LEN(\"" + inFile(type) + "\")");
    }

    /** POI shows the names as they are in the file. */
    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void areThoseOfTheUserInNamesOfSheets(WorkbookType type) {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook(type);
        workbook.sheet(CODE).withPrintSetup(PrintSetup.landscape().withPrintArea("A1:B2").withRepeatedRows("1:1")).nextCell().havingValue(5);
        workbook.sheet("A").withValidation("A1", Validation.listFrom(CODE + "!$A$1")).nextCell().withFormula("SUM(" + CODE + "!A1)");
        Workbook written = saveAndReopen(workbook.createWorkbook());

        assertThat(written.getSheetName(0)).isEqualTo(inFile(type));
        assertThat(written.getSheetName(1)).isEqualTo("A");
        assertThat(written.getSheetAt(1).getRow(0).getCell(0).getCellFormula()).isEqualTo("SUM(" + inFile(type) + "!A1)");
        assertThat(written.getSheetAt(1).getDataValidations().get(0).getValidationConstraint().getFormula1()).isEqualTo(inFile(type) + "!$A$1");
        assertThat(written.getAllNames()).hasSize(2).allSatisfy(name -> assertThat(name.getRefersToFormula().replace("'", "")).startsWith(inFile(type) + "!"));
        assertThat(saveAndReopen(workbook.createWorkbook()).getSheetName(0)).isEqualTo(inFile(type));
    }

    @Test
    void areThoseOfTheUserInTables() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data");
        sheet.nextCell().havingValue(CODE).startTable().nextCell().havingValue("A").nextCell().havingValue("l\nb_x000a_").nextCell().havingValue("Total");
        sheet.nextRow().nextCell().havingValue(1).nextCell().havingValue(2).nextCell().havingValue(3).nextCell().withFormula("[@_x0041_]+[@A]");
        sheet.endTable(new DefaultTableConfiguration(TableStyle.NONE).withName(CODE).withTotals(
            TableTotals.of(List.of(TotalsRowFunction.SUM)).withLabel("A", CODE)));
        sheet.cell("G1").withFormula("SUM(_x0041_[_x0041_])+SUM(_x0041_[l\nb_x000a_])");
        XSSFSheet written = ((XSSFWorkbook) saveAndReopen(sheet.createWorkbook())).getSheet("Data");
        XSSFTable table = written.getTables().get(0);
        List<CTTableColumn> columns = table.getCTTable().getTableColumns().getTableColumnList();

        assertThat(table.getDisplayName()).isEqualTo(IN_FILE);
        assertThat(table.getName()).isEqualTo(IN_FILE);
        assertThat(columns).extracting(CTTableColumn::getName).containsExactly(IN_FILE, "A", "l_x000a_b_x005F_x000a_", "Total");
        assertThat(columns.get(1).getTotalsRowLabel()).isEqualTo(IN_FILE);
        assertThat(text(written, 0, 0)).isEqualTo(CODE);
        assertThat(text(written, 2, 1)).isEqualTo(CODE);
        String sum = IN_FILE + "[[#This Row],[" + IN_FILE + "]]+" + IN_FILE + "[[#This Row],[A]]";
        assertThat(written.getRow(1).getCell(3).getCellFormula()).isEqualTo(sum);
        assertThat(columns.get(3).getCalculatedColumnFormula().getStringValue()).isEqualTo(sum);
        assertThat(written.getRow(2).getCell(0).getCellFormula()).isEqualTo("SUBTOTAL(109," + IN_FILE + "[" + IN_FILE + "])");
        assertThat(written.getRow(0).getCell(6).getCellFormula()).isEqualTo("SUM(" + IN_FILE + "[" + IN_FILE + "])+SUM(" + IN_FILE + "[l\nb_x005F_x000a_])");
    }

    @ParameterizedTest
    @ValueSource(strings = {"_x0001_", "_xD83D_", "_xFFFF_", "_x005F_x0041_"})
    void canBeHeadersThatLookLikeOtherCharacters(String header) {
        SheetGenerator sheet = WorkbookGenerator.createSheet();
        sheet.nextCell().havingValue(header).startTable().nextRow().nextCell().havingValue(1).endTable(TableStyle.NONE);

        assertThat(text(saveAndReopen(sheet.createWorkbook()).getSheetAt(0), 0, 0)).isEqualTo(header);
    }

    /** Excel counts the characters that it shows, here 8192 in both cells. */
    @Test
    void canBeInFormulasAsLongAsOthers() {
        String longText = "+LEN(\"" + CODE.repeat(36) + "\")";
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data");
        sheet.nextCell().havingValue("Number").startTable().nextRow().nextCell().havingValue(1);
        sheet.endTable(new DefaultTableConfiguration(TableStyle.NONE).withName("T"));
        for (String start : List.of("1", "SUM(T[Number])")) {
            String formula = start + longText.repeat((8192 - start.length()) / longText.length());
            formula += " ".repeat(8192 - formula.length());
            sheet.cell("C1").withFormula(formula);
            XSSFCell cell = (XSSFCell) sheet.createWorkbook().getSheetAt(0).getRow(0).getCell(2);
            assertThat(cell.getCTCell().getF().getStringValue()).startsWith(start).contains(IN_FILE).hasSizeGreaterThan(8192);

            sheet.cell("C1").withFormula(formula + " ");
            assertThatThrownBy(sheet::createWorkbook).hasMessageContaining("has 8193 characters");
        }
    }

    /** POI allows the cells of a table to be created after it. */
    @Test
    void doNotGetInTheWayOfTablesThatAreAddedWithPoi() {
        XSSFWorkbook workbook = (XSSFWorkbook) WorkbookGenerator.createSheet("Data").createWorkbook();
        XSSFSheet sheet = workbook.getSheet("Data");
        XSSFTable table = sheet.createTable(new AreaReference("B3:C4", SpreadsheetVersion.EXCEL2007));
        table.updateHeaders();
        sheet.createRow(2).createCell(1).setCellValue(CODE);
        table.updateHeaders();
        sheet.getRow(2).createCell(2).setCellValue(5);
        table.updateHeaders();

        assertThat(table.getCTTable().getTableColumns().getTableColumnList()).extracting(CTTableColumn::getName).containsExactly(IN_FILE, "5");
    }
}
