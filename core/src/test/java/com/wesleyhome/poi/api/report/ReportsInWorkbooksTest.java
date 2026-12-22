package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.CellStyler;
import com.wesleyhome.poi.api.DefaultTableConfiguration;
import com.wesleyhome.poi.api.SheetGenerator;
import com.wesleyhome.poi.api.TableStyle;
import com.wesleyhome.poi.api.TableTotals;
import com.wesleyhome.poi.api.TotalsRowFunction;
import com.wesleyhome.poi.api.WorkbookGenerator;
import com.wesleyhome.poi.api.WorkbookType;
import com.wesleyhome.poi.api.report.CodedColumn.CodedReport;
import com.wesleyhome.poi.api.report.annotations.CalculatedColumn;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import com.wesleyhome.test.jupiter.annotations.GeneratedParametersTest;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFTable;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.EnumSource;
import org.junit.jupiter.params.provider.ValueSource;

import java.io.IOException;
import java.util.List;
import java.util.function.UnaryOperator;

import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static com.wesleyhome.poi.api.report.ReportSheets.area;
import static com.wesleyhome.poi.api.report.ReportSheets.cell;
import static com.wesleyhome.poi.api.report.ReportSheets.font;
import static com.wesleyhome.poi.api.report.ReportSheets.format;
import static com.wesleyhome.poi.api.report.ReportSheets.table;
import static com.wesleyhome.poi.api.report.ReportSheets.text;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;
import static org.assertj.core.api.Assertions.assertThatIllegalStateException;
import static org.assertj.core.api.Assertions.assertThatThrownBy;

/** Reports next to sheets and rows that were written by hand. */
class ReportsInWorkbooksTest {

    @Report(sheetName = "Orders", title = "", tableName = "Orders")
    record Order(String product, @ReportColumn int quantity) {
    }

    @Report(sheetName = "Orders", title = "")
    record Unnamed(int quantity) {
    }

    private static final List<Order> ORDERS = List.of(new Order("Keyboard", 3), new Order("Monitor", 4));

    private static XSSFWorkbook generate(WorkbookGenerator workbook) {
        return (XSSFWorkbook) saveAndReopen(workbook.createWorkbook());
    }

    @Test
    void putsAReportNextToOtherSheets() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        workbook.sheet("Before").cell("A1").havingValue("before");
        ReportGenerator reports = ReportGenerator.into(workbook).applyReport(ORDERS, Order.class);
        workbook.sheet("After").cell("A1").havingValue("after");

        for (XSSFWorkbook written : List.of(generate(workbook), ReportSheets.generate(reports))) {
            assertThat(written).extracting(Sheet::getSheetName).containsExactly("Before", "Orders", "After");
            assertThat(area(table(written.getSheet("Orders")))).isEqualTo("A1:A3");
            assertThat(text(written.getSheet("After"), "A1")).isEqualTo("after");
        }
    }

    enum Above {
        NOTHING("A1:A3"),
        EMPTY_SHEET("A1:A3"),
        START_ROW("A5:A7"),
        ONE_ROW("A3:A5"),
        CURRENT_ROW_IS_NOT_THE_LAST("A12:A14"),
        ROW_WITHOUT_CELLS("A3:A5"),
        TABLE_WITH_TOTALS("A5:A7");

        private final String table;

        Above(String table) {
            this.table = table;
        }

        void write(WorkbookGenerator workbook) {
            switch (this) {
                case NOTHING -> {
                }
                case EMPTY_SHEET -> workbook.sheet("Orders");
                case START_ROW -> workbook.sheet("Orders").withStartRow(4);
                case ONE_ROW -> workbook.sheet("Orders").nextCell().havingValue("above");
                case CURRENT_ROW_IS_NOT_THE_LAST -> workbook.sheet("Orders").cell("A10").havingValue("above").cell("A1").havingValue("top");
                case ROW_WITHOUT_CELLS -> workbook.sheet("Orders").nextRow();
                case TABLE_WITH_TOTALS -> workbook.sheet("Orders").startTable().havingValue("Amount").cell("A2").havingValue(1)
                    .endTable(TableStyle.NONE, TableTotals.NONE.with("Amount", TotalsRowFunction.SUM));
            }
        }
    }

    @ParameterizedTest
    @EnumSource
    void startsBelowTheLastRowOfTheSheetWithOneBlankRowBetween(Above above) {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        above.write(workbook);

        ReportGenerator.into(workbook).applyReport(ORDERS, Order.class);

        List<XSSFTable> tables = generate(workbook).getSheet("Orders").getTables();
        assertThat(area(tables.get(tables.size() - 1))).isEqualTo(above.table);
    }

    @Test
    void continuesBelowTheReport() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        workbook.sheet("Orders").nextCell().havingValue("above");

        ReportGenerator reports = ReportGenerator.into(workbook).applyReport(ORDERS, Order.class);
        assertThat(workbook.sheet()).hasToString("Orders");
        workbook.nextRow().nextCell().havingValue("below");
        reports.applyReport(List.of(new Unnamed(1)), Unnamed.class);

        XSSFSheet sheet = generate(workbook).getSheet("Orders");
        assertThat(text(sheet, "A6")).isEqualTo("below");
        assertThat(sheet.getTables()).extracting(ReportSheets::area).containsExactlyInAnyOrder("A3:A5", "A8:A9");
    }

    @ParameterizedTest
    @ValueSource(strings = {"Orders", "ORDERS"})
    void findsTheSheetThatHasTheSameNameToExcel(String name) {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        workbook.sheet(name).nextCell().havingValue("above");

        ReportGenerator.into(workbook).applyReport(ORDERS, Order.class);

        XSSFWorkbook written = generate(workbook);
        assertThat(written.getNumberOfSheets()).isEqualTo(1);
        assertThat(area(table(written.getSheet(name)))).isEqualTo("A3:A5");
    }

    @Report(sheetName = "In/Out", title = "")
    record Slashed(int count) {
    }

    @Test
    void createsTheSheetWithTheNameThatTheReportHas() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        ReportGenerator reports = ReportGenerator.into(workbook).applyReport(List.of(new Slashed(1)), Slashed.class);

        workbook.sheet("In/Out").nextRow().nextCell().havingValue("below");

        assertThat(text(generate(workbook).getSheet("In Out"), "A3")).isEqualTo("below");
        assertThat(ReportSheets.generate(reports.applyReport(List.of(new Slashed(1)), Slashed.class)).getNumberOfSheets()).isEqualTo(1);
    }

    @Test
    void followsASheetThatWasRenamed() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        ReportGenerator reports = ReportGenerator.into(workbook).applyReport(List.of(new Unnamed(1)), Unnamed.class);
        workbook.sheet("Orders").withSheetName("Old orders");

        reports.applyReport(ORDERS, Order.class);

        assertThat(generate(workbook)).extracting(Sheet::getSheetName).containsExactly("Old orders", "Orders");
    }

    @Test
    void numbersTheTablesOfBothTogether() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        writeTable(workbook.sheet("First"), null);
        ReportGenerator reports = ReportGenerator.into(workbook).applyReport(List.of(new Unnamed(1)), Unnamed.class);
        writeTable(workbook.sheet("Last"), null);
        reports.applyReport(ORDERS, Order.class);

        XSSFWorkbook written = generate(workbook);
        assertThat(table(written.getSheet("First")).getName()).isEqualTo("Table1");
        assertThat(table(written.getSheet("Last")).getName()).isEqualTo("Table3");
        assertThat(written.getSheet("Orders").getTables()).extracting(XSSFTable::getName).containsExactlyInAnyOrder("Table2", "Orders");
    }

    private static void writeTable(SheetGenerator sheet, String name) {
        sheet.cell("A1").havingValue("Amount").startTable().cell("A2").havingValue(5)
            .endTable(new DefaultTableConfiguration(TableStyle.NONE).withName(name));
    }

    @Test
    void refusesATableNameOfTheWorkbook() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        writeTable(workbook.sheet("First"), "ORDERS");

        assertThatIllegalArgumentException().isThrownBy(() -> ReportGenerator.into(workbook).applyReport(ORDERS, Order.class))
            .withMessage("The workbook already has a table 'Orders', and Excel ignores case");
        assertThat(generate(workbook).getNumberOfSheets()).isEqualTo(1);
    }

    @CalculatedColumn(header = "PRICE", formula = "[@QUANTITY]*Prices!$A$2")
    @CalculatedColumn(header = "SHARE", formula = "[@QUANTITY]/SUM(Budget[Amount])")
    @CalculatedColumn(header = "PLAIN", formula = "Prices!A2")
    @Report(sheetName = "Priced", title = "", tableName = "Priced")
    record Priced(int quantity) {
    }

    @Test
    void refersFromAReportToOtherSheetsAndBack() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        writeTable(workbook.sheet("Prices"), "Budget");
        workbook.sheet("Summary").cell("A1").withFormula("SUM(Priced[PRICE])");
        ReportGenerator.into(workbook).applyReport(List.of(new Priced(2), new Priced(3)), Priced.class);

        XSSFWorkbook written = generate(workbook);
        assertThat(cell(written.getSheet("Summary"), "A1").getCellFormula()).isEqualTo("SUM(Priced[PRICE])");
        assertThat(cell(written.getSheet("Priced"), "B2").getCellFormula()).isEqualTo("Priced[[#This Row],[QUANTITY]]*Prices!$A$2");
        assertThat(cell(written.getSheet("Priced"), "C3").getCellFormula()).isEqualTo("Priced[[#This Row],[QUANTITY]]/SUM(Budget[Amount])");
        assertThat(cell(written.getSheet("Priced"), "D3").getCellFormula()).isEqualTo("Prices!A2");
    }

    @Report(sheetName = "Orders", title = "Orders", freezeHeader = true)
    record Frozen(int quantity) {
    }

    @Test
    void doesNotFreezeTheRowsAboveAReport() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        workbook.sheet("Orders").nextCell().havingValue("above");

        assertThatIllegalArgumentException().isThrownBy(() -> ReportGenerator.into(workbook).applyReport(List.of(new Frozen(1)), Frozen.class))
            .withMessage("The header of the report on sheet 'Orders' cannot be frozen, because there are rows above the report. "
                + "Write it first or to another sheet, or freeze the rows of the sheet with withFrozenRows");
        assertThat(generate(workbook).getSheet("Orders").getPaneInformation()).isNull();
    }

    @ParameterizedTest
    @CsvSource({"0, 3", "4, 7"})
    void freezesTheHeaderOfTheFirstReportOnASheetThatIsEmpty(int startRow, int frozenRows) {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        workbook.sheet("Orders").withStartRow(startRow).withFrozenColumns(1);

        ReportGenerator.into(workbook).applyReport(List.of(new Frozen(1)), Frozen.class);

        XSSFSheet sheet = generate(workbook).getSheet("Orders");
        assertThat(sheet.getPaneInformation().getHorizontalSplitPosition()).isEqualTo((short) frozenRows);
        assertThat(sheet.getPaneInformation().getVerticalSplitPosition()).isEqualTo((short) 1);
    }

    private static ReportConfiguration<Order> styled(UnaryOperator<CellStyler> style, String... names) {
        return new AnnotatedReportConfiguration<>(Order.class) {
            @Override
            public void createStyles(CellStyler styler) {
                style.apply(styler);
            }

            @Override
            public CellGenerator applyStyleAndValueToCell(CellGenerator cell, ColumnConfiguration<Order> column, Object value) {
                return cell.havingValue(value).usingStyles(List.of(names));
            }
        };
    }

    @Test
    void usesTheNamedStylesOfTheWorkbook() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook()
            .generateStyles(styler -> styler.withBackgroundColor(IndexedColors.RED).as("mine"));

        ReportGenerator.into(workbook).applyReport(ORDERS, styled(styler -> styler.usingStyle("mine").withItalicFont().as("slanted"), "mine", "slanted"));

        XSSFSheet sheet = generate(workbook).getSheet("Orders");
        assertThat(cell(sheet, "A2").getCellStyle().getFillForegroundColor()).isEqualTo(IndexedColors.RED.getIndex());
        assertThat(font(sheet, "A2").getItalic()).isTrue();
    }

    @Test
    void usesABuiltInStyleThatTheWorkbookRedefined() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook()
            .generateStyles(styler -> styler.withNumberFormat("0.0000").as("NUMERIC"));

        ReportGenerator.into(workbook).applyReport(ORDERS, styled(styler -> styler, "NUMERIC"));

        assertThat(format(generate(workbook).getSheet("Orders"), "A2")).isEqualTo("0.0000");
    }

    @GeneratedParametersTest
    void keepsTheStylesOfAReportFromTheWorkbook(boolean refused) {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook()
            .generateStyles(styler -> styler.withBackgroundColor(IndexedColors.RED).as("mine"));
        ReportConfiguration<Order> report = styled(styler -> {
            styler.withBackgroundColor(IndexedColors.GREEN).as("mine").as("theirs");
            if (refused) {
                throw new IllegalStateException("refused");
            }
            return styler;
        }, "mine");

        if (refused) {
            assertThatIllegalStateException().isThrownBy(() -> ReportGenerator.into(workbook).applyReport(ORDERS, report)).withMessage("refused");
        } else {
            ReportGenerator.into(workbook).applyReport(ORDERS, report);
        }
        workbook.sheet("After").nextCell().havingValue("after").usingStyle("mine");
        workbook.cellStyler().withBoldFont().as("later");
        workbook.sheet("After").cell("B1").havingValue("bold").usingStyle("later");

        XSSFWorkbook written = generate(workbook);
        assertThat(cell(written.getSheet("After"), "A1").getCellStyle().getFillForegroundColor()).isEqualTo(IndexedColors.RED.getIndex());
        assertThat(font(written.getSheet("After"), "B1").getBold()).isTrue();
        if (!refused) {
            assertThat(cell(written.getSheet("Orders"), "A2").getCellStyle().getFillForegroundColor()).isEqualTo(IndexedColors.GREEN.getIndex());
        }
        workbook.cell("C1").usingStyle("theirs");
        assertThatThrownBy(workbook::createWorkbook).hasMessage("The style 'theirs' of cell C1 on sheet 'After' does not exist in this workbook");
    }

    @GeneratedParametersTest
    void leavesTheWorkbookAsItWasIfAReportIsRefused(boolean sheetExists) {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        if (sheetExists) {
            workbook.sheet("Orders").nextCell().havingValue("above").cell("A10").havingValue("last");
        }
        workbook.sheet("Notes").nextCell().havingValue("note");
        String tooLong = "x".repeat(32_768);

        assertThatIllegalArgumentException().isThrownBy(() -> ReportGenerator.into(workbook).applyReport(List.of("a"),
            new CodedReport(new CodedColumn("A", "one", ColumnType.TEXT, text -> tooLong)) {
                @Override
                public String getReportSheetName() {
                    return "Orders";
                }
            }));
        workbook.nextCell().havingValue("next");

        XSSFWorkbook written = generate(workbook);
        assertThat(written.getNumberOfSheets()).isEqualTo(sheetExists ? 2 : 1);
        assertThat(text(written.getSheet("Notes"), "B1")).isEqualTo("next");
        if (sheetExists) {
            assertThat(written.getSheet("Orders").getPhysicalNumberOfRows()).isEqualTo(2);
        }
    }

    /** The method can do anything, so it is only called when everything else is known to work. */
    @GeneratedParametersTest
    void removesAReportWhoseCellCannotBeWritten(boolean sheetExists, boolean opensATable) {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        if (sheetExists) {
            workbook.sheet("Orders").withStartRow(2).nextCell().havingValue("A text that is wider than a column").row().nextCell().havingValue("next to it").cell("A1").havingValue("top");
        }
        workbook.sheet("Notes").nextCell().havingValue("note");
        ReportConfiguration<Order> failing = new AnnotatedReportConfiguration<>(Order.class) {
            private int cells;

            @Override
            public CellGenerator applyStyleAndValueToCell(CellGenerator cell, ColumnConfiguration<Order> column, Object value) {
                if (++cells == 2) {
                    if (opensATable) {
                        cell.startTable();
                    }
                    throw new IllegalStateException("no cell");
                }
                return super.applyStyleAndValueToCell(cell, column, value);
            }
        };
        ReportGenerator reports = ReportGenerator.into(workbook);

        assertThatIllegalStateException().isThrownBy(() -> reports.applyReport(ORDERS, failing)).withMessage("no cell");
        workbook.nextCell().havingValue("next");

        XSSFWorkbook written = generate(workbook);
        assertThat(written).extracting(Sheet::getSheetName).isEqualTo(sheetExists ? List.of("Orders", "Notes") : List.of("Notes"));
        assertThat(text(written.getSheet("Notes"), "B1")).isEqualTo("next");
        if (sheetExists) {
            XSSFSheet sheet = written.getSheet("Orders");
            assertThat(sheet.getPhysicalNumberOfRows()).isEqualTo(2);
            assertThat(sheet.getColumnWidth(0)).isEqualTo(sheet.getDefaultColumnWidth() * 256);
            workbook.sheet("Orders").nextCell().havingValue("below the top");
            assertThat(text(generate(workbook).getSheet("Orders"), "B1")).isEqualTo("below the top");
        }
        reports.applyReport(ORDERS, Order.class);
        assertThat(area(table(generate(workbook).getSheet("Orders")))).isEqualTo(sheetExists ? "A5:A7" : "A1:A3");
    }

    private static ReportConfiguration<Frozen> writing(UnaryOperator<CellGenerator> override) {
        return new AnnotatedReportConfiguration<>(Frozen.class) {
            @Override
            public CellGenerator applyStyleAndValueToCell(CellGenerator cell, ColumnConfiguration<Frozen> column, Object value) {
                return override.apply(super.applyStyleAndValueToCell(cell, column, value));
            }
        };
    }

    @Test
    void removesATableThatACellOfAFailedReportWrote() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        workbook.sheet("Orders").cell("A1").havingValue("Kept").startTable().cell("A2").havingValue(1).endTable(TableStyle.NONE);
        ReportConfiguration<Order> failing = new AnnotatedReportConfiguration<>(Order.class) {
            @Override
            public CellGenerator applyStyleAndValueToCell(CellGenerator cell, ColumnConfiguration<Order> column, Object value) {
                cell.cell("F20").havingValue("Removed").startTable().cell("F21").havingValue(1).endTable(TableStyle.NONE);
                throw new IllegalStateException("no cell");
            }
        };

        assertThatIllegalStateException().isThrownBy(() -> ReportGenerator.into(workbook).applyReport(ORDERS, failing)).withMessage("no cell");

        assertThat(area(table(generate(workbook).getSheet("Orders")))).isEqualTo("A1:A2");
    }

    @Test
    void doesNotFreezeTheRowsOfAFailedReport() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        workbook.sheet("Orders").withFrozenRows(9);

        assertThatIllegalStateException().isThrownBy(() -> ReportGenerator.into(workbook)
            .applyReport(List.of(new Frozen(1)), writing(CellGenerator::startTable)));
        workbook.sheet("Orders").nextCell().havingValue("next");

        assertThat(generate(workbook).getSheet("Orders").getPaneInformation().getHorizontalSplitPosition()).isEqualTo((short) 9);
    }

    @Test
    void replacesTheFrozenRowsOfAnEmptySheet() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        workbook.sheet("Orders").withFrozenRows(9);

        ReportGenerator.into(workbook).applyReport(List.of(new Frozen(1)), Frozen.class);

        assertThat(generate(workbook).getSheet("Orders").getPaneInformation().getHorizontalSplitPosition()).isEqualTo((short) 3);
    }

    @Test
    void refusesAReportInsideAnOpenTable() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        CellGenerator start = workbook.sheet("Notes").cell("A1").havingValue("Note").startTable();

        assertThatIllegalStateException().isThrownBy(() -> ReportGenerator.into(workbook).applyReport(ORDERS, Order.class))
            .withMessage("The table on sheet 'Notes' is still open: call endTable before applyReport");
        start.cell("A2").havingValue("a").endTable(TableStyle.NONE);

        assertThat(generate(workbook).getNumberOfSheets()).isEqualTo(1);
    }

    @ParameterizedTest
    @EnumSource(names = "EXCEL_OPEN", mode = EnumSource.Mode.EXCLUDE)
    void refusesAWorkbookWithoutTables(WorkbookType type) {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook(type);

        assertThatIllegalArgumentException().isThrownBy(() -> ReportGenerator.into(workbook))
            .withMessage("A report is a table, and only a workbook of the type EXCEL_OPEN can have tables, not " + type);
    }

    @ParameterizedTest
    @CsvSource({"1048570, true", "1048571, false"})
    void countsTheRowsAboveTheReport(int lastRow, boolean fits) throws IOException {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        workbook.sheet("Orders").cell("A" + lastRow).havingValue("above");
        List<Unnamed> records = List.of(new Unnamed(1), new Unnamed(2), new Unnamed(3), new Unnamed(4));

        if (fits) {
            ReportGenerator.into(workbook).applyReport(records, Unnamed.class);
            try (Workbook written = workbook.createWorkbook()) {
                assertThat(written.getSheet("Orders").getLastRowNum()).isEqualTo(1_048_575);
            }
        } else {
            assertThatIllegalArgumentException().isThrownBy(() -> ReportGenerator.into(workbook).applyReport(records, Unnamed.class))
                .withMessageContaining("Orders");
        }
    }

    @Test
    void refusesAReportBelowTheLastRowOfExcel() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        workbook.sheet("Orders").cell("A1048576").havingValue("last");

        assertThatIllegalArgumentException().isThrownBy(() -> ReportGenerator.into(workbook).applyReport(List.of(), Unnamed.class));
    }
}
