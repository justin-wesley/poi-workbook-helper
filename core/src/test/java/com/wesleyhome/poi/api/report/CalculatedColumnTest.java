package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.DefaultTableConfiguration;
import com.wesleyhome.poi.api.TableConfiguration;
import com.wesleyhome.poi.api.TableStyle;
import com.wesleyhome.poi.api.TableTotals;
import com.wesleyhome.poi.api.TotalsRowFunction;
import com.wesleyhome.poi.api.report.annotations.CalculatedColumn;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.EnumSource;
import org.junit.jupiter.params.provider.ValueSource;

import java.lang.annotation.Annotation;
import java.time.Duration;
import java.time.LocalDate;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;

import static com.wesleyhome.poi.api.report.ReportSheets.*;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatCode;
import static org.assertj.core.api.Assertions.assertThatThrownBy;
import static org.junit.jupiter.api.Assertions.assertTimeoutPreemptively;

class CalculatedColumnTest {

    @CalculatedColumn(header = "AMOUNT", formula = "[@QUANTITY]*[@[UNIT PRICE]]", columnType = ColumnType.CURRENCY, totalFunction = TotalsRowFunction.SUM)
    record Order(String product, int quantity, double unitPrice) {
    }

    private static final Order KEYBOARDS = new Order("Keyboard", 3, 79.5);
    private static final Order MONITORS = new Order("Monitor", 2, 249);

    @Test
    void comesAfterThePlainComponents() {
        XSSFSheet sheet = sheetOf(Order.class, KEYBOARDS, MONITORS);

        assertThat(headers(sheet)).containsExactly("PRODUCT", "QUANTITY", "UNIT PRICE", "AMOUNT");
        assertThat(area(table(sheet))).isEqualTo("A3:D6");
        assertThat(cell(sheet, "D4").getCellFormula()).isEqualTo("Table1[[#This Row],[QUANTITY]]*Table1[[#This Row],[UNIT PRICE]]");
        assertThat(cell(sheet, "D6").getCellFormula()).isEqualTo("SUBTOTAL(109,Table1[AMOUNT])");
        assertThat(format(sheet, "D4")).startsWith("\"$\"#,##0");
        assertThat(format(sheet, "D6")).isEqualTo(format(sheet, "D4"));
        assertThat(table(sheet).getCTTable().getTableColumns().getTableColumnArray(3).isSetCalculatedColumnFormula()).isTrue();
    }

    @Report(sheetName = "Lines", title = "", tableName = "Lines")
    @CalculatedColumn(header = "With tax", formula = "=[@net]*1.2+0*ROWS(Lines)+0*SUM(Lines[Net])", columnType = ColumnType.DECIMAL)
    @CalculatedColumn(header = "Net", formula = "[@count]*[@Price]")
    @CalculatedColumn(header = "Due", formula = "[@Day]+30", columnType = ColumnType.DATE, totalFunction = TotalsRowFunction.MAX)
    static class Line {
        @ReportColumn
        private final int count = 2;
        @ReportColumn(columnIdentifier = "C")
        private final double price = 10;
        @ReportColumn
        private final LocalDate day = LocalDate.of(2026, 1, 5);
        @ReportColumn(display = false)
        private final String hidden = "x";

        /** Not annotated. */
        private final String note = "y";
    }

    @Test
    void comesAfterTheAnnotatedColumnsInTheOrderOfTheAnnotations() {
        XSSFSheet sheet = sheetOf(Line.class, new Line());

        assertThat(headers(sheet)).containsExactly("PRICE", "COUNT", "DAY", "With tax", "Net", "Due");
        assertThat(area(table(sheet))).isEqualTo("C1:H3");
        assertThat(cell(sheet, "F2").getCellFormula()).startsWith("Lines[[#This Row],[Net]]*1.2+0*ROWS(Lines[])");
        assertThat(format(sheet, "F2")).isEqualTo("#,##0.00");
        assertThat(format(sheet, "G2")).isEqualTo("General");
        assertThat(format(sheet, "H2")).isEqualTo("m/d/yy");
        assertThat(cell(sheet, "H3").getCellFormula()).isEqualTo("SUBTOTAL(104,Lines[Due])");
    }

    @CalculatedColumn(header = "First", formula = "1+1")
    static class Base {
        @ReportColumn
        int value = 1;
    }

    @Report(title = "")
    @CalculatedColumn(header = "Second", formula = "[@First]+[@VALUE]")
    static class Derived extends Base {
    }

    @Test
    void isInheritedFromSuperclasses() {
        assertThat(headers(sheetOf(Derived.class, new Derived()))).containsExactly("VALUE", "First", "Second");
    }

    @Report(title = "")
    @CalculatedColumn(header = "Now", formula = "NOW()")
    static class OnlyCalculated {
    }

    @Test
    void canBeTheOnlyColumn() {
        assertThat(cell(sheetOf(OnlyCalculated.class, new OnlyCalculated()), "A2").getCellFormula()).isEqualTo("NOW()");
    }

    @Test
    void isBlankInAnEmptyReport() {
        XSSFSheet sheet = sheetOf(Order.class);

        assertThat(headers(sheet)).containsExactly("PRODUCT", "QUANTITY", "UNIT PRICE", "AMOUNT");
        assertThat(cell(sheet, "D4").getCellType()).isEqualTo(CellType.BLANK);
        assertThat(cell(sheet, "D5").getCellFormula()).isEqualTo("SUBTOTAL(109,Table1[AMOUNT])");
    }

    @Test
    void isWrittenByAnOverrideThatStylesCells() {
        ReportConfiguration<Order> report = new AnnotatedReportConfiguration<>(Order.class) {
            @Override
            public CellGenerator applyStyleAndValueToCell(CellGenerator cell, ColumnConfiguration<Order> column, Object value) {
                super.applyStyleAndValueToCell(cell, column, value);
                return column.getPropertyName().equals("AMOUNT") ? cell.withBoldFont() : cell;
            }
        };

        XSSFSheet sheet = sheetOf(report, List.of(KEYBOARDS));

        assertThat(cell(sheet, "D4").getCellFormula()).contains("[QUANTITY]");
        assertThat(font(sheet, "D4").getBold()).isTrue();
        assertThat(format(sheet, "D4")).startsWith("\"$\"#,##0");
    }

    @Test
    void isFoundByItsHeader() {
        ColumnConfiguration<Order> column = new AnnotatedReportConfiguration<>(Order.class).getColumnConfiguration("AMOUNT");

        assertThat(column.getColumnType()).isEqualTo(ColumnType.CURRENCY);
        assertThat(column.getColumnHeader()).isEqualTo("AMOUNT");
        assertThat(column.getColumn()).isEqualTo("D");
        assertThat(column.isDisplayed()).isTrue();
        assertThat(column.getColumnValue(KEYBOARDS)).isEqualTo("[@QUANTITY]*[@[UNIT PRICE]]");
    }

    @CalculatedColumn(header = "Twice", formula = "[@VALUE]*2")
    record Linked(@ReportColumn int value, @ReportColumn(columnType = ColumnType.URL, urlFormattingText = "https://example.com/${Twice}") String link) {
    }

    @Test
    void cannotBePartOfALink() {
        assertThatThrownBy(() -> sheetOf(Linked.class)).isInstanceOf(IllegalArgumentException.class)
            .hasMessage("The link of property 'link' cannot refer to the calculated column 'Twice', whose values only Excel knows");
    }

    /** A record with one column, and a calculated one. */
    private static ReportGenerator applied(String header, String formula, ColumnType type, TotalsRowFunction function) {
        ReportGenerator generator = ReportGenerator.createNewWorkbook();
        generator.applyReport(List.of(new Single(1)), new WithColumn(header, formula, type, function));
        return generator;
    }

    private static ReportGenerator applied(String formula) {
        return applied("Result", formula, ColumnType.FORMULA, TotalsRowFunction.SUM);
    }

    record Single(int value) {
    }

    private static class WithColumn extends AnnotatedReportConfiguration<Single> {
        private final CalculatedColumn annotation;

        WithColumn(String header, String formula, ColumnType type, TotalsRowFunction function) {
            super(Single.class);
            this.annotation = new CalculatedColumn() {
                @Override
                public String header() {
                    return header;
                }

                @Override
                public String formula() {
                    return formula;
                }

                @Override
                public ColumnType columnType() {
                    return type;
                }

                @Override
                public TotalsRowFunction totalFunction() {
                    return function;
                }

                @Override
                public Class<? extends Annotation> annotationType() {
                    return CalculatedColumn.class;
                }
            };
        }

        @Override
        List<CalculatedColumn> calculatedColumns() {
            return List.of(annotation);
        }
    }

    @ParameterizedTest
    @EnumSource(value = ColumnType.class, names = {"TEXT", "URL", "DERIVED"})
    void refusesATypeThatDependsOnAValue(ColumnType type) {
        assertThatThrownBy(() -> applied("Result", "1+1", type, TotalsRowFunction.NONE)).isInstanceOf(IllegalArgumentException.class)
            .hasMessage("The calculated column 'Result' cannot have the type " + type + ". Use FORMULA, or a type with a number format");
    }

    @ParameterizedTest
    @EnumSource(value = ColumnType.class, names = {"TEXT", "URL", "DERIVED"}, mode = EnumSource.Mode.EXCLUDE)
    void allowsEveryOtherType(ColumnType type) {
        XSSFSheet sheet = generate(applied("Result", "[@VALUE]+1", type, TotalsRowFunction.COUNT)).getSheetAt(0);

        assertThat(cell(sheet, "B4").getCellFormula()).startsWith("Table1[");
    }

    @Test
    void refusesATotalThatMakesNoSense() {
        assertThatThrownBy(() -> applied("Result", "1+1", ColumnType.DATE, TotalsRowFunction.SUM)).isInstanceOf(IllegalArgumentException.class)
            .hasMessage("The calculated column 'Result' cannot have the total SUM: its values are DATE");
    }

    @ParameterizedTest
    @ValueSource(strings = {"", " "})
    void refusesABlankHeader(String header) {
        assertThatThrownBy(() -> applied(header, "[@VALUE]*2", ColumnType.FORMULA, TotalsRowFunction.NONE)).isInstanceOf(IllegalArgumentException.class)
            .hasMessage("The calculated column with the formula '[@VALUE]*2' needs a header");
    }

    @ParameterizedTest
    @ValueSource(strings = {"", " ", "=", "= "})
    void refusesABlankFormula(String formula) {
        assertThatThrownBy(() -> applied(formula)).isInstanceOf(IllegalArgumentException.class)
            .hasMessage("The calculated column 'Result' needs a formula");
    }

    @Test
    void refusesAHeaderThatIsTaken() {
        assertThatThrownBy(() -> applied("Value", "1+1", ColumnType.FORMULA, TotalsRowFunction.NONE)).isInstanceOf(IllegalArgumentException.class)
            .hasMessage("The header 'Value' of a calculated column is the same to Excel as that of 'value', which ignores case. Set a different one");
    }

    @ParameterizedTest
    @ValueSource(strings = {"SUM(1", "[@VALUE]*", "[@VALUE", "[@VALUE]*[@Missing]", "SUM([Missing])", "[@[VALUE]:[Missing]]", "[[#Nothing],[VALUE]]", "\"Other[x]\"&[@Missing]",
        "SUM(A4,[@Missing])", "IF(TRUE,[@Missing],1)", "Missing(1)+[@Missing]", "1E5*[@Missing]", "ROWS(Mine[Missing])"})
    void refusesAFormulaThatCannotWorkBeforeWritingAnything(String formula) {
        ReportGenerator generator = ReportGenerator.createNewWorkbook();
        WithColumn report = new WithColumn("Result", formula, ColumnType.FORMULA, TotalsRowFunction.NONE) {
            @Override
            public TableConfiguration getTableConfiguration() {
                return new DefaultTableConfiguration(TableStyle.NONE).withName("Mine");
            }
        };

        assertThatThrownBy(() -> generator.applyReport(List.of(), report)).isInstanceOf(IllegalArgumentException.class)
            .hasMessageStartingWith("The calculated column 'Result'").hasMessageContaining(formula);
        assertThat(generator.createWorkbook().getSheetName(0)).isEqualTo("Sheet1");
    }

    @ParameterizedTest
    @ValueSource(strings = {"[@VALUE]&\"[@Missing]\"", "SUM(A4:B4)", "ROW()", "[@VALUE]*TRUE", "SUBTOTAL(9,[VALUE])", "[[#Totals],[VALUE]]", "MYFUNCTION([@VALUE])", "=[@VALUE]"})
    void acceptsWhatExcelCanRead(String formula) {
        assertThat(cell(generate(applied(formula)).getSheetAt(0), "B4").getCellType()).isEqualTo(CellType.FORMULA);
    }

    /** What is missing now may be added by a later report. */
    @ParameterizedTest
    @ValueSource(strings = {"SUM(Later[AMOUNT])", "[@VALUE]/ROWS(Later)", "[@VALUE]/SUM(Later[AMOUNT])"})
    void leavesOtherTablesToTheEnd(String formula) {
        assertThatThrownBy(applied(formula)::createWorkbook).hasMessageContaining("Later");

        ReportConfiguration<Order> later = new AnnotatedReportConfiguration<>(Order.class) {
            @Override
            public TableConfiguration getTableConfiguration() {
                return new DefaultTableConfiguration(TableStyle.NONE).withName("Later");
            }
        };
        XSSFWorkbook workbook = generate(applied(formula).applyReport(List.of(KEYBOARDS), later));

        assertThat(cell(workbook.getSheetAt(0), "B4").getCellFormula()).contains("Later[");
    }

    /** The message names the cell in the report and not one of the trial. */
    @Test
    void saysWhichCellRefersToAMissingColumn() {
        ReportGenerator generator = ReportGenerator.createReport(List.of(new Single(1)), Single.class);

        assertThatThrownBy(() -> generator.applyReport(List.of(new Single(1)), new WithColumn("Result", "[@Missing]", ColumnType.FORMULA, TotalsRowFunction.NONE)))
            .hasMessageStartingWith("The calculated column 'Result' is wrong. The formula '[@Missing]' in cell B9 on sheet 'Single' refers to the column 'Missing'")
            .hasMessageEndingWith("which has VALUE, Result");
    }

    private static ReportGenerator applied(Map<String, String> formulasByHeader, TableTotals totals) {
        List<CalculatedColumn> annotations = formulasByHeader.entrySet().stream()
            .map(entry -> new WithColumn(entry.getKey(), entry.getValue(), ColumnType.FORMULA, TotalsRowFunction.NONE).annotation).toList();
        WithColumn report = new WithColumn("", "", ColumnType.FORMULA, TotalsRowFunction.NONE) {
            @Override
            List<CalculatedColumn> calculatedColumns() {
                return annotations;
            }

            @Override
            public TableConfiguration getTableConfiguration() {
                return new DefaultTableConfiguration(TableStyle.NONE).withName("Mine").withTotals(totals);
            }
        };
        return ReportGenerator.createNewWorkbook().applyReport(List.of(new Single(1)), report);
    }

    private static final TableTotals ALL_TOTALS = TableTotals.NONE.with("VALUE", TotalsRowFunction.SUM).with("Result", TotalsRowFunction.SUM);

    /** Excel reports a circular reference for each of these, and shows no value. */
    @ParameterizedTest
    @ValueSource(strings = {"[@Result]+[@VALUE]", "SUM([Result])", "[@[ result ]]*2", "SUM(mine[Result])", "SUM([@[VALUE]:[Result]])", "SUM([[VALUE]:[Result]])",
        "SUM([[Result]:[VALUE]])", "SUM(Mine)", "SUM([])", "COUNTA([@])", "SUM(Mine[#All])", "SUM([#Data])", "[[#Totals],[Result]]", "SUM([#Totals])", "SUM([[#Data],[#Totals],[Result]])",
        "ISBLANK([@Result])", "SUM(ROW([Result]),[Result])", "ROW()+[@Result]", "[@Result]+SUM(Later[AMOUNT])", "IF([@VALUE]>1,2,3)+[@Result]", "INDEX([VALUE],[@Result])",
        "(1+(2))*[@Result]", "\")\"&[@Result]"})
    void cannotReferToItself(String formula) {
        assertThatThrownBy(() -> applied(Map.of("Result", formula), ALL_TOTALS)).isInstanceOf(IllegalArgumentException.class)
            .hasMessage("The calculated column 'Result' refers to itself, which Excel cannot calculate: '" + formula + "'");
    }

    /** Excel calculates each of these: they need only the place of the column, or another value of it. */
    @ParameterizedTest
    @ValueSource(strings = {"[[#Headers],[Result]]", "COLUMNS([#Headers])", "[[#Totals],[VALUE]]", "ROW()-ROW(Mine[[#Headers],[Result]])", "ROWS([Result])", "ROW( [@Result])", "COLUMN([Result])",
        "COLUMNS([[VALUE]:[Result]])", "ROWS(Mine)", "CELL(\"row\",[@Result])", "SUM(OFFSET([@Result],0,-1))", "IF(([@VALUE]>0),1,[@Result])", "IFERROR(1,SUM([Result]))",
        "IF(ROW()=ROW(Mine[[#Headers],[Result]])+1,[@VALUE],INDEX([Result],ROW()-ROW(Mine[[#Headers],[Result]])-1)+[@VALUE])",
        "[@VALUE]&\"[@Result]\"", "ISREF([Result])"})
    void canReferToItsPlaceAndToOtherRows(String formula) {
        assertThat(cell(generate(applied(Map.of("Result", formula), ALL_TOTALS)).getSheetAt(0), "B4").getCellType()).isEqualTo(CellType.FORMULA);
    }

    /** The total of a column needs its values, but a label or no total does not. */
    @ParameterizedTest
    @ValueSource(strings = {"[[#Totals],[Result]]&\"\"", "COUNTA([#Totals])"})
    void canReferToItsTotalsRowWithoutATotal(String formula) {
        TableTotals totals = TableTotals.NONE.with("VALUE", TotalsRowFunction.SUM);

        assertThatCode(() -> applied(Map.of("Result", formula), totals)).doesNotThrowAnyException();
        assertThatCode(() -> applied(Map.of("Result", formula), totals.withLabel("Result", "x"))).doesNotThrowAnyException();
    }

    @Test
    void cannotReferToEachOtherInACircle() {
        Map<String, String> formulas = new LinkedHashMap<>();
        formulas.put("Before", "[@First]");
        formulas.put("First", "[@VALUE]+[@Second]");
        formulas.put("Second", "[@VALUE]+SUM([Third])+SUM(Later[AMOUNT])");
        formulas.put("Third", "[@VALUE]+[@First]");

        assertThatThrownBy(() -> applied(formulas, TableTotals.NONE)).isInstanceOf(IllegalArgumentException.class)
            .hasMessage("The calculated columns 'First', 'Second', 'Third' refer to each other in a circle, which Excel cannot calculate");
    }

    /** Each column refers to all before it, which are 2^40 ways from the last to the first. */
    @Test
    void canReferToTheSameColumnInManyWays() {
        Map<String, String> formulas = new LinkedHashMap<>();
        formulas.put("C0", "[@VALUE]");
        for (int i = 1; i <= 40; i++) {
            formulas.put("C" + i, "SUM([@[C0]:[C" + (i - 1) + "]])");
        }

        assertTimeoutPreemptively(Duration.ofSeconds(60), () -> applied(formulas, TableTotals.NONE));
    }

    /** XFD is the last column, and 1048576 the last row. */
    @ParameterizedTest
    @ValueSource(strings = {"XYZ2026", "Q20261231", "XFE1", "A1048577", "A0", "Q1"})
    void canReferToALaterTableWhoseNameLooksLikeACell(String name) {
        assertThatCode(() -> applied("[@VALUE]*SUM(" + name + "[AMOUNT])")).doesNotThrowAnyException();
    }

    @ParameterizedTest
    @ValueSource(strings = {"XYZ2026", "Q20261231", "XFE1", "A1048577"})
    void canCountTheRowsOfALaterTableWhoseNameLooksLikeACell(String name) {
        assertThatCode(() -> applied("[@VALUE]*ROWS(" + name + ")")).doesNotThrowAnyException();
    }

    /** The value of the annotation is known, so its problem is not one of a record. */
    @ParameterizedTest
    @EnumSource(value = ColumnType.class, names = {"FORMULA", "CURRENCY"})
    void isWrongAsAWholeAndNotInOneRecord(ColumnType type) {
        assertThatThrownBy(() -> applied("Result", "SUM(1", type, TotalsRowFunction.NONE)).isInstanceOf(IllegalArgumentException.class)
            .hasMessageStartingWith("The calculated column 'Result' has a formula that cannot be read: 'SUM(1'");
    }

    @ParameterizedTest
    @ValueSource(strings = {"+1", "+[@VALUE]"})
    void cannotBeLongerThanExcelReads(String part) {
        assertThatThrownBy(() -> applied("1" + part.repeat(4096))).isInstanceOf(IllegalArgumentException.class)
            .hasMessageStartingWith("The calculated column 'Result'").hasMessageContaining("but Excel can read only 8192").hasMessageNotContainingAny(part.repeat(300));
    }

    @Test
    void canBeAsLongAsExcelReadsWithoutTheEqualsSign() {
        String formula = "=" + ("\"" + "x".repeat(253) + "\"&").repeat(31) + "\"" + "x".repeat(254) + "\"";

        assertThat(cell(generate(applied(formula)).getSheetAt(0), "B4").getCellFormula()).hasSize(8192);
    }

    @CalculatedColumn(header = "id", formula = "[@VALUE]*2")
    record SameName(@ReportColumn int value, @ReportColumn(display = false) String id,
                    @ReportColumn(columnType = ColumnType.URL, urlFormattingText = "https://example.com/${id}") String link) {
    }

    @Test
    void doesNotHideAPropertyWithTheSameName() {
        assertThat(new AnnotatedReportConfiguration<>(SameName.class).getColumnConfiguration("id").getColumnValue(new SameName(1, "x7", "Show"))).isEqualTo("x7");
        assertThat(cell(sheetOf(SameName.class, new SameName(1, "x7", "Show")), "B4").getHyperlink().getAddress()).isEqualTo("https://example.com/x7");
    }
}
