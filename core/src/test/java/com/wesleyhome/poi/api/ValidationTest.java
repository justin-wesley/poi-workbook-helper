package com.wesleyhome.poi.api;

import com.wesleyhome.test.jupiter.annotations.GeneratedParametersTest;
import com.wesleyhome.test.jupiter.annotations.StringSource;
import org.apache.poi.hssf.record.DVRecord;
import org.apache.poi.hssf.usermodel.DVConstraint;
import org.apache.poi.hssf.usermodel.HSSFSheet;
import org.apache.poi.ss.formula.ptg.AreaPtgBase;
import org.apache.poi.ss.formula.ptg.Ptg;
import org.apache.poi.ss.usermodel.DataValidation;
import org.apache.poi.ss.usermodel.DataValidation.ErrorStyle;
import org.apache.poi.ss.usermodel.DataValidationConstraint;
import org.apache.poi.ss.usermodel.DataValidationConstraint.OperatorType;
import org.apache.poi.ss.usermodel.DataValidationConstraint.ValidationType;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.Arguments;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.EnumSource;
import org.junit.jupiter.params.provider.MethodSource;
import org.junit.jupiter.params.provider.ValueSource;

import java.math.BigDecimal;
import java.time.LocalDate;
import java.util.ArrayList;
import java.util.Collections;
import java.util.List;
import java.util.function.Supplier;
import java.util.stream.Stream;

import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;
import static org.assertj.core.api.Assertions.assertThatNullPointerException;
import static org.junit.jupiter.params.provider.Arguments.arguments;

class ValidationTest {

    private static final LocalDate DATE = LocalDate.of(2026, 1, 5);

    private static List<? extends DataValidation> validationsOf(SheetGenerator sheet, String name) {
        return saveAndReopen(sheet.createWorkbook()).getSheet(name).getDataValidations();
    }

    private static DataValidation written(WorkbookType type, Validation validation) {
        SheetGenerator sheet = WorkbookGenerator.createSheet(type, "Data").withValidation("D2:D10", validation);
        List<? extends DataValidation> validations = validationsOf(sheet, "Data");
        assertThat(validations).hasSize(1);
        return validations.get(0);
    }

    private static DataValidationConstraint constraint(Validation validation) {
        return written(WorkbookType.EXCEL_OPEN, validation).getValidationConstraint();
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void offersTexts(WorkbookType type) {
        DataValidation validation = written(type, Validation.list("Open", "6\" pipe", "Closed & done"));

        assertThat(validation.getRegions().getCellRangeAddresses()).singleElement().hasToString("org.apache.poi.ss.util.CellRangeAddress [D2:D10]");
        assertThat(validation.getValidationConstraint().getValidationType()).isEqualTo(ValidationType.LIST);
        assertThat(validation.getValidationConstraint().getExplicitListValues()).containsExactly("Open", "6\"\" pipe", "Closed & done");
    }

    @GeneratedParametersTest
    void saysAndAllowsWhatItWasTold(WorkbookType type, boolean withError, boolean warning, boolean withPrompt, boolean refusingBlanks) {
        Validation validation = Validation.wholeNumber().between(1, 10);
        validation = refusingBlanks ? validation.refusingBlanks() : validation;
        validation = withPrompt ? validation.withPrompt(null, "From 1 to 10") : validation;
        validation = warning ? validation.asWarning() : validation;
        validation = withError ? validation.withError("Quantity", "Only 1 to 10") : validation;
        DataValidation written = written(type, validation);

        assertThat(written.getShowErrorBox()).isTrue();
        assertThat(written.getErrorStyle()).isEqualTo(warning ? ErrorStyle.WARNING : ErrorStyle.STOP);
        assertThat(written.getEmptyCellAllowed()).isEqualTo(!refusingBlanks);
        assertThat(written.getShowPromptBox()).isEqualTo(withPrompt);
        if (withError) {
            assertThat(written.getErrorBoxTitle()).isEqualTo("Quantity");
            assertThat(written.getErrorBoxText()).isEqualTo("Only 1 to 10");
        } else {
            assertThat(written.getErrorBoxText()).isNullOrEmpty();
        }
        if (withPrompt) {
            assertThat(written.getPromptBoxTitle()).isNullOrEmpty();
            assertThat(written.getPromptBoxText()).isEqualTo("From 1 to 10");
        }
    }

    @Test
    void doesNotChangeTheValidationItIsMadeFrom() {
        Validation original = Validation.list("a");
        original.withError("Title", "Message").refusingBlanks();

        assertThat(original).isEqualTo(Validation.list("a"));
        assertThat(original.asWarning().withPrompt("t", "m")).isEqualTo(original.withPrompt("t", "m").asWarning());
    }

    static Stream<Arguments> comparisons() {
        return Stream.of(
            comparison(() -> Validation.wholeNumber().between(1, 10L), ValidationType.INTEGER, OperatorType.BETWEEN, 1.0, 10.0),
            comparison(() -> Validation.wholeNumber().equalTo(new BigDecimal("2.0")), ValidationType.INTEGER, OperatorType.EQUAL, 2.0, null),
            comparison(() -> Validation.wholeNumber().atLeast(1E9), ValidationType.INTEGER, OperatorType.GREATER_OR_EQUAL, 1E9, null),
            comparison(() -> Validation.decimal().notBetween(-1.5, 2), ValidationType.DECIMAL, OperatorType.NOT_BETWEEN, -1.5, 2.0),
            comparison(() -> Validation.decimal().between(3, 3), ValidationType.DECIMAL, OperatorType.BETWEEN, 3.0, 3.0),
            comparison(() -> Validation.decimal().greaterThan(0.00001), ValidationType.DECIMAL, OperatorType.GREATER_THAN, 0.00001, null),
            comparison(() -> Validation.decimal().lessThan(1E300), ValidationType.DECIMAL, OperatorType.LESS_THAN, 1E300, null),
            comparison(() -> Validation.date().atMost(DATE), ValidationType.DATE, OperatorType.LESS_OR_EQUAL, 46027.0, null),
            comparison(() -> Validation.date().between(LocalDate.of(1900, 1, 1), LocalDate.of(9999, 12, 31)), ValidationType.DATE, OperatorType.BETWEEN, 1.0, 2958465.0),
            comparison(() -> Validation.textLength().notEqualTo(5), ValidationType.TEXT_LENGTH, OperatorType.NOT_EQUAL, 5.0, null),
            comparison(() -> Validation.textLength().atLeast(0), ValidationType.TEXT_LENGTH, OperatorType.GREATER_OR_EQUAL, 0.0, null));
    }

    /** Not created before the test, so that a failure belongs to it. */
    private static Arguments comparison(Supplier<Validation> validation, int type, int operator, Double first, Double second) {
        return arguments(validation, type, operator, first, second);
    }

    @ParameterizedTest
    @MethodSource("comparisons")
    void compares(Supplier<Validation> validation, int type, int operator, Double first, Double second) {
        for (WorkbookType workbookType : WorkbookType.values()) {
            DataValidationConstraint constraint = written(workbookType, validation.get()).getValidationConstraint();

            assertThat(constraint.getValidationType()).isEqualTo(type);
            assertThat(constraint.getOperator()).isEqualTo(operator);
            assertThat(number(constraint, true)).isEqualTo(first);
            assertThat(number(constraint, false)).isEqualTo(second);
        }
    }

    /** A number is a formula in an .xlsx file, and also as the limit of a date in an .xls file. */
    private static Double number(DataValidationConstraint constraint, boolean first) {
        if (constraint instanceof DVConstraint) {
            DVConstraint old = (DVConstraint) constraint;
            Double value = first ? old.getValue1() : old.getValue2();
            if (value != null && !value.isNaN()) {
                return value;
            }
        }
        String formula = first ? constraint.getFormula1() : constraint.getFormula2();
        return formula == null ? null : Double.valueOf(formula);
    }

    static Stream<Arguments> refused() {
        return Stream.of(
            refused("A list needs at least one text", () -> Validation.list(List.of())),
            refused("empty text", () -> Validation.list("a", "")),
            refused("two texts of 'a,b'", () -> Validation.list("a,b")),
            refused("up to 255 characters with its commas, not 256", () -> Validation.list("x".repeat(127), "x".repeat(128))),
            refused("up to 255 characters with its commas, not 256", () -> Validation.list("\"".repeat(128))),
            refused("formula of a list can have up to 255 characters, not 256", () -> Validation.listFrom("A".repeat(256))),
            refused("formula that is not empty", () -> Validation.formula(" = ")),
            refused("1.5 is not a whole number", () -> Validation.wholeNumber().equalTo(1.5)),
            refused("lower limit 2 is greater than the upper one, 1", () -> Validation.wholeNumber().between(2, 1)),
            refused("lower limit 2 is greater than the upper one, 1", () -> Validation.decimal().notBetween(2, 1)),
            refused("number NaN", () -> Validation.decimal().equalTo(Double.NaN)),
            refused("number Infinity", () -> Validation.decimal().equalTo(Double.POSITIVE_INFINITY)),
            refused("number -1.0E308", () -> Validation.decimal().equalTo(-1.0E308)),
            refused("number 4.9E-324", () -> Validation.decimal().equalTo(Double.MIN_VALUE)),
            refused("number -2.225E-308", () -> Validation.decimal().equalTo(-2.225E-308)),
            refused("number 1E-400", () -> Validation.wholeNumber().between(0, new BigDecimal("1E-400"))),
            refused("from 1900-01-01 to 9999-12-31, not 1899-12-31", () -> Validation.date().equalTo(LocalDate.of(1899, 12, 31))),
            refused("from 1900-01-01 to 9999-12-31, not +10000-01-01", () -> Validation.date().equalTo(LocalDate.of(10000, 1, 1))),
            refused("cannot have -1 characters", () -> Validation.textLength().equalTo(-1)),
            refused("title of a validation can have up to 32 characters, not 33", () -> Validation.list("a").withError("t".repeat(33), "m")),
            refused("title of a validation can have up to 32 characters, not 33", () -> Validation.list("a").withPrompt("t".repeat(33), "m")),
            refused("message of a validation can have up to 255 characters, not 256", () -> Validation.list("a").withError(null, "m".repeat(256))));
    }

    private static Arguments refused(String message, Supplier<Validation> validation) {
        return arguments(message, validation);
    }

    @ParameterizedTest(name = "{0}")
    @MethodSource("refused")
    void refusesWhatExcelCannotDoAtOnce(String message, Supplier<Validation> validation) {
        assertThatIllegalArgumentException().isThrownBy(validation::get).withMessageContaining(message);
    }

    @Test
    void takesTheLargestAndTheSmallestNumber() {
        assertThat(constraint(Validation.decimal().atMost(9.99999999999999E307)).getFormula1()).isEqualTo("9.99999999999999E+307");
        assertThat(constraint(Validation.decimal().between(-2.2251E-308, 2.2251E-308)).getFormula1()).isEqualTo("-2.2251E-308");
    }

    @ParameterizedTest
    @ValueSource(strings = {"0", "0E+400", "0E-400", "0.0"})
    void writesAnyZeroAsZero(String zero) {
        assertThat(constraint(Validation.decimal().atMost(new BigDecimal(zero))).getFormula1()).isEqualTo("0");
        assertThat(constraint(Validation.wholeNumber().atMost(new BigDecimal(zero))).getFormula1()).isEqualTo("0");
    }

    /** An .xlsx file takes _x0041_ for the letter A. */
    @ParameterizedTest
    @CsvSource({"EXCEL_BIN, _x0041_x0042_", "EXCEL_OPEN, _x005F_x0041_x005F_x0042_", "EXCEL_STREAM, _x005F_x0041_x005F_x0042_"})
    void writesNoCodesOfCharacters(WorkbookType type, String inFile) {
        String text = "_x0041_x0042_";
        DataValidation list = written(type, Validation.list(text, "_x", "x0041_").withError(text, "e " + text).withPrompt(text, "p " + text));

        assertThat(list.getValidationConstraint().getExplicitListValues()).containsExactly(inFile, "_x", "x0041_");
        assertThat(list.getErrorBoxTitle()).isEqualTo(inFile);
        assertThat(list.getErrorBoxText()).isEqualTo("e " + inFile);
        assertThat(list.getPromptBoxTitle()).isEqualTo(inFile);
        assertThat(list.getPromptBoxText()).isEqualTo("p " + inFile);
        assertThat(written(type, Validation.listFrom("INDIRECT(\"" + text + "\")")).getValidationConstraint().getFormula1()).isEqualTo("INDIRECT(\"" + inFile + "\")");
    }

    /** An .xlsx file has six characters more for each code, and POI writes no more than this. */
    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void countsTheLengthInTheFile(WorkbookType type) {
        String code = "_x0041_";
        written(type, Validation.list(code + "x".repeat(242)).withError(code + "t".repeat(19), code + "m".repeat(242)));
        written(type, Validation.listFrom("\"" + code + "x".repeat(240) + "\""));

        assertThatIllegalArgumentException().isThrownBy(() -> Validation.list(code + "x".repeat(243))).withMessageContaining("not 256");
        assertThatIllegalArgumentException().isThrownBy(() -> Validation.listFrom("\"" + code + "x".repeat(241) + "\"")).withMessageContaining("not 256");
        assertThatIllegalArgumentException().isThrownBy(() -> Validation.list("a").withError(code + "t".repeat(20), "m")).withMessageContaining("not 33");
        assertThatIllegalArgumentException().isThrownBy(() -> Validation.list("a").withPrompt(null, code + "m".repeat(243))).withMessageContaining("not 256");
    }

    @Test
    void countsTheLengthOfAFormulaInTheFile() {
        // 7,855 characters, and 6 more for each code.
        String formula = "D2=\"" + "x".repeat(200) + "\"" + "&\"_x0041_\"".repeat(765);
        assertThat(formula).hasSizeLessThan(8192);
        SheetGenerator sheet = WorkbookGenerator.createSheet().withValidation("D2", Validation.formula(formula));

        assertThatIllegalArgumentException().isThrownBy(sheet::createWorkbook).withMessageContaining("but Excel can read only 8192");
    }

    @Test
    void replacesThatOfTheSameRange() {
        SheetGenerator sheet = WorkbookGenerator.createSheet().withValidation("B2:C10", Validation.list("a")).withValidation("D1", Validation.list("d"))
            .withValidation("C10:B2", Validation.list("b"));

        assertThat(validationsOf(sheet, "Sheet1")).extracting(validation -> validation.getValidationConstraint().getExplicitListValues()[0]).containsExactly("b", "d");
        assertThatIllegalArgumentException().isThrownBy(() -> sheet.withValidation("B2:C9", Validation.list("c")))
            .withMessage("The range B2:C9 overlaps B2:C10, which has a validation already");
    }

    @Test
    void refusesNull() {
        assertThatNullPointerException().isThrownBy(() -> Validation.list((String) null));
        assertThatNullPointerException().isThrownBy(() -> Validation.list(Collections.singletonList(null)));
        assertThatNullPointerException().isThrownBy(() -> Validation.listFrom(null));
        assertThatNullPointerException().isThrownBy(() -> Validation.formula(null));
        assertThatNullPointerException().isThrownBy(() -> Validation.date().equalTo(null)).withMessage("limit");
        assertThatNullPointerException().isThrownBy(() -> Validation.list("a").withError("title", null)).withMessage("message");
        assertThatNullPointerException().isThrownBy(() -> WorkbookGenerator.createSheet().withValidation("A1", null)).withMessage("validation");
        assertThatNullPointerException().isThrownBy(() -> WorkbookGenerator.createSheet().withValidation(null, Validation.list("a"))).withMessage("range");
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void takesTheLongestTexts(WorkbookType type) {
        DataValidation validation = written(type, Validation.list("x".repeat(127), "y".repeat(127)).withError("t".repeat(32), "m".repeat(255)));

        assertThat(validation.getValidationConstraint().getExplicitListValues()).containsExactly("x".repeat(127), "y".repeat(127));
        assertThat(validation.getErrorBoxText()).hasSize(255);
        assertThat(written(type, Validation.listFrom("=" + "\"" + "x".repeat(253) + "\"")).getValidationConstraint().getValidationType()).isEqualTo(ValidationType.LIST);
    }

    @GeneratedParametersTest
    void takesTheValuesOfASheetThatIsAddedBeforeOrAfter(WorkbookType type, boolean before, boolean custom, @StringSource(values = {"", "="}) String equalsSign) {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook(type);
        if (before) {
            workbook.sheet("Bob's list").nextCell().havingValue("a");
        }
        String formula = equalsSign + (custom ? "COUNTIF('Bob''s list'!$A$1:$A$3,$D$2)>0" : "'Bob''s list'!$A$1:$A$3");
        SheetGenerator sheet = workbook.sheet("Data").withValidation("D2:D10", custom ? Validation.formula(formula) : Validation.listFrom(formula));
        if (!before) {
            workbook.sheet("Bob's list").nextCell().havingValue("a");
        }

        for (int i = 0; i < 2; i++) {
            assertThat(validationsOf(sheet, "Data")).singleElement().satisfies(validation -> {
                assertThat(validation.getValidationConstraint().getValidationType()).isEqualTo(custom ? ValidationType.FORMULA : ValidationType.LIST);
                assertThat(validation.getValidationConstraint().getFormula1()).isEqualTo(formula.substring(equalsSign.length()));
            });
        }
    }

    /** An .xls file has the distance from D2, which POI shows as a cell counted from A1. A negative one counts from the end. */
    @ParameterizedTest
    @CsvSource(delimiter = '|', quoteCharacter = '`', value = {
        "D2>0                       | A1>0",
        "E5=$A$1                    | B4=$A$1",
        "A1=1                       | IT65536=1",
        "COUNTIF(D$2:D2,D2)=1       | COUNTIF(A$2:A1,A1)=1",
        "SUM($A2:$B4)>0             | SUM($A1:$B3)>0",
        "SUM(D:E)>0                 | SUM(A:B)>0",
        "SUM($2:$3)>0               | SUM($A$2:$IV$3)>0",
        "'Other one'!D3=Data!D$2    | 'Other one'!A2=Data!A$2",
        "SUM('Other one'!D2:E$4)=1  | SUM('Other one'!A1:B$4)=1"
    })
    void countsFromTheTopLeftCell(String formula, String oldFormat) {
        for (WorkbookType type : WorkbookType.values()) {
            WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook(type);
            SheetGenerator sheet = workbook.sheet("Data").withValidation("D2:E10", Validation.formula(formula));
            workbook.sheet("Other one");

            assertThat(validationsOf(sheet, "Data").get(0).getValidationConstraint().getFormula1())
                .isEqualTo(type == WorkbookType.EXCEL_BIN ? oldFormat : formula);
        }
    }

    /** What an .xls file has for AR5:AS20 is seen from its first cell and from AS8, as in an .xlsx file. */
    @ParameterizedTest
    @CsvSource({
        "$A:$A,          A1:A65536,  A1:A65536",
        "A:A,            A1:A65536,  B1:B65536",
        "$A:B,           A1:B65536,  A1:C65536",
        "A:$C,           A1:C65536,  B1:C65536",
        "$3:$3,          A3:IV3,     A3:IV3",
        "3:4,            A3:IV4,     A6:IV7",
        "$3:4,           A3:IV4,     A3:IV7",
        "3:$9,           A3:IV9,     A6:IV9",
        "$A$1:$A$65536,  A1:A65536,  A1:A65536",
        "A$1:A$65536,    A1:A65536,  B1:B65536",
        "$A1:$A65536,    A1:A65536,  A1:A65536",
        "$A1:$A$65536,   A1:A65536,  A4:A65536",
        "A$4:$IV6,       A4:IV6,     B4:IV9",
        "$A$1:$IV$2,     A1:IV2,     A1:IV2",
        "A$1:IV$2,       A1:IV2,     A1:IV2",
        "$A$2:$A$65536,  A2:A65536,  A2:A65536",
        "$A$1:$A$65535,  A1:A65535,  A1:A65535",
        "$B$1:$IV$1,     B1:IV1,     B1:IV1",
        "$A$1:$IU$1,     A1:IU1,     A1:IU1",
        "A$2:$B9,        A2:B9,      B2:B12"
    })
    void refersToWholeColumnsAndRowsInAnOldFile(String range, String first, String other) {
        for (String sheetName : List.of("", "Later!")) {
            for (Validation validation : List.of(Validation.listFrom(sheetName + range), Validation.formula("SUM(" + sheetName + range + ")>0"))) {
                WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook(WorkbookType.EXCEL_BIN);
                SheetGenerator sheet = workbook.sheet("Data").withValidation("AR5:AS20", validation);
                workbook.sheet("Later");
                AreaPtgBase area = Stream.of(partsInOldFile(sheet)).filter(AreaPtgBase.class::isInstance).map(AreaPtgBase.class::cast).findFirst().orElseThrow();
                assertThat(seenFrom("AR5", area)).isEqualTo(first);
                assertThat(seenFrom("AS8", area)).isEqualTo(other);
            }
        }
    }

    private static Ptg[] partsInOldFile(SheetGenerator sheet) {
        List<DVRecord> records = new ArrayList<>();
        ((HSSFSheet) saveAndReopen(sheet.createWorkbook()).getSheet("Data")).getSheet().getOrCreateDataValidityTable().visitContainedRecords(part -> {
            if (part instanceof DVRecord) {
                records.add((DVRecord) part);
            }
        });
        return records.get(0).getFormula1();
    }

    /** A list needs the cells, and a formula their value. */
    @ParameterizedTest
    @ValueSource(booleans = {true, false})
    void readsAReferenceAsCellsOnlyForAList(boolean list) {
        SheetGenerator sheet = WorkbookGenerator.createSheet(WorkbookType.EXCEL_BIN, "Data")
            .withValidation("D2", list ? Validation.listFrom("$A$1") : Validation.formula("$A$1"));

        assertThat(partsInOldFile(sheet)).singleElement().extracting(Ptg::getPtgClass).isEqualTo(list ? Ptg.CLASS_REF : Ptg.CLASS_VALUE);
    }

    private static String seenFrom(String cellName, AreaPtgBase area) {
        CellReference cell = new CellReference(cellName);
        return new CellReference((area.getFirstRow() + (area.isFirstRowRelative() ? cell.getRow() : 0)) % 65536,
            (area.getFirstColumn() + (area.isFirstColRelative() ? cell.getCol() : 0)) % 256).formatAsString()
            + ":" + new CellReference((area.getLastRow() + (area.isLastRowRelative() ? cell.getRow() : 0)) % 65536,
            (area.getLastColumn() + (area.isLastColRelative() ? cell.getCol() : 0)) % 256).formatAsString();
    }

    @GeneratedParametersTest
    void saysTheSameWithAFormula(WorkbookType type, boolean list, boolean withTexts) {
        Validation validation = list ? Validation.listFrom("$A$1:$A$3") : Validation.formula("D2>0");
        DataValidation written = written(type, withTexts ? validation.withError("Title", "Message").withPrompt(null, "Prompt").asWarning().refusingBlanks() : validation);

        assertThat(written.getValidationConstraint().getValidationType()).isEqualTo(list ? ValidationType.LIST : ValidationType.FORMULA);
        assertThat(written.getRegions().getCellRangeAddresses()).containsExactly(CellRangeAddress.valueOf("D2:D10"));
        assertThat(written.getShowErrorBox()).isTrue();
        assertThat(written.getErrorStyle()).isEqualTo(withTexts ? ErrorStyle.WARNING : ErrorStyle.STOP);
        assertThat(written.getEmptyCellAllowed()).isEqualTo(!withTexts);
        assertThat(written.getShowPromptBox()).isEqualTo(withTexts);
        if (type == WorkbookType.EXCEL_BIN) {
            assertThat(written.getSuppressDropDownArrow()).isFalse();
        }
        if (withTexts) {
            assertThat(written.getErrorBoxTitle()).isEqualTo("Title");
            assertThat(written.getErrorBoxText()).isEqualTo("Message");
            assertThat(written.getPromptBoxTitle()).isNullOrEmpty();
            assertThat(written.getPromptBoxText()).isEqualTo("Prompt");
        } else {
            assertThat(written.getErrorBoxText()).isNullOrEmpty();
            assertThat(written.getPromptBoxText()).isNullOrEmpty();
        }
    }

    @ParameterizedTest
    @CsvSource(delimiter = '|', value = {
        "$A$1:INDEX($A$1:$A$9,3)       | has a range that ends in a function or another range, which Excel does not allow there. For one that grows, write OFFSET(Sheet1!$A$1,0,0,COUNTA(Sheet1!$A:$A),1)",
        "SUM($A$1:OFFSET($A$1,2,0))    | has a range that ends in a function or another range",
        "SUM(                     | cannot be read: ",
        "Unknown                  | cannot be read: ",
        "Sales[Region]            | refers to a table or another workbook, which Excel does not allow there. For a table, write INDIRECT(\"Table1[Name]\")",
        "Missing!A1               | refers to a sheet that does not exist",
        "SUM(Missing!A1:A3)       | refers to a sheet that does not exist",
        "SUM((A1,C1))             | has several areas or sheets in one reference, or a fixed array, which Excel does not allow there",
        "A1:B2 B2:C3              | has several areas or sheets in one reference, or a fixed array, which Excel does not allow there",
        "SUM({1,2})               | has several areas or sheets in one reference, or a fixed array, which Excel does not allow there"
    })
    void saysWhatIsWrongWithAFormula(String formula, String problem) {
        for (WorkbookType type : WorkbookType.values()) {
            for (Validation validation : List.of(Validation.formula(formula), Validation.listFrom(formula))) {
                SheetGenerator sheet = WorkbookGenerator.createSheet(type, "Data").withValidation("D2:D10", validation);

                assertThatIllegalArgumentException().isThrownBy(sheet::createWorkbook)
                    .withMessageStartingWith("The formula '" + formula + "' of the validation of D2:D10 on sheet 'Data' " + problem);
            }
        }
    }

    @ParameterizedTest
    @EnumSource(value = WorkbookType.class, names = "EXCEL_BIN", mode = EnumSource.Mode.EXCLUDE)
    void refusesAReferenceToSeveralSheets(WorkbookType type) {
        SheetGenerator sheet = WorkbookGenerator.createSheet(type, "Data").withValidation("D2", Validation.formula("SUM(Data:Data!A1)=1"));

        assertThatIllegalArgumentException().isThrownBy(sheet::createWorkbook).withMessageContaining("has several areas or sheets");
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void allowsBracketsInTexts(WorkbookType type) {
        assertThat(written(type, Validation.listFrom("INDIRECT(\"Sales[Region]\")")).getValidationConstraint().getFormula1()).isEqualTo("INDIRECT(\"Sales[Region]\")");
    }

    @ParameterizedTest
    @CsvSource({
        "EXCEL_OPEN,   8192, has 8193 characters",
        "EXCEL_STREAM, 8192, has 8193 characters",
        "EXCEL_BIN,    1778, needs 1801 bytes in this file format"
    })
    void refusesAFormulaThatIsTooLongForTheFile(WorkbookType type, int length, String problem) {
        // Every text of 97 characters needs 100 in both formats, and an operator of one byte in the old one.
        StringBuilder formula = new StringBuilder("D2=\"x\"");
        while (formula.length() + 100 <= length) {
            formula.append("&\"").append("x".repeat(97)).append('"');
        }
        String lastText = "x".repeat(length - formula.length() - 3);
        formula.append("&\"").append(lastText).append('"');

        assertThat(written(type, Validation.formula(formula.toString()))).isNotNull();
        String longer = formula.toString().replaceFirst("\"x\"", "\"xy\"");
        SheetGenerator sheet = WorkbookGenerator.createSheet(type, "Data").withValidation("D2", Validation.formula(longer));
        assertThatIllegalArgumentException().isThrownBy(sheet::createWorkbook).withMessageContaining(problem);
    }

    @Test
    void cannotOverlapAnother() {
        SheetGenerator sheet = WorkbookGenerator.createSheet().withValidation("B2:C10", Validation.list("a"));

        assertThatIllegalArgumentException().isThrownBy(() -> sheet.withValidation("C10:D12", Validation.list("b")))
            .withMessage("The range C10:D12 overlaps B2:C10, which has a validation already");
        sheet.withValidation("D2:D10", Validation.list("c")).withValidation("A1", Validation.list("d"));
        assertThat(validationsOf(sheet, "Sheet1")).hasSize(3);
    }

    @ParameterizedTest
    @ValueSource(strings = {"", "A", "A1:B2:C3", "A1:A65537"})
    void needsARangeOfTheSheet(String range) {
        SheetGenerator sheet = WorkbookGenerator.createSheet(WorkbookType.EXCEL_BIN);

        assertThatIllegalArgumentException().isThrownBy(() -> sheet.withValidation(range, Validation.list("a"))).withMessageContaining(range);
    }

    @ParameterizedTest
    @CsvSource({"EXCEL_BIN, B1:B65536", "EXCEL_OPEN, B1:B1048576", "EXCEL_STREAM, B1:B1048576"})
    void coversAWholeColumn(WorkbookType type, String range) {
        SheetGenerator sheet = WorkbookGenerator.createSheet(type).withValidation(range, Validation.list("a"));

        assertThat(validationsOf(sheet, "Sheet1").get(0).getRegions().getCellRangeAddresses()).containsExactly(CellRangeAddress.valueOf(range));
        assertThatIllegalArgumentException().isThrownBy(() -> sheet.withValidation("C:C", Validation.list("a"))).withMessageContaining("C:C");
    }

    @Test
    void writesNothingWithoutOne() {
        XSSFSheet sheet = (XSSFSheet) WorkbookGenerator.createSheet().createWorkbook().getSheetAt(0);

        assertThat(sheet.getCTWorksheet().isSetDataValidations()).isFalse();
    }
}
