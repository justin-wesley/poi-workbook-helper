package com.wesleyhome.poi.api;

import com.wesleyhome.test.jupiter.annotations.GeneratedParametersTest;
import com.wesleyhome.test.jupiter.annotations.StringSource;
import org.apache.poi.hssf.usermodel.HSSFSheet;
import org.apache.poi.ss.usermodel.HeaderFooter;
import org.apache.poi.ss.usermodel.PageMargin;
import org.apache.poi.ss.usermodel.PaperSize;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.EnumSource;
import org.junit.jupiter.params.provider.ValueSource;

import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;
import static org.assertj.core.api.Assertions.assertThatNullPointerException;

class PrintSetupTest {

    private static final PrintSetup SETUP = PrintSetup.portrait();

    private static Sheet written(WorkbookType type, PrintSetup setup) {
        SheetGenerator sheet = WorkbookGenerator.createSheet(type, "Data").withPrintSetup(setup);
        sheet.nextCell().havingValue(1);
        return saveAndReopen(sheet.createWorkbook()).getSheetAt(0);
    }

    /** For an .xls file, POI has this under the name of another setting, and the setting of this name is always on. */
    private static boolean fitsToPages(Sheet sheet) {
        return sheet instanceof HSSFSheet ? sheet.getAutobreaks() : sheet.getFitToPage();
    }

    @GeneratedParametersTest
    void turnsThePageAndTakesAPaperSize(WorkbookType type, boolean landscape) {
        PrintSetup setup = landscape ? PrintSetup.landscape() : PrintSetup.portrait();

        assertThat(written(type, setup).getPrintSetup().getLandscape()).isEqualTo(landscape);
        Sheet a4 = written(type, setup.withPaperSize(PaperSize.A4_PAPER));
        assertThat(a4.getPrintSetup().getLandscape()).isEqualTo(landscape);
        assertThat(a4.getPrintSetup().getPaperSize()).isEqualTo(org.apache.poi.ss.usermodel.PrintSetup.A4_PAPERSIZE);
        assertThat(fitsToPages(a4)).isFalse();
        assertThat(a4.isPrintGridlines()).isFalse();
        assertThat(a4.getRepeatingRows()).isNull();
        assertThat(a4.getWorkbook().getPrintArea(0)).isNull();
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void fitsOrScalesWhicheverComesLast(WorkbookType type) {
        Sheet width = written(type, SETUP.withScale(50).fitToWidth());
        assertThat(fitsToPages(width)).isTrue();
        assertThat(width.getPrintSetup().getFitWidth()).isEqualTo((short) 1);
        assertThat(width.getPrintSetup().getFitHeight()).isZero();
        assertThat(width.getPrintSetup().getScale()).isEqualTo((short) 100);

        Sheet pages = written(type, SETUP.fitToPages(32767, 3));
        assertThat(pages.getPrintSetup().getFitWidth()).isEqualTo((short) 32767);
        assertThat(pages.getPrintSetup().getFitHeight()).isEqualTo((short) 3);

        for (int percent : new int[]{10, 400}) {
            Sheet scaled = written(type, SETUP.fitToWidth().withScale(percent));
            assertThat(fitsToPages(scaled)).isFalse();
            assertThat(scaled.getPrintSetup().getScale()).isEqualTo((short) percent);
        }
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void setsMargins(WorkbookType type) {
        Sheet sheet = written(type, SETUP.withMargins(0, 0.25, 0.5, 49).withHeaderAndFooterMargins(0.1, 0.2));

        assertThat(sheet.getMargin(PageMargin.LEFT)).isZero();
        assertThat(sheet.getMargin(PageMargin.RIGHT)).isEqualTo(0.25);
        assertThat(sheet.getMargin(PageMargin.TOP)).isEqualTo(0.5);
        assertThat(sheet.getMargin(PageMargin.BOTTOM)).isEqualTo(49);
        assertThat(sheet.getMargin(PageMargin.HEADER)).isEqualTo(0.1);
        assertThat(sheet.getMargin(PageMargin.FOOTER)).isEqualTo(0.2);
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void printsGridlinesHeaderAndFooter(WorkbookType type) {
        Sheet sheet = written(type, SETUP.withGridlines().withHeader("R&&D", null, "&D").withFooter(null, "&P", null));
        // Excel would take the code of the next part as the text of an empty one in an .xls file.
        String empty = type == WorkbookType.EXCEL_BIN ? " " : "";

        assertThat(sheet.isPrintGridlines()).isTrue();
        assertTexts(sheet.getHeader(), "R&&D", empty, "&D");
        assertTexts(sheet.getFooter(), empty, "&P", empty);
    }

    private static void assertTexts(HeaderFooter texts, String left, String center, String right) {
        assertThat(texts.getLeft()).isEqualTo(left);
        assertThat(texts.getCenter()).isEqualTo(center);
        assertThat(texts.getRight()).isEqualTo(right);
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void takesTheLongestHeader(WorkbookType type) {
        assertTexts(written(type, SETUP.withHeader("l".repeat(100), "c".repeat(100), "r".repeat(46))).getHeader(),
            "l".repeat(100), "c".repeat(100), "r".repeat(46));
    }

    /** POI fails for a comma in an .xlsx file, and for a print area on any sheet in an .xls file. */
    @GeneratedParametersTest
    void limitsAndRepeatsOnSheetsOfAnyName(WorkbookType type,
        @StringSource(values = {"Data", "Bob's, Ann's", "2026", "A1", "R1C1", "C", "a!b", "\u65E5 \u672C"}) String name) {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook(type);
        workbook.sheet("First").withPrintSetup(SETUP.withPrintArea("B2:C3").withRepeatedRows("1").withRepeatedColumns("A"));
        workbook.sheet("Without");
        workbook.sheet(name).withPrintSetup(SETUP.withPrintArea("D9:A1").withRepeatedRows("$1:$2").withRepeatedColumns("c:B"));
        workbook.sheet("Only rows").withPrintSetup(SETUP.withRepeatedRows("3:2"));
        workbook.sheet("Only columns").withPrintSetup(SETUP.withRepeatedColumns("A:B"));

        for (int i = 0; i < 2; i++) {
            Workbook written = saveAndReopen(workbook.createWorkbook());
            String quoted = "'" + name.replace("'", "''") + "'!";
            assertThat(written.getPrintArea(0)).isEqualTo("First!$B$2:$C$3");
            assertThat(written.getPrintArea(1)).isNull();
            assertThat(written.getPrintArea(2)).endsWith("!$A$1:$D$9").startsWith(name.equals("Data") ? "Data!" : quoted);
            assertThat(titles(written, 0)).isEqualTo("First!$A:$A,First!$1:$1");
            assertThat(titles(written, 1)).isNull();
            assertThat(titles(written, 2)).isEqualTo(name.equals("Data") ? "Data!$B:$C,Data!$1:$2" : quoted + "$B:$C," + quoted + "$1:$2");
            assertThat(titles(written, 3)).isEqualTo("'Only rows'!$2:$3");
            assertThat(titles(written, 4)).isEqualTo("'Only columns'!$A:$B");
        }
    }

    /** In the form of an .xlsx file. POI shows the columns of an .xls file without dollar signs, and the rows as A1:IV2. */
    private static String titles(Workbook workbook, int sheetIndex) {
        return workbook.getAllNames().stream()
            .filter(name -> name.getSheetIndex() == sheetIndex && name.getNameName().endsWith("Print_Titles"))
            .map(name -> name.getRefersToFormula().replaceAll("!\\$?([A-Z]+):\\$?([A-Z]+)", "!\\$$1:\\$$2").replaceAll("\\$A(\\$\\d+):\\$IV(\\$\\d+)", "$1:$2"))
            .reduce((first, second) -> first + " and " + second).orElse(null);
    }

    @Test
    void replacesAnEarlierSetupInAnyOrder() {
        SheetGenerator sheet = WorkbookGenerator.createSheet().withPrintSetup(SETUP.withGridlines().withPrintArea("A1:B2"));
        sheet.nextCell().havingValue(1);
        Sheet written = saveAndReopen(sheet.withPrintSetup(PrintSetup.landscape()).createWorkbook()).getSheetAt(0);

        assertThat(written.isPrintGridlines()).isFalse();
        assertThat(written.getWorkbook().getPrintArea(0)).isNull();
        assertThat(written.getPrintSetup().getLandscape()).isTrue();
    }

    @Test
    void doesNotChangeTheSetupItIsMadeFrom() {
        PrintSetup original = PrintSetup.landscape().withMargins(1, 1, 1, 1);
        original.withMargins(2, 2, 2, 2).withGridlines().withHeader("a", "b", "c");

        assertThat(original).isEqualTo(PrintSetup.landscape().withMargins(1, 1, 1, 1));
        assertThat(SETUP.withGridlines().withPrintArea("A1").fitToWidth().withFooter("a", null, "").withHeader("h", "", "").withPaperSize(PaperSize.A5_PAPER))
            .isEqualTo(SETUP.withPaperSize(PaperSize.A5_PAPER).withHeader("h", null, null).withFooter("a", "", "").fitToPages(1, 0).withPrintArea("A1").withGridlines());
    }

    @Test
    void refusesWhatExcelCannotDo() {
        assertThatIllegalArgumentException().isThrownBy(() -> SETUP.withScale(9)).withMessage("Excel allows a scale of 10 to 400 percent, not 9");
        assertThatIllegalArgumentException().isThrownBy(() -> SETUP.withScale(401));
        assertThatIllegalArgumentException().isThrownBy(() -> SETUP.fitToPages(0, 0))
            .withMessage("Cannot fit to 0 by 0 pages: Excel allows 0 to 32767, and not 0 for both");
        assertThatIllegalArgumentException().isThrownBy(() -> SETUP.fitToPages(-1, 1));
        assertThatIllegalArgumentException().isThrownBy(() -> SETUP.fitToPages(1, 32768));
        assertThatIllegalArgumentException().isThrownBy(() -> SETUP.withMargins(0, 0, -0.1, 0)).withMessage("Excel allows margins of 0 to 49 inches, not -0.1");
        assertThatIllegalArgumentException().isThrownBy(() -> SETUP.withHeaderAndFooterMargins(49.1, 0));
        assertThatIllegalArgumentException().isThrownBy(() -> SETUP.withHeaderAndFooterMargins(0, Double.NaN));
        assertThatIllegalArgumentException().isThrownBy(() -> SETUP.withHeader("l".repeat(100), "c".repeat(100), "r".repeat(47)))
            .withMessage("A header or footer can have up to 246 characters, not 247");
        assertThatIllegalArgumentException().isThrownBy(() -> SETUP.withPrintArea("A")).withMessage("'A' is not a range such as A2:D20");
        assertThatNullPointerException().isThrownBy(() -> SETUP.withPaperSize(null)).withMessage("paperSize");
        assertThatNullPointerException().isThrownBy(() -> WorkbookGenerator.createSheet().withPrintSetup(null)).withMessage("printSetup");
    }

    @ParameterizedTest
    @ValueSource(strings = {"", "A", "0:1", "1:", "1:2:3", "1:B", "-1", "A1:B2", "99999999"})
    void needsRowsToRepeat(String rows) {
        assertThatIllegalArgumentException().isThrownBy(() -> SETUP.withRepeatedRows(rows)).withMessage("'" + rows + "' are not rows such as 1:2");
    }

    @ParameterizedTest
    @ValueSource(strings = {"", "1", "A:", "A:B:C", "A:1", "A1:B2", "ABCD"})
    void needsColumnsToRepeat(String columns) {
        assertThatIllegalArgumentException().isThrownBy(() -> SETUP.withRepeatedColumns(columns)).withMessage("'" + columns + "' are not columns such as A:B");
    }

    @ParameterizedTest
    @CsvSource({
        "EXCEL_BIN,    65536,   IV",
        "EXCEL_OPEN,   1048576, XFD",
        "EXCEL_STREAM, 1048576, XFD"
    })
    void staysOnTheSheet(WorkbookType type, int lastRow, String lastColumn) {
        SheetGenerator sheet = WorkbookGenerator.createSheet(type)
            .withPrintSetup(SETUP.withPrintArea("A1:" + lastColumn + lastRow).withRepeatedRows("1:" + lastRow).withRepeatedColumns("A:" + lastColumn));
        String nextColumn = type == WorkbookType.EXCEL_BIN ? "IW" : "XFE";

        assertThatIllegalArgumentException().isThrownBy(() -> sheet.withPrintSetup(SETUP.withPrintArea("A1:A" + (lastRow + 1))))
            .withMessageContaining("A1:A" + (lastRow + 1));
        assertThatIllegalArgumentException().isThrownBy(() -> sheet.withPrintSetup(SETUP.withRepeatedRows("1:" + (lastRow + 1))))
            .withMessageStartingWith("The range 1:" + (lastRow + 1) + " is larger");
        assertThatIllegalArgumentException().isThrownBy(() -> sheet.withPrintSetup(SETUP.withRepeatedColumns("A:" + nextColumn)))
            .withMessageStartingWith("The range A:" + nextColumn + " is larger");
    }

    @Test
    void writesNothingWithoutOne() {
        XSSFSheet sheet = (XSSFSheet) WorkbookGenerator.createSheet().createWorkbook().getSheetAt(0);

        assertThat(sheet.getCTWorksheet().isSetPageSetup()).isFalse();
        assertThat(sheet.getWorkbook().getAllNames()).isEmpty();
    }
}
