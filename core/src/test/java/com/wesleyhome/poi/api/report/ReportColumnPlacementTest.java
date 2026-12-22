package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.report.CodedColumn.CodedReport;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.ValueSource;

import java.util.Collections;
import java.util.List;

import static com.wesleyhome.poi.api.report.ReportSheets.*;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatCode;
import static org.assertj.core.api.Assertions.assertThatThrownBy;

class ReportColumnPlacementTest {

    @Report(sheetName = "Gap", title = "Title", description = "Details")
    record Gap(@ReportColumn(columnIdentifier = "D") String last, @ReportColumn(columnIdentifier = "B") String first) {
    }

    @Test
    void placesColumnsAtTheirIdentifiers() {
        XSSFSheet sheet = sheetOf(Gap.class, new Gap("d", "b"));

        assertThat(area(table(sheet))).isEqualTo("B4:D5");
        assertThat(cell(sheet, "A5")).isNull();
        assertThat(text(sheet, "B5")).isEqualTo("b");
        assertThat(cell(sheet, "C5")).isNull();
        assertThat(text(sheet, "D5")).isEqualTo("d");
    }

    @Test
    void namesTheColumnsInAGapSoThatTheTableIsValid() {
        assertThat(headers(sheetOf(Gap.class, new Gap("d", "b")))).containsExactly("FIRST", "Column2", "LAST");
    }

    @Test
    void spansTheTitleAndDescriptionOverTheWholeTable() {
        XSSFSheet sheet = sheetOf(Gap.class, new Gap("d", "b"));

        assertThat(sheet.getMergedRegions())
            .containsExactly(CellRangeAddress.valueOf("B1:D1"), CellRangeAddress.valueOf("B2:D2"));
        assertThat(text(sheet, "B1")).isEqualTo("Title");
        assertThat(text(sheet, "B2")).isEqualTo("Details");
    }

    @Report(sheetName = "Gap")
    record GapWithTakenName(
        @ReportColumn(columnIdentifier = "A", columnHeader = "column2") String a,
        @ReportColumn(columnIdentifier = "D", columnHeader = "Column3") String d,
        @ReportColumn(columnIdentifier = "E", columnHeader = "") String e
    ) {
    }

    @Test
    void generatesHeadersThatNoOtherColumnUses() {
        assertThat(headers(sheetOf(GapWithTakenName.class, new GapWithTakenName("a", "d", "e"))))
            .hasSize(5)
            .doesNotContain("")
            .extracting(String::toLowerCase).doesNotHaveDuplicates()
            .contains("column2", "column3");
    }

    @Report(sheetName = "Clash")
    record Clash(@ReportColumn(columnIdentifier = "B") String one, @ReportColumn(columnIdentifier = "b") String two) {
    }

    @Test
    void rejectsTwoColumnsWithTheSameIdentifier() {
        assertThatThrownBy(() -> sheetOf(Clash.class, new Clash("1", "2")))
            .isInstanceOf(IllegalArgumentException.class)
            .hasMessageContaining("'b'").hasMessageContaining("one").hasMessageContaining("two");
    }

    @Report(sheetName = "Mixed")
    record Mixed(
        @ReportColumn String zulu,
        @ReportColumn String yankee,
        @ReportColumn(columnIdentifier = "B") String bravo,
        @ReportColumn String mike,
        @ReportColumn(columnIdentifier = "A") String alpha,
        @ReportColumn String kilo
    ) {
    }

    @Test
    void putsColumnsWithoutAnIdentifierAfterTheOthersInDeclarationOrder() {
        assertThat(headers(sheetOf(Mixed.class, new Mixed("z", "y", "b", "m", "a", "k"))))
            .containsExactly("ALPHA", "BRAVO", "ZULU", "YANKEE", "MIKE", "KILO");
    }

    @Report(sheetName = "Hidden")
    record Hidden(
        @ReportColumn String first,
        @ReportColumn(display = false) String secret,
        @ReportColumn(display = false, columnIdentifier = "H") String farAway,
        @ReportColumn String second
    ) {
    }

    @Test
    void givesHiddenColumnsNoSpace() {
        XSSFSheet sheet = sheetOf(Hidden.class, new Hidden("1", "x", "y", "2"));

        assertThat(headers(sheet)).containsExactly("FIRST", "SECOND");
        assertThat(area(table(sheet))).isEqualTo("A3:B4");
        assertThat(text(sheet, "B4")).isEqualTo("2");
    }

    @Test
    void keepsHiddenColumnsInTheConfiguration() {
        ReportConfiguration<Hidden> configuration = new AnnotatedReportConfiguration<>(Hidden.class);

        assertThat(configuration.columns()).extracting(ColumnConfiguration::getPropertyName)
            .containsExactlyInAnyOrder("first", "secret", "farAway", "second");
        assertThat(configuration.displayedColumns()).extracting(ColumnConfiguration::getPropertyName)
            .containsExactly("first", "second");
    }

    @Report(sheetName = "Nothing")
    record AllHidden(@ReportColumn(display = false) String secret) {
    }

    @Test
    void rejectsAReportWithoutColumns() {
        assertThatThrownBy(() -> sheetOf(AllHidden.class, new AllHidden("x")))
            .isInstanceOf(IllegalArgumentException.class)
            .hasMessageContaining("Nothing");
    }

    @Report(sheetName = "Headers")
    record SameHeader(@ReportColumn(columnHeader = "Name") String first, @ReportColumn(columnHeader = "NAME") String last) {
    }

    @Test
    void rejectsTwoColumnsWithTheSameHeader() {
        assertThatThrownBy(() -> sheetOf(SameHeader.class, new SameHeader("a", "b")))
            .isInstanceOf(IllegalArgumentException.class)
            .hasMessageContaining("'NAME'").hasMessageContaining("first").hasMessageContaining("last");
    }

    @ParameterizedTest
    @ValueSource(strings = {"NAME", "B2", "", " B", "2", "XFE", "$B", "AAAA", "ZZZZZZZZ", "É"})
    void rejectsAnIdentifierThatIsNoColumn(String identifier) {
        assertThatThrownBy(() -> sheetOf(new CodedReport(CodedColumn.at("A", "good"), CodedColumn.at(identifier, "bad")), List.of("x")))
            .isInstanceOf(IllegalArgumentException.class)
            .hasMessageContaining("'" + identifier + "'").hasMessageContaining("'bad'").hasMessageContaining("XFD");
    }

    @Report(sheetName = "Bad")
    record BadIdentifier(@ReportColumn String fine, @ReportColumn(columnIdentifier = "NAME", display = false) String bad) {
    }

    @Test
    void rejectsAnAnnotatedIdentifierThatIsNoColumnEvenWhenHidden() {
        assertThatThrownBy(() -> new AnnotatedReportConfiguration<>(BadIdentifier.class).columns())
            .isInstanceOf(IllegalArgumentException.class)
            .hasMessageContaining("'NAME'").hasMessageContaining("'bad'");
    }

    @Report(sheetName = "Full")
    record Full(@ReportColumn(columnIdentifier = "XFD") String last, @ReportColumn String more) {
    }

    @Test
    void rejectsAColumnBeyondTheLastOne() {
        assertThatThrownBy(() -> new AnnotatedReportConfiguration<>(Full.class).columns())
            .isInstanceOf(IllegalArgumentException.class)
            .hasMessageContaining("'more'").hasMessageContaining("XFD");
        assertThatThrownBy(() -> sheetOf(new CodedReport(CodedColumn.at("XFD", "last"), CodedColumn.at(ReportColumn.NULL, "more")), List.of("x")))
            .isInstanceOf(IllegalArgumentException.class)
            .hasMessageContaining("'more'").hasMessageContaining("XFD");
    }

    @Report(sheetName = "Wide")
    record Wide(@ReportColumn(columnIdentifier = "AA") String second, @ReportColumn(columnIdentifier = "B") String first) {
    }

    @Test
    void ordersColumnsPastZ() {
        XSSFSheet sheet = sheetOf(Wide.class, new Wide("aa", "b"));

        assertThat(area(table(sheet))).isEqualTo("B3:AA4");
        assertThat(text(sheet, "B4")).isEqualTo("b");
        assertThat(text(sheet, "AA4")).isEqualTo("aa");
        assertThat(headers(sheet)).startsWith("FIRST", "Column2", "Column3").endsWith("Column25", "SECOND").hasSize(26);
    }

    @Test
    void leavesTheCellsInAGapOut() {
        XSSFSheet sheet = sheetOf(new CodedReport(CodedColumn.at("A", "one"), CodedColumn.at("ZZ", "two")), List.of("x"));

        assertThat(area(table(sheet))).isEqualTo("A1:ZZ2");
        assertThat(sheet.getRow(1).getPhysicalNumberOfCells()).isEqualTo(2);
        assertThat(text(sheet, "ZZ2")).isEqualTo("two x");
        assertThat(sheet.getColumnWidth(1)).isGreaterThan(sheet.getDefaultColumnWidth() * 256);
    }

    /** Without create(), because POI needs minutes for a table of 16,384 columns. */
    @Test
    void acceptsManyRecordsAroundTheWidestGap() {
        ReportConfiguration<String> report = new CodedReport(CodedColumn.at("A", "one"), CodedColumn.at("XFD", "two"));

        assertThatCode(() -> ReportGenerator.createNewWorkbook().applyReport(Collections.nCopies(20_000, "x"), report)).doesNotThrowAnyException();
    }

    @Test
    void placesAColumnWithoutAnIdentifierInTheLastColumn() {
        assertThat(ColumnPlacement.place(List.of(CodedColumn.at("XFC", "one"), CodedColumn.at(ReportColumn.NULL, "two"))))
            .containsOnlyKeys(16382, 16383);
    }

    @Test
    void placesCodedColumnsWithoutAnIdentifierLast() {
        XSSFSheet sheet = sheetOf(new CodedReport(CodedColumn.at(ReportColumn.NULL, "y"), CodedColumn.at("C", "c"),
            CodedColumn.at(ReportColumn.NULL, "x"), CodedColumn.at("B", "b")), List.of("1"));

        assertThat(headers(sheet)).containsExactly("b", "c", "x", "y");
        assertThat(rowTexts(sheet, 2)).containsExactly("b 1", "c 1", "x 1", "y 1");
    }

    @Test
    void rejectsTwoCodedColumnsWithTheSameIdentifier() {
        assertThatThrownBy(() -> sheetOf(new CodedReport(CodedColumn.at("A", "one"), CodedColumn.at("a", "two"), CodedColumn.at("B", "b")), List.of("1")))
            .isInstanceOf(IllegalArgumentException.class)
            .hasMessageContaining("'one'").hasMessageContaining("'two'");
    }

    @Test
    void ordersColumnsByPosition() {
        CodedColumn b = CodedColumn.at("B", "one");
        CodedColumn aa = CodedColumn.at("AA", "one");
        CodedColumn unplaced = CodedColumn.at(ReportColumn.NULL, "one");

        assertThat(b.compareTo(aa)).isNegative();
        assertThat(aa.compareTo(b)).isPositive();
        assertThat(aa.compareTo(unplaced)).isNegative();
        assertThat(unplaced.compareTo(aa)).isPositive();
        assertThat(b.compareTo(CodedColumn.at("b", "one"))).isZero();
        assertThat(b.compareTo(CodedColumn.at("b", "two"))).isNegative();
        assertThat(unplaced.compareTo(CodedColumn.at(ReportColumn.NULL, "one"))).isZero();
        assertThat(unplaced.compareTo(CodedColumn.at(ReportColumn.NULL, "two"))).isNegative();
    }
}
