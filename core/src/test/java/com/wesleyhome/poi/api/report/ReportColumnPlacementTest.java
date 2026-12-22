package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.junit.jupiter.api.Test;

import static com.wesleyhome.poi.api.report.ReportSheets.*;
import static org.assertj.core.api.Assertions.assertThat;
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
        assertThat(cell(sheet, "C5").getCellType()).isEqualTo(CellType.BLANK);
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
}
