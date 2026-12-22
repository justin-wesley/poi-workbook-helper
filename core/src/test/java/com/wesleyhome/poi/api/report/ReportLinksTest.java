package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.junit.jupiter.api.Test;

import static com.wesleyhome.poi.api.report.ReportSheets.*;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatThrownBy;

class ReportLinksTest {

    @Report(sheetName = "Links")
    record Link(
        @ReportColumn(columnType = ColumnType.URL) String site,
        @ReportColumn(columnType = ColumnType.URL,
            urlFormattingText = "https://example.com/${section}/" + ReportColumn.THIS + "?again=${page}") String page,
        @ReportColumn(display = false) String section
    ) {
    }

    @Test
    void usesTheValueAsAddressAndTextByDefault() {
        XSSFSheet sheet = sheetOf(Link.class, new Link("https://example.com", "p", "s"));

        assertThat(text(sheet, "A4")).isEqualTo("https://example.com");
        assertThat(cell(sheet, "A4").getHyperlink().getAddress()).isEqualTo("https://example.com");
    }

    @Test
    void fillsInTheColumnItselfAndOtherColumns() {
        XSSFSheet sheet = sheetOf(Link.class, new Link("x", "p$1", "s"));

        assertThat(text(sheet, "B4")).isEqualTo("p$1");
        assertThat(cell(sheet, "B4").getHyperlink().getAddress()).isEqualTo("https://example.com/s/p$1?again=p$1");
    }

    @Test
    void writesANullLinkAsABlankCell() {
        XSSFSheet sheet = sheetOf(Link.class, new Link(null, null, "s"));

        assertThat(cell(sheet, "A4").getCellType()).isEqualTo(CellType.BLANK);
        assertThat(cell(sheet, "B4").getCellType()).isEqualTo(CellType.BLANK);
        assertThat(sheet.getHyperlinkList()).isEmpty();
    }

    @Test
    void writesAnEmptyLinkAsABlankCell() {
        XSSFSheet sheet = sheetOf(Link.class, new Link("", "", "s"));

        assertThat(cell(sheet, "A4").getCellType()).isEqualTo(CellType.BLANK);
        assertThat(cell(sheet, "B4").getCellType()).isEqualTo(CellType.BLANK);
        assertThat(sheet.getHyperlinkList()).isEmpty();
    }

    @Report(sheetName = "Links")
    record Named(
        @ReportColumn(columnType = ColumnType.URL, urlFormattingText = "${address}") String name,
        @ReportColumn(display = false) String address
    ) {
    }

    @Test
    void writesOnlyTheTextOfALinkWithoutAnAddress() {
        XSSFSheet sheet = sheetOf(Named.class, new Named("home", "https://example.com"), new Named("nowhere", null));

        assertThat(cell(sheet, "A4").getHyperlink().getAddress()).isEqualTo("https://example.com");
        assertThat(text(sheet, "A5")).isEqualTo("nowhere");
        assertThat(cell(sheet, "A5").getHyperlink()).isNull();
    }

    @Test
    void treatsANullReferencedColumnAsEmptyText() {
        XSSFSheet sheet = sheetOf(Link.class, new Link("x", "p", null));

        assertThat(cell(sheet, "B4").getHyperlink().getAddress()).isEqualTo("https://example.com//p?again=p");
    }

    @Report(sheetName = "Links")
    record Mutual(
        @ReportColumn(columnType = ColumnType.URL, urlFormattingText = "https://example.com/${right}") String left,
        @ReportColumn(columnType = ColumnType.URL, urlFormattingText = "https://example.com/${left}") String right
    ) {
    }

    @Test
    void letsTwoLinksReferToEachOther() {
        XSSFSheet sheet = sheetOf(Mutual.class, new Mutual("l", "r"));

        assertThat(cell(sheet, "A4").getHyperlink().getAddress()).isEqualTo("https://example.com/r");
        assertThat(cell(sheet, "B4").getHyperlink().getAddress()).isEqualTo("https://example.com/l");
    }

    @Report(sheetName = "Links")
    record Misspelled(@ReportColumn(columnType = ColumnType.URL, urlFormattingText = "${nowhere}") String page) {
    }

    @Test
    void namesAReferencedColumnThatDoesNotExist() {
        assertThatThrownBy(() -> sheetOf(Misspelled.class, new Misspelled("p")))
            .isInstanceOf(IllegalArgumentException.class)
            .hasMessageContaining("nowhere");
    }
}
