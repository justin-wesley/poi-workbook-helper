package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.Link;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.NullAndEmptySource;
import org.junit.jupiter.params.provider.ValueSource;

import java.math.BigDecimal;
import java.util.List;

import static com.wesleyhome.poi.api.report.ReportSheets.*;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatThrownBy;

class ReportLinksTest {

    @Report(sheetName = "Links")
    record SearchLink(
        @ReportColumn(columnType = ColumnType.URL) String site,
        @ReportColumn(columnType = ColumnType.URL,
            urlFormattingText = "https://example.com/${section}/" + ReportColumn.THIS + "?again=${page}") String page,
        @ReportColumn(display = false) String section
    ) {
    }

    @Test
    void usesTheValueAsAddressAndTextByDefault() {
        XSSFSheet sheet = sheetOf(SearchLink.class, new SearchLink("https://example.com", "p", "s"));

        assertThat(text(sheet, "A4")).isEqualTo("https://example.com");
        assertThat(cell(sheet, "A4").getHyperlink().getAddress()).isEqualTo("https://example.com");
    }

    @Test
    void fillsInTheColumnItselfAndOtherColumns() {
        XSSFSheet sheet = sheetOf(SearchLink.class, new SearchLink("x", "p$1", "s"));

        assertThat(text(sheet, "B4")).isEqualTo("p$1");
        assertThat(cell(sheet, "B4").getHyperlink().getAddress()).isEqualTo("https://example.com/s/p%241?again=p%241");
    }

    @Test
    void writesANullLinkAsABlankCell() {
        XSSFSheet sheet = sheetOf(SearchLink.class, new SearchLink(null, null, "s"));

        assertThat(cell(sheet, "A4").getCellType()).isEqualTo(CellType.BLANK);
        assertThat(cell(sheet, "B4").getCellType()).isEqualTo(CellType.BLANK);
        assertThat(sheet.getHyperlinkList()).isEmpty();
    }

    @Test
    void writesAnEmptyLinkAsABlankCell() {
        XSSFSheet sheet = sheetOf(SearchLink.class, new SearchLink("", "", "s"));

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
        XSSFSheet sheet = sheetOf(SearchLink.class, new SearchLink("x", "p", null));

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

    @Report(sheetName = "Escaped")
    record Escaped(
        @ReportColumn(columnType = ColumnType.URL, urlFormattingText = "https://example.com/?q=${this}") String last,
        @ReportColumn(columnType = ColumnType.URL, urlFormattingText = "https://example.com/${last}/end") String middle,
        @ReportColumn(columnType = ColumnType.URL, urlFormattingText = "${site}${this}") String afterAnother,
        @ReportColumn(display = false) String site
    ) {
    }

    @ParameterizedTest
    @CsvSource({
        "C&A, C%26A",
        "C#, C%23",
        "100%, 100%25",
        "a b, a%20b",
        "a/b, a%2Fb",
        "a+b*c, a%2Bb%2Ac",
        "x?y=z, x%3Fy%3Dz",
        "ü, %C3%BC",
        "😀, %F0%9F%98%80",
        "a%20b, a%2520b",
        "Az09-._~, Az09-._~"
    })
    void escapesAValueInsideAnAddress(String value, String escaped) {
        XSSFSheet sheet = sheetOf(Escaped.class, new Escaped(value, value, value, "https://example.com/?a=1&q="));

        assertThat(address(sheet, "A4")).isEqualTo("https://example.com/?q=" + escaped);
        assertThat(address(sheet, "B4")).isEqualTo("https://example.com/" + escaped + "/end");
        assertThat(address(sheet, "C4")).isEqualTo("https://example.com/?a=1&q=" + escaped);
        assertThat(rowTexts(sheet, 4)).containsExactly(value, value, value);
    }

    @Report(sheetName = "Unescaped")
    record Unescaped(
        @ReportColumn(columnType = ColumnType.URL) String withoutTemplate,
        @ReportColumn(columnType = ColumnType.URL, urlFormattingText = ReportColumn.THIS) String whole,
        @ReportColumn(columnType = ColumnType.URL, urlFormattingText = "${whole}&c=${whole}") String first,
        @ReportColumn(columnType = ColumnType.URL, urlFormattingText = "https://example.com/${raw:raw}/${raw:this}/${raw}") String inserted,
        @ReportColumn(display = false) String raw
    ) {
    }

    @Test
    void insertsAnAddressOrARawValueAsItIs() {
        String address = "https://example.com/a%20b?a=1&b=2#c";

        XSSFSheet sheet = sheetOf(Unescaped.class, new Unescaped(address, address, "first", "d/e", "f/%67"));

        assertThat(address(sheet, "A4")).isEqualTo(address);
        assertThat(address(sheet, "B4")).isEqualTo(address);
        assertThat(address(sheet, "C4")).isEqualTo("https://example.com/a%20b?a=1&b=2#c&c=https%3A%2F%2Fexample.com%2Fa%2520b%3Fa%3D1%26b%3D2%23c");
        assertThat(address(sheet, "D4")).isEqualTo("https://example.com/f/%67/d/e/f%2F%2567");
    }

    @Test
    void namesAnAddressThatIsNotValid() {
        assertThatThrownBy(() -> sheetOf(Unescaped.class, new Unescaped("x", "https://example.com/100%", "x", "x", "x")))
            .isInstanceOf(IllegalArgumentException.class)
            .hasMessageContaining("'whole'").hasMessageContaining("'https://example.com/100%'");
    }

    @Report(sheetName = "Hyperlinks")
    record WithLink(@ReportColumn Link link) {
    }

    @Test
    void namesAHyperlinkWithoutAValidAddress() {
        assertThatThrownBy(() -> sheetOf(WithLink.class, new WithLink(new Link("a|b", "text"))))
            .isInstanceOf(IllegalArgumentException.class).hasMessageContaining("'link'").hasMessageContaining("'a|b'");
    }

    @Report(sheetName = "Numbers")
    record Numbered(
        @ReportColumn(columnType = ColumnType.URL, urlFormattingText = "https://example.com/${this}/${id}") Double page,
        @ReportColumn(columnType = ColumnType.TEXT) Object id
    ) {
    }

    @Test
    void writesNumbersInLinksAsInTextColumns() {
        XSSFSheet sheet = sheetOf(Numbered.class, new Numbered(12000000.0, new BigDecimal("1E+3")));

        assertThat(rowTexts(sheet, 4)).containsExactly("12000000", "1000");
        assertThat(address(sheet, "A4")).isEqualTo("https://example.com/12000000/1000");
    }

    @Report(sheetName = "Hidden")
    record HiddenParts(
        @ReportColumn(columnType = ColumnType.URL, urlFormattingText = "${host}${raw:path}") String name,
        @ReportColumn(display = false) String host,
        @ReportColumn(display = false) String path
    ) {
    }

    @Test
    void combinesSeveralHiddenColumns() {
        XSSFSheet sheet = sheetOf(HiddenParts.class, new HiddenParts("home", "https://example.com", "/start"));

        assertThat(address(sheet, "A4")).isEqualTo("https://example.com/start");
    }

    @Report(sheetName = "Blank")
    record BlankFormat(@ReportColumn(columnType = ColumnType.URL, urlFormattingText = "  ") String site) {
    }

    @Test
    void takesABlankFormattingTextForNone() {
        assertThat(address(sheetOf(BlankFormat.class, new BlankFormat("https://example.com")), "A4")).isEqualTo("https://example.com");
    }

    @Test
    void refersToAColumnThatIsConfiguredInCode() {
        ReportConfiguration<Misspelled> configuration = new AnnotatedReportConfiguration<>(Misspelled.class) {
            @Override
            public ColumnConfiguration<Misspelled> getColumnConfiguration(String propertyName) {
                return new ColumnConfiguration<>() {
                    @Override
                    public boolean isDisplayed() {
                        return false;
                    }

                    @Override
                    public String getColumnHeader() {
                        return null;
                    }

                    @Override
                    public Object getColumnValue(Misspelled value) {
                        return "https://example.com/" + value.page();
                    }

                    @Override
                    public String getColumn() {
                        return ReportColumn.NULL;
                    }

                    @Override
                    public ColumnType getColumnType() {
                        return ColumnType.TEXT;
                    }

                    @Override
                    public String getPropertyName() {
                        return propertyName;
                    }
                };
            }
        };

        assertThat(address(sheetOf(configuration, List.of(new Misspelled("p"))), "A4")).isEqualTo("https://example.com/p");
    }

    @Report(sheetName = "Hosts")
    record Host(
        @ReportColumn(columnType = ColumnType.URL, urlFormattingText = "https://${this}/x") String host
    ) {
    }

    @ParameterizedTest
    @ValueSource(strings = {"localhost:8080", "bücher.example", "user:pw@h.com", "a b"})
    void explainsThatAHostCannotBeEscaped(String host) {
        assertThatThrownBy(() -> ReportGenerator.createNewWorkbook().applyReport(List.of(new Host(host)), new AnnotatedReportConfiguration<>(Host.class)))
            .isInstanceOf(IllegalArgumentException.class)
            .hasMessageContaining("'host'").hasMessageContaining("https://").hasMessageContaining("%").hasMessageContaining("${raw:...}");
    }

    @Report(sheetName = "Hosts")
    record RawHost(
        @ReportColumn(columnType = ColumnType.URL, urlFormattingText = "https://${raw:this}/x") String host
    ) {
    }

    @ParameterizedTest
    @ValueSource(strings = {"localhost:8080", "bücher.example", "user:pw@h.com"})
    void insertsARawHost(String host) {
        assertThat(address(sheetOf(RawHost.class, new RawHost(host)), "A4")).isEqualTo("https://" + host + "/x");
    }

    @Test
    void namesAnAddressThatIsTooLong() {
        assertThatThrownBy(() -> ReportGenerator.createNewWorkbook().applyReport(List.of(new BlankFormat("https://e.com/" + "x".repeat(8179))), new AnnotatedReportConfiguration<>(BlankFormat.class)))
            .isInstanceOf(IllegalArgumentException.class)
            .hasMessageContaining("'site'").hasMessageContaining("8192").message().hasSizeLessThan(400);
    }

    @ParameterizedTest
    @NullAndEmptySource
    void writesTheTextOfAHyperlinkWithoutAnAddress(String address) {
        XSSFSheet sheet = sheetOf(WithLink.class, new WithLink(new Link(address, "text")));

        assertThat(text(sheet, "A4")).isEqualTo("text");
        assertThat(cell(sheet, "A4").getHyperlink()).isNull();
    }

    private static String address(XSSFSheet sheet, String reference) {
        return cell(sheet, reference).getHyperlink().getAddress();
    }
}
