package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.internal.Hyperlink;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.junit.jupiter.api.Test;

import java.util.function.Function;

import static com.wesleyhome.poi.api.report.ReportSheets.*;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatThrownBy;

class ReportFormatterTest {

    public static class Shout implements Function<String, String> {
        @Override
        public String apply(String value) {
            return value == null ? "NOTHING" : value.toUpperCase();
        }
    }

    private static final class Length implements Function<String, Integer> {
        private static int created;

        private Length() {
            created++;
        }

        @Override
        public Integer apply(String value) {
            return value.length();
        }
    }

    static class Parse implements Function<String, Double> {
        @Override
        public Double apply(String value) {
            return Double.valueOf(value);
        }
    }

    static class Search implements Function<String, Hyperlink> {
        @Override
        public Hyperlink apply(String value) {
            return new Hyperlink("https://example.com/" + value, "Find " + value);
        }
    }

    static class Prefixed implements Function<String, String> {
        private final String prefix;

        Prefixed(String prefix) {
            this.prefix = prefix;
        }

        @Override
        public String apply(String value) {
            return prefix + value;
        }
    }

    static class Failing implements Function<String, String> {
        Failing() {
            throw new IllegalStateException("not today");
        }

        @Override
        public String apply(String value) {
            return value;
        }
    }

    @Report(sheetName = "Formatted")
    record Formatted(
        @ReportColumn(formatter = Shout.class) String shouted,
        @ReportColumn(formatter = Parse.class) String parsed,
        @ReportColumn String plain
    ) {
    }

    @Test
    void writesTheFormattedValue() {
        XSSFSheet sheet = sheetOf(Formatted.class, new Formatted("loud", "1.5", "quiet"));

        assertThat(text(sheet, "A4")).isEqualTo("LOUD");
        assertThat(text(sheet, "C4")).isEqualTo("quiet");
    }

    @Test
    void derivesTheTypeFromTheFormattedValue() {
        XSSFSheet sheet = sheetOf(Formatted.class, new Formatted("a", "1.5", "b"));

        assertThat(cell(sheet, "B4").getCellType()).isEqualTo(CellType.NUMERIC);
        assertThat(text(sheet, "B4")).isEqualTo("1.50");
    }

    @Test
    void letsTheFormatterReplaceNull() {
        XSSFSheet sheet = sheetOf(Formatted.class, new Formatted(null, "1", "b"));

        assertThat(text(sheet, "A4")).isEqualTo("NOTHING");
    }

    @Report(sheetName = "Lengths")
    record Measured(@ReportColumn(formatter = Length.class) String word) {
    }

    @Test
    void createsANonPublicFormatterOncePerColumn() {
        Length.created = 0;

        XSSFSheet sheet = sheetOf(Measured.class, new Measured("one"), new Measured("three"), new Measured("eleven"));

        assertThat(cell(sheet, "A6").getNumericCellValue()).isEqualTo(6);
        assertThat(Length.created).isEqualTo(1);
    }

    @Report(sheetName = "Links")
    record Linked(
        @ReportColumn(columnType = ColumnType.URL, formatter = Shout.class,
            urlFormattingText = "https://example.com/${this}/${section}") String page,
        @ReportColumn(display = false, formatter = Shout.class) String section,
        @ReportColumn(columnType = ColumnType.URL, formatter = Search.class) String search
    ) {
    }

    @Test
    void buildsLinksFromFormattedValues() {
        XSSFSheet sheet = sheetOf(Linked.class, new Linked("home", "top", "cats"));

        assertThat(text(sheet, "A4")).isEqualTo("HOME");
        assertThat(cell(sheet, "A4").getHyperlink().getAddress()).isEqualTo("https://example.com/HOME/TOP");
    }

    @Test
    void keepsAHyperlinkMadeByTheFormatter() {
        XSSFSheet sheet = sheetOf(Linked.class, new Linked("home", "top", "cats"));

        assertThat(text(sheet, "B4")).isEqualTo("Find cats");
        assertThat(cell(sheet, "B4").getHyperlink().getAddress()).isEqualTo("https://example.com/cats");
    }

    @Report(sheetName = "Broken")
    record NoDefaultConstructor(@ReportColumn(formatter = Prefixed.class) String word) {
    }

    @Report(sheetName = "Broken")
    record FailingConstructor(@ReportColumn(formatter = Failing.class) String word) {
    }

    @Test
    void explainsWhyAFormatterCannotBeCreated() {
        assertThatThrownBy(() -> new AnnotatedReportConfiguration<>(NoDefaultConstructor.class).columns())
            .isInstanceOf(IllegalArgumentException.class)
            .hasMessageContaining(Prefixed.class.getName())
            .hasMessageContaining("no-argument constructor");
        assertThatThrownBy(() -> new AnnotatedReportConfiguration<>(FailingConstructor.class).columns())
            .isInstanceOf(IllegalArgumentException.class)
            .hasMessageContaining(Failing.class.getName())
            .hasRootCauseMessage("not today");
    }
}
