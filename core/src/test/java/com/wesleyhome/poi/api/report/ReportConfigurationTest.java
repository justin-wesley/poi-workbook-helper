package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.CellStyler;
import com.wesleyhome.poi.api.TableStyle;
import com.wesleyhome.poi.api.TableConfiguration;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import com.wesleyhome.poi.api.report.annotations.TotalsRowFunction;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.Arguments;
import org.junit.jupiter.params.provider.MethodSource;

import java.util.List;
import java.util.SortedSet;
import java.util.TreeSet;
import java.util.stream.Stream;

import static com.wesleyhome.poi.api.report.ReportSheets.*;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatThrownBy;
import static org.junit.jupiter.params.provider.Arguments.arguments;

class ReportConfigurationTest {

    @Report
    record Plain(@ReportColumn String firstName, @ReportColumn(columnHeader = "Family name") String lastName) {
    }

    @Test
    void namesTheSheetAndTitleAfterTheClassByDefault() {
        XSSFSheet sheet = sheetOf(Plain.class, new Plain("Ada", "Lovelace"));

        assertThat(sheet.getSheetName()).isEqualTo("Plain");
        assertThat(text(sheet, "A1")).isEqualTo("Plain");
        assertThat(area(table(sheet))).isEqualTo("A3:B4");
        assertThat(table(sheet).getStyle().getName()).isEqualTo("TableStyleMedium6");
    }

    @Test
    void takesHeadersFromTheAnnotationOrThePropertyName() {
        assertThat(headers(sheetOf(Plain.class, new Plain("Ada", "Lovelace")))).containsExactly("FIRST NAME", "Family name");
    }

    static class Styler implements ReportStyler {
        @Override
        public void createStyles(CellStyler styler) {
            styler.reset().withFontSize(20).as("CUSTOM_TITLE");
            styler.reset().withFontSize(8).as("CUSTOM_DETAILS");
        }

        @Override
        public String getReportTitleStyleName() {
            return "CUSTOM_TITLE";
        }

        @Override
        public String getDescriptionStyleName() {
            return "CUSTOM_DETAILS";
        }
    }

    @Report(sheetName = "Styled", title = "Title", description = "Details",
        styler = Styler.class, tableStyle = TableStyle.TABLE_STYLE_DARK_11)
    record Styled(@ReportColumn String name) {
    }

    @Test
    void appliesACustomStylerAndTableStyle() {
        XSSFSheet sheet = sheetOf(Styled.class, new Styled("a"));

        assertThat(text(sheet, "A1")).isEqualTo("Title");
        assertThat(font(sheet, "A1").getFontHeightInPoints()).isEqualTo((short) 20);
        assertThat(text(sheet, "A2")).isEqualTo("Details");
        assertThat(font(sheet, "A2").getFontHeightInPoints()).isEqualTo((short) 8);
        assertThat(table(sheet).getStyle().getName()).isEqualTo("TableStyleDark11");
    }

    @Test
    void letsASubclassReplaceWhatTheAnnotationsSay() {
        ReportConfiguration<Plain> configuration = new AnnotatedReportConfiguration<>(Plain.class) {
            @Override
            public String getReportSheetName() {
                return "Other";
            }

            @Override
            public String getReportTitle() {
                return "Other title";
            }

            @Override
            public String getReportDescriptionDetail() {
                return "Other details";
            }

            @Override
            protected ReportStyler initializeReportStyler() {
                return new Styler();
            }

            @Override
            public TableConfiguration getTableConfiguration() {
                return () -> TableStyle.TABLE_STYLE_LIGHT_1;
            }

            @Override
            public List<String> columnHeaders() {
                return List.of("One", "Two");
            }

            @Override
            public CellGenerator applyStyleAndValueToCell(CellGenerator cell, ColumnConfiguration<Plain> column, Object value) {
                return super.applyStyleAndValueToCell(cell, column, "<" + value + ">");
            }
        };

        XSSFSheet sheet = sheetOf(configuration, List.of(new Plain("Ada", "Lovelace")));

        assertThat(sheet.getSheetName()).isEqualTo("Other");
        assertThat(text(sheet, "A1")).isEqualTo("Other title");
        assertThat(font(sheet, "A1").getFontHeightInPoints()).isEqualTo((short) 20);
        assertThat(text(sheet, "A2")).isEqualTo("Other details");
        assertThat(headers(sheet)).containsExactly("One", "Two");
        assertThat(text(sheet, "A5")).isEqualTo("<Ada>");
        assertThat(table(sheet).getStyle().getName()).isEqualTo("TableStyleLight1");
    }

    /** A report configured in code, without annotations. */
    private abstract static class Words extends AbstractReportConfiguration<String> {
        @Override
        public String getReportSheetName() {
            return "Words";
        }

        @Override
        public String getReportDescriptionDetail() {
            return null;
        }

        @Override
        protected ReportStyler initializeReportStyler() {
            return new DefaultReportStyler();
        }

        @Override
        protected SortedSet<ColumnConfiguration<String>> initializeColumns() {
            return new TreeSet<>(List.of(new Letter("A", 0), new Letter("B", 1)));
        }
    }

    private record Letter(String getColumn, int index) implements ColumnConfiguration<String> {
        @Override
        public boolean isDisplayed() {
            return true;
        }

        @Override
        public String getColumnHeader() {
            return "Letter " + index;
        }

        @Override
        public Object getColumnValue(String value) {
            return value.substring(index, index + 1);
        }

        @Override
        public ColumnType getColumnType() {
            return ColumnType.TEXT;
        }

        @Override
        public String getPropertyName() {
            return "letter" + index;
        }
    }

    @Test
    void writesAReportThatIsConfiguredInCode() {
        XSSFSheet sheet = sheetOf(new Words() {
            @Override
            public String getReportTitle() {
                return null;
            }

            @Override
            public TableConfiguration getTableConfiguration() {
                return () -> TableStyle.TABLE_STYLE_LIGHT_1;
            }
        }, List.of("hi", "yo"));

        assertThat(area(table(sheet))).isEqualTo("A1:B3");
        assertThat(headers(sheet)).containsExactly("Letter 0", "Letter 1");
        assertThat(text(sheet, "B3")).isEqualTo("o");
    }

    static class NotAReport {
        @ReportColumn
        String name;
    }

    @Test
    void requiresTheReportAnnotation() {
        assertThatThrownBy(() -> new AnnotatedReportConfiguration<>(NotAReport.class))
            .isInstanceOf(IllegalArgumentException.class)
            .hasMessageContaining(NotAReport.class.getName())
            .hasMessageContaining("@Report");
    }

    static Stream<Arguments> propertyNames() {
        return Stream.of(
            arguments("name", "NAME"),
            arguments("firstName", "FIRST NAME"),
            arguments("URL", "URL"),
            arguments("url", "URL"),
            arguments("homeURL", "HOME URL"),
            arguments("aB", "A B"),
            arguments("A", "A"),
            arguments("x", "X"),
            arguments("address2", "ADDRESS2"),
            arguments("line2Text", "LINE2 TEXT"),
            arguments("iso8601Date", "ISO8601 DATE"),
            arguments("a1B2", "A1 B2"),
            arguments("first_name", "FIRST NAME"),
            arguments("_hidden", "HIDDEN"),
            arguments("trailing_", "TRAILING"),
            arguments("MAX_VALUE", "MAX VALUE"),
            arguments("snake_Case", "SNAKE CASE"),
            arguments("x_Y", "X Y"),
            arguments("__double", "DOUBLE"),
            arguments("$dollar", "$DOLLAR"),
            arguments("über", "ÜBER"),
            arguments("straßeName", "STRASSE NAME"),
            arguments("éCole", "É COLE"),
            arguments("ǆabc", "ǄABC"),
            arguments("isActive", "IS ACTIVE"),
            arguments("HTMLPage", "HTML PAGE"),
            arguments("aÉb", "A ÉB"),
            arguments("foo_über", "FOO ÜBER"),
            arguments("aBC", "A BC"),
            arguments("x1", "X1"),
            arguments("öÄü", "Ö ÄÜ"),
            arguments("naïveName", "NAÏVE NAME"),
            arguments("𐐨x", "𐐀X"),
            arguments("aZebra", "A ZEBRA"),
            arguments("fizz", "FIZZ"),
            arguments("zZz", "Z ZZ"),
            arguments("URLPath", "URL PATH"),
            arguments("ÉCOLEName", "ÉCOLE NAME"),
            arguments("homeURL2", "HOME URL2"),
            arguments("HTML5Page", "HTML5 PAGE"),
            arguments("userIDs", "USER IDS"),
            arguments("URLsFound", "URLS FOUND"),
            arguments("aSample", "A SAMPLE"),
            arguments("URLSample", "URL SAMPLE"),
            arguments("MAX__VALUE_", "MAX VALUE"),
            arguments("__", ""));
    }

    @ParameterizedTest
    @MethodSource("propertyNames")
    void turnsAPropertyNameIntoAHeader(String propertyName, String header) {
        assertThat(new AnnotatedProperty(propertyName, null, null).defaultHeader()).isEqualTo(header);
    }

    @Report
    record Tricky(@ReportColumn int homeURL, @ReportColumn int first_name, @ReportColumn int MAX_VALUE, @ReportColumn int iso8601Date) {
    }

    @Test
    void writesHeadersOfTrickyPropertyNames() {
        assertThat(headers(sheetOf(Tricky.class, new Tricky(1, 2, 3, 4))))
            .containsExactly("HOME URL", "FIRST NAME", "MAX VALUE", "ISO8601 DATE");
    }

    @Report
    record WithTotals(@ReportColumn String name, @ReportColumn(totalFunction = TotalsRowFunction.SUM) int count) {
    }

    @Test
    void passesOnTheTotalFunctions() {
        assertThat(new AnnotatedReportConfiguration<>(WithTotals.class).getTableConfiguration().getTotalRowFunctions())
            .containsExactly(TotalsRowFunction.NONE, TotalsRowFunction.SUM);
    }
}
