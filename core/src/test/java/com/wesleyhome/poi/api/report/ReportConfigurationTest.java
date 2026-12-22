package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.CellStyler;
import com.wesleyhome.poi.api.TableStyle;
import com.wesleyhome.poi.api.internal.TableConfiguration;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.junit.jupiter.api.Test;

import java.util.List;
import java.util.SortedSet;
import java.util.TreeSet;

import static com.wesleyhome.poi.api.report.ReportSheets.*;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatThrownBy;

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
            protected String initializeSheetName() {
                return "Other";
            }

            @Override
            protected String initializeReportTitle() {
                return "Other title";
            }

            @Override
            protected String initializeReportDescription() {
                return "Other details";
            }

            @Override
            protected ReportStyler initializeReportStyler() {
                return new Styler();
            }

            @Override
            protected TableConfiguration initializeTableConfiguration() {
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
    private static class Words extends AbstractReportConfiguration<String> {
        @Override
        protected String initializeSheetName() {
            return "Words";
        }

        @Override
        protected String initializeReportDescription() {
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
            protected String initializeReportTitle() {
                return null;
            }

            @Override
            protected TableConfiguration initializeTableConfiguration() {
                return () -> TableStyle.TABLE_STYLE_LIGHT_1;
            }
        }, List.of("hi", "yo"));

        assertThat(area(table(sheet))).isEqualTo("A1:B3");
        assertThat(headers(sheet)).containsExactly("Letter 0", "Letter 1");
        assertThat(text(sheet, "B3")).isEqualTo("o");
    }

    @Test
    void saysWhichMethodToOverrideWhenTheTitleOrTableIsMissing() {
        assertThatThrownBy(() -> new Words().getReportTitle())
            .hasStackTraceContaining("You must override getReportTitle or initializeReportTitle");
        assertThatThrownBy(() -> new Words().getTableConfiguration())
            .hasStackTraceContaining("You must override getTableConfiguration or initializeTableConfiguration");
    }

    record NotAReport(@ReportColumn String name) {
    }

    @Test
    void requiresTheReportAnnotation() {
        assertThatThrownBy(() -> new AnnotatedReportConfiguration<>(NotAReport.class))
            .isInstanceOf(IllegalArgumentException.class)
            .hasMessageContaining(NotAReport.class.getName())
            .hasMessageContaining("@Report");
    }
}
