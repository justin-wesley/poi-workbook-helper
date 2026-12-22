package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.CellStyler;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import com.wesleyhome.test.jupiter.annotations.GeneratedParametersTest;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.ValueSource;

import java.time.LocalDateTime;
import java.util.List;
import java.util.concurrent.atomic.AtomicReference;
import java.util.stream.IntStream;

import static com.wesleyhome.poi.api.report.ReportSheets.*;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatThrownBy;

/** Reports in one workbook whose stylers use the same style names for different looks. */
class ReportStylesTest {

    @Report(title = "Title", description = "Details")
    record Row(@ReportColumn(columnType = ColumnType.DECIMAL) Double amount) {
    }

    @GeneratedParametersTest
    void keepsTheStylesOfEachReport(boolean sameSheet, boolean smallFirst) {
        String secondSheet = sameSheet ? "First" : "Second";
        XSSFWorkbook workbook = generate(ReportGenerator.createNewWorkbook()
            .applyReport(List.of(new Row(1.5)), smallFirst ? small("First") : large("First"))
            .applyReport(List.of(new Row(1.5)), smallFirst ? large(secondSheet) : small(secondSheet)));

        XSSFSheet first = workbook.getSheet("First");
        XSSFSheet second = workbook.getSheet(secondSheet);
        // A report takes five rows, and a second one on the same sheet starts after one more.
        int secondTop = sameSheet ? 6 : 0;
        assertThat(fontSizes(smallFirst ? first : second, smallFirst ? 0 : secondTop)).containsExactly(9, 8, 7);
        assertThat(fontSizes(smallFirst ? second : first, smallFirst ? secondTop : 0)).containsExactly(20, 19, 18);
    }

    @Test
    void keepsWhatIsStyledOnTheCellItself() {
        XSSFSheet sheet = sheetOf(small("First"), List.of(new Row(1.5)));

        assertThat(format(sheet, "A5")).isEqualTo("#,##0.00");
        assertThat(cell(sheet, "A5").getCellStyle().getFillForegroundColor()).isEqualTo(IndexedColors.YELLOW.getIndex());
    }

    @Test
    void sharesOneStyleBetweenCellsThatLookTheSame() {
        XSSFSheet one = sheetOf(small("First"), List.of(new Row(1.5)));
        XSSFSheet many = sheetOf(small("First"), IntStream.range(0, 50).mapToObj(i -> new Row(i + 0.5)).toList());

        assertThat(many.getWorkbook().getNumCellStyles()).isEqualTo(one.getWorkbook().getNumCellStyles());
    }

    private static List<Integer> fontSizes(XSSFSheet sheet, int top) {
        return List.of(top + 1, top + 2, top + 5).stream()
            .map(row -> (int) font(sheet, "A" + row).getFontHeightInPoints()).toList();
    }

    private static ReportConfiguration<Row> small(String sheetName) {
        return styled(sheetName, 9);
    }

    private static ReportConfiguration<Row> large(String sheetName) {
        return styled(sheetName, 20);
    }

    /** A title in the given size, the description one point smaller and the values another point smaller. */
    private static ReportConfiguration<Row> styled(String sheetName, int size) {
        return new AnnotatedReportConfiguration<>(Row.class) {
            @Override
            public String getReportSheetName() {
                return sheetName;
            }

            @Override
            protected ReportStyler initializeReportStyler() {
                return new DefaultReportStyler() {
                    @Override
                    public void createStyles(CellStyler styler) {
                        styler.reset().withFontSize(size).as(REPORT_TITLE);
                        styler.reset().withFontSize(size - 1).as(REPORT_DESCRIPTION_DETAILS);
                        styler.reset().withFontSize(size - 2).withNumericFormat().as("VALUE");
                    }
                };
            }

            @Override
            public CellGenerator applyStyleAndValueToCell(CellGenerator cell, ColumnConfiguration<Row> column, Object value) {
                cell.usingStyle("VALUE").withBackgroundColor(IndexedColors.YELLOW);
                return cell.havingValue(value);
            }
        };
    }

    @Test
    void startsEachReportFromTheDefaultStyles() {
        ReportConfiguration<Row> titleOnly = new AnnotatedReportConfiguration<>(Row.class) {
            @Override
            protected ReportStyler initializeReportStyler() {
                return new DefaultReportStyler() {
                    @Override
                    public void createStyles(CellStyler styler) {
                        styler.withFontSize(12).as(REPORT_TITLE);
                    }
                };
            }
        };

        XSSFWorkbook workbook = generate(ReportGenerator.createNewWorkbook()
            .applyReport(List.of(new Row(1.5)), large("First"))
            .applyReport(List.of(new Row(1.5)), titleOnly));

        assertThat(font(workbook.getSheet("Row"), "A1").getFontHeightInPoints()).isEqualTo((short) 12);
        assertThat(font(workbook.getSheet("Row"), "A2").getFontHeightInPoints()).isEqualTo((short) 10);
        assertThat(font(workbook.getSheet("Row"), "A2").getItalic()).isTrue();
    }

    @Report(sheetName = "Mixed")
    record Mixed(@ReportColumn Object value) {
    }

    @Test
    void formatsEachValueOfAColumnByItsOwnType() {
        XSSFSheet sheet = sheetOf(Mixed.class, new Mixed(1), new Mixed(1.5), new Mixed("text"), new Mixed(2), new Mixed(2.5));

        assertThat(IntStream.rangeClosed(4, 8).mapToObj(row -> format(sheet, "A" + row)))
            .containsExactly("0", "#,##0.00", "General", "0", "#,##0.00");
    }

    @Test
    void keepsAStyleThatDependsOnTheValue() {
        ReportConfiguration<Mixed> highlighting = new AnnotatedReportConfiguration<>(Mixed.class) {
            @Override
            public CellGenerator applyStyleAndValueToCell(CellGenerator cell, ColumnConfiguration<Mixed> column, Object value) {
                CellGenerator written = super.applyStyleAndValueToCell(cell, column, value);
                if ((int) value < 0) {
                    written.withBackgroundColor(IndexedColors.RED);
                }
                return written;
            }
        };

        XSSFSheet sheet = sheetOf(highlighting, List.of(new Mixed(-1), new Mixed(1), new Mixed(-2)));

        assertThat(IntStream.rangeClosed(4, 6).mapToObj(row -> (int) cell(sheet, "A" + row).getCellStyle().getFillForegroundColor()))
            .containsExactly((int) IndexedColors.RED.getIndex(), (int) IndexedColors.AUTOMATIC.getIndex(), (int) IndexedColors.RED.getIndex());
        assertThat(format(sheet, "A5")).isEqualTo("0");
    }

    @Test
    void restoresTheBuiltInStylesForEachReport() {
        ReportConfiguration<Row> redefining = new AnnotatedReportConfiguration<>(Row.class) {
            @Override
            public String getReportSheetName() {
                return "Redefined";
            }

            @Override
            protected ReportStyler initializeReportStyler() {
                return new DefaultReportStyler() {
                    @Override
                    public void createStyles(CellStyler styler) {
                        super.createStyles(styler);
                        styler.reset().withFontSize(33).as("NUMERIC");
                    }
                };
            }
        };

        XSSFWorkbook workbook = generate(ReportGenerator.createNewWorkbook()
            .applyReport(List.of(new Row(1.5)), redefining)
            .applyReport(List.of(new Row(1.5)), new AnnotatedReportConfiguration<>(Row.class)));

        assertThat(font(workbook.getSheet("Redefined"), "A5").getFontHeightInPoints()).isEqualTo((short) 33);
        assertThat(font(workbook.getSheet("Row"), "A5").getFontHeightInPoints()).isEqualTo((short) 11);
        assertThat(format(workbook.getSheet("Row"), "A5")).isEqualTo("#,##0.00");
    }

    @Report(sheetName = "Dates", title = "")
    record Dated(@ReportColumn LocalDateTime date) {
    }

    /** Also without a call to reset() after the one of the superclass. */
    @ParameterizedTest
    @CsvSource({"false, m/d/yy h:mm", "true, m/d/yy h:mm AM/PM"})
    void replacesABuiltInStyleWithItsFormat(boolean withFormat, String format) {
        ReportConfiguration<Dated> redefining = new AnnotatedReportConfiguration<>(Dated.class) {
            @Override
            protected ReportStyler initializeReportStyler() {
                return new DefaultReportStyler() {
                    @Override
                    public void createStyles(CellStyler styler) {
                        super.createStyles(styler);
                        CellStyler yellow = styler.withBackgroundColor(IndexedColors.YELLOW);
                        (withFormat ? yellow.withDateTimeFormat() : yellow).as("DATE_TIME");
                    }
                };
            }
        };

        XSSFSheet sheet = sheetOf(redefining, List.of(new Dated(LocalDateTime.of(2024, 5, 6, 7, 8))));

        assertThat(cell(sheet, "A2").getCellStyle().getFillForegroundColor()).isEqualTo(IndexedColors.YELLOW.getIndex());
        assertThat(font(sheet, "A2").getItalic()).isFalse();
        assertThat(format(sheet, "A2")).isEqualTo(format);
    }

    /** A report whose styler defines one style, and whose cells use one. */
    private static ReportConfiguration<Row> naming(String sheetName, String defined, IndexedColors color, String used) {
        return new AnnotatedReportConfiguration<>(Row.class) {
            @Override
            public String getReportSheetName() {
                return sheetName;
            }

            @Override
            protected ReportStyler initializeReportStyler() {
                return new DefaultReportStyler() {
                    @Override
                    public void createStyles(CellStyler styler) {
                        super.createStyles(styler);
                        styler.withBackgroundColor(color).as(defined);
                    }
                };
            }

            @Override
            public CellGenerator applyStyleAndValueToCell(CellGenerator cell, ColumnConfiguration<Row> column, Object value) {
                return super.applyStyleAndValueToCell(cell, column, value).usingStyle(used);
            }
        };
    }

    @Test
    void keepsTheStyleNamesOfAReportFromTheNextOne() {
        ReportGenerator generator = ReportGenerator.createNewWorkbook()
            .applyReport(List.of(new Row(1.5)), naming("First", "MINE", IndexedColors.YELLOW, "MINE"))
            .applyReport(List.of(new Row(1.5)), naming("Second", "OTHER", IndexedColors.RED, "MINE"));

        assertThatThrownBy(generator::createWorkbook).isInstanceOf(IllegalArgumentException.class)
            .hasMessage("The style 'MINE' of cell A5 on sheet 'Second' does not exist in this report");
    }

    @Test
    void refusesANameFromAnotherReportInAStyler() {
        ReportGenerator generator = ReportGenerator.createNewWorkbook()
            .applyReport(List.of(new Row(1.5)), naming("First", "MINE", IndexedColors.YELLOW, "MINE"));

        assertThatThrownBy(() -> generator.applyReport(List.of(new Row(1.5)), new AnnotatedReportConfiguration<>(Row.class) {
            @Override
            public void createStyles(CellStyler styler) {
                styler.usingStyle("MINE");
            }
        })).isInstanceOf(IllegalArgumentException.class).hasMessage("The style 'MINE' does not exist in this report");
    }

    @Test
    void givesOneNameADifferentLookInEachReportEachTimeTheWorkbookIsCreated() {
        ReportGenerator generator = ReportGenerator.createNewWorkbook()
            .applyReport(List.of(new Row(1.5)), naming("Same", "MINE", IndexedColors.YELLOW, "MINE"))
            .applyReport(List.of(new Row(1.5)), naming("Same", "MINE", IndexedColors.RED, "MINE"));

        for (int i = 0; i < 2; i++) {
            XSSFSheet sheet = generate(generator).getSheet("Same");
            assertThat(cell(sheet, "A5").getCellStyle().getFillForegroundColor()).isEqualTo(IndexedColors.YELLOW.getIndex());
            assertThat(cell(sheet, "A11").getCellStyle().getFillForegroundColor()).isEqualTo(IndexedColors.RED.getIndex());
        }
    }

    @Test
    void definesStylesForTheReportThatACellBelongsTo() {
        AtomicReference<CellGenerator> kept = new AtomicReference<>();
        ReportGenerator generator = ReportGenerator.createNewWorkbook()
            .applyReport(List.of(new Row(1.5)), new AnnotatedReportConfiguration<>(Row.class) {
                @Override
                public String getReportSheetName() {
                    return "First";
                }

                @Override
                public CellGenerator applyStyleAndValueToCell(CellGenerator cell, ColumnConfiguration<Row> column, Object value) {
                    kept.set(cell);
                    return super.applyStyleAndValueToCell(cell, column, value).usingStyle("MINE");
                }
            })
            .applyReport(List.of(new Row(1.5)), naming("Second", "MINE", IndexedColors.RED, "MINE"));

        kept.get().cellStyler().withBackgroundColor(IndexedColors.GREEN).as("MINE");

        XSSFWorkbook workbook = generate(generator);
        assertThat(cell(workbook.getSheet("First"), "A5").getCellStyle().getFillForegroundColor()).isEqualTo(IndexedColors.GREEN.getIndex());
        assertThat(cell(workbook.getSheet("Second"), "A5").getCellStyle().getFillForegroundColor()).isEqualTo(IndexedColors.RED.getIndex());
    }

    /** Excel allows 64,000 styles in a workbook. */
    @Test
    void sharesOneStyleBetweenReportsThatLookTheSame() {
        ReportGenerator one = ReportGenerator.createNewWorkbook()
            .applyReport(List.of(new Row(1.5)), naming("Sheet", "MINE", IndexedColors.YELLOW, "MINE"));
        ReportGenerator many = ReportGenerator.createNewWorkbook();
        IntStream.range(0, 20).forEach(i -> many
            .applyReport(List.of(new Row(1.5)), naming("Sheet" + i, "MINE" + i, IndexedColors.YELLOW, "MINE" + i)));

        XSSFWorkbook workbook = generate(many);
        assertThat(workbook.getNumCellStyles()).isEqualTo(generate(one).getNumCellStyles());
        assertThat(workbook.getNumberOfFonts()).isEqualTo(generate(one).getNumberOfFonts());
    }

    @ParameterizedTest
    @ValueSource(strings = {"title", "description"})
    void refusesAnUnknownStyleForAHeading(String heading) {
        ReportGenerator generator = ReportGenerator.createNewWorkbook()
            .applyReport(List.of(new Row(1.5)), naming("First", "MINE", IndexedColors.YELLOW, "MINE"));

        assertThatThrownBy(() -> generator.applyReport(List.of(new Row(1.5)), heading(heading, "text")))
            .isInstanceOf(IllegalArgumentException.class).hasMessage("The style 'MINE' of the " + heading + " does not exist in this report");
        assertThat(generate(generator).getNumberOfSheets()).isEqualTo(1);
    }

    @ParameterizedTest
    @ValueSource(strings = {"title", "description"})
    void doesNotMissTheStyleOfAHeadingThatIsNotWritten(String heading) {
        assertThat(cell(sheetOf(heading(heading, ""), List.of(new Row(1.5))), "A4").getNumericCellValue()).isEqualTo(1.5);
    }

    /** A report whose title or description has the given text and a style that it does not define. */
    private static ReportConfiguration<Row> heading(String heading, String text) {
        return new AnnotatedReportConfiguration<>(Row.class) {
            @Override
            public String getReportTitle() {
                return heading.equals("title") ? text : "Title";
            }

            @Override
            public String getReportTitleStyleName() {
                return heading.equals("title") ? "MINE" : super.getReportTitleStyleName();
            }

            @Override
            public String getReportDescriptionDetail() {
                return heading.equals("description") ? text : "Details";
            }

            @Override
            public String getReportDescriptionDetailStyleName() {
                return heading.equals("description") ? "MINE" : super.getReportDescriptionDetailStyleName();
            }
        };
    }
}
