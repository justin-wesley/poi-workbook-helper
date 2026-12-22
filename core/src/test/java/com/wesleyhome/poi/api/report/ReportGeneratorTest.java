package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFTable;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.util.List;
import java.util.concurrent.atomic.AtomicBoolean;
import java.util.stream.IntStream;

import static com.wesleyhome.poi.api.CellNameHelper.convertToCell;
import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static com.wesleyhome.poi.api.report.ReportSheets.area;
import static com.wesleyhome.poi.api.report.ReportSheets.table;
import static org.assertj.core.api.Assertions.assertThat;

class ReportGeneratorTest {

    private static final LocalDateTime NOW = LocalDateTime.of(2026, 1, 15, 13, 45);
    private static final List<Person> PEOPLE = List.of(
        new Person(1, "Ada", LocalDate.of(1970, 12, 10), NOW, 99.5, 1234.56, "fidget spinner"),
        new Person(2, "Grace", LocalDate.of(2010, 12, 9), NOW, 88.25, 6543.21, "laptop"));

    private final ReportConfiguration<Person> configuration = new AnnotatedReportConfiguration<>(Person.class);

    @Test
    void writesTitleAndDescriptionAcrossTheTable() {
        XSSFSheet sheet = generate(ReportGenerator.createNewWorkbook().applyReport(PEOPLE, configuration)).getSheet("MySheet");

        assertThat(sheet.getMergedRegions())
            .containsExactly(CellRangeAddress.valueOf("A1:H1"), CellRangeAddress.valueOf("A2:H2"));
        assertThat(text(sheet, "A1")).isEqualTo("My Title");
        assertThat(text(sheet, "A2")).isEqualTo("MySheet");
        Font title = fontOf(sheet, "A1");
        assertThat(title.getBold()).isTrue();
        assertThat(title.getFontHeightInPoints()).isEqualTo((short) 28);
        assertThat(fontOf(sheet, "A2").getItalic()).isTrue();
    }

    @Test
    void writesOneTableRowPerRecordAndTheTotalsWithoutTheHiddenColumn() {
        XSSFSheet sheet = generate(ReportGenerator.createNewWorkbook().applyReport(PEOPLE, configuration)).getSheet("MySheet");

        assertThat(sheet.getTables()).singleElement().satisfies(table -> {
            assertThat(table.getArea().formatAsString()).isEqualTo("A4:H7");
            assertThat(table.getStyle().getName()).isEqualTo("TableStyleMedium6");
            assertThat(table.getStyle().isShowRowStripes()).isTrue();
        });
        assertThat(IntStream.range(0, 8).mapToObj(i -> sheet.getRow(3).getCell(i).getStringCellValue()))
            .containsExactly("ID", "NAME", "BIRTHDATE", "NOW", "OLD", "AVERAGE SCORE", "BANK BALANCE", "SEARCH TERM");
        assertThat(sheet.getRow(3).getLastCellNum()).isEqualTo((short) 8);

        assertThat(convertToCell(sheet, "A5").getNumericCellValue()).isEqualTo(1);
        assertThat(text(sheet, "B5")).isEqualTo("Ada");
        assertThat(convertToCell(sheet, "C5").getLocalDateTimeCellValue()).isEqualTo("1970-12-10T00:00:00");
        assertThat(convertToCell(sheet, "D5").getLocalDateTimeCellValue()).isEqualTo(NOW);
        assertThat(convertToCell(sheet, "E5").getBooleanCellValue()).isTrue();
        assertThat(convertToCell(sheet, "F5").getNumericCellValue()).isEqualTo(99.5);
        assertThat(convertToCell(sheet, "G5").getNumericCellValue()).isEqualTo(1234.56);
        assertThat(text(sheet, "B6")).isEqualTo("Grace");
        assertThat(convertToCell(sheet, "E6").getBooleanCellValue()).isFalse();
    }

    @Test
    void formatsColumnsFromTheirValues() {
        XSSFSheet sheet = generate(ReportGenerator.createNewWorkbook().applyReport(PEOPLE, configuration)).getSheet("MySheet");

        assertThat(convertToCell(sheet, "A5").getCellStyle().getDataFormatString()).isEqualTo("0");
        assertThat(convertToCell(sheet, "C5").getCellStyle().getDataFormatString()).isEqualTo("m/d/yy");
        assertThat(convertToCell(sheet, "D5").getCellStyle().getDataFormatString()).isEqualTo("m/d/yy h:mm AM/PM");
        assertThat(convertToCell(sheet, "F5").getCellStyle().getDataFormatString()).isEqualTo("#,##0.00");
    }

    @Test
    void buildsLinksFromOtherColumns() {
        XSSFSheet sheet = generate(ReportGenerator.createNewWorkbook().applyReport(PEOPLE, configuration)).getSheet("MySheet");

        Cell link = convertToCell(sheet, "H5");
        assertThat(link.getStringCellValue()).isEqualTo("fidget spinner");
        assertThat(link.getHyperlink().getAddress()).isEqualTo("https://www.bing.com/search?q=fidget%20spinner");
        assertThat(fontOf(sheet, "H5").getUnderline()).isEqualTo(Font.U_SINGLE);
    }

    @Test
    void putsReportsWithDifferentSheetNamesOnTheirOwnSheets() {
        XSSFWorkbook workbook = generate(ReportGenerator.createNewWorkbook()
            .applyReport(PEOPLE, named("First"))
            .applyReport(PEOPLE, named("Second")));

        assertThat(workbook.getNumberOfSheets()).isEqualTo(2);
        assertThat(workbook.getSheet("First").getTables()).hasSize(1);
        assertThat(workbook.getSheet("Second").getTables()).hasSize(1);
    }

    @Test
    void stacksReportsOnTheSameSheetWithAGapBetweenTables() {
        ReportConfiguration<Person> untitled = new AnnotatedReportConfiguration<>(Person.class) {
            @Override
            public String getReportTitle() {
                return null;
            }

            @Override
            public String getReportDescriptionDetail() {
                return null;
            }
        };

        XSSFSheet sheet = generate(ReportGenerator.createNewWorkbook()
            .applyReport(PEOPLE, configuration)
            .applyReport(PEOPLE, untitled)).getSheet("MySheet");

        assertThat(sheet.getTables()).extracting(table -> table.getArea().formatAsString())
            .containsExactlyInAnyOrder("A4:H7", "A9:H12");
        assertThat(sheet.getTables()).extracting(XSSFTable::getName).doesNotHaveDuplicates();
        assertThat(sheet.getRow(7).getPhysicalNumberOfCells()).isZero();
    }

    @Test
    void usesOneSheetForNamesThatAreTheSameToExcel() {
        XSSFWorkbook workbook = generate(new DefaultReportGenerator()
            .applyReport(PEOPLE, named("Stra\u00DFe"))
            .applyReport(PEOPLE, named("STRASSE")));

        assertThat(workbook.getNumberOfSheets()).isEqualTo(1);
        assertThat(workbook.getSheetAt(0).getTables()).hasSize(2);
    }

    private static ReportConfiguration<Person> named(String sheetName) {
        return new AnnotatedReportConfiguration<>(Person.class) {
            @Override
            public String getReportSheetName() {
                return sheetName;
            }
        };
    }

    private static XSSFWorkbook generate(ReportGenerator generator) {
        return (XSSFWorkbook) saveAndReopen(generator.createWorkbook());
    }

    private static String text(XSSFSheet sheet, String cell) {
        return convertToCell(sheet, cell).getStringCellValue();
    }

    private static Font fontOf(XSSFSheet sheet, String cell) {
        CellStyle style = convertToCell(sheet, cell).getCellStyle();
        return sheet.getWorkbook().getFontAt(style.getFontIndex());
    }

    @Report(sheetName = "Shapes", title = "")
    static class Shape {
        @ReportColumn
        private final String name;

        Shape(String name) {
            this.name = name;
        }
    }

    static class Circle extends Shape {
        Circle() {
            super("circle");
        }
    }

    @Report(sheetName = "Colors", title = "")
    record Color(@ReportColumn String color) {
    }

    @Test
    void createsAReportFromAConfiguration() {
        XSSFWorkbook workbook = generate(ReportGenerator.createReport(List.of(new Circle()), new AnnotatedReportConfiguration<>(Shape.class)));

        assertThat(text(workbook.getSheet("Shapes"), "A2")).isEqualTo("circle");
    }

    @Test
    void writesReportsOnSeveralClassesFromTheClassesAlone() {
        // The records can be of a subclass.
        List<Circle> circles = List.of(new Circle(), new Circle());

        XSSFWorkbook workbook = generate(ReportGenerator.createReport(circles, Shape.class)
            .applyReport(List.of(new Color("red")), Color.class));

        assertThat(area(table(workbook.getSheet("Shapes")))).isEqualTo("A1:A3");
        assertThat(text(workbook.getSheet("Shapes"), "A3")).isEqualTo("circle");
        assertThat(text(workbook.getSheet("Colors"), "A2")).isEqualTo("red");
    }

    @Test
    void writesAFileInPlaceOfTheOneThatIsThere(@TempDir Path directory) throws IOException {
        Path file = Files.writeString(directory.resolve("colors.xlsx"), "x".repeat(100_000));

        ReportGenerator.createReport(List.of(new Color("red")), Color.class).writeTo(file);

        try (InputStream in = Files.newInputStream(file); XSSFWorkbook workbook = new XSSFWorkbook(in)) {
            assertThat(text(workbook.getSheet("Colors"), "A2")).isEqualTo("red");
        }
        assertThat(directory).isDirectoryContaining(file::equals).isDirectoryNotContaining(other -> !other.equals(file));
    }

    @Test
    void writesToAStreamThatStaysOpen() throws IOException {
        AtomicBoolean closed = new AtomicBoolean();
        ByteArrayOutputStream out = new ByteArrayOutputStream() {
            @Override
            public void close() {
                closed.set(true);
            }
        };

        ReportGenerator.createReport(List.of(new Color("red")), Color.class).writeTo(out);

        assertThat(closed).isFalse();
        try (XSSFWorkbook workbook = new XSSFWorkbook(new ByteArrayInputStream(out.toByteArray()))) {
            assertThat(text(workbook.getSheet("Colors"), "A2")).isEqualTo("red");
        }
    }
}
