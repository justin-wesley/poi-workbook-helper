package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.report.ReportGenerator;
import com.wesleyhome.poi.api.report.annotations.CalculatedColumn;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import org.junit.jupiter.api.Tag;
import org.junit.jupiter.api.io.TempDir;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.ValueSource;

import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.time.LocalDate;
import java.util.stream.IntStream;

import static org.assertj.core.api.Assertions.assertThat;

class StreamedRowsMemoryTest {
    private static final int ROWS = 100_000;

    /** Runs in a program of its own, whose heap has about a third of the room that the generators of so many cells need. */
    static final class ManyRows {
        public static void main(String[] args) throws IOException {
            SheetGenerator sheet = WorkbookGenerator.createSheet(WorkbookType.EXCEL_STREAM, "Data").autosize();
            sheet.streamRowsFrom(() -> IntStream.range(0, ROWS).boxed(), (row, i) ->
                row.generateCells(IntStream.range(0, 10).mapToObj(column -> "Text " + i + " " + column).toList(), CellGenerator::havingValue));
            sheet.writeTo(Path.of(args[0]));
        }
    }

    /** The same number of cells in a table, with numbers, a calculated column and totals. */
    static final class ManyTableRows {
        public static void main(String[] args) throws IOException {
            SheetGenerator sheet = WorkbookGenerator.createSheet(WorkbookType.EXCEL_STREAM, "Data").autosize();
            sheet.startTable().generateCells(IntStream.range(0, 10).mapToObj(column -> "Column " + column).toList(), CellGenerator::havingValue);
            sheet.streamRowsFrom(() -> IntStream.range(0, ROWS).boxed(), (row, i) -> row
                .generateCells(IntStream.range(0, 5).mapToObj(column -> "Text " + i + " " + column).toList(), CellGenerator::havingValue)
                .generateCells(IntStream.range(0, 4).mapToObj(column -> i + column).toList(), CellGenerator::havingValue)
                .nextCell().withFormula("[@[Column 5]]*2"));
            sheet.endTable(new DefaultTableConfiguration(TableStyle.TABLE_STYLE_MEDIUM_2).withName("Items").withTotals(TableTotals.labeled("Total")
                .with("Column 5", TotalsRowFunction.SUM).with("Column 6", TotalsRowFunction.STD_DEV).with("Column 9", TotalsRowFunction.SUM)));
            sheet.writeTo(Path.of(args[0]));
        }
    }

    /** The same number of cells in a report. */
    static final class ManyRecords {
        @Report(sheetName = "Many")
        @CalculatedColumn(header = "Double", formula = "[@A]*2", totalFunction = TotalsRowFunction.SUM)
        record Many(@ReportColumn String text1, @ReportColumn String text2, @ReportColumn String text3, @ReportColumn String text4,
                    @ReportColumn String text5, @ReportColumn(totalFunction = TotalsRowFunction.AVERAGE) int a, @ReportColumn int b,
                    @ReportColumn double c, @ReportColumn LocalDate date) {
        }

        public static void main(String[] args) throws IOException {
            ReportGenerator.createStreamedReportFrom(() -> IntStream.range(0, ROWS).mapToObj(i -> new Many("Text " + i, "Text " + i, "Other " + i,
                "Other " + i, "Last " + i, i, i, i / 4.0, LocalDate.of(2026, 1, 1).plusDays(i % 1000))), Many.class).writeTo(Path.of(args[0]));
        }
    }

    @ParameterizedTest
    @ValueSource(classes = {ManyRows.class, ManyTableRows.class, ManyRecords.class})
    // Mutation tests would start the program many times.
    @Tag("slow")
    void doesNotGrowWithTheNumberOfRows(Class<?> manyRows, @TempDir Path directory) throws IOException, InterruptedException {
        Path file = directory.resolve("many-rows.xlsx");
        Path output = directory.resolve("output.txt");
        ProcessBuilder program = new ProcessBuilder(Path.of(System.getProperty("java.home"), "bin", "java").toString(),
            "-Xmx64m", "-Djava.awt.headless=true", "-Djava.io.tmpdir=" + directory, manyRows.getName(), file.toString())
            .redirectErrorStream(true).redirectOutput(output.toFile());
        program.environment().put("CLASSPATH", System.getProperty("java.class.path"));

        int exitCode = program.start().waitFor();

        assertThat(exitCode).as(() -> readString(output)).isZero();
        assertThat(file).isNotEmptyFile();
    }

    private static String readString(Path file) {
        try {
            return Files.readString(file);
        } catch (IOException e) {
            return e.toString();
        }
    }
}
