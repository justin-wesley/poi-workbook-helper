package com.wesleyhome.poi.examples.website;

import com.wesleyhome.poi.api.SheetGenerator;
import com.wesleyhome.poi.api.WorkbookGenerator;
import com.wesleyhome.poi.api.WorkbookType;
import com.wesleyhome.poi.api.report.ReportGenerator;

import java.io.IOException;
import java.nio.file.Path;
import java.util.stream.IntStream;

/**
 * Writes 500,000 rows of ten texts, either as a streamed report or with normal rows. The numbers on the website are the smallest
 * {@code -Xmx} with which this worked three times in a row, tried in steps of 8 MB for the report and 64 MB for the normal rows.
 * Not a test, because each run takes seconds and the result depends on the JVM.
 */
final class MemoryComparison {
    private static final int ROWS = 500_000;

    record Ten(String a, String b, String c, String d, String e, String f, String g, String h, String i, String j) {
    }

    public static void main(String[] args) throws IOException {
        Path file = Path.of(args[1]);
        if (args[0].equals("streamed")) {
            ReportGenerator.createStreamedReportFrom(() -> IntStream.range(0, ROWS).mapToObj(MemoryComparison::ten), Ten.class).writeTo(file);
        } else {
            SheetGenerator sheet = WorkbookGenerator.createSheet(WorkbookType.EXCEL_STREAM, "Ten");
            for (int row = 0; row < ROWS; row++) {
                int number = row;
                sheet.nextRow().generateCells(IntStream.range(0, 10).boxed().toList(), (cell, column) -> cell.havingValue(text(number, column)));
            }
            sheet.writeTo(file);
        }
    }

    private static Ten ten(int row) {
        return new Ten(text(row, 0), text(row, 1), text(row, 2), text(row, 3), text(row, 4), text(row, 5), text(row, 6), text(row, 7), text(row, 8), text(row, 9));
    }

    private static String text(int row, int column) {
        return "Text " + row + " " + column;
    }
}
