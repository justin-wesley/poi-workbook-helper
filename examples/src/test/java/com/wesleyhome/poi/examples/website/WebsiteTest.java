package com.wesleyhome.poi.examples.website;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.FormulaEvaluator;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFTable;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.text.SimpleDateFormat;
import java.time.LocalDate;
import java.util.ArrayList;
import java.util.List;
import java.util.Locale;
import java.util.stream.Collectors;
import java.util.stream.Stream;

import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.catchThrowable;

/** The website shows the code of this package, and draws what is in website/data/demo.json. */
class WebsiteTest {
    private interface Demo {
        void writeTo(Path file) throws IOException;
    }

    @TempDir
    private Path directory;

    @Test
    void theWebsiteShowsWhatTheCodeCreates() throws IOException {
        Throwable broken = catchThrowable(() -> com.wesleyhome.poi.examples.website.kotlin.BrokenTable.INSTANCE.writeTo(directory.resolve("broken.xlsx")));
        String expected = """
            {
              "plain": %s,
              "calculated": %s,
              "totals": %s,
              "brokenTable": {"exception": %s, "message": %s}
            }
            """.formatted(
            sheet(PlainReport::writeTo, com.wesleyhome.poi.examples.website.kotlin.PlainReport.INSTANCE::writeTo),
            sheet(CalculatedReport::writeTo, com.wesleyhome.poi.examples.website.kotlin.CalculatedReport.INSTANCE::writeTo),
            sheet(TotalsReport::writeTo, com.wesleyhome.poi.examples.website.kotlin.TotalsReport.INSTANCE::writeTo),
            quoted(broken.getClass().getSimpleName()), quoted(broken.getMessage()));
        Path created = Path.of(System.getProperty("website.created"));
        Files.createDirectories(created.getParent());
        Files.writeString(created, expected);

        assertThat(Path.of(System.getProperty("website.demo")))
            .as("If the change is meant, copy %s over it, and look at the website", created)
            .content().isEqualToNormalizingNewlines(expected);
    }

    @Test
    void theStreamedReportHasAllRecords() throws IOException {
        Path file = directory.resolve("streamed.xlsx");
        StreamedReport.writeTo(file, () -> Stream.of("USB cable", "Keyboard").map(product ->
            new StreamedReport.Order(product, LocalDate.of(2026, 1, 5), 3, 12)));

        try (XSSFWorkbook workbook = new XSSFWorkbook(Files.newInputStream(file))) {
            assertThat(workbook.getSheet("Order").getTables()).singleElement()
                .extracting(XSSFTable::getDataRowCount).isEqualTo(2);
        }
    }

    /** The sheet as JSON, which is the same from Java and Kotlin. */
    private String sheet(Demo java, Demo kotlin) throws IOException {
        String fromJava = sheet(java, "java.xlsx");
        assertThat(sheet(kotlin, "kotlin.xlsx")).isEqualTo(fromJava);
        return fromJava;
    }

    private String sheet(Demo demo, String name) throws IOException {
        Path file = directory.resolve(name);
        demo.writeTo(file);
        try (XSSFWorkbook workbook = new XSSFWorkbook(Files.newInputStream(file))) {
            assertThat(workbook).hasSize(1);
            XSSFSheet sheet = workbook.getSheetAt(0);
            assertThat(sheet.getTables()).hasSize(1);
            XSSFTable table = sheet.getTables().get(0);
            assertThat(table.getStyle().isShowRowStripes()).isTrue();
            assertThat(table.getCTTable().isSetAutoFilter()).as("filter buttons").isTrue();
            List<String> merged = sheet.getMergedRegions().stream().map(CellRangeAddress::formatAsString).toList();
            FormulaEvaluator evaluator = workbook.getCreationHelper().createFormulaEvaluator();
            List<String> rows = new ArrayList<>();
            for (int row = 0; row <= table.getEndRowIndex(); row++) {
                List<String> cells = new ArrayList<>();
                for (int column = 0; column <= table.getEndColIndex(); column++) {
                    cells.add(quoted(textOf(sheet.getRow(row) == null ? null : sheet.getRow(row).getCell(column), evaluator)));
                }
                rows.add("      [" + String.join(", ", cells) + "]");
            }
            return """
                {
                    "sheet": %s,
                    "table": %s,
                    "style": %s,
                    "fontSizes": {"title": %d, "cells": %d},
                    "totals": %s,
                    "merged": [%s],
                    "rows": [
                %s
                    ]
                  }""".formatted(quoted(sheet.getSheetName()), quoted(table.getArea().formatAsString()), quoted(table.getStyleName()),
                fontSize(sheet, sheet.getMergedRegion(0).getFirstRow()), fontSize(sheet, table.getStartRowIndex() + 1),
                table.getTotalsRowCount() == 1, merged.stream().map(WebsiteTest::quoted).collect(Collectors.joining(", ")), String.join(",\n", rows));
        }
    }

    private static int fontSize(XSSFSheet sheet, int row) {
        return sheet.getRow(row).getCell(0).getCellStyle().getFont().getFontHeightInPoints();
    }

    private static String textOf(Cell cell, FormulaEvaluator evaluator) {
        if (cell == null) return "";
        DataFormatter formatter = new DataFormatter(Locale.US);
        // Excel shows its built-in date format with the short date of the system, which has four digits for the year.
        formatter.addFormat("m/d/yy", new SimpleDateFormat("M/d/yyyy", Locale.US));
        String text = formatter.formatCellValue(cell, evaluator);
        CellType type = cell.getCellType() == CellType.FORMULA ? evaluator.evaluateFormulaCell(cell) : cell.getCellType();
        // The website aligns them by this.
        assertThat(text.matches("[$\\d].*")).as("%s is a number", text).isEqualTo(type == CellType.NUMERIC);
        return text;
    }

    private static String quoted(String text) {
        assertThat(text).doesNotContain("\"", "\\", "\n");
        return '"' + text + '"';
    }
}
