package com.wesleyhome.poi.examples;

// readme:start
import com.wesleyhome.poi.api.report.AnnotatedReportConfiguration;
import com.wesleyhome.poi.api.report.ColumnType;
import com.wesleyhome.poi.api.report.DefaultReportGenerator;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import org.apache.poi.ss.usermodel.Workbook;

import java.io.IOException;
import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.time.LocalDate;
import java.util.List;

public class OrdersQuickStart {

    @Report(sheetName = "Orders", title = "January orders")
    record Order(
        @ReportColumn int number,
        // ${this} is the value of the column, so this links to https://example.com/search?q=USB%20cable
        @ReportColumn(columnType = ColumnType.URL, urlFormattingText = "https://example.com/search?q=${this}")
        String product,
        @ReportColumn(columnHeader = "Ordered on") LocalDate ordered,
        @ReportColumn(columnType = ColumnType.CURRENCY) double price
    ) {
    }

    public static void main(String[] args) throws IOException {
        write(Path.of("orders.xlsx"));
    }

    static void write(Path file) throws IOException {
        List<Order> orders = List.of(
            new Order(1, "USB cable", LocalDate.of(2026, 1, 5), 12),
            new Order(2, "Keyboard", LocalDate.of(2026, 1, 9), 80),
            new Order(3, "Monitor", LocalDate.of(2026, 1, 12), 249));

        try (Workbook workbook = new DefaultReportGenerator()
                .applyReport(orders, new AnnotatedReportConfiguration<>(Order.class))
                .create();
             OutputStream out = Files.newOutputStream(file)) {
            workbook.write(out);
        }
    }
}
// readme:end
