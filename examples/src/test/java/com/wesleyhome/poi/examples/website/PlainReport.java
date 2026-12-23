package com.wesleyhome.poi.examples.website;

import com.wesleyhome.poi.api.report.ColumnType;
import com.wesleyhome.poi.api.report.ReportGenerator;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;

import java.io.IOException;
import java.nio.file.Path;
import java.time.LocalDate;
import java.util.List;

final class PlainReport {
    // website:start
    @Report(title = "January orders")
    record Order(
        @ReportColumn(columnHeader = "Product")
        String product,
        @ReportColumn(columnHeader = "Ordered")
        LocalDate ordered,
        @ReportColumn(columnHeader = "Quantity")
        int quantity,
        @ReportColumn(columnHeader = "Price",
            columnType = ColumnType.CURRENCY)
        double price
    ) {}
    // website:end

    static void writeTo(Path file) throws IOException {
        List<Order> orders = DemoOrders.of(Order::new);
        // website:start
        ReportGenerator.createReport(orders, Order.class).writeTo(file);
        // website:end
    }
}
