package com.wesleyhome.poi.examples;

// readme:start
import com.wesleyhome.poi.api.SheetGenerator;
import com.wesleyhome.poi.api.WorkbookGenerator;
import com.wesleyhome.poi.api.WorkbookType;

import java.io.IOException;
import java.nio.file.Path;

public class StreamedRowsQuickStart {
    record Order(String name, double amount) {
    }

    static void write(Iterable<Order> orders, Path file) throws IOException {
        SheetGenerator sheet = WorkbookGenerator.createSheet(WorkbookType.EXCEL_STREAM, "Orders");
        sheet.nextRow().nextCell().havingValue("Name").nextCell().havingValue("Amount");
        sheet.autosize()
            .streamRows(orders, (row, order) -> row
                .nextCell().havingValue(order.name())
                .nextCell().withCurrencyFormat().havingValue(order.amount()));
        sheet.writeTo(file);
    }
}
// readme:end
