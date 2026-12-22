package com.wesleyhome.poi.examples;

// readme:start
import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.SheetGenerator;
import com.wesleyhome.poi.api.TableStyle;
import com.wesleyhome.poi.api.WorkbookGenerator;
import com.wesleyhome.poi.api.internal.DefaultTableConfiguration;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Workbook;

import java.io.IOException;
import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.time.LocalDate;
import java.util.List;

public class SalesQuickStart {

    record Sale(String region, LocalDate date, double amount) {
    }

    public static void main(String[] args) throws IOException {
        write(Path.of("sales.xlsx"));
    }

    static void write(Path file) throws IOException {
        List<Sale> sales = List.of(
            new Sale("North", LocalDate.of(2026, 1, 5), 1200),
            new Sale("South", LocalDate.of(2026, 1, 9), 950),
            new Sale("West", LocalDate.of(2026, 1, 12), 1475));

        SheetGenerator sheet = WorkbookGenerator.createNewWorkbook()
            .generateStyles(styles -> styles.reset()
                .withBoldFont()
                .withFontSize(16)
                .withFontColor(IndexedColors.DARK_BLUE)
                .as("title"))
            .sheet("Sales");

        sheet.nextCell().havingValue("January sales").usingStyle("title");

        // The table starts two rows below the title, and ends at the last cell that was written.
        sheet.nextRow().nextRow().startTable()
            .generateCells(List.of("Region", "Date", "Amount"), CellGenerator::havingValue);
        for (Sale sale : sales) {
            sheet.nextRow()
                .nextCell().havingValue(sale.region())
                .nextCell().havingValue(sale.date()).withDateFormat()
                .nextCell().havingValue(sale.amount()).withCurrencyFormat();
        }
        sheet.endTable(DefaultTableConfiguration.builder().tableStyle(TableStyle.TABLE_STYLE_MEDIUM_2).build());
        sheet.autosize(0).autosize(1).autosize(2);

        // The result is an ordinary POI workbook.
        try (Workbook workbook = sheet.createWorkbook(); OutputStream out = Files.newOutputStream(file)) {
            workbook.write(out);
        }
    }
}
// readme:end
