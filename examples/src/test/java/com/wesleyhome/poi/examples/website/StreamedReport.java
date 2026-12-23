package com.wesleyhome.poi.examples.website;

import com.wesleyhome.poi.api.report.ReportGenerator;

import java.io.IOException;
import java.nio.file.Path;
import java.time.LocalDate;
import java.util.stream.Stream;

final class StreamedReport {
    record Order(String product, LocalDate ordered, int quantity, double price) {
    }

    interface Repository {
        Stream<Order> streamAll();
    }

    static void writeTo(Path file, Repository repository) throws IOException {
        // website:start
        ReportGenerator
            .createStreamedReportFrom(repository::streamAll, Order.class)
            .writeTo(file);
        // website:end
    }
}
