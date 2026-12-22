package com.wesleyhome.poi.api.outside;

import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;

import java.util.function.Function;

/** A report class that the report package can only read through reflection, as the classes of its users are. */
@Report(sheetName = "Private")
public class PrivateMembers {

    @ReportColumn
    private final String field = "field";

    @ReportColumn(formatter = Quote.class)
    private String getSecret() {
        return "method";
    }

    private static class Quote implements Function<String, String> {
        private Quote() {
        }

        @Override
        public String apply(String value) {
            return "'" + value + "'";
        }
    }
}
