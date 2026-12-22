package com.wesleyhome.poi.api.report;

import java.util.function.Function;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;

public class DerivedFormatter implements Function<Object, Object> {

    private final ReportColumn reportColumn;

    public DerivedFormatter(ReportColumn reportColumn) {
        this.reportColumn = reportColumn;
    }

    @Override
    public Object apply(Object input) {
        return null;
    }
}
