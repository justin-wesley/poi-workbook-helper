package com.wesleyhome.poi.api.report;

import org.apache.poi.ss.util.NumberToTextConverter;

import java.math.BigDecimal;

/** The text of a value where a report writes text: in text columns, link texts and addresses. */
final class ValueText {

    private ValueText() {
    }

    static String of(Object value) {
        if (value instanceof BigDecimal) {
            return ((BigDecimal) value).toPlainString();
        }
        if ((value instanceof Double || value instanceof Float) && Double.isFinite(((Number) value).doubleValue())) {
            // As Excel shows the number, so 1.0E7 becomes 10000000. The string keeps a float from gaining digits.
            return NumberToTextConverter.toText(Double.parseDouble(value.toString()));
        }
        return value == null ? "" : value.toString();
    }
}
