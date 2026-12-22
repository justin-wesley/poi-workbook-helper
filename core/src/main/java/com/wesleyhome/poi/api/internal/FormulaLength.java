package com.wesleyhome.poi.api.internal;

import java.util.Optional;

/** The limit for a formula as it is in the file. Excel does not open a file with a longer one, which POI writes anyway. */
public final class FormulaLength {
    private static final int MAX_LENGTH = 8192;

    private FormulaLength() {
    }

    /** Says that a formula without references to tables is too long, as the end of a sentence about it. */
    public static Optional<String> problemOf(String formula) {
        return problemOf(formula, "");
    }

    static Optional<String> problemOf(TableFormula formula) {
        return problemOf(formula.written(), " with its references to tables in the long form of the file");
    }

    private static Optional<String> problemOf(String written, String form) {
        return written.length() <= MAX_LENGTH ? Optional.empty()
            : Optional.of(String.format("has %d characters%s, but Excel can read only %d", written.length(), form, MAX_LENGTH));
    }
}
