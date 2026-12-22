package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.CellNameHelper;

import java.util.regex.Pattern;

/** What Excel demands of the name of a table. It does not open a file with a table that breaks one of these rules. */
final class TableNameRules {
    private static final int MAX_LENGTH = 255;
    /** Excel takes these for the start of a cell name like R1C1, whatever comes after it. */
    private static final Pattern ROW_AND_COLUMN = Pattern.compile("(?i)[RC]|RC|(R|C|RC)0*[1-9].*");
    private static final Pattern RESERVED = Pattern.compile("(?i)TRUE|FALSE|_xl.*");

    private TableNameRules() {
    }

    /** Refuses what cannot be the name of a table. */
    static void check(String name) {
        if (name.isEmpty() || !isStart(name.charAt(0)) || !name.chars().allMatch(c -> isPart((char) c))) {
            throw invalid(name, "must start with a letter, an underscore or a backslash, and can only contain these, digits and periods");
        }
        if (name.length() > MAX_LENGTH) {
            throw invalid(name, "has more than " + MAX_LENGTH + " characters");
        }
        if (ROW_AND_COLUMN.matcher(name).matches() || isCell(name)) {
            throw invalid(name, "looks like the name of a cell, a row or a column to Excel");
        }
        if (RESERVED.matcher(name).matches()) {
            throw invalid(name, "has a meaning of its own in Excel");
        }
    }

    private static boolean isStart(char c) {
        return Character.isLetter(c) || c == '_' || c == '\\';
    }

    /**
     * Excel allows some more characters without their use in formulas. It does not know the rarest letters and marks, which
     * Unicode got last, and refuses those.
     */
    static boolean isPart(char c) {
        return isStart(c) || c >= '0' && c <= '9' || c == '.' || isMark(c);
    }

    /** An accent or a vowel sign that joins the letter before it. */
    private static boolean isMark(char c) {
        int type = Character.getType(c);
        return type == Character.NON_SPACING_MARK || type == Character.COMBINING_SPACING_MARK;
    }

    private static boolean isCell(String name) {
        try {
            CellNameHelper.parse(name);
            return true;
        } catch (IllegalArgumentException e) {
            return false;
        }
    }

    private static IllegalArgumentException invalid(String name, String problem) {
        return new IllegalArgumentException(String.format("A table cannot have the name '%s', which %s", name, problem));
    }
}
