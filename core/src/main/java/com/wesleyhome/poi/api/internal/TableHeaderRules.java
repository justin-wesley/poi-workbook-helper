package com.wesleyhome.poi.api.internal;

import java.text.Normalizer;
import java.util.Locale;
import java.util.Optional;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/** What Excel demands of the headers of a table. It does not open a file with a table that breaks one of these rules. */
public final class TableHeaderRules {
    private static final int MAX_LENGTH = 255;
    /** Found by trying, because it is not documented. A cell could hold twice as much. */
    private static final int MAX_LABEL_LENGTH = 16_381;
    private static final String REFUSED = "has a character that Excel does not allow";
    /** A surrogate matches only without its other half, because the pattern looks at whole characters. */
    private static final Pattern REFUSED_CHARACTER = Pattern.compile("[\\x00-\\x1F\\uD800-\\uDFFF\\uFFFE\\uFFFF&&[^\\t\\n\\r]]");
    /** How the file format writes characters that XML does not allow, which it reads back in any text. */
    private static final Pattern ESCAPED_CHARACTER = Pattern.compile("_x([0-9A-Fa-f]{4})_");
    /**
     * Excel ignores these when it compares names: the soft hyphen, joiners, marks of the writing direction and some newer
     * currency signs, such as those of the ruble and of Bitcoin. The list cannot be complete, because Excel ignores every
     * character that its tables do not know, such as the thousands that Unicode has not assigned.
     */
    private static final Pattern INVISIBLE_CHARACTER = Pattern.compile(
        "[\\u00AD\\u034F\\u0604\\u0605\\u061C\\u0640\\u08E2\\u180B-\\u180D\\u180F\\u200C-\\u200F\\u202A-\\u202E\\u2060-\\u206F"
        + "\\u20B6-\\u20B8\\u20BB-\\u20C1\\uFE00-\\uFE0F\\uFEFF\\uFFF0-\\uFFFD]");

    private TableHeaderRules() {
    }

    /** Says what is wrong with the label of a totals row, as the end of a sentence about it. */
    public static Optional<String> problemOfLabel(String label) {
        if (label.length() > MAX_LABEL_LENGTH) {
            return Optional.of(tooLong(MAX_LABEL_LENGTH));
        }
        return REFUSED_CHARACTER.matcher(label).find() ? Optional.of(REFUSED) : Optional.empty();
    }

    private static String tooLong(int maxLength) {
        return "has more than " + maxLength + " characters";
    }

    /** Says what is wrong with the header on its own, as the end of a sentence about it. */
    public static Optional<String> problemOf(String header) {
        if (header.length() > MAX_LENGTH) {
            return Optional.of(tooLong(MAX_LENGTH));
        }
        String text = decode(header);
        if (REFUSED_CHARACTER.matcher(header).find() || REFUSED_CHARACTER.matcher(text).find()) {
            return Optional.of(REFUSED);
        }
        // POI decodes the header to name the table's column, and Excel decodes that name again, so it differs from the cell.
        if (ESCAPED_CHARACTER.matcher(text).find()) {
            return Optional.of("has an escaped escape sequence, which Excel does not allow");
        }
        return Optional.empty();
    }

    static String decode(String header) {
        return ESCAPED_CHARACTER.matcher(header)
            .replaceAll(escaped -> Matcher.quoteReplacement(String.valueOf((char) Integer.parseInt(escaped.group(1), 16))));
    }

    /**
     * Equal for headers that Excel takes for the same, such as "Straße" and "STRASSE". A few that Excel can tell
     * apart are equal as well, such as the micro sign and the Greek letter mu.
     */
    public static String toComparable(String header) {
        String text = INVISIBLE_CHARACTER.matcher(decode(header)).replaceAll("");
        // To lower case first, because the capital ẞ has no other upper case.
        return Normalizer.normalize(text, Normalizer.Form.NFC).toLowerCase(Locale.ROOT).toUpperCase(Locale.ROOT);
    }
}
