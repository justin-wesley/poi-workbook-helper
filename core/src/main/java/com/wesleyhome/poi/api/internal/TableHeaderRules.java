package com.wesleyhome.poi.api.internal;

import java.text.Normalizer;
import java.util.Locale;
import java.util.Optional;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/** What Excel demands of the headers of a table. It does not open a file with a table that breaks one of these rules. */
public final class TableHeaderRules {
    private static final int MAX_LENGTH = 255;
    private static final Pattern REFUSED_CHARACTER = Pattern.compile("[\\x00-\\x1F\\uFFFE\\uFFFF&&[^\\t\\n\\r]]");
    /** How the file format writes characters that XML does not allow, which it reads back in any text. */
    private static final Pattern ESCAPED_CHARACTER = Pattern.compile("_x([0-9A-Fa-f]{4})_");
    private static final String SOFT_HYPHEN = "\u00AD";

    private TableHeaderRules() {
    }

    /** Says what is wrong with the header on its own, as the end of a sentence about it. */
    public static Optional<String> problemOf(String header) {
        if (header.length() > MAX_LENGTH) {
            return Optional.of("has more than " + MAX_LENGTH + " characters");
        }
        if (REFUSED_CHARACTER.matcher(header).find()) {
            return Optional.of("has a character that Excel does not allow");
        }
        return Optional.empty();
    }

    /**
     * Equal for headers that Excel takes for the same, such as "Straße" and "STRASSE". A few that Excel can tell
     * apart are equal as well, such as the micro sign and the Greek letter mu.
     */
    public static String toComparable(String header) {
        String text = ESCAPED_CHARACTER.matcher(header)
            .replaceAll(escaped -> Matcher.quoteReplacement(String.valueOf((char) Integer.parseInt(escaped.group(1), 16))))
            .replace(SOFT_HYPHEN, "");
        // To lower case first, because the capital ẞ has no other upper case.
        return Normalizer.normalize(text, Normalizer.Form.NFC).toLowerCase(Locale.ROOT).toUpperCase(Locale.ROOT);
    }
}
