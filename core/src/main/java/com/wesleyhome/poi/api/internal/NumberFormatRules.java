package com.wesleyhome.poi.api.internal;

import java.util.List;
import java.util.Objects;
import java.util.Optional;
import java.util.regex.Pattern;

/**
 * What Excel demands of a number format. It does not open an {@code .xlsx} file with another one, and ignores all formats
 * of an {@code .xls} file. Excel has no complete description of its rules, so this finds the common mistakes and leaves
 * out what is not certain.
 */
public final class NumberFormatRules {
    /** Excel cuts off the rest in an .xlsx file, and shows General in an .xls file. */
    private static final int MAX_LENGTH = 255;
    private static final int MAX_PARTS = 4;
    private static final int MAX_TEXT_LENGTH = 125;
    private static final int MAX_FRACTION_OF_SECOND = 3;
    private static final String GENERAL = "General";
    private static final String DATE_LETTERS = "ymdhsegb";
    /** The name of the day, and the half of the day in English and Chinese. */
    private static final List<String> OTHER_DATE_PARTS = List.of("aaa", "AM/PM", "A/P", "\u4E0A\u5348/\u4E0B\u5348");
    /** A color, a condition, a time that can be longer than a day, digits of East Asia, or a currency and language. */
    private static final Pattern IN_BRACKETS = Pattern.compile(
        "\\s*(black|blue|cyan|green|magenta|red|white|yellow|colou?r\\s*0*([1-9]|[1-4]\\d|5[0-6]))\\s*|[<=>].*|h+|m+|s+|dbnum\\d|\\$.*",
        Pattern.CASE_INSENSITIVE | Pattern.DOTALL);
    private static final Pattern REFUSED_CHARACTER = Pattern.compile("[\\x00-\\x08\\x0B\\x0C\\x0E-\\x1F\\uFFFE\\uFFFF]");

    private NumberFormatRules() {
    }

    /** Says what is wrong with the format, as the end of a sentence about it. */
    public static Optional<String> problemOf(String format) {
        return Optional.ofNullable(new Reader(format).problem());
    }

    static void check(String format) {
        problemOf(Objects.requireNonNull(format, "format")).ifPresent(problem -> {
            throw new IllegalArgumentException(String.format("The number format '%s' %s", format, problem));
        });
    }

    /** Goes through a format from left to right. */
    private static final class Reader {
        private final String format;
        private int position;
        private int parts = 1;
        private int textLength;
        private boolean textValueBefore;
        // What the current part has.
        private boolean digits;
        private boolean colon;
        private boolean digitsAfterColon;
        private boolean general;
        private boolean textValue;
        private String dateLetter;
        private boolean otherDatePart;
        /** Whether there is a point or slash before any part of a date, which cannot have one after it then. */
        private boolean separatorBeforeDate;
        /** The number of zeros after the point behind a time, or -1 elsewhere. */
        private int fraction;

        Reader(String format) {
            this.format = format;
        }

        String problem() {
            if (REFUSED_CHARACTER.matcher(format).find()) {
                return "has a character that Excel does not allow";
            }
            if (format.length() > MAX_LENGTH) {
                return String.format("has %d characters, but Excel reads only %d", format.length(), MAX_LENGTH);
            }
            startPart();
            while (position < format.length()) {
                String problem = readNext();
                if (problem != null) {
                    return problem;
                }
            }
            return textLength > MAX_TEXT_LENGTH ? String.format("has %d characters of text, but Excel allows only %d", textLength, MAX_TEXT_LENGTH) : problemOfPart();
        }

        private void startPart() {
            textValueBefore |= textValue;
            digits = false;
            colon = false;
            digitsAfterColon = false;
            general = false;
            textValue = false;
            dateLetter = null;
            otherDatePart = false;
            separatorBeforeDate = false;
            fraction = -1;
        }

        private String readNext() {
            char c = format.charAt(position);
            boolean inFraction = c == '0' && fraction >= 0 && fraction < MAX_FRACTION_OF_SECOND;
            fraction = inFraction ? fraction + 1 : -1;
            if (inFraction) {
                position++;
                return null;
            }
            switch (c) {
                case '"':
                    return readQuotes();
                case '[':
                    return readBrackets();
                case '\\', '_', '*':
                    if (position + 1 == format.length()) {
                        return String.format("ends with %s, which needs a character after it", c);
                    }
                    textLength += c == '\\' ? 1 : 0;
                    position += 2;
                    return null;
                case ';':
                    position++;
                    String problem = problemOfPart();
                    startPart();
                    return ++parts > MAX_PARTS && problem == null ? "has more than four parts, which are for positive and negative numbers, zero and texts" : problem;
                case '0', '#', '?':
                    digits = true;
                    digitsAfterColon |= colon;
                    break;
                case '.':
                    fraction = dateLetter == null ? -1 : 0;
                    readSeparator();
                    break;
                case ':':
                    colon = true;
                    separatorBeforeDate = false;
                    break;
                case '@':
                    textValue = true;
                    break;
                default:
                    return readText(c);
            }
            position++;
            return null;
        }

        private String readQuotes() {
            int end = format.indexOf('"', position + 1);
            if (end < 0) {
                return "has a quote that is not closed";
            }
            textLength += end - position - 1;
            position = end + 1;
            return null;
        }

        private String readBrackets() {
            int end = format.indexOf(']', position);
            if (end < 0) {
                return "has a bracket that is not closed";
            }
            String content = format.substring(position + 1, end);
            if (!IN_BRACKETS.matcher(content).matches()) {
                return String.format("has [%s], which Excel does not know. In brackets it takes colors in English such as [Red], conditions such as [>=100], "
                    + "and [h], [m] or [s]", content);
            }
            if (!content.isEmpty() && "hms".indexOf(Character.toLowerCase(content.charAt(0))) >= 0 && content.chars().distinct().count() == 1) {
                dateLetter = content.substring(0, 1);
            }
            position = end + 1;
            return null;
        }

        private String readText(char c) {
            if (startsWith(GENERAL)) {
                general = true;
                position += GENERAL.length();
                return null;
            }
            Optional<String> datePart = OTHER_DATE_PARTS.stream().filter(this::startsWith).findFirst();
            if (datePart.isPresent()) {
                otherDatePart = true;
                position += datePart.get().length();
            } else if (c == 'E' && digits && (format.startsWith("+", position + 1) || format.startsWith("-", position + 1))) {
                position += 2;
            } else if (c == 'n' || c == 'N' || c == 'E') {
                return String.format("has the letter %s outside of quotes, which Excel does not allow. Put text in quotes, as in 0 \"min\"", c);
            } else if (DATE_LETTERS.indexOf(Character.toLowerCase(c)) < 0) {
                if (c == '/') {
                    readSeparator();
                } else if (c == ',') {
                    separatorBeforeDate = false;
                }
                textLength++;
                position++;
            } else if (separatorBeforeDate && !digits) {
                return String.format("has the letter %s after a point or slash, where it stands for a part of a date or time. "
                    + "Excel takes only English letters for them, as in dd.mm.yyyy", c);
            } else {
                dateLetter = dateLetter == null ? String.valueOf(c) : dateLetter;
                position++;
            }
            return null;
        }

        private void readSeparator() {
            separatorBeforeDate |= dateLetter == null && !otherDatePart;
        }

        private boolean startsWith(String text) {
            return format.regionMatches(true, position, text, 0, text.length());
        }

        private String problemOfPart() {
            if (digits && dateLetter != null) {
                return String.format("has the letter %s next to digits, where it stands for a part of a date or time. Put text in quotes, as in 0 \"kg\"", dateLetter);
            }
            if (digits && general) {
                return "has General next to digits. Use one of them";
            }
            if (textValue && (digits || general || dateLetter != null)) {
                return "has @, which stands for a text, next to digits or a date";
            }
            if (digitsAfterColon) {
                return "has a colon before digits, which is only for times. Put it in quotes, as in 00\":\"00";
            }
            if (textValueBefore) {
                return "has @, which stands for a text, before the last part";
            }
            if (parts == MAX_PARTS && (digits || dateLetter != null)) {
                return "has digits or a date in its fourth part, which is for texts. Use @ there";
            }
            return null;
        }
    }
}
