package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.Validation;
import org.apache.poi.hssf.record.DVRecord;
import org.apache.poi.hssf.usermodel.HSSFSheet;
import org.apache.poi.ss.formula.ptg.Ptg;
import org.apache.poi.ss.usermodel.DataValidation;
import org.apache.poi.ss.usermodel.DataValidation.ErrorStyle;
import org.apache.poi.ss.usermodel.DataValidationConstraint;
import org.apache.poi.ss.usermodel.DataValidationConstraint.OperatorType;
import org.apache.poi.ss.usermodel.DataValidationConstraint.ValidationType;
import org.apache.poi.ss.usermodel.DataValidationHelper;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellRangeAddressList;

import java.math.BigDecimal;
import java.time.LocalDate;
import java.util.List;
import java.util.Objects;
import java.util.function.Function;

/**
 * A rule for the values of cells, and what Excel says about it.
 *
 * @param error  null for the message of Excel
 * @param prompt null for none
 */
public record DefaultValidation(Rule rule, Message error, boolean warning, Message prompt, boolean blanksAllowed) implements Validation {
    private static final int MAX_LIST_LENGTH = 255;
    private static final int MAX_TITLE_LENGTH = 32;
    private static final int MAX_MESSAGE_LENGTH = 255;
    /** Excel makes a smaller number 0, or does not open the file. */
    private static final BigDecimal MIN_NUMBER = new BigDecimal("2.2251E-308");
    private static final BigDecimal MAX_NUMBER = new BigDecimal("9.99999999999999E307");
    private static final LocalDate FIRST_DATE = LocalDate.of(1900, 1, 1);
    private static final LocalDate LAST_DATE = LocalDate.of(9999, 12, 31);

    private DefaultValidation(Rule rule) {
        this(rule, null, false, null, true);
    }

    /** Turns itself into what POI writes. */
    interface Rule {
        DataValidationConstraint in(Sheet sheet, CellRangeAddress range);
    }

    record Message(String title, String text) {
        static final Message NONE = new Message("", "");

        static Message of(String title, String text) {
            Objects.requireNonNull(text, "message");
            checkLength("title", title == null ? "" : title, MAX_TITLE_LENGTH);
            checkLength("message", text, MAX_MESSAGE_LENGTH);
            return new Message(title == null ? "" : title, text);
        }

        private static void checkLength(String what, String text, int max) {
            int length = lengthInFile(text);
            if (length > max) {
                throw new IllegalArgumentException(String.format("The %s of a validation can have up to %d characters, not %d: '%s'", what, max, length, text));
            }
        }
    }

    private record Texts(List<String> texts) implements Rule {
        @Override
        public DataValidationConstraint in(Sheet sheet, CellRangeAddress range) {
            DataValidationHelper helper = sheet.getDataValidationHelper();
            return sheet instanceof HSSFSheet ? helper.createExplicitListConstraint(texts.toArray(String[]::new))
                // POI does not double quotes, and Excel cannot open the file then.
                : helper.createFormulaListConstraint('"' + EscapedText.escape(joined(texts)) + '"');
        }
    }

    /** Only for an .xlsx file as a rule. */
    private record Formula(String formula, boolean list) implements Rule {
        @Override
        public DataValidationConstraint in(Sheet sheet, CellRangeAddress range) {
            DataValidationHelper helper = sheet.getDataValidationHelper();
            String written = new ValidationFormula(formula, sheet, range).toWrite();
            return list ? helper.createFormulaListConstraint(written) : helper.createCustomConstraint(written);
        }
    }

    private enum Kind {
        WHOLE_NUMBER, DECIMAL, DATE, TEXT_LENGTH
    }

    /** @param second null unless the operator needs two limits */
    private record Limits(Kind kind, int operator, String first, String second) implements Rule {
        @Override
        public DataValidationConstraint in(Sheet sheet, CellRangeAddress range) {
            DataValidationHelper helper = sheet.getDataValidationHelper();
            return switch (kind) {
                case WHOLE_NUMBER -> helper.createIntegerConstraint(operator, first, second);
                case DECIMAL -> helper.createDecimalConstraint(operator, first, second);
                case TEXT_LENGTH -> helper.createTextLengthConstraint(operator, first, second);
                // As a formula, because POI takes a plain number for an .xlsx file only.
                case DATE -> helper.createDateConstraint(operator, "=" + first, second == null ? null : "=" + second, null);
            };
        }
    }

    /** @param toText checks a limit and returns it as it is in the file */
    private record DefaultComparison<V>(Kind kind, Function<V, BigDecimal> toNumber) implements Comparison<V> {

        private Validation with(int operator, V value) {
            return new DefaultValidation(new Limits(kind, operator, number(value).toString(), null));
        }

        private Validation with(int operator, V min, V max) {
            BigDecimal first = number(min);
            BigDecimal second = number(max);
            if (first.compareTo(second) > 0) {
                throw new IllegalArgumentException(String.format("The lower limit %s is greater than the upper one, %s", min, max));
            }
            return new DefaultValidation(new Limits(kind, operator, first.toString(), second.toString()));
        }

        private BigDecimal number(V value) {
            return toNumber.apply(Objects.requireNonNull(value, "limit"));
        }

        @Override
        public Validation between(V min, V max) {
            return with(OperatorType.BETWEEN, min, max);
        }

        @Override
        public Validation notBetween(V min, V max) {
            return with(OperatorType.NOT_BETWEEN, min, max);
        }

        @Override
        public Validation equalTo(V value) {
            return with(OperatorType.EQUAL, value);
        }

        @Override
        public Validation notEqualTo(V value) {
            return with(OperatorType.NOT_EQUAL, value);
        }

        @Override
        public Validation greaterThan(V value) {
            return with(OperatorType.GREATER_THAN, value);
        }

        @Override
        public Validation lessThan(V value) {
            return with(OperatorType.LESS_THAN, value);
        }

        @Override
        public Validation atLeast(V value) {
            return with(OperatorType.GREATER_OR_EQUAL, value);
        }

        @Override
        public Validation atMost(V value) {
            return with(OperatorType.LESS_OR_EQUAL, value);
        }
    }

    public static Validation list(List<String> texts) {
        if (texts.isEmpty()) {
            throw new IllegalArgumentException("A list needs at least one text");
        }
        for (String text : texts) {
            if (Objects.requireNonNull(text, "text").isEmpty()) {
                throw new IllegalArgumentException("A list cannot have an empty text. Blank cells are allowed without it");
            }
            if (text.contains(",")) {
                throw new IllegalArgumentException(String.format("Excel would make two texts of '%s' in a list, because of the comma. Write the texts to cells and use listFrom", text));
            }
        }
        int length = lengthInFile(joined(texts));
        if (length > MAX_LIST_LENGTH) {
            throw new IllegalArgumentException(String.format("A list can have up to %d characters with its commas, not %d. Write the texts to cells and use listFrom",
                MAX_LIST_LENGTH, length));
        }
        return new DefaultValidation(new Texts(List.copyOf(texts)));
    }

    private static String joined(List<String> texts) {
        return String.join(",", texts).replace("\"", "\"\"");
    }

    /** That of an .xlsx file, which can be longer than the text. POI takes no more characters than Excel does without codes. */
    private static int lengthInFile(String text) {
        return EscapedText.escape(text).length();
    }

    public static Validation listFrom(String formula) {
        String withoutEqualsSign = withoutEqualsSign(formula);
        int length = lengthInFile(withoutEqualsSign);
        if (length > MAX_LIST_LENGTH) {
            throw new IllegalArgumentException(String.format("The formula of a list can have up to %d characters, not %d: '%s'",
                MAX_LIST_LENGTH, length, LinkAddressRules.abbreviate(formula)));
        }
        return new DefaultValidation(new Formula(withoutEqualsSign, true));
    }

    public static Validation formula(String formula) {
        return new DefaultValidation(new Formula(withoutEqualsSign(formula), false));
    }

    private static String withoutEqualsSign(String formula) {
        String result = Objects.requireNonNull(formula, "formula").strip().replaceFirst("^=", "");
        if (result.isBlank()) {
            throw new IllegalArgumentException("A validation needs a formula that is not empty");
        }
        return result;
    }

    public static Comparison<Number> wholeNumber() {
        return new DefaultComparison<>(Kind.WHOLE_NUMBER, value -> {
            BigDecimal number = toDecimal(value);
            if (number.stripTrailingZeros().scale() > 0) {
                throw new IllegalArgumentException(value + " is not a whole number");
            }
            return number;
        });
    }

    public static Comparison<Number> decimal() {
        return new DefaultComparison<>(Kind.DECIMAL, DefaultValidation::toDecimal);
    }

    public static Comparison<LocalDate> date() {
        return new DefaultComparison<>(Kind.DATE, date -> {
            if (date.isBefore(FIRST_DATE) || date.isAfter(LAST_DATE)) {
                throw new IllegalArgumentException(String.format("Excel has only dates from %s to %s, not %s", FIRST_DATE, LAST_DATE, date));
            }
            return BigDecimal.valueOf((long) DateUtil.getExcelDate(date));
        });
    }

    public static Comparison<Integer> textLength() {
        return new DefaultComparison<>(Kind.TEXT_LENGTH, length -> {
            if (length < 0) {
                throw new IllegalArgumentException("A text cannot have " + length + " characters");
            }
            return BigDecimal.valueOf(length);
        });
    }

    private static BigDecimal toDecimal(Number value) {
        try {
            BigDecimal number = new BigDecimal(value.toString());
            if (number.signum() == 0) {
                // Excel does not open a file with 0E-400.
                return BigDecimal.ZERO;
            }
            if (number.abs().compareTo(MIN_NUMBER) >= 0 && number.abs().compareTo(MAX_NUMBER) <= 0) {
                return number;
            }
        } catch (NumberFormatException e) {
            // NaN and infinity, which the message below shows.
        }
        throw new IllegalArgumentException("Excel cannot compare with the number " + value);
    }

    @Override
    public Validation withError(String title, String message) {
        return new DefaultValidation(rule, Message.of(title, message), warning, prompt, blanksAllowed);
    }

    @Override
    public Validation asWarning() {
        return new DefaultValidation(rule, error, true, prompt, blanksAllowed);
    }

    @Override
    public Validation withPrompt(String title, String message) {
        return new DefaultValidation(rule, error, warning, Message.of(title, message), blanksAllowed);
    }

    @Override
    public Validation refusingBlanks() {
        return new DefaultValidation(rule, error, warning, prompt, false);
    }

    void applyTo(Sheet sheet, CellRangeAddress range) {
        CellRangeAddressList cells = new CellRangeAddressList(range.getFirstRow(), range.getLastRow(), range.getFirstColumn(), range.getLastColumn());
        if (sheet instanceof HSSFSheet oldSheet && rule instanceof Formula formula) {
            oldSheet.getSheet().getOrCreateDataValidityTable().addDataValidation(
                toOldRecord(formula.list(), new ValidationFormula(formula.formula(), sheet, range).toWriteInOldFormat(formula.list()), cells));
            return;
        }
        DataValidation validation = sheet.getDataValidationHelper().createValidation(rule.in(sheet, range), cells);
        validation.setShowErrorBox(true);
        validation.setErrorStyle(warning ? ErrorStyle.WARNING : ErrorStyle.STOP);
        validation.setEmptyCellAllowed(blanksAllowed);
        if (error != null) {
            validation.createErrorBox(EscapedText.in(sheet.getWorkbook(), error.title()), EscapedText.in(sheet.getWorkbook(), error.text()));
        }
        validation.setShowPromptBox(prompt != null);
        if (prompt != null) {
            validation.createPromptBox(EscapedText.in(sheet.getWorkbook(), prompt.title()), EscapedText.in(sheet.getWorkbook(), prompt.text()));
        }
        sheet.addValidationData(validation);
    }

    private DVRecord toOldRecord(boolean list, Ptg[] formula, CellRangeAddressList cells) {
        Message shownError = Objects.requireNonNullElse(error, Message.NONE);
        Message shownPrompt = Objects.requireNonNullElse(prompt, Message.NONE);
        return new DVRecord(list ? ValidationType.LIST : ValidationType.FORMULA, OperatorType.IGNORED, warning ? ErrorStyle.WARNING : ErrorStyle.STOP,
            blanksAllowed, false, false, prompt != null, shownPrompt.title(), shownPrompt.text(), true, shownError.title(), shownError.text(),
            formula, Ptg.EMPTY_PTG_ARRAY, cells);
    }
}
