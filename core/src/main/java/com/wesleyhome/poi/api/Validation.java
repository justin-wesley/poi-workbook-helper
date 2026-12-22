package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.internal.DefaultValidation;

import java.time.LocalDate;
import java.util.List;
import java.util.stream.Stream;

/**
 * What a user may enter in cells. Excel checks only what is typed there: a value that this library writes, or that is pasted,
 * can break the rule. Every method returns a new object.
 *
 * <pre>{@code
 * sheet.withValidation("B2:B100", Validation.list("Open", "Closed"));
 * sheet.withValidation("C2:C100", Validation.wholeNumber().between(1, 10)
 *     .withError("Quantity", "Enter a whole number from 1 to 10.")
 *     .refusingBlanks());
 * }</pre>
 *
 * A formula can start with an equals sign, and is written as for the top left cell of the range: for {@code B2:B100},
 * {@code B2} is each cell itself, and {@code $A$2} always the same cell. It can refer to other sheets, added before or
 * after this one. Excel does not allow references to tables here, but {@code INDIRECT("Sales[Region]")} does the same.
 * It does not allow several areas such as {@code (A1,C1)}, ranges that end in a function such as {@code A1:INDEX(...)}, or fixed
 * arrays such as {@code {1,2}} either. A formula with a mistake makes {@code createWorkbook()} fail.
 * <p>
 * {@code LET}, {@code @A1} and, in an {@code .xlsx} file, references to several sheets such as {@code Jan:Mar!A1} are refused as well.
 * {@code IFERROR}, {@code COUNTIFS} and other functions that are newer than {@code .xls} files do not work there, as in cells.
 * <p>
 * This interface is not meant to be implemented elsewhere.
 */
public interface Validation {

    /** Offers these texts in a list, and allows nothing else. See {@link #list(List)}. */
    static Validation list(String first, String... more) {
        return list(Stream.concat(Stream.of(first), Stream.of(more)).toList());
    }

    /**
     * Offers these texts in a list, and allows nothing else. Excel does not keep blanks at the start or the end of
     * a text, and may not accept that text then.
     *
     * @throws IllegalArgumentException if there are none, if one is empty or has a comma, or if they have more than 255 characters
     *                                  together, with a comma between them and with every quote counted twice. {@link #listFrom(String)} can offer such texts.
     */
    static Validation list(List<String> texts) {
        return DefaultValidation.list(texts);
    }

    /**
     * Offers the values of a range in a list, and allows nothing else. This can be a single row or column such as
     * {@code Settings!$A$1:$A$20}, or a formula of up to 255 characters that returns one.
     */
    static Validation listFrom(String formula) {
        return DefaultValidation.listFrom(formula);
    }

    /** Allows whole numbers, compared with others. A limit with a fraction is refused. */
    static Comparison<Number> wholeNumber() {
        return DefaultValidation.wholeNumber();
    }

    /** Allows numbers, compared with others. */
    static Comparison<Number> decimal() {
        return DefaultValidation.decimal();
    }

    /**
     * Allows dates, compared with others from 1900 to 9999. A date with a time is later than the same date without one, so
     * it is not allowed by {@code atMost} that day.
     */
    static Comparison<LocalDate> date() {
        return DefaultValidation.date();
    }

    /** Allows anything with a certain number of characters. */
    static Comparison<Integer> textLength() {
        return DefaultValidation.textLength();
    }

    /** Allows what makes this formula true, such as {@code COUNTIF($A$2:$A$100,A2)=1} for values that differ. */
    static Validation formula(String formula) {
        return DefaultValidation.formula(formula);
    }

    /**
     * The last step to a validation that compares a value.
     *
     * @param <V> the type of the limits
     */
    interface Comparison<V> {

        /** Allows these two and what is between them. */
        Validation between(V min, V max);

        /** Allows what is less than the first or greater than the second. */
        Validation notBetween(V min, V max);

        /** Allows only this value. */
        Validation equalTo(V value);

        /** Allows everything but this value. */
        Validation notEqualTo(V value);

        /** Allows what is greater. */
        Validation greaterThan(V value);

        /** Allows what is less. */
        Validation lessThan(V value);

        /** Allows this value and what is greater. */
        Validation atLeast(V value);

        /** Allows this value and what is less. */
        Validation atMost(V value);
    }

    /**
     * Replaces the message that Excel shows for a value that is not allowed.
     *
     * @param title   at most 32 characters, or null for the one of Excel
     * @param message at most 255 characters
     */
    Validation withError(String title, String message);

    /** Lets the user keep a value that is not allowed, after a question. */
    Validation asWarning();

    /**
     * Shows a message next to the cell while it is selected.
     *
     * @param title   at most 32 characters, or null for none
     * @param message at most 255 characters
     */
    Validation withPrompt(String title, String message);

    /** Does not let the user empty a cell while editing it. Cells that are blank from the start, or are deleted, stay blank. */
    Validation refusingBlanks();
}
