package com.wesleyhome.poi.api;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.util.CellRangeAddress;

import java.util.Arrays;
import java.util.List;
import java.util.function.*;
import java.util.stream.Stream;

/**
 * Defines named styles, which cells use with {@link CellGenerator#usingStyle(String)}. Get one from
 * {@link WorkbookGenerator#generateStyles} or {@code cellStyler()}.
 *
 * <pre>{@code styles.withBoldFont().withFontSize(16).as("title");}</pre>
 *
 * <p>Every method that styles changes this styler and returns it. Only {@code usingStyle} and {@code usingStyles} return
 * a new one. To define several styles that build on the same one, start each of them with {@code usingStyle}.
 */
public interface CellStyler extends Styleable<CellStyler> {

    /**
     * Saves the styling so far as a style with this name, instead of any earlier one. The styler goes on from there, so
     * that another {@code as} saves a style that builds on this one, which stays as it was saved.
     */
    CellStyler as(String cellStyleName);

    /**
     * Returns a new styler that starts from a named style. Neither this styler nor the named style changes.
     *
     * @throws IllegalArgumentException if there is no such style
     */
    CellStyler usingStyle(String cellStyle);

    /**
     * Gives a named style to a range on any POI sheet, usually one of merged cells. The borders go around the range, and
     * everything else goes to its first cell.
     */
    void applyCellStyle(CellRangeAddress cellRangeAddress, Sheet sheet, String cellStyleName);

    /** Gives a named style to a cell of any POI workbook, instead of the style that it had. */
    void applyCellStyle(Cell cell, String cellStyleName);

    /** Calls the consumer with this styler if the condition holds for it, and goes on with this styler in any case. */
    default CellStyler applyIf(Predicate<CellStyler> filter, Consumer<CellStyler> consumer) {
        if(filter.test(this)){
            consumer.accept(this);
        }
        return this;
    }

    /** Goes on with what the function returns if the condition holds, and otherwise with this styler. */
    default CellStyler applyIf(boolean filter, Function<CellStyler, CellStyler> function) {
        if(filter) {
            return function.apply(this);
        }
        return this;
    }

    /** Removes all styling from this styler, to define another style that has nothing from the last one. */
    CellStyler reset();

    /** Adds the styling of the other styler on top of this one. */
    CellStyler mergeWith(CellStyler that);

    /** Like {@link #usingStyle(String)} with several styles on top of each other, where the last one counts most. */
    CellStyler usingStyles(Iterable<String> styles);

    /** Like {@link #usingStyles(Iterable)}. */
    default CellStyler usingStyles(String firstStyle, String... otherStyles) {
        return usingStyles(Stream.concat(Stream.of(firstStyle), Stream.of(otherStyles)).toList());
    }

    /** Calls the function for each value, each time with a new styler without any styling. */
    default <T> CellStyler applyEach(T[] values, BiConsumer<CellStyler, T> biConsumer) {
        return applyEach(Arrays.asList(values), biConsumer);
    }

    /** Calls the function for each value, each time with a new styler without any styling. */
    default <T> CellStyler applyEach(Iterable<T> values, BiConsumer<CellStyler, T> biConsumer) {
        values.forEach(value -> biConsumer.accept(usingStyles(List.of()), value));
        return this;
    }
}
