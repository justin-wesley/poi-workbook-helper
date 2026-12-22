package com.wesleyhome.poi.api;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.util.CellRangeAddress;

import java.util.function.*;
import java.util.stream.Stream;
import java.util.stream.StreamSupport;

/**
 * Defines named styles, which cells use with {@link CellGenerator#usingStyle(String)}. Get one from
 * {@link WorkbookGenerator#generateStyles} or {@code cellStyler()}.
 *
 * <pre>{@code styles.withBoldFont().withFontSize(16).as("title");}</pre>
 */
public interface CellStyler extends Styleable<CellStyler> {

    /**
     * Saves the styling so far as a style with this name, instead of any earlier one. Styling after this adds to a copy,
     * so that another {@code as} saves a style that builds on this one.
     */
    CellStyler as(String cellStyleName);

    /**
     * Returns a styler that starts from a named style, which itself stays as it is.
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

    /** Returns a styler without any styling, to define another style with that has nothing from the last one. */
    CellStyler reset();

    /** Returns the styling so far. */
    CellStyleSpec getCellStyle();

    /** Returns the combination of both styles, in which the other one wins. */
    CellStyler mergeWith(CellStyler that);

    /** Like {@link #usingStyle(String)} with several styles on top of each other, where the last one counts most. */
    CellStyler usingStyles(Iterable<String> styles);

    /** Like {@link #usingStyles(Iterable)}. */
    default CellStyler usingStyles(String firstStyle, String... otherStyles) {
        return usingStyles(Stream.concat(Stream.of(firstStyle), Stream.of(otherStyles)).toList());
    }

    /** Calls the function for each value, after a {@link #reset()}. */
    default <T> CellStyler applyEach(T[] values, BiConsumer<CellStyler, T> biConsumer) {
        Stream.of(values)
            .forEach(v-> biConsumer.accept(this.reset(), v));
        return this;
    }

    /** Calls the function for each value, after a {@link #reset()}. */
    default <T> CellStyler applyEach(Iterable<T> values, BiConsumer<CellStyler, T> biConsumer) {
        StreamSupport.stream(values.spliterator(), false)
            .forEach(v-> biConsumer.accept(this.reset(), v));
        return this;
    }
}
