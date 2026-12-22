package com.wesleyhome.poi.api;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.util.CellRangeAddress;

import java.util.function.*;
import java.util.stream.Stream;
import java.util.stream.StreamSupport;

public interface CellStyler extends Styleable<CellStyler> {

    /**
     * Saves the styling so far as a style with this name, instead of any earlier one. Styling after this adds to a copy,
     * so that another {@code as} saves a style that builds on this one.
     */
    CellStyler as(String cellStyleName);

    CellStyler usingStyle(String cellStyle);

    void applyCellStyle(CellRangeAddress cellRangeAddress, Sheet sheet, String cellStyleName);

    void applyCellStyle(Cell cell, String cellStyleName);

    default CellStyler applyIf(Predicate<CellStyler> filter, Consumer<CellStyler> consumer) {
        if(filter.test(this)){
            consumer.accept(this);
        }
        return this;
    }

    default CellStyler applyIf(boolean filter, Function<CellStyler, CellStyler> function) {
        if(filter) {
            return function.apply(this);
        }
        return this;
    }

    /** Returns a styler without any styling, to define another style with. */
    CellStyler reset();

    CellStyleSpec getCellStyle();

    /** Returns the combination of both styles, in which the other one wins. It has no name until it is given one. */
    CellStyler mergeWith(CellStyler that);

    CellStyler usingStyles(Iterable<String> styles);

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
