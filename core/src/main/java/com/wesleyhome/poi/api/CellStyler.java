package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.internal.ExtendedCellStyle;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;

import java.util.function.*;
import java.util.stream.Stream;
import java.util.stream.StreamSupport;

public interface CellStyler {
    ExtendedCellStyle DEFAULT_STYLE = ExtendedCellStyle.builder().immutable(true).build();

    String name();

    CellStyler withHorizontalAlignment(HorizontalAlignment horizontalAlignment);

    CellStyler withDateTimeFormat();

    CellStyler withDateFormat();

    CellStyler withIntegerFormat();

    CellStyler withCurrencyFormat();

    CellStyler withNumericFormat();

    CellStyler withZipCodeFormat();

    CellStyler withAccountingFormat();

    CellStyler withFractionFormat();

    CellStyler withScientificFormat();

    CellStyler withBackgroundColor(IndexedColors color);

    CellStyler withFontColor(IndexedColors color);

    CellStyler withFontSize(int fontSize);

    CellStyler withBoldFont();

    CellStyler notBold();

    CellStyler withItalicFont();

    CellStyler withNoBackgroundColor();

    CellStyler withAllBorders(BorderStyle borderStyle, IndexedColors color);

    CellStyler withTopBorder(BorderStyle borderStyle, IndexedColors color);

    CellStyler withBottomBorder(BorderStyle borderStyle, IndexedColors color);

    CellStyler withLeftBorder(BorderStyle borderStyle, IndexedColors color);

    CellStyler withRightBorder(BorderStyle borderStyle, IndexedColors color);

    CellStyler withWrappedText();

    CellStyler withoutWrappedText();

    /**
     * Saves the styling so far as a named style. A style that continues from a named one gets both names: "b" after
     * "a" is saved as "b_a". The styler of a cell saves the whole look of the cell, under exactly the given name.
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

    /**
     * Returns a styler without any styling, to define another style with. On the styler of a cell this removes the
     * styling that was set on the cell itself, but not its named styles, and goes on with the same cell.
     */
    CellStyler reset();

    CellStyler immutable();

    ExtendedCellStyle getCellStyle();

//    CellStyler usingStyles(String firstStyle, String... otherStyles);

    /** Returns the combination of both styles, in which the other one wins. It has no name until it is given one. */
    CellStyler mergeWith(CellStyler that);

    CellStyler usingStyles(Iterable<String> styles);

    /** Calls the function for each value, after a {@link #reset()}. On the styler of a cell the last value stays. */
    default <T> CellStyler applyEach(T[] values, BiConsumer<CellStyler, T> biConsumer) {
        Stream.of(values)
            .forEach(v-> biConsumer.accept(this.reset(), v));
        return this;
    }

    /** Calls the function for each value, after a {@link #reset()}. On the styler of a cell the last value stays. */
    default <T> CellStyler applyEach(Iterable<T> values, BiConsumer<CellStyler, T> biConsumer) {
        StreamSupport.stream(values.spliterator(), false)
            .forEach(v-> biConsumer.accept(this.reset(), v));
        return this;
    }

    CellStyler withUnderline();
}
