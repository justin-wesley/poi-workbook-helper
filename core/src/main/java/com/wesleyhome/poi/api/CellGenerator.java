package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.creator.WorkbookCreator;
import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.util.CellAddress;
import org.apache.poi.ss.util.CellRangeAddress;

import java.util.Arrays;
import java.util.function.BiFunction;
import java.util.function.Consumer;
import java.util.function.Function;
import java.util.function.Predicate;

public interface CellGenerator extends WorkbookCreator{
    /**
     * Puts a value into the cell, instead of any value or formula that it had. Null leaves the cell blank.
     *
     * <p>Excel has no dates before 1900, so earlier ones are written as text like "1850-01-01". Of the links on a sheet,
     * Excel allows 65,530, and any more are written as plain text.
     */
    CellGenerator havingValue(Object cellValue);

    boolean hasValue();

    CellGenerator sumOfPreviousXRows(int numberOfRows);

    /**
     * Puts a formula into the cell, with or without the equals sign that Excel shows in front of it. If there are
     * arguments, the formula is a template for {@link String#format}.
     */
    CellGenerator withFormula(String formula, Object... args);

    CellGenerator usingStyle(String cellStyle);

    CellGenerator usingStyles(String firstStyle, String... otherStyles);

    CellGenerator usingStyles(Iterable<String> styles);

    CellGenerator withDateFormat();

    CellGenerator withDateTimeFormat();

    CellGenerator withIntegerFormat();

    CellGenerator withCurrencyFormat();

    CellGenerator withNumericStyle();

    CellGenerator withAccountingFormat();

    CellStyler withBackgroundColor(IndexedColors color);

    CellStyler withFontColor(IndexedColors color);

    CellGenerator hide();

    CellStyler isBold();

    CellStyler notBold();

    CellGenerator as(String cellStyleName);

    CellGenerator withNoBackgroundColor();

    CellGenerator cellWidth(float width);

    CellStyler withAllBorders(BorderStyle borderStyle, IndexedColors color);

    CellStyler withTopBorder(BorderStyle borderStyle, IndexedColors color);

    CellStyler withBottomBorder(BorderStyle borderStyle, IndexedColors color);

    CellStyler withLeftBorder(BorderStyle borderStyle, IndexedColors color);

    CellStyler withRightBorder(BorderStyle borderStyle, IndexedColors color);

    CellGenerator mergeWithNextXCells(int numberOfCellsToMerge);

    CellStyler withHorizontalAlignment(HorizontalAlignment horizontalAlignment);

    CellGenerator withWrappedText();

    CellGenerator withoutWrappedText();

    /** Sizes the column of this cell, as {@link SheetGenerator#autosize(int)} does. */
    CellGenerator autosize();

    CellAddress cellAddress();

    default CellGenerator applyIf(Predicate<CellGenerator> filter, Consumer<CellGenerator> consumer) {
        if(filter.test(this)){
            consumer.accept(this);
        }
        return this;
    }

    default CellGenerator applyIf(boolean filter, Function<CellGenerator, CellGenerator> function) {
        if(filter) {
            return function.apply(this);
        }
        return this;
    }

    default CellGenerator generateCell(Function<CellGenerator, CellGenerator> cellGeneratorFunction) {
        return cellGeneratorFunction.apply(this);
    }

    default <T1> CellGenerator generateCells(Iterable<T1> iterable, BiFunction<CellGenerator, T1, CellGenerator> cellGeneratorFunction) {
        return GeneratorHelper.iterate(this, iterable, cellGeneratorFunction, WorkbookCreator::nextCell);
    }

    default <T1> CellGenerator generateCells(T1[] array, BiFunction<CellGenerator, T1, CellGenerator> cellGeneratorFunction) {
        return generateCells(Arrays.asList(array), cellGeneratorFunction);
    }

    CellRangeAddress rangeAddress(int endRow, int columnNum);
}
