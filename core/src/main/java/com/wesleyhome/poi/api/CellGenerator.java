package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.creator.WorkbookCreator;
import org.apache.poi.ss.util.CellAddress;
import org.apache.poi.ss.util.CellRangeAddress;

import java.util.Arrays;
import java.util.function.BiFunction;
import java.util.function.Consumer;
import java.util.function.Function;
import java.util.function.Predicate;

/**
 * A cell: its value, its look, and the size of its column. The styling methods change this cell only, on top of its named
 * styles, whichever of them is called first.
 */
public interface CellGenerator extends WorkbookCreator, Styleable<CellGenerator> {

    /**
     * Puts a value into the cell, instead of any value or formula that it had. Null leaves the cell blank.
     *
     * <p>Dates and times are numbers to Excel. If no style of the cell has a number format, they look like 1/15/26, 1/15/26 13:45 or
     * 13:45, depending on the type of the value: a {@code java.util.Date} and a {@code Calendar} show only the date. To see the
     * number, use {@code withNumberFormat("General")}. A {@code ZonedDateTime}, an {@code OffsetDateTime} and a {@code Calendar} are
     * written with the time of their own zone, because Excel knows no zones. An {@code Instant} and an {@code OffsetTime} are written
     * as text. Use {@code instant.atZone(zone)} or {@code offsetTime.toLocalTime()} instead.
     *
     * <p>Excel has no dates before 1900 or after 9999, so these are written as text like "1850-01-01". Of the links on a sheet,
     * Excel allows 65,530, and any more are written as plain text.
     */
    CellGenerator havingValue(Object cellValue);

    /** Returns whether the cell has a value or a formula. */
    boolean hasValue();

    /** Puts a formula into the cell that adds up the cells right above it, as many as given. */
    CellGenerator sumOfPreviousXRows(int numberOfRows);

    /**
     * Puts a formula into the cell, with or without the equals sign that Excel shows in front of it. If there are
     * arguments, the formula is a template for {@link String#format}, where a percent sign is written as {@code %%}. Without
     * arguments, it is taken as it is.
     *
     * <p>The formula can refer to any table of the workbook, such as {@code SUM(Sales[Amount])}, and in a table to its own
     * columns, such as {@code [@Price]*[@Quantity]}. Creating the workbook fails if there is no such table or column, or if it is
     * an {@link WorkbookType#EXCEL_BIN} one, which has no tables. It also fails if the formula cannot be read or is too long for Excel:
     * in an {@code .xlsx} file at most 8,192 characters, and in an {@code .xls} file 8,202 bytes, where a reference such as A2 takes 5.
     */
    CellGenerator withFormula(String formula, Object... args);

    /**
     * Gives the cell the look of a named style, instead of the named styles that it had. The style may be defined later, but
     * creating the workbook fails if it does not exist by then.
     *
     * @param cellStyle a name saved with {@link CellStyler#as(String)}, or one of {@link BuiltInStyles}
     */
    CellGenerator usingStyle(String cellStyle);

    /** Like {@link #usingStyle(String)} with several styles on top of each other, where the last one counts most. */
    CellGenerator usingStyles(String firstStyle, String... otherStyles);

    /** Like {@link #usingStyles(String, String...)}. Without any names the cell has no named style. */
    CellGenerator usingStyles(Iterable<String> styles);

    /** Removes the styling that was set on this cell itself, such as colors and formats. Its named styles stay. */
    CellGenerator withoutOwnStyling();

    /** Hides the whole column of this cell. */
    CellGenerator hide();

    /**
     * Saves the look that the cell has now as a named style for other cells, instead of any earlier one with that name.
     *
     * @throws IllegalArgumentException if a style that the cell uses does not exist yet
     */
    CellGenerator as(String cellStyleName);

    /** Sets the width of the whole column, in characters of the default font. */
    CellGenerator cellWidth(float width);

    /**
     * Merges this cell with as many cells on its right as given. {@link #nextCell()} then goes on after them.
     *
     * <p>Only this cell shows. The others can have styles, but {@code createWorkbook()} throws an {@link IllegalStateException} if one of
     * them has a value other than an empty text, or is merged itself.
     */
    CellGenerator mergeWithNextXCells(int numberOfCellsToMerge);

    /** Sizes the column of this cell, as {@link SheetGenerator#autosize(int...)} does. */
    CellGenerator autosize();

    /** Returns the position of the cell on its sheet. */
    CellAddress cellAddress();

    /** Calls the consumer with this cell if the condition holds for it, and goes on with this cell in any case. */
    default CellGenerator applyIf(Predicate<CellGenerator> filter, Consumer<CellGenerator> consumer) {
        if(filter.test(this)){
            consumer.accept(this);
        }
        return this;
    }

    /** Goes on with what the function returns if the condition holds, and otherwise with this cell. */
    default CellGenerator applyIf(boolean filter, Function<CellGenerator, CellGenerator> function) {
        if(filter) {
            return function.apply(this);
        }
        return this;
    }

    /** Goes on with what the function returns, which keeps a longer step within one chain of calls. */
    default CellGenerator generateCell(Function<CellGenerator, CellGenerator> cellGeneratorFunction) {
        return cellGeneratorFunction.apply(this);
    }

    /**
     * Calls the function for each value, with this cell for the first one and the next cell for each further one.
     *
     * @return the last cell
     */
    default <T1> CellGenerator generateCells(Iterable<T1> iterable, BiFunction<CellGenerator, T1, CellGenerator> cellGeneratorFunction) {
        return GeneratorHelper.iterate(this, iterable, cellGeneratorFunction, WorkbookCreator::nextCell);
    }

    /** Like {@link #generateCells(Iterable, BiFunction)}, for an array. */
    default <T1> CellGenerator generateCells(T1[] array, BiFunction<CellGenerator, T1, CellGenerator> cellGeneratorFunction) {
        return generateCells(Arrays.asList(array), cellGeneratorFunction);
    }

    /** Returns the range from this cell to the one in the given row and column, which count from 0. */
    CellRangeAddress rangeAddress(int endRow, int columnNum);
}
