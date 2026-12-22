package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.creator.WorkbookCreator;

import java.util.function.BiFunction;
import java.util.function.Consumer;
import java.util.function.Function;

/** A sheet: its name, its rows, and what goes for whole columns. */
public interface SheetGenerator extends WorkbookCreator {

    /**
     * Renames the sheet, with the same rules as {@link #sheet(String)}. Its old name is free for another sheet. Formulas
     * that name the sheet are not changed.
     *
     * @throws IllegalArgumentException if another sheet has this name to Excel, which ignores case for example
     */
    SheetGenerator withSheetName(String sheetName);

    /**
     * Leaves this many rows free.
     *
     * @throws IllegalArgumentException if the sheet has rows already
     */
    SheetGenerator withStartRow(int rowNum);

    /** Goes on with what the function returns, which keeps a longer step within one chain of calls. */
    default SheetGenerator generateSheet(Function<SheetGenerator, SheetGenerator> sheetGeneratorFunction) {
        return sheetGeneratorFunction.apply(this);
    }

    /** Calls the function for each value, with the current row for the first one and the next row for each further one. */
    default <T> SheetGenerator generateRows(Iterable<T> iterable, BiFunction<RowGenerator, T, RowGenerator> rowGeneratorConsumer) {
        return this.row().generateRows(iterable, rowGeneratorConsumer).sheet();
    }

    /** Calls the function with the current row, and goes on with the sheet of the row that it returns. */
    default SheetGenerator generateRow(Function<RowGenerator, RowGenerator> rowGeneratorFunction) {
        return rowGeneratorFunction.apply(this.row()).sheet();
    }

    /** Calls the function with the current cell, and goes on with the sheet of the cell that it returns. */
    default SheetGenerator generateCell(Function<CellGenerator, CellGenerator> cellGeneratorFunction) {
        return cellGeneratorFunction.apply(this.cell()).sheet();
    }

    /**
     * Makes these columns as wide as their longest content. The results of formulas are not measured, because they are
     * not known until Excel calculates them: set the width of a column whose formulas have long results.
     *
     * @param columnNums counted from 0
     */
    SheetGenerator autosize(int... columnNums);

    /**
     * Sizes every column that has a value when the workbook is created, as {@link #autosize(int...)} does, except those
     * with a {@link CellGenerator#cellWidth(float)}.
     */
    SheetGenerator autosize();

    /**
     * Colors the rows or columns of a range such as "A2:D20" in turn. A table has the colors of its {@link TableStyle}, and
     * does not need this.
     *
     * @throws IllegalArgumentException if this is not a range of the sheet, or if it has nothing but header rows
     */
    SheetGenerator withBanding(String range, Banding banding);

    /**
     * Restricts what a user can enter in a range such as "B2:B100". A cell can have only one validation, so ranges cannot overlap.
     * Another one for the same range replaces the first.
     * "B:B" is refused: a whole column is "B1:B1048576", or "B1:B65536" in an {@code .xls} file.
     *
     * @throws IllegalArgumentException if this is no range of the sheet, or overlaps the different range of another validation
     */
    SheetGenerator withValidation(String range, Validation validation);

    /**
     * Sets how Excel prints the sheet. It replaces an earlier setup.
     *
     * @throws IllegalArgumentException if a range of the setup is larger than a sheet of this workbook type
     */
    SheetGenerator withPrintSetup(PrintSetup printSetup);

    /**
     * Keeps this many rows at the top in view while the others scroll. The number replaces an earlier one, and 0 freezes no
     * rows. Freeze only what leaves room on a small screen: Excel cannot scroll to a frozen row that does not fit.
     *
     * @throws IllegalArgumentException if this is negative, leaves no row of the sheet to scroll, or is more than 32,767 in an
     *                                  {@code .xls} file
     */
    SheetGenerator withFrozenRows(int rows);

    /**
     * Keeps this many columns on the left in view while the others scroll, as {@link #withFrozenRows(int)} does for rows. A
     * sheet can have both.
     *
     * @throws IllegalArgumentException if this is negative, or leaves no column of the sheet to scroll
     */
    SheetGenerator withFrozenColumns(int columns);

    /** Hides a column, counted from 0. */
    SheetGenerator hide(int columnNum);
}
