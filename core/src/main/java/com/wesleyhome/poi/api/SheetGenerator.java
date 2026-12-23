package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.creator.WorkbookCreator;

import java.util.function.BiConsumer;
import java.util.function.BiFunction;
import java.util.function.Consumer;
import java.util.function.Function;
import java.util.function.Supplier;
import java.util.stream.Stream;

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

    /**
     * Writes one row for each item below the other rows, without keeping these rows in memory. For very large sheets. In a workbook of the
     * type {@link WorkbookType#EXCEL_STREAM}, the memory does not grow with the number of rows, except for links and merged cells,
     * which POI keeps. The other types can use this as well, but POI keeps their whole workbook in memory.
     *
     * <pre>{@code
     * sheet.nextRow().nextCell().havingValue("Name").nextCell().havingValue("Amount");
     * sheet.autosize(0, 1).streamRows(orders, (row, order) -> row
     *     .nextCell().havingValue(order.name())
     *     .nextCell().withCurrencyFormat().havingValue(order.amount()));
     * sheet.writeTo(file);
     * }</pre>
     *
     * <p><strong>The function does not run now</strong>, but each time that a workbook is created, by {@code createWorkbook()} or
     * {@code writeTo(...)}. The items are read then too, so what they come from must still be open. An exception of the function or the items
     * passes through these methods. {@code writeTo(Path)} then keeps the file that was there.
     *
     * <p>The function can only write its own row. It cannot go to another row or sheet, define named styles, or keep the row for later. What
     * the items come from cannot change the workbook at all. A row without cells stays blank. The function cannot throw checked exceptions,
     * so wrap them, for example in an {@link java.io.UncheckedIOException}.
     *
     * <p>This comes last on its sheet. Going to a row at or below its start fails, and so does a report or table that would need rows there.
     * Rows above can still change.
     *
     * <p>A table that is open contains these rows. End it right afterwards, with everything that a table can have:
     *
     * <pre>{@code
     * sheet.startTable().generateCells(List.of("Name", "Amount"), CellGenerator::havingValue);
     * sheet.streamRows(orders, (row, order) -> row
     *         .nextCell().havingValue(order.name())
     *         .nextCell().havingValue(order.amount()))
     *     .endTable(new DefaultTableConfiguration(style).withName("Orders")
     *         .withTotals(TableTotals.labeled("Total").with("Amount", TotalsRowFunction.SUM)));
     * }</pre>
     *
     * <p>It has all columns whose headers follow each other, whichever cell is the current one. If {@code endTable} is called on a cell, the
     * table has the columns from the one where it was started to that of the cell instead, and the upper one of the two cells is in the header.
     *
     * <p>The table ends at the last streamed row of each workbook, and only its totals row comes below. If there are no items, it gets a blank
     * row, because Excel needs one.
     *
     * <p>Creating the workbook fails with an {@link IllegalArgumentException} if there are more items than rows left on the sheet, and with an
     * {@link IllegalStateException} if the items return the same iterator, or an iterator of the same stream, as for an earlier workbook. Other
     * sources that can be read only once are not noticed: a second workbook would then have none of these rows.
     *
     * @param items    must start from the beginning for each workbook
     * @param writeRow is called with the new row and its item
     * @throws IllegalStateException if the sheet has streamed rows already, or a table on another sheet is still open
     */
    <T> SheetGenerator streamRows(Iterable<T> items, BiConsumer<RowGenerator, ? super T> writeRow);

    /**
     * Writes one row for each item, as {@link #streamRows(Iterable, BiConsumer)} does, of a stream that has to be closed, such as the result of
     * a database query.
     *
     * <pre>{@code
     * sheet.streamRowsFrom(repository::streamAll, (row, order) -> row.nextCell().havingValue(order.name()));
     * }</pre>
     *
     * @param streams  is asked for a new stream each time that a workbook is created. It must open the source itself. With
     *                 {@code reader::lines} of a reader that is open already, a second workbook would have none of these rows. The
     *                 stream is closed after its last item, and also if anything fails
     * @param writeRow is called with the new row and its item
     * @throws IllegalStateException if the sheet has streamed rows already, or a table on another sheet is still open
     */
    <T> SheetGenerator streamRowsFrom(Supplier<? extends Stream<? extends T>> streams, BiConsumer<RowGenerator, ? super T> writeRow);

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
