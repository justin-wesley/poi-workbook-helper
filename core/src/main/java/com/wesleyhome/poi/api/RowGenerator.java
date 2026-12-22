package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.creator.WorkbookCreator;

import java.util.function.BiFunction;
import java.util.function.Function;

import static org.apache.poi.ss.util.CellReference.convertColStringToIndex;

/** A row: its height, and the cells in it. */
public interface RowGenerator extends WorkbookCreator {
    /**
     * Leaves the columns before this one free, such as A for "B".
     *
     * @throws IllegalArgumentException if the row has cells already
     */
    default RowGenerator withStartColumn(String columnName) {
        return withStartColumn(convertColStringToIndex(columnName));
    }

    /**
     * Leaves this many columns free.
     *
     * @throws IllegalArgumentException if the row has cells already
     */
    RowGenerator withStartColumn(int columnNum);

    /** Goes to the cell in this column, counted from 0, and creates it if necessary. */
    CellGenerator cell(int columnNum);

    /** Sets the height in points. Excel uses 15 by default. */
    RowGenerator height(float rowHeight);

    /** Calls the function for each value, with the current cell for the first one and the next cell for each further one. */
    default <T> RowGenerator generateCells(Iterable<T> iterable, BiFunction<CellGenerator, T, CellGenerator> rowGeneratorConsumer) {
        return GeneratorHelper.iterate(this.cell(), iterable, rowGeneratorConsumer, WorkbookCreator::nextCell).row();
    }

    /** Goes on with what the function returns, which keeps a longer step within one chain of calls. */
    default RowGenerator generateRow(Function<RowGenerator, RowGenerator> rowGeneratorFunction) {
        return rowGeneratorFunction.apply(this);
    }

    /**
     * Calls the function for each value, with this row for the first one and the next row for each further one.
     *
     * @return the last row
     */
    default <T> RowGenerator generateRows(Iterable<T> iterable, BiFunction<RowGenerator, T, RowGenerator> rowGeneratorConsumer) {
        return GeneratorHelper.iterate(this, iterable, rowGeneratorConsumer, WorkbookCreator::nextRow);
    }

    /** Calls the function with the current cell, and goes on with the row of the cell that it returns. */
    default RowGenerator generateCell(Function<CellGenerator, CellGenerator> cellGeneratorFunction) {
        return cellGeneratorFunction.apply(this.cell()).row();
    }
}
