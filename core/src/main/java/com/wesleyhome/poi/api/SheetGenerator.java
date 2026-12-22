package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.creator.WorkbookCreator;

import java.util.Iterator;
import java.util.function.BiFunction;
import java.util.function.Consumer;
import java.util.function.Function;

public interface SheetGenerator extends WorkbookCreator {

    /**
     * Renames the sheet, with the same rules as {@link #sheet(String)}. Its old name is free for another sheet.
     *
     * @throws IllegalArgumentException if another sheet has this name, ignoring case
     */
    SheetGenerator withSheetName(String sheetName);

    /**
     * @param rowNum (0-based)
     * @return
     */
    SheetGenerator withStartRow(int rowNum);

    default SheetGenerator generateSheet(Function<SheetGenerator, SheetGenerator> sheetGeneratorFunction) {
        return sheetGeneratorFunction.apply(this);
    }

    default <T> SheetGenerator generateRows(Iterable<T> iterable, BiFunction<RowGenerator, T, RowGenerator> rowGeneratorConsumer) {
        RowGenerator rg = this.row();
        Iterator<T> i = iterable.iterator();
        while(i.hasNext()) {
            T t = i.next();
            rg = rowGeneratorConsumer.apply(rg, t);
            if(i.hasNext()){
                rg = rg.nextRow();
            }
        }
        return rg.sheet();
    }

    default SheetGenerator generateRow(Function<RowGenerator, RowGenerator> rowGeneratorFunction) {
        return rowGeneratorFunction.apply(this.row()).sheet();
    }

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

    SheetGenerator hide(int columnNum);
}
