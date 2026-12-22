package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.CellStyleSpec;
import com.wesleyhome.poi.api.CellStyler;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.util.CellRangeAddress;

import java.util.function.UnaryOperator;
import java.util.stream.StreamSupport;

public class DefaultCellStyler implements CellStyler, SpecStyleable<CellStyler> {

    private final CellStyleManager cellStyleManager;
    private CellStyleSpec currentCellStyle;
    /** Whether the current style has a name. Changes then go to a new styler, so that others can start from this one. */
    private boolean saved;

    DefaultCellStyler(CellStyleManager cellStyleManager) {
        this(cellStyleManager, CellStyleSpec.EMPTY, false);
    }

    private DefaultCellStyler(CellStyleManager cellStyleManager, CellStyleSpec cellStyle, boolean saved) {
        this.cellStyleManager = cellStyleManager;
        this.currentCellStyle = cellStyle;
        this.saved = saved;
    }

    static CellStyler ofSavedStyle(CellStyleManager cellStyleManager, CellStyleSpec cellStyle) {
        return new DefaultCellStyler(cellStyleManager, cellStyle, true);
    }

    @Override
    public CellStyler reset() {
        return new DefaultCellStyler(cellStyleManager);
    }

    @Override
    public CellStyler change(UnaryOperator<CellStyleSpec> change) {
        if (saved) {
            return new DefaultCellStyler(cellStyleManager, change.apply(currentCellStyle), false);
        }
        this.currentCellStyle = change.apply(this.currentCellStyle);
        return this;
    }

    @Override
    public CellStyleSpec getCellStyle() {
        return this.currentCellStyle;
    }

    @Override
    public CellStyler as(String cellStyleName) {
        cellStyleManager.saveStyle(cellStyleName, this.currentCellStyle);
        this.saved = true;
        return this;
    }

    @Override
    public void applyCellStyle(CellRangeAddress cellRangeAddress, Sheet sheet, String cellStyleName) {
        cellStyleManager.applyCellStyle(cellRangeAddress, sheet, usingStyle(cellStyleName).getCellStyle());
    }

    @Override
    public void applyCellStyle(Cell cell, String cellStyleName) {
        cellStyleManager.applyCellStyle(cell, usingStyle(cellStyleName).getCellStyle());
    }

    @Override
    public CellStyler usingStyles(Iterable<String> styles) {
        return StreamSupport.stream(styles.spliterator(), false)
            .map(this::usingStyle)
            .reduce(CellStyler::mergeWith)
            .orElseGet(this::reset);
    }

    @Override
    public CellStyler usingStyle(String cellStyle) {
        return cellStyleManager.get(cellStyle);
    }

    @Override
    public CellStyler mergeWith(CellStyler that) {
        return new DefaultCellStyler(cellStyleManager, this.getCellStyle().merge(that.getCellStyle()), false);
    }
}
