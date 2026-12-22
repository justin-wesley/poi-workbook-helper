package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.CellStyler;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.util.CellRangeAddress;

import java.util.function.UnaryOperator;

public class DefaultCellStyler implements CellStyler, SpecStyleable<CellStyler> {

    private final CellStyleManager cellStyleManager;
    private CellStyleSpec currentCellStyle;

    DefaultCellStyler(CellStyleManager cellStyleManager) {
        this(cellStyleManager, CellStyleSpec.EMPTY);
    }

    DefaultCellStyler(CellStyleManager cellStyleManager, CellStyleSpec cellStyle) {
        this.cellStyleManager = cellStyleManager;
        this.currentCellStyle = cellStyle;
    }

    @Override
    public CellStyler reset() {
        return change(style -> CellStyleSpec.EMPTY);
    }

    @Override
    public CellStyler change(UnaryOperator<CellStyleSpec> change) {
        this.currentCellStyle = change.apply(this.currentCellStyle);
        return this;
    }

    /** Returns the styling so far. */
    public CellStyleSpec getCellStyle() {
        return this.currentCellStyle;
    }

    @Override
    public CellStyler as(String cellStyleName) {
        cellStyleManager.saveStyle(cellStyleName, this.currentCellStyle);
        return this;
    }

    @Override
    public void applyCellStyle(CellRangeAddress cellRangeAddress, Sheet sheet, String cellStyleName) {
        cellStyleManager.applyCellStyle(cellRangeAddress, sheet, usingStyle(cellStyleName).currentCellStyle);
    }

    @Override
    public void applyCellStyle(Cell cell, String cellStyleName) {
        cellStyleManager.applyCellStyle(cell, usingStyle(cellStyleName).currentCellStyle);
    }

    @Override
    public CellStyler usingStyles(Iterable<String> styles) {
        CellStyler combined = new DefaultCellStyler(cellStyleManager);
        styles.forEach(style -> combined.mergeWith(usingStyle(style)));
        return combined;
    }

    @Override
    public DefaultCellStyler usingStyle(String cellStyle) {
        return cellStyleManager.get(cellStyle);
    }

    @Override
    public CellStyler mergeWith(CellStyler that) {
        return change(style -> style.merge(((DefaultCellStyler) that).currentCellStyle));
    }
}
