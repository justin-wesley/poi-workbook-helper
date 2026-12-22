package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.CellStyleSpec;
import com.wesleyhome.poi.api.CellStyler;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.util.CellRangeAddress;

import java.util.function.UnaryOperator;
import java.util.stream.StreamSupport;

public class DefaultCellStyler implements CellStyler, SpecStyleable<CellStyler> {

    public static final String DEFAULT_STYLE_NAME = "DEFAULT_STYLE_NAME";

    final CellStyleManager cellStyleManager;
    private CellStyleSpec currentCellStyle;
    String styleName;
    /** Whether the current style has a name. Changes then go to a new styler, so that others can start from this one. */
    private boolean named;

    DefaultCellStyler(CellStyleManager cellStyleManager) {
        this(cellStyleManager, DEFAULT_STYLE_NAME, CellStyleSpec.EMPTY);
        this.named = false;
    }

    DefaultCellStyler(CellStyleManager cellStyleManager, String styleName, CellStyleSpec cellStyle) {
        this.cellStyleManager = cellStyleManager;
        this.styleName = styleName;
        this.currentCellStyle = cellStyle;
        this.named = true;
    }

    @Override
    public String name() {
        return this.styleName;
    }

    @Override
    public CellStyler reset() {
        return new DefaultCellStyler(cellStyleManager);
    }

    @Override
    public CellStyler change(UnaryOperator<CellStyleSpec> change) {
        if (named) {
            DefaultCellStyler next = new DefaultCellStyler(cellStyleManager, styleName, change.apply(currentCellStyle));
            next.named = false;
            return next;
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
        this.styleName = getNewName(cellStyleName);
        this.named = true;
        cellStyleManager.saveStyle(this.styleName, this.currentCellStyle);
        return this;
    }

    public String getNewName(String cellStyleName) {
        return DEFAULT_STYLE_NAME.equals(this.styleName) ?
            cellStyleName :
            cellStyleName + "_" + this.styleName;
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
        DefaultCellStyler merged = new DefaultCellStyler(cellStyleManager);
        merged.currentCellStyle = this.getCellStyle().merge(that.getCellStyle());
        return merged;
    }
}
