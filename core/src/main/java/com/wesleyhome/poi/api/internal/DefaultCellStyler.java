package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.CellStyleSpec;
import com.wesleyhome.poi.api.CellStyleSpec.Background;
import com.wesleyhome.poi.api.CellStyleSpec.Border;
import com.wesleyhome.poi.api.CellStyler;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;

import java.util.function.UnaryOperator;
import java.util.stream.StreamSupport;

public class DefaultCellStyler implements CellStyler {

    public static final String DEFAULT_STYLE_NAME = "DEFAULT_STYLE_NAME";
    public static final String CURRENCY_FORMAT = "\"$\"#,##0_);(\"$\"#,##0)";
    public static final String DATE_FORMAT = "m/d/yy";
    public static final String DATE_TIME_FORMAT = "m/d/yy h:mm AM/PM";
    public static final String NUMERIC_FORMAT = "#,##0.00";
    public static final String ACCOUNTING_FORMAT = "_(\"$\"* #,##0.00_);_(\"$\"* (#,##0.00);_(\"$\"* \"-\"??_);_(@_)";
    public static final String ZIP_FORMAT = "[<=99999]00000;00000-0000";
    public static final String FRACTION_FORMAT = "# ?/?";
    public static final String SCIENTIFIC_FORMAT = "0.00E+00";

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
    public CellStyler withHorizontalAlignment(HorizontalAlignment horizontalAlignment) {
        return change(style -> style.withAlignment(horizontalAlignment));
    }

    @Override
    public CellStyler withDateTimeFormat() {
        return applyFormat(DATE_TIME_FORMAT);
    }

    @Override
    public CellStyler withDateFormat() {
        return applyFormat(DATE_FORMAT);
    }

    @Override
    public CellStyler withIntegerFormat() {
        return applyFormat("0");
    }

    @Override
    public CellStyler withCurrencyFormat() {
        return applyFormat(CURRENCY_FORMAT);
    }

    @Override
    public CellStyler withNumericFormat() {
        return applyFormat(NUMERIC_FORMAT);
    }

    @Override
    public CellStyler withZipCodeFormat() {
        return applyFormat(ZIP_FORMAT);
    }

    @Override
    public CellStyler withAccountingFormat() {
        return applyFormat(ACCOUNTING_FORMAT);
    }

    @Override
    public CellStyler withFractionFormat() {
        return applyFormat(FRACTION_FORMAT);
    }

    @Override
    public CellStyler withScientificFormat() {
        return applyFormat(SCIENTIFIC_FORMAT);
    }

    @Override
    public CellStyler withBackgroundColor(IndexedColors color) {
        return change(style -> style.withBackground(color == null ? null : new Background(color)));
    }

    @Override
    public CellStyler withFontColor(IndexedColors color) {
        return change(style -> style.withFont(style.font().withColor(color)));
    }

    @Override
    public CellStyler withFontSize(int fontHeightInPoints) {
        return change(style -> style.withFont(style.font().withSize(fontHeightInPoints)));
    }

    @Override
    public CellStyler withBoldFont() {
        return change(style -> style.withFont(style.font().withBold(true)));
    }

    @Override
    public CellStyler withItalicFont() {
        return change(style -> style.withFont(style.font().withItalic(true)));
    }

    @Override
    public CellStyler notBold() {
        return change(style -> style.withFont(style.font().withBold(false)));
    }

    @Override
    public CellStyler withNoBackgroundColor() {
        return change(style -> style.withBackground(Background.NONE));
    }

    @Override
    public CellStyler withAllBorders(BorderStyle borderStyle, IndexedColors color) {
        return this.withTopBorder(borderStyle, color)
            .withBottomBorder(borderStyle, color)
            .withLeftBorder(borderStyle, color)
            .withRightBorder(borderStyle, color);
    }

    @Override
    public CellStyler withTopBorder(BorderStyle borderStyle, IndexedColors color) {
        return change(style -> style.withBorders(style.borders().withTop(new Border(borderStyle, color))));
    }

    @Override
    public CellStyler withBottomBorder(BorderStyle borderStyle, IndexedColors color) {
        return change(style -> style.withBorders(style.borders().withBottom(new Border(borderStyle, color))));
    }

    @Override
    public CellStyler withLeftBorder(BorderStyle borderStyle, IndexedColors color) {
        return change(style -> style.withBorders(style.borders().withLeft(new Border(borderStyle, color))));
    }

    @Override
    public CellStyler withRightBorder(BorderStyle borderStyle, IndexedColors color) {
        return change(style -> style.withBorders(style.borders().withRight(new Border(borderStyle, color))));
    }

    @Override
    public CellStyler withWrappedText() {
        return change(style -> style.withWrappedText(true));
    }

    @Override
    public CellStyler withoutWrappedText() {
        return change(style -> style.withWrappedText(false));
    }

    @Override
    public CellStyler withUnderline() {
        return change(style -> style.withFont(style.font().withUnderlined(true)));
    }

    private CellStyler applyFormat(String format) {
        return change(style -> style.withNumberFormat(format));
    }

    CellStyler change(UnaryOperator<CellStyleSpec> change) {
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
