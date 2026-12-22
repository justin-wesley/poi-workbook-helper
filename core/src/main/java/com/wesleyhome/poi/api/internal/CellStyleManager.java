package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.CellStyler;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellUtil;
import org.apache.poi.ss.util.RegionUtil;

import java.util.HashMap;
import java.util.List;
import java.util.Map;
import java.util.WeakHashMap;
import java.util.function.BiConsumer;
import java.util.function.Consumer;
import java.util.function.Function;

import static org.apache.poi.ss.usermodel.FillPatternType.SOLID_FOREGROUND;

/** The named styles of one workbook generator, and the POI styles made from them for the workbooks being created. */
public class CellStyleManager {

    private final Map<String, ExtendedCellStyle> namedStyles = new HashMap<>();
    private final Map<List<String>, List<String>> styleNames = new HashMap<>();
    // By index, because a CellStyle refers to its workbook and would keep it in memory.
    private final Map<Workbook, Map<ExtendedCellStyle, Integer>> cellStyles = new WeakHashMap<>();
    private final Map<Workbook, Map<FontLook, Integer>> fonts = new WeakHashMap<>();
    private final Map<CellLook, CellStyle> stylesOfCurrentWorkbook = new HashMap<>();

    /** What determines the style of a cell: the named styles from bottom to top, and the cell's own styling or null. */
    private record CellLook(List<String> styleNames, ExtendedCellStyle inlineStyle) {
    }

    /** What determines a font, which many styles can share. */
    private record FontLook(IndexedColors color, Integer heightInPoints, String name, boolean bold, boolean italic, boolean underline) {
    }

    /** Returns a styler that starts from the named style, or from no styling if there is no such style. */
    CellStyler get(String styleName) {
        ExtendedCellStyle style = getStyle(styleName);
        return style == null ? new DefaultCellStyler(this) : new DefaultCellStyler(this, styleName, style);
    }

    /** Returns the named style, which is immutable, or null if there is no such style. */
    ExtendedCellStyle getStyle(String styleName) {
        return namedStyles.get(styleName);
    }

    /** Returns one shared list for equal lists of names, because many cells use the same styles. */
    List<String> shareNames(List<String> names) {
        return styleNames.computeIfAbsent(names, n -> n);
    }

    /** Forgets the styles used while creating a workbook, which would otherwise keep that workbook in memory. */
    void finishWorkbook() {
        stylesOfCurrentWorkbook.clear();
    }

    /** Puts the named styles on top of each other, and the inline style, if any, on top of those. */
    ExtendedCellStyle combine(List<String> names, ExtendedCellStyle inlineStyle) {
        ExtendedCellStyle combined = CellStyler.DEFAULT_STYLE;
        for (String name : names) {
            ExtendedCellStyle style = getStyle(name);
            combined = style == null ? combined : combined.merge(style);
        }
        return inlineStyle == null ? combined : combined.merge(inlineStyle);
    }

    /** Styles a cell of the workbook that is being created. */
    void applyCellStyle(Cell cell, List<String> names, ExtendedCellStyle inlineStyle) {
        cell.setCellStyle(stylesOfCurrentWorkbook.computeIfAbsent(new CellLook(names, inlineStyle),
            look -> getCellStyle(cell.getSheet().getWorkbook(), combine(names, inlineStyle))));
    }

    /**
     * Gives merged cells the look of one cell: the first one gets everything but the inner borders, and the others the
     * borders on the outside. This replaces any look that the other cells had, since only their borders would show.
     */
    void applyMergedCellStyle(Row row, int firstColumn, int lastColumn, ExtendedCellStyle style) {
        for (int column = firstColumn; column <= lastColumn; column++) {
            ExtendedCellStyle look = style.partOfMergedCells(column == firstColumn, column == lastColumn);
            CellUtil.getCell(row, column).setCellStyle(getCellStyle(row.getSheet().getWorkbook(), look));
        }
    }

    private void applyBackgroundColor(CellStyle cs1, Short index) {
        cs1.setFillForegroundColor(index);
        cs1.setFillPattern(SOLID_FOREGROUND);
    }

    private <T, U> void setProperty(T value, Function<T, U> supplier, Consumer<U> consumer) {
        if (value != null) {
            U apply = supplier.apply(value);
            consumer.accept(apply);
        }
    }

    private <T, U, P> void setProperty(P style, T value, Function<T, U> supplier, BiConsumer<P, U> consumer) {
        if (value != null) {
            U apply = supplier.apply(value);
            consumer.accept(style, apply);
        }
    }

    private <T> void setProperty(T value, Consumer<T> consumer) {
        if (value != null) {
            consumer.accept(value);
        }
    }

    void saveStyle(String styleName, ExtendedCellStyle style) {
        style.markImmutable();
        namedStyles.put(styleName, style);
    }

    public void applyCellStyle(CellRangeAddress cellRangeAddress, Sheet sheet, ExtendedCellStyle cs) {
        CellStyle cellStyle = getCellStyle(sheet.getWorkbook(), cs.withoutBorders());
        Cell cell = CellUtil.getCell(CellUtil.getRow(cellRangeAddress.getFirstRow(), sheet), cellRangeAddress.getFirstColumn());
        cell.setCellStyle(cellStyle);
        if (cs.getBottomBorderColor() != null) {
            RegionUtil.setBottomBorderColor(cs.getBottomBorderColor().index, cellRangeAddress, sheet);
        }
        if (cs.getTopBorderColor() != null) {
            RegionUtil.setTopBorderColor(cs.getTopBorderColor().index, cellRangeAddress, sheet);
        }
        if (cs.getLeftBorderColor() != null) {
            RegionUtil.setLeftBorderColor(cs.getLeftBorderColor().index, cellRangeAddress, sheet);
        }
        if (cs.getRightBorderColor() != null) {
            RegionUtil.setRightBorderColor(cs.getRightBorderColor().index, cellRangeAddress, sheet);
        }
        RegionUtil.setBorderLeft(cs.getLeftBorderStyle(), cellRangeAddress, sheet);
        RegionUtil.setBorderRight(cs.getRightBorderStyle(), cellRangeAddress, sheet);
        RegionUtil.setBorderBottom(cs.getBottomBorderStyle(), cellRangeAddress, sheet);
        RegionUtil.setBorderTop(cs.getTopBorderStyle(), cellRangeAddress, sheet);
    }

    public void applyCellStyle(Cell cell, ExtendedCellStyle extendedCellStyle) {
        CellStyle cellStyle = getCellStyle(cell.getRow().getSheet().getWorkbook(), extendedCellStyle);
        cell.setCellStyle(cellStyle);
    }

    private CellStyle getCellStyle(Workbook workbook, ExtendedCellStyle style) {
        ExtendedCellStyle ecs = style.resolved();
        int index = cellStyles.computeIfAbsent(workbook, wb -> new HashMap<>()).computeIfAbsent(ecs, cs1 -> {
            CellStyle cellStyle = workbook.createCellStyle();
            IndexedColors backgroundColor = ecs.getBackgroundColor();
            Short dataFormat = ecs.getDataFormat();
            if(dataFormat == null) {
                String dataFormatString = ecs.getDataFormatString();
                if(dataFormatString != null){
                    DataFormat dataFormat1 = workbook.createDataFormat();
                    dataFormat = dataFormat1.getFormat(dataFormatString);
                }
            }
            IndexedColors fontColor = ecs.getFontColor();
            Integer fontHeightInPoints = ecs.getFontHeightInPoints();
            String fontName = ecs.getFontName();
            HorizontalAlignment horizontalAlignment = ecs.getHorizontalAlignment();
            VerticalAlignment verticalAlignment = ecs.getVerticalAlignment();
            boolean bold = ecs.isBold();
            boolean italic = ecs.isItalic();
            boolean underline = ecs.isUnderline();
            boolean wrappedText = ecs.isWrappedText();
            setProperty(cellStyle, backgroundColor, IndexedColors::getIndex, this::applyBackgroundColor);
            setProperty(verticalAlignment, cellStyle::setVerticalAlignment);
            setProperty(horizontalAlignment, cellStyle::setAlignment);
            setProperty(dataFormat, cellStyle::setDataFormat);
            cellStyle.setWrapText(wrappedText);
            if (fontColor != null || fontHeightInPoints != null || fontName != null || bold || italic || underline) {
                cellStyle.setFont(getFont(workbook, new FontLook(fontColor, fontHeightInPoints, fontName, bold, italic, underline)));
            }
            IndexedColors bottomBorderColor = ecs.getBottomBorderColor();
            BorderStyle bottomBorderStyle = ecs.getBottomBorderStyle();
            IndexedColors leftBorderColor = ecs.getLeftBorderColor();
            BorderStyle leftBorderStyle = ecs.getLeftBorderStyle();
            IndexedColors rightBorderColor = ecs.getRightBorderColor();
            BorderStyle rightBorderStyle = ecs.getRightBorderStyle();
            IndexedColors topBorderColor = ecs.getTopBorderColor();
            BorderStyle topBorderStyle = ecs.getTopBorderStyle();
            setProperty(bottomBorderColor, IndexedColors::getIndex, cellStyle::setBottomBorderColor);
            setProperty(bottomBorderStyle, cellStyle::setBorderBottom);
            setProperty(topBorderColor, IndexedColors::getIndex, cellStyle::setTopBorderColor);
            setProperty(topBorderStyle, cellStyle::setBorderTop);
            setProperty(rightBorderColor, IndexedColors::getIndex, cellStyle::setRightBorderColor);
            setProperty(rightBorderStyle, cellStyle::setBorderRight);
            setProperty(leftBorderColor, IndexedColors::getIndex, cellStyle::setLeftBorderColor);
            setProperty(leftBorderStyle, cellStyle::setBorderLeft);
            // POI returns the index as a short, but a workbook can have more styles than fit into a positive one.
            return Short.toUnsignedInt(cellStyle.getIndex());
        });
        return workbook.getCellStyleAt(index);
    }

    private Font getFont(Workbook workbook, FontLook look) {
        int index = fonts.computeIfAbsent(workbook, wb -> new HashMap<>()).computeIfAbsent(look, l -> {
            Font font = workbook.createFont();
            setProperty(look.color(), IndexedColors::getIndex, font::setColor);
            setProperty(look.heightInPoints(), Integer::shortValue, font::setFontHeightInPoints);
            setProperty(look.name(), font::setFontName);
            font.setBold(look.bold());
            font.setItalic(look.italic());
            if (look.underline()) {
                font.setUnderline(Font.U_SINGLE);
            }
            return font.getIndex();
        });
        return workbook.getFontAt(index);
    }

}
