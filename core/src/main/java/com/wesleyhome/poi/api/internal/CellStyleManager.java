package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.CellStyler;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellUtil;
import org.apache.poi.ss.util.RegionUtil;

import java.util.HashMap;
import java.util.Map;
import java.util.function.BiConsumer;
import java.util.function.Consumer;
import java.util.function.Function;

import static org.apache.poi.ss.usermodel.FillPatternType.SOLID_FOREGROUND;

/** The named styles of one workbook generator, and the POI styles made from them for the workbooks being created. */
public class CellStyleManager {

    private final Map<String, ExtendedCellStyle> namedStyles = new HashMap<>();
    private final Map<Workbook, Map<ExtendedCellStyle, CellStyle>> cellStyles = new HashMap<>();

    /** Returns a styler that starts from the named style, or from no styling if there is no such style. */
    CellStyler get(String styleName) {
        ExtendedCellStyle style = namedStyles.get(styleName);
        return style == null ? new DefaultCellStyler(this) : new DefaultCellStyler(this, styleName, style);
    }

    /** Forgets the POI styles of a workbook, which would otherwise keep the whole workbook in memory. */
    void release(Workbook workbook) {
        cellStyles.remove(workbook);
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
        Map<ExtendedCellStyle, CellStyle> extendCSMap = cellStyles.computeIfAbsent(workbook, wb -> new HashMap<>());
        return extendCSMap.computeIfAbsent(ecs, cs1 -> {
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
                Font font = workbook.createFont();
                setProperty(fontColor, IndexedColors::getIndex, font::setColor);
                setProperty(fontHeightInPoints, Integer::shortValue, font::setFontHeightInPoints);
                setProperty(fontName, font::setFontName);
                font.setBold(bold);
                font.setItalic(italic);
                if(underline) {
                    font.setUnderline(Font.U_SINGLE);
                }
                cellStyle.setFont(font);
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
            return cellStyle;
        });
    }

}
