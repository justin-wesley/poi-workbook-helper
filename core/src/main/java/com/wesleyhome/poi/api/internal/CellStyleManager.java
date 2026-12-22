package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.CellStyleSpec;
import com.wesleyhome.poi.api.CellStyleSpec.Border;
import com.wesleyhome.poi.api.CellStyleSpec.Borders;
import com.wesleyhome.poi.api.CellStyler;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellUtil;
import org.apache.poi.ss.util.RegionUtil;

import java.util.HashMap;
import java.util.List;
import java.util.Map;
import java.util.WeakHashMap;
import java.util.function.Consumer;

/** The named styles of one workbook generator, and the POI styles made from them for the workbooks being created. */
public class CellStyleManager {

    private final Map<String, CellStyleSpec> namedStyles = new HashMap<>();
    private final Map<List<String>, List<String>> styleNames = new HashMap<>();
    // By index, because a CellStyle refers to its workbook and would keep it in memory.
    private final Map<Workbook, Map<CellStyleSpec, Integer>> cellStyles = new WeakHashMap<>();
    private final Map<Workbook, Map<CellStyleSpec.Font, Integer>> fonts = new WeakHashMap<>();
    private final Map<CellLook, CellStyle> stylesOfCurrentWorkbook = new HashMap<>();

    /** What determines the style of a cell: the named styles from bottom to top, and the cell's own styling or null. */
    private record CellLook(List<String> styleNames, CellStyleSpec inlineStyle) {
    }

    /** Returns a styler that starts from the named style, or from no styling if there is no such style. */
    CellStyler get(String styleName) {
        CellStyleSpec style = getStyle(styleName);
        return style == null ? new DefaultCellStyler(this) : new DefaultCellStyler(this, styleName, style);
    }

    /** Returns the named style, or null if there is no such style. */
    CellStyleSpec getStyle(String styleName) {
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
    CellStyleSpec combine(List<String> names, CellStyleSpec inlineStyle) {
        CellStyleSpec combined = CellStyleSpec.EMPTY;
        for (String name : names) {
            CellStyleSpec style = getStyle(name);
            combined = style == null ? combined : combined.merge(style);
        }
        return inlineStyle == null ? combined : combined.merge(inlineStyle);
    }

    /** Styles a cell of the workbook that is being created. */
    void applyCellStyle(Cell cell, List<String> names, CellStyleSpec inlineStyle) {
        cell.setCellStyle(stylesOfCurrentWorkbook.computeIfAbsent(new CellLook(names, inlineStyle),
            look -> getCellStyle(cell.getSheet().getWorkbook(), combine(names, inlineStyle))));
    }

    /**
     * Gives merged cells the look of one cell: the first one gets everything but the inner borders, and the others the
     * borders on the outside. This replaces any look that the other cells had, since only their borders would show.
     */
    void applyMergedCellStyle(Row row, int firstColumn, int lastColumn, CellStyleSpec style) {
        Borders borders = style.borders();
        for (int column = firstColumn; column <= lastColumn; column++) {
            boolean first = column == firstColumn;
            CellStyleSpec look = (first ? style : CellStyleSpec.EMPTY).withBorders(new Borders(borders.top(), borders.bottom(),
                first ? borders.left() : null, column == lastColumn ? borders.right() : null));
            CellUtil.getCell(row, column).setCellStyle(getCellStyle(row.getSheet().getWorkbook(), look));
        }
    }

    void saveStyle(String styleName, CellStyleSpec style) {
        namedStyles.put(styleName, style);
    }

    void applyCellStyle(CellRangeAddress range, Sheet sheet, CellStyleSpec style) {
        Cell cell = CellUtil.getCell(CellUtil.getRow(range.getFirstRow(), sheet), range.getFirstColumn());
        cell.setCellStyle(getCellStyle(sheet.getWorkbook(), style.withBorders(Borders.EMPTY)));
        Borders borders = style.borders();
        applyBorder(borders.bottom(), range, sheet, RegionUtil::setBottomBorderColor, RegionUtil::setBorderBottom);
        applyBorder(borders.top(), range, sheet, RegionUtil::setTopBorderColor, RegionUtil::setBorderTop);
        applyBorder(borders.left(), range, sheet, RegionUtil::setLeftBorderColor, RegionUtil::setBorderLeft);
        applyBorder(borders.right(), range, sheet, RegionUtil::setRightBorderColor, RegionUtil::setBorderRight);
    }

    private interface RangeSetter<T> {
        void set(T value, CellRangeAddress range, Sheet sheet);
    }

    /** Without a border this removes the one that the range had. */
    private static void applyBorder(Border border, CellRangeAddress range, Sheet sheet, RangeSetter<Integer> color, RangeSetter<BorderStyle> style) {
        if (border != null && border.color() != null) {
            color.set((int) border.color().index, range, sheet);
        }
        style.set(border == null ? null : border.style(), range, sheet);
    }

    void applyCellStyle(Cell cell, CellStyleSpec style) {
        cell.setCellStyle(getCellStyle(cell.getSheet().getWorkbook(), style));
    }

    private CellStyle getCellStyle(Workbook workbook, CellStyleSpec style) {
        int index = cellStyles.computeIfAbsent(workbook, wb -> new HashMap<>()).computeIfAbsent(style.resolved(),
            // POI returns the index as a short, but a workbook can have more styles than fit into a positive one.
            look -> Short.toUnsignedInt(createCellStyle(workbook, look).getIndex()));
        return workbook.getCellStyleAt(index);
    }

    private CellStyle createCellStyle(Workbook workbook, CellStyleSpec look) {
        CellStyle style = workbook.createCellStyle();
        ifSet(look.alignment(), style::setAlignment);
        ifSet(look.wrappedText(), style::setWrapText);
        ifSet(look.numberFormat(), format -> style.setDataFormat(workbook.createDataFormat().getFormat(format)));
        ifSet(look.background(), background -> {
            style.setFillForegroundColor(background.color().index);
            style.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        });
        if (!look.font().equals(CellStyleSpec.Font.EMPTY)) {
            style.setFont(getFont(workbook, look.font()));
        }
        Borders borders = look.borders();
        applyBorder(borders.top(), style::setBorderTop, style::setTopBorderColor);
        applyBorder(borders.bottom(), style::setBorderBottom, style::setBottomBorderColor);
        applyBorder(borders.left(), style::setBorderLeft, style::setLeftBorderColor);
        applyBorder(borders.right(), style::setBorderRight, style::setRightBorderColor);
        return style;
    }

    private static void applyBorder(Border border, Consumer<BorderStyle> style, Consumer<Short> color) {
        if (border != null) {
            ifSet(border.style(), style);
            ifSet(border.color(), c -> color.accept(c.index));
        }
    }

    private Font getFont(Workbook workbook, CellStyleSpec.Font look) {
        int index = fonts.computeIfAbsent(workbook, wb -> new HashMap<>()).computeIfAbsent(look, l -> {
            Font font = workbook.createFont();
            ifSet(look.color(), color -> font.setColor(color.index));
            ifSet(look.size(), size -> font.setFontHeightInPoints(size.shortValue()));
            ifSet(look.bold(), font::setBold);
            ifSet(look.italic(), font::setItalic);
            ifSet(look.underlined(), underlined -> font.setUnderline(Font.U_SINGLE));
            return font.getIndex();
        });
        return workbook.getFontAt(index);
    }

    private static <T> void ifSet(T value, Consumer<T> setter) {
        if (value != null) {
            setter.accept(value);
        }
    }
}
