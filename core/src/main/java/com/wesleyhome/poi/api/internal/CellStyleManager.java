package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.internal.CellStyleSpec.Border;
import com.wesleyhome.poi.api.internal.CellStyleSpec.Borders;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellUtil;
import org.apache.poi.ss.util.RegionUtil;

import java.util.HashMap;
import java.util.List;
import java.util.Map;
import java.util.WeakHashMap;
import java.util.function.Consumer;
import java.util.function.Supplier;

/**
 * The named styles of a workbook generator or of one report in it, and the POI styles made from them for the workbooks
 * being created. The POI styles are shared by the whole generator, because a workbook can hold only so many.
 */
public class CellStyleManager {

    /** What the names are valid in, for messages. */
    private final String owner;
    private final Map<String, CellStyleSpec> namedStyles = new HashMap<>();
    private final Map<List<String>, List<String>> styleNames;
    // By index, because a CellStyle refers to its workbook and would keep it in memory.
    private final Map<Workbook, Map<CellStyleSpec, Integer>> cellStyles;
    private final Map<Workbook, Map<CellStyleSpec.Font, Integer>> fonts;
    private final Map<CellLook, CellStyle> stylesOfCurrentWorkbook;

    /**
     * What determines the style of a cell: the named styles from bottom to top, who defined them, and the cell's own
     * styling or null.
     */
    private record CellLook(CellStyleManager names, List<String> styleNames, CellStyleSpec inlineStyle) {
    }

    CellStyleManager() {
        owner = "workbook";
        styleNames = new HashMap<>();
        cellStyles = new WeakHashMap<>();
        fonts = new WeakHashMap<>();
        stylesOfCurrentWorkbook = new HashMap<>();
    }

    private CellStyleManager(CellStyleManager parent, String owner) {
        this.owner = owner;
        styleNames = parent.styleNames;
        cellStyles = parent.cellStyles;
        fonts = parent.fonts;
        stylesOfCurrentWorkbook = parent.stylesOfCurrentWorkbook;
    }

    /** Returns a manager without any named styles, whose cells still share their POI styles with those of this one. */
    CellStyleManager newScope(String owner) {
        return new CellStyleManager(this, owner);
    }

    String owner() {
        return owner;
    }

    /** Returns a styler that starts from the named style. */
    DefaultCellStyler get(String styleName) {
        CellStyleSpec style = getStyle(styleName);
        if (style == null) {
            throw new IllegalArgumentException(String.format("The style '%s' does not exist in this %s", styleName, owner));
        }
        return new DefaultCellStyler(this, style);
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

    /**
     * Styles a cell of the workbook that is being created.
     *
     * @param look what the names and the inline style add up to, which is only asked for once
     */
    void applyCellStyle(Cell cell, List<String> names, CellStyleSpec inlineStyle, Supplier<CellStyleSpec> look) {
        cell.setCellStyle(stylesOfCurrentWorkbook.computeIfAbsent(new CellLook(this, names, inlineStyle),
            l -> getCellStyle(cell.getSheet().getWorkbook(), look.get())));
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
