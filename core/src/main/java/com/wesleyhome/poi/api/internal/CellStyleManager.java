package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.internal.CellStyleSpec.Border;
import com.wesleyhome.poi.api.internal.CellStyleSpec.Borders;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellUtil;
import org.apache.poi.xssf.usermodel.XSSFCellStyle;
import org.apache.poi.xssf.usermodel.XSSFColor;
import org.apache.poi.xssf.usermodel.XSSFFont;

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

    /** Excel cannot open an .xlsx file with more, and shows General for the others in an .xls file. Its own formats do not count. */
    private static final int MAX_NUMBER_FORMATS = 206;
    private static final Border NO_BORDER = new Border(BorderStyle.NONE, null);

    /** Has the names that this one does not define, or null. */
    private final CellStyleManager parent;
    /** Refuses changes at the wrong time. Takes what would be done, for the message. */
    private final Consumer<String> check;
    /** What the names are valid in, for messages. */
    private final String owner;
    private final Map<String, CellStyleSpec> namedStyles = new HashMap<>();
    private final Map<List<String>, List<String>> styleNames;
    // By index, because a CellStyle refers to its workbook and would keep it in memory.
    private final Map<Workbook, Map<CellStyleSpec, Integer>> cellStyles;
    private final Map<Workbook, Map<CellStyleSpec.Font, Integer>> fonts;
    private final Map<Workbook, Map<BorderChange, Integer>> borderChanges;
    private final Map<CellLook, CellStyle> stylesOfCurrentWorkbook;

    /** The index of a style whose borders are replaced by those that are not null. */
    private record BorderChange(int style, Borders borders) {
    }

    /**
     * What determines the style of a cell: the number format if no style has one, or null, the named styles from bottom to top, who defined them, and the cell's own
     * styling or null.
     */
    private record CellLook(CellStyleManager names, String defaultFormat, List<String> styleNames, CellStyleSpec inlineStyle) {
    }

    CellStyleManager(Consumer<String> check) {
        parent = null;
        this.check = check;
        owner = "workbook";
        styleNames = new HashMap<>();
        cellStyles = new WeakHashMap<>();
        fonts = new WeakHashMap<>();
        borderChanges = new WeakHashMap<>();
        stylesOfCurrentWorkbook = new HashMap<>();
    }

    private CellStyleManager(CellStyleManager parent, String owner) {
        this.parent = parent;
        this.owner = owner;
        check = parent.check;
        styleNames = parent.styleNames;
        cellStyles = parent.cellStyles;
        fonts = parent.fonts;
        borderChanges = parent.borderChanges;
        stylesOfCurrentWorkbook = parent.stylesOfCurrentWorkbook;
    }

    /**
     * Returns a manager that also knows the named styles of this one, but not the other way round. The cells of both share
     * their POI styles.
     */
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
        CellStyleSpec style = namedStyles.get(styleName);
        return style == null && parent != null ? parent.getStyle(styleName) : style;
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
    void applyCellStyle(Cell cell, String defaultFormat, List<String> names, CellStyleSpec inlineStyle, Supplier<CellStyleSpec> look) {
        cell.setCellStyle(stylesOfCurrentWorkbook.computeIfAbsent(new CellLook(this, defaultFormat, names, inlineStyle),
            l -> getCellStyle(cell, look.get())));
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
            Cell cell = CellUtil.getCell(row, column);
            cell.setCellStyle(getCellStyle(cell, look));
        }
    }

    void saveStyle(String styleName, CellStyleSpec style) {
        check.accept("define the style '" + styleName + "'. Define it before");
        namedStyles.put(styleName, style);
    }

    void applyCellStyle(CellRangeAddress range, Sheet sheet, CellStyleSpec style) {
        Cell cell = CellUtil.getCell(CellUtil.getRow(range.getFirstRow(), sheet), range.getFirstColumn());
        cell.setCellStyle(getCellStyle(cell, style.withBorders(Borders.EMPTY)));
        Borders borders = withColorsOf(sheet.getWorkbook(), style).borders();
        for (int rowNum = range.getFirstRow(); rowNum <= range.getLastRow(); rowNum++) {
            boolean outerRow = rowNum == range.getFirstRow() || rowNum == range.getLastRow();
            // Between the first and the last row, only the first and the last column are at the edge.
            int step = outerRow ? 1 : Math.max(1, range.getLastColumn() - range.getFirstColumn());
            for (int column = range.getFirstColumn(); column <= range.getLastColumn(); column += step) {
                applyOuterBorders(CellUtil.getCell(CellUtil.getRow(rowNum, sheet), column), range, borders);
            }
        }
    }

    /** Replaces the borders of the cell on those sides that are at the edge of the range, also by none. */
    private void applyOuterBorders(Cell cell, CellRangeAddress range, Borders borders) {
        Workbook workbook = cell.getSheet().getWorkbook();
        Borders outer = new Borders(
            cell.getRowIndex() == range.getFirstRow() ? orNone(borders.top()) : null,
            cell.getRowIndex() == range.getLastRow() ? orNone(borders.bottom()) : null,
            cell.getColumnIndex() == range.getFirstColumn() ? orNone(borders.left()) : null,
            cell.getColumnIndex() == range.getLastColumn() ? orNone(borders.right()) : null);
        Map<BorderChange, Integer> known = borderChanges.computeIfAbsent(workbook, wb -> new HashMap<>());
        int before = Short.toUnsignedInt(cell.getCellStyle().getIndex());
        Integer after = known.get(new BorderChange(before, outer));
        if (after == null) {
            CellStyle changed = workbook.createCellStyle();
            changed.cloneStyleFrom(cell.getCellStyle());
            applyBorders(changed, outer);
            after = Short.toUnsignedInt(changed.getIndex());
            known.put(new BorderChange(before, outer), after);
            // The same borders once more change nothing.
            known.put(new BorderChange(after, outer), after);
        }
        cell.setCellStyle(workbook.getCellStyleAt(after));
    }

    private static Border orNone(Border border) {
        return border == null || border.style() == null ? NO_BORDER : border;
    }

    void applyCellStyle(Cell cell, CellStyleSpec style) {
        cell.setCellStyle(getCellStyle(cell, style));
    }

    private CellStyle getCellStyle(Cell cell, CellStyleSpec style) {
        Workbook workbook = cell.getSheet().getWorkbook();
        int index = cellStyles.computeIfAbsent(workbook, wb -> new HashMap<>()).computeIfAbsent(withColorsOf(workbook, style.resolved()),
            // POI returns the index as a short, but a workbook can have more styles than fit into a positive one.
            look -> Short.toUnsignedInt(createCellStyle(cell, look).getIndex()));
        return workbook.getCellStyleAt(index);
    }

    private static CellStyleSpec withColorsOf(Workbook workbook, CellStyleSpec style) {
        return workbook instanceof HSSFWorkbook ? style.in(((HSSFWorkbook) workbook).getCustomPalette()) : style;
    }

    private CellStyle createCellStyle(Cell cell, CellStyleSpec look) {
        Workbook workbook = cell.getSheet().getWorkbook();
        CellStyle style = workbook.createCellStyle();
        ifSet(look.alignment(), style::setAlignment);
        ifSet(look.wrappedText(), style::setWrapText);
        ifSet(look.numberFormat(), format -> style.setDataFormat(getFormat(cell, format)));
        ifSet(look.background(), background -> {
            // The other way round, POI adds a fill for the color without the pattern as well, and it searches all of them each time.
            style.setFillPattern(FillPatternType.SOLID_FOREGROUND);
            background.color().apply(style::setFillForegroundColor, color -> ((XSSFCellStyle) style).setFillForegroundColor(color));
        });
        if (!look.font().equals(CellStyleSpec.Font.EMPTY)) {
            style.setFont(getFont(workbook, look.font()));
        }
        applyBorders(style, look.borders());
        return style;
    }

    private static short getFormat(Cell cell, String format) {
        Workbook workbook = cell.getSheet().getWorkbook();
        short index = workbook.createDataFormat().getFormat(EscapedText.in(workbook, format));
        // POI numbers those that Excel does not have itself from there.
        if (index >= BuiltinFormats.FIRST_USER_DEFINED_FORMAT_INDEX + MAX_NUMBER_FORMATS) {
            throw new IllegalArgumentException(String.format("The number format '%s' of cell %s on sheet '%s' is one too many: "
                + "Excel can read only %d of your own in a workbook", format, cell.getAddress(), cell.getSheet().getSheetName(), MAX_NUMBER_FORMATS));
        }
        return index;
    }

    private static void applyBorders(CellStyle style, Borders borders) {
        applyBorder(borders.top(), style::setBorderTop, style::setTopBorderColor,
            color -> ((XSSFCellStyle) style).setTopBorderColor(color));
        applyBorder(borders.bottom(), style::setBorderBottom, style::setBottomBorderColor,
            color -> ((XSSFCellStyle) style).setBottomBorderColor(color));
        applyBorder(borders.left(), style::setBorderLeft, style::setLeftBorderColor,
            color -> ((XSSFCellStyle) style).setLeftBorderColor(color));
        applyBorder(borders.right(), style::setBorderRight, style::setRightBorderColor,
            color -> ((XSSFCellStyle) style).setRightBorderColor(color));
    }

    private static void applyBorder(Border border, Consumer<BorderStyle> style, Consumer<Short> color, Consumer<XSSFColor> rgbColor) {
        if (border != null) {
            ifSet(border.style(), style);
            ifSet(border.color(), c -> c.apply(color, rgbColor));
        }
    }

    private Font getFont(Workbook workbook, CellStyleSpec.Font look) {
        int index = fonts.computeIfAbsent(workbook, wb -> new HashMap<>()).computeIfAbsent(look, l -> {
            Font font = workbook.createFont();
            ifSet(look.color(), color -> color.apply(font::setColor, rgb -> ((XSSFFont) font).setColor(rgb)));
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
