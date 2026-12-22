package com.wesleyhome.poi.api.internal;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.SheetUtil;
import org.apache.poi.xssf.usermodel.XSSFSheet;

import java.awt.font.FontRenderContext;
import java.util.HashMap;
import java.util.List;
import java.util.Map;
import java.util.Set;

/**
 * Makes the columns of one sheet as wide as their contents. POI lays out the text of every cell for that, which takes
 * most of the time of a workbook. This adds up the widths of the characters instead, and lets POI measure only the cell
 * with the widest text of each style. That assumes horizontal text: the width of rotated text depends on its height too.
 */
final class ColumnSizer {
    private static final int MAX_COLUMN_WIDTH = 255 * 256;
    /** Letters from here on can change their shape or combine with others. */
    private static final char FIRST_COMBINING_CHARACTER = '\u0300';

    private final Set<Integer> columns;
    private final Map<Group, Widest> widestCells = new HashMap<>();
    private final Map<Integer, TextWidths> fonts = new HashMap<>();
    private final DataFormatter formatter = new DataFormatter();

    ColumnSizer(Set<Integer> columns) {
        this.columns = columns;
    }

    /** Cells of which the one with the widest text is the widest. */
    private record Group(int column, int style, int cellsToMerge) {
    }

    private static final class Widest {
        private final TextWidths widths;
        private final int format;
        private final String formatString;
        private double width = -1;
        /** Also valid after a streamed sheet has written the row. */
        private Cell cell;

        Widest(TextWidths widths, CellStyle style) {
            this.widths = widths;
            this.format = style.getDataFormat();
            this.formatString = style.getDataFormatString();
        }
    }

    /** Takes a finished cell into account. The text of merged cells is spread over their columns. */
    void add(Cell cell, int cellsToMerge) {
        for (int column = cell.getColumnIndex(); column <= cell.getColumnIndex() + cellsToMerge; column++) {
            if (columns.contains(column)) {
                add(column, cell, cellsToMerge);
            }
        }
    }

    private void add(int column, Cell cell, int cellsToMerge) {
        CellType type = cell.getCellType() == CellType.FORMULA ? cell.getCachedFormulaResultType() : cell.getCellType();
        if (type == CellType.BLANK) {
            return;
        }
        CellStyle style = cell.getCellStyle();
        Widest widest = widestCells.computeIfAbsent(new Group(column, Short.toUnsignedInt(style.getIndex()), cellsToMerge),
            group -> new Widest(widthsOf(cell, style), style));
        double width = widest.widths.of(text(cell, type, widest));
        if (width > widest.width) {
            widest.width = width;
            widest.cell = cell;
        }
    }

    private TextWidths widthsOf(Cell cell, CellStyle style) {
        return fonts.computeIfAbsent(style.getFontIndex(), index -> TextWidths.in(cell.getSheet().getWorkbook().getFontAt(index)));
    }

    private String text(Cell cell, CellType type, Widest widest) {
        return switch (type) {
            case NUMERIC -> formatter.formatRawCellContents(cell.getNumericCellValue(), widest.format, widest.formatString);
            case BOOLEAN -> cell.getBooleanCellValue() ? "TRUE" : "FALSE";
            default -> cell.getStringCellValue();
        };
    }

    /** Sizes the columns after all cells were added. */
    void apply(Sheet sheet) {
        float digitWidth = SheetUtil.getDefaultCharWidthAsFloat(sheet.getWorkbook());
        List<CellRangeAddress> mergedRegions = sheet.getMergedRegions();
        Map<Integer, Double> measured = new HashMap<>();
        widestCells.forEach((group, widest) -> measured.merge(group.column(),
            SheetUtil.getCellWidth(widest.cell, digitWidth, formatter, true, mergedRegions), Math::max));
        for (int column : columns) {
            double characters = measured.getOrDefault(column, -1.0);
            boolean isMeasured = characters >= 0;
            double width = isMeasured ? Math.min(Math.round(characters * 256), MAX_COLUMN_WIDTH) : sheet.getColumnWidth(column);
            // POI measures about 10% narrower than Excel. The two characters are for dates, which Excel may show with a
            // four-digit year where POI measures two.
            sheet.setColumnWidth(column, Math.min((int) (width * 11 / 10) + 2 * 256, MAX_COLUMN_WIDTH));
            if (isMeasured && sheet instanceof XSSFSheet) {
                ((XSSFSheet) sheet).getColumnHelper().setColBestFit(column, true);
            }
        }
    }

    /** The widths of texts in one font. */
    static final class TextWidths {
        private static final FontRenderContext CONTEXT = new FontRenderContext(null, true, true);
        /** Null if the system has no fonts, for which POI has a fallback. */
        private final java.awt.Font font;
        private final Map<Character, Double> characters = new HashMap<>();

        TextWidths(java.awt.Font font) {
            this.font = font;
        }

        private static TextWidths in(Font font) {
            int style = (font.getBold() ? java.awt.Font.BOLD : 0) | (font.getItalic() ? java.awt.Font.ITALIC : 0);
            return new TextWidths(SheetUtil.canComputeColumnWidth(font) ? new java.awt.Font(font.getFontName(), style, font.getFontHeightInPoints()) : null);
        }

        /** The width of the longest line. */
        double of(String text) {
            double longest = 0;
            for (int start = 0; start <= text.length(); ) {
                int end = text.indexOf('\n', start);
                end = end < 0 ? text.length() : end;
                longest = Math.max(longest, ofLine(text, start, end));
                start = end + 1;
            }
            return longest;
        }

        private double ofLine(String text, int start, int end) {
            if (font == null) {
                return end - start;
            }
            double width = 0;
            for (int i = start; i < end; i++) {
                char character = text.charAt(i);
                if (character >= FIRST_COMBINING_CHARACTER) {
                    return font.getStringBounds(text, start, end, CONTEXT).getWidth();
                }
                width += characters.computeIfAbsent(character, c -> font.getStringBounds(String.valueOf(c), CONTEXT).getWidth());
            }
            return width;
        }
    }
}
