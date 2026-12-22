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
 * with the widest text of each style. Texts whose characters can join or have no width of their own are still measured
 * by POI, each of them. All of this assumes horizontal text: the width of rotated text depends on its height too.
 */
final class ColumnSizer {
    private static final int MAX_COLUMN_WIDTH = 255 * 256;
    /** Room for 1,234,567.89, because the result of most formulas is only known to Excel. */
    private static final double FORMULA_CHARACTERS = 12;
    private final Set<Integer> columns;
    private final Map<Group, Widest> widestCells = new HashMap<>();
    private final Map<Integer, TextWidths> fonts = new HashMap<>();
    private final DataFormatter formatter = new DataFormatter();
    /** The largest width of each column in characters, as far as POI has measured it. */
    private final Map<Integer, Double> measured = new HashMap<>();
    /** Null until the first text is measured, because this loads the fonts. */
    private Float digitWidth;

    ColumnSizer(Set<Integer> columns) {
        this.columns = columns;
    }

    /** Cells of which the one with the widest text is the widest. */
    private record Group(int column, int style, int cellsToMerge) {
    }

    private static final class Widest {
        /** Null until there is a second cell to compare the first one with. */
        private TextWidths widths;
        private final int format;
        private final String formatString;
        private double width = -1;
        /**
         * The first cell, or later the widest of those that were not measured. Also valid after a streamed sheet has written
         * the row.
         */
        private Cell cell;

        Widest(CellStyle style) {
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
        CellType type = contentType(cell);
        // POI makes an error of NaN and infinity, and does not measure errors.
        if (type == CellType.BLANK || type == CellType.ERROR) {
            return;
        }
        // This is also how a formula without a result looks.
        if (cell.getCellType() == CellType.FORMULA && type == CellType.NUMERIC && cell.getNumericCellValue() == 0 && cellsToMerge == 0) {
            measured.merge(column, FORMULA_CHARACTERS, Math::max);
        }
        CellStyle style = cell.getCellStyle();
        Widest widest = widestCells.computeIfAbsent(new Group(column, Short.toUnsignedInt(style.getIndex()), cellsToMerge),
            group -> new Widest(style));
        if (widest.widths != null) {
            rank(column, cell, cellsToMerge, widest);
        } else if (widest.cell == null) {
            // Loading the widths of the characters is slower than measuring one cell.
            widest.cell = cell;
        } else {
            Cell first = widest.cell;
            widest.cell = null;
            widest.widths = widthsOf(cell, style);
            rank(column, first, cellsToMerge, widest);
            rank(column, cell, cellsToMerge, widest);
        }
    }

    private static CellType contentType(Cell cell) {
        return cell.getCellType() == CellType.FORMULA ? cell.getCachedFormulaResultType() : cell.getCellType();
    }

    private void rank(int column, Cell cell, int cellsToMerge, Widest widest) {
        double width = widest.widths.of(text(cell, contentType(cell), widest));
        if (Double.isNaN(width)) {
            measure(column, cell, cellsToMerge);
        } else if (width > widest.width) {
            widest.width = width;
            widest.cell = cell;
        }
    }

    private void measure(int column, Cell cell, int cellsToMerge) {
        if (digitWidth == null) {
            digitWidth = SheetUtil.getDefaultCharWidthAsFloat(cell.getSheet().getWorkbook());
        }
        List<CellRangeAddress> merged = cellsToMerge == 0 ? List.of() : List.of(new CellRangeAddress(
            cell.getRowIndex(), cell.getRowIndex(), cell.getColumnIndex(), cell.getColumnIndex() + cellsToMerge));
        measured.merge(column, SheetUtil.getCellWidth(cell, digitWidth, formatter, true, merged), Math::max);
    }

    private TextWidths widthsOf(Cell cell, CellStyle style) {
        return fonts.computeIfAbsent(style.getFontIndex(), index -> TextWidths.in(cell.getSheet().getWorkbook().getFontAt(index)));
    }

    private String text(Cell cell, CellType type, Widest widest) {
        return switch (type) {
            case NUMERIC -> formatter.formatRawCellContents(cell.getNumericCellValue(), widest.format, widest.formatString);
            case BOOLEAN -> cell.getBooleanCellValue() ? "TRUE" : "FALSE";
            default -> {
                String text = cell.getStringCellValue();
                // Only a streamed cell still has the code of a character here, such as _x0041_, which POI measures as the character.
                yield text.contains("_x") && cell.getCellType() == CellType.STRING ? cell.getRichStringCellValue().getString() : text;
            }
        };
    }

    /** Sizes the columns after all cells were added. */
    void apply(Sheet sheet) {
        if (columns.isEmpty()) {
            return;
        }
        widestCells.forEach((group, widest) -> {
            if (widest.cell != null) {
                measure(group.column(), widest.cell, group.cellsToMerge());
            }
        });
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

        /** The width of the longest line, or NaN if it is not the sum of the widths of the characters. */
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
                if (!standsAlone(character)) {
                    return Double.NaN;
                }
                width += characters.computeIfAbsent(character, c -> font.getStringBounds(String.valueOf(c), CONTEXT).getWidth());
            }
            return width;
        }

        /** Whether the character always has the same width: Latin, Greek, Cyrillic, common signs, and those of East Asia. */
        private static boolean standsAlone(char character) {
            return character >= ' ' && character < '\u007F'
                || character >= '\u00A0' && character < '\u02B0' && character != '\u00AD'
                || character >= '\u0370' && character < '\u0483' && character != '\u03D3'
                || character >= '\u2010' && character < '\u2028' && character != '\u2011'
                || character >= '\u20A0' && character < '\u20C0'
                || character >= '\u3041' && character < '\u3097'
                || character >= '\u30A0' && character < '\u3100'
                || character >= '\u4E00' && character < '\uA000'
                || character >= '\uAC00' && character < '\uD7A4';
        }
    }
}
