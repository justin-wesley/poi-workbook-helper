package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.Banding;
import com.wesleyhome.poi.api.RgbColor;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.ConditionalFormattingRule;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.PatternFormatting;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.SheetConditionalFormatting;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellReference;

import java.util.Arrays;
import java.util.List;
import java.util.Objects;

/**
 * Colors for rows or columns in turn.
 *
 * @param rows   or else columns
 * @param colors one or two
 */
public record DefaultBanding(boolean rows, List<StyleColor> colors, int headerRows) implements Banding {

    public static Banding of(boolean rows, RgbColor... colors) {
        return new DefaultBanding(rows, Arrays.stream(colors).map(color -> StyleColor.of(Objects.requireNonNull(color, "color"))).toList(), 0);
    }

    public static Banding of(boolean rows, IndexedColors... colors) {
        return new DefaultBanding(rows, Arrays.stream(colors).map(color -> StyleColor.of(Objects.requireNonNull(color, "color"))).toList(), 0);
    }

    @Override
    public Banding skippingHeaderRows(int headerRows) {
        if (headerRows < 0) {
            throw new IllegalArgumentException("The number of header rows cannot be negative: " + headerRows);
        }
        return new DefaultBanding(rows, colors, headerRows);
    }

    CellRangeAddress withoutHeaders(CellRangeAddress range) {
        if (headerRows > range.getLastRow() - range.getFirstRow()) {
            throw new IllegalArgumentException(String.format("The range %s has no row below its %d header rows", range.formatAsString(), headerRows));
        }
        return new CellRangeAddress(range.getFirstRow() + headerRows, range.getLastRow(), range.getFirstColumn(), range.getLastColumn());
    }

    void applyTo(Sheet sheet, CellRangeAddress range) {
        SheetConditionalFormatting formatting = sheet.getSheetConditionalFormatting();
        String remainder = remainder(range, sheet.getWorkbook() instanceof HSSFWorkbook);
        ConditionalFormattingRule[] rules = new ConditionalFormattingRule[colors.size()];
        for (int i = 0; i < rules.length; i++) {
            rules[i] = formatting.createConditionalFormattingRule(remainder + "=" + (1 - i));
            PatternFormatting pattern = rules[i].createPatternFormatting();
            pattern.setFillPattern(PatternFormatting.SOLID_FOREGROUND);
            StyleColor color = colors.get(i);
            if (sheet.getWorkbook() instanceof HSSFWorkbook) {
                color = color.in(((HSSFWorkbook) sheet.getWorkbook()).getCustomPalette());
            }
            // Unlike in the style of a cell, this is the color of a solid pattern.
            color.apply(pattern::setFillBackgroundColor, pattern::setFillBackgroundColor);
        }
        formatting.addConditionalFormatting(new CellRangeAddress[]{range}, rules);
    }

    /** A formula that is 1 for the first row or column of the range, 0 for the second, and so on. */
    private String remainder(CellRangeAddress range, boolean oldFormat) {
        int firstRow = range.getFirstRow();
        int firstColumn = range.getFirstColumn();
        if (oldFormat) {
            // Excel loses count with the references below when it inserts rows into an .xls file.
            // They count from 1 and these numbers from 0, so one at an even number has an odd one there.
            boolean odd = (rows ? firstRow : firstColumn) % 2 == 0;
            return String.format(odd ? "MOD(%s(),2)" : "MOD(%s()+1,2)", rows ? "ROW" : "COLUMN");
        }
        // Nothing else is absolute, or the formula would break when Excel deletes the first row or column of the range.
        String first = new CellReference(firstRow, firstColumn, rows, !rows).formatAsString();
        String current = new CellReference(firstRow, firstColumn, false, false).formatAsString();
        return String.format("MOD(%s(%s:%s),2)", rows ? "ROWS" : "COLUMNS", first, current);
    }
}
