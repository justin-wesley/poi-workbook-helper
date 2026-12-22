package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.RgbColor;
import org.apache.poi.hssf.usermodel.HSSFPalette;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.xssf.usermodel.XSSFColor;

import java.util.function.Consumer;

/**
 * A color of either kind.
 *
 * @param index the position in the palette of Excel, or 0 if there is an RGB color
 * @param rgb   the RGB color, or null for a color of the palette
 */
record StyleColor(short index, RgbColor rgb) {

    static StyleColor of(IndexedColors color) {
        return color == null ? null : new StyleColor(color.index, null);
    }

    static StyleColor of(RgbColor color) {
        return color == null ? null : new StyleColor((short) 0, color);
    }

    /** Returns the nearest color that a file in the old format can have. */
    StyleColor in(HSSFPalette palette) {
        return rgb == null ? this
            : new StyleColor(palette.findSimilarColor(rgb.red(), rgb.green(), rgb.blue()).getIndex(), null);
    }

    void apply(Consumer<Short> indexed, Consumer<XSSFColor> exact) {
        if (rgb == null) {
            indexed.accept(index);
        } else {
            exact.accept(new XSSFColor(new byte[]{(byte) rgb.red(), (byte) rgb.green(), (byte) rgb.blue()}));
        }
    }
}
