package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.RgbColor;
import org.apache.poi.hssf.record.PaletteRecord;
import org.apache.poi.hssf.usermodel.HSSFPalette;
import org.apache.poi.hssf.util.HSSFColor;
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
        if (rgb != null) {
            short nearest = PaletteRecord.FIRST_COLOR_INDEX;
            for (short other = nearest; other < PaletteRecord.FIRST_COLOR_INDEX + PaletteRecord.STANDARD_PALETTE_SIZE; other++) {
                if (distanceTo(palette.getColor(other)) < distanceTo(palette.getColor(nearest))) {
                    nearest = other;
                }
            }
            return new StyleColor(nearest, null);
        }
        return this;
    }

    /** Closer to what people see than the plain difference of findSimilarColor in POI, which turns green into teal. */
    private double distanceTo(HSSFColor other) {
        short[] triplet = other.getTriplet();
        double meanRed = (rgb.red() + triplet[0]) / 2.0;
        double red = rgb.red() - triplet[0];
        double green = rgb.green() - triplet[1];
        double blue = rgb.blue() - triplet[2];
        return (2 + meanRed / 256) * red * red + 4 * green * green + (2 + (255 - meanRed) / 256) * blue * blue;
    }

    void apply(Consumer<Short> indexed, Consumer<XSSFColor> exact) {
        if (rgb == null) {
            indexed.accept(index);
        } else {
            exact.accept(new XSSFColor(new byte[]{(byte) rgb.red(), (byte) rgb.green(), (byte) rgb.blue()}));
        }
    }
}
