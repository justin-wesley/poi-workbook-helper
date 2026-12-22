package com.wesleyhome.poi.api;

import java.util.regex.Pattern;

/**
 * Any color, for where the {@link org.apache.poi.ss.usermodel.IndexedColors} of Excel are not enough. The old file format
 * of {@link WorkbookType#EXCEL_BIN} has only 56 colors, so there it becomes the nearest one of these. Thousands of different
 * backgrounds in one workbook take POI many seconds.
 *
 * <pre>{@code cell.withBackgroundColor(RgbColor.of("#1F4E79"));}</pre>
 *
 * @param red   from 0 to 255
 * @param green from 0 to 255
 * @param blue  from 0 to 255
 */
public record RgbColor(int red, int green, int blue) {
    private static final int MAX = 0xFFFFFF;
    private static final Pattern HEX = Pattern.compile("#?[0-9A-Fa-f]{6}");

    /** Refuses components that are not from 0 to 255. */
    public RgbColor {
        check("red", red);
        check("green", green);
        check("blue", blue);
    }

    private static void check(String name, int component) {
        if (component < 0 || component > 255) {
            throw new IllegalArgumentException(String.format("The %s component must be from 0 to 255, not %d", name, component));
        }
    }

    /** Returns the color of a number such as {@code 0x1F4E79}, with two hexadecimal digits each for red, green and blue. */
    public static RgbColor of(int rgb) {
        if (rgb < 0 || rgb > MAX) {
            throw new IllegalArgumentException(String.format("A color must be from 0 to 0xFFFFFF, not 0x%X", rgb));
        }
        return new RgbColor(rgb >> 16, rgb >> 8 & 0xFF, rgb & 0xFF);
    }

    /** Returns the color of a text such as {@code #1F4E79}, as in HTML. The {@code #} can be left out. */
    public static RgbColor of(String hex) {
        if (hex == null || !HEX.matcher(hex).matches()) {
            throw new IllegalArgumentException(String.format("A color must have six hexadecimal digits, such as #1F4E79, not '%s'", hex));
        }
        return of(Integer.parseInt(hex.substring(hex.length() - 6), 16));
    }

    /** Returns the color as in HTML, such as {@code #1F4E79}. */
    @Override
    public String toString() {
        return String.format("#%02X%02X%02X", red, green, blue);
    }
}
