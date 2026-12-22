package com.wesleyhome.poi.api;

import java.util.Locale;
import java.util.stream.Collectors;
import java.util.stream.Stream;

/** The styles that Excel has for tables. In its gallery they are called "Light 1", "Medium 1" and so on. */
public enum TableStyle {
    NONE,
    TABLE_STYLE_LIGHT_1,
    TABLE_STYLE_LIGHT_2,
    TABLE_STYLE_LIGHT_3,
    TABLE_STYLE_LIGHT_4,
    TABLE_STYLE_LIGHT_5,
    TABLE_STYLE_LIGHT_6,
    TABLE_STYLE_LIGHT_7,
    TABLE_STYLE_LIGHT_8,
    TABLE_STYLE_LIGHT_9,
    TABLE_STYLE_LIGHT_10,
    TABLE_STYLE_LIGHT_11,
    TABLE_STYLE_LIGHT_12,
    TABLE_STYLE_LIGHT_13,
    TABLE_STYLE_LIGHT_14,
    TABLE_STYLE_LIGHT_15,
    TABLE_STYLE_LIGHT_16,
    TABLE_STYLE_LIGHT_17,
    TABLE_STYLE_LIGHT_18,
    TABLE_STYLE_LIGHT_19,
    TABLE_STYLE_LIGHT_20,
    TABLE_STYLE_LIGHT_21,
    TABLE_STYLE_MEDIUM_1,
    TABLE_STYLE_MEDIUM_2,
    TABLE_STYLE_MEDIUM_3,
    TABLE_STYLE_MEDIUM_4,
    TABLE_STYLE_MEDIUM_5,
    TABLE_STYLE_MEDIUM_6,
    TABLE_STYLE_MEDIUM_7,
    TABLE_STYLE_MEDIUM_8,
    TABLE_STYLE_MEDIUM_9,
    TABLE_STYLE_MEDIUM_10,
    TABLE_STYLE_MEDIUM_11,
    TABLE_STYLE_MEDIUM_12,
    TABLE_STYLE_MEDIUM_13,
    TABLE_STYLE_MEDIUM_14,
    TABLE_STYLE_MEDIUM_15,
    TABLE_STYLE_MEDIUM_16,
    TABLE_STYLE_MEDIUM_17,
    TABLE_STYLE_MEDIUM_18,
    TABLE_STYLE_MEDIUM_19,
    TABLE_STYLE_MEDIUM_20,
    TABLE_STYLE_MEDIUM_21,
    TABLE_STYLE_MEDIUM_22,
    TABLE_STYLE_MEDIUM_23,
    TABLE_STYLE_MEDIUM_24,
    TABLE_STYLE_MEDIUM_25,
    TABLE_STYLE_MEDIUM_26,
    TABLE_STYLE_MEDIUM_27,
    TABLE_STYLE_MEDIUM_28,
    TABLE_STYLE_DARK_1,
    TABLE_STYLE_DARK_2,
    TABLE_STYLE_DARK_3,
    TABLE_STYLE_DARK_4,
    TABLE_STYLE_DARK_5,
    TABLE_STYLE_DARK_6,
    TABLE_STYLE_DARK_7,
    TABLE_STYLE_DARK_8,
    TABLE_STYLE_DARK_9,
    TABLE_STYLE_DARK_10,
    TABLE_STYLE_DARK_11;

    private final String excelName = Stream.of(name().split("_"))
        .map(word -> word.charAt(0) + word.substring(1).toLowerCase(Locale.ROOT))
        .collect(Collectors.joining());

    /** The name of the style in an Excel file, such as "TableStyleMedium2". */
    @Override
    public String toString() {
        return excelName;
    }
}
