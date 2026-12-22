package com.wesleyhome.poi.api.internal;

import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.Workbook;

import java.util.regex.Pattern;

/** A text as an .xlsx file has it, where _x0041_ stands for the letter A. POI does this for cells only. */
final class EscapedText {
    /** The underscore that would start the code of a character. */
    private static final Pattern START_OF_CODE = Pattern.compile("_(?=x[0-9A-Fa-f]{4}_)");

    private EscapedText() {
    }

    static String escape(String text) {
        return START_OF_CODE.matcher(text).replaceAll("_x005F_");
    }

    /** Returns the text as it is for an .xls file, which has no such codes. */
    static String in(Workbook workbook, String text) {
        return workbook instanceof HSSFWorkbook ? text : escape(text);
    }
}
