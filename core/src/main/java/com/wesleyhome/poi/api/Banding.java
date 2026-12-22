package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.internal.DefaultBanding;
import org.apache.poi.ss.usermodel.IndexedColors;

/**
 * Backgrounds that take turns from row to row, or from column to column, for a range that is not a table. The first row or
 * column gets the first color. With one color, every other one stays as it is, starting with the second.
 *
 * <p>This is conditional formatting: the colors stay in turn when rows are sorted, inserted or deleted, and they cover the
 * background that a cell has itself. In an {@code .xls} file, they are swapped if an odd number of rows or columns is
 * inserted before the range. If ranges overlap, the first one that was given is on top.
 *
 * <pre>{@code sheet.withBanding("A1:D20", Banding.rows(RgbColor.of("#DDEBF7")).skippingHeaderRows(1));}</pre>
 *
 * This interface is not meant to be implemented elsewhere.
 */
public interface Banding {

    /** Gives the first, third and so on row this color. */
    static Banding rows(RgbColor color) {
        return DefaultBanding.of(true, color);
    }

    /** Gives the first, third and so on row this color. */
    static Banding rows(IndexedColors color) {
        return DefaultBanding.of(true, color);
    }

    /** Gives the rows these colors in turn. */
    static Banding rows(RgbColor first, RgbColor second) {
        return DefaultBanding.of(true, first, second);
    }

    /** Gives the rows these colors in turn. */
    static Banding rows(IndexedColors first, IndexedColors second) {
        return DefaultBanding.of(true, first, second);
    }

    /** Gives the first, third and so on column this color. */
    static Banding columns(RgbColor color) {
        return DefaultBanding.of(false, color);
    }

    /** Gives the first, third and so on column this color. */
    static Banding columns(IndexedColors color) {
        return DefaultBanding.of(false, color);
    }

    /** Gives the columns these colors in turn. */
    static Banding columns(RgbColor first, RgbColor second) {
        return DefaultBanding.of(false, first, second);
    }

    /** Gives the columns these colors in turn. */
    static Banding columns(IndexedColors first, IndexedColors second) {
        return DefaultBanding.of(false, first, second);
    }

    /** Leaves out this many rows at the top of the range, and starts below them. */
    Banding skippingHeaderRows(int headerRows);
}
