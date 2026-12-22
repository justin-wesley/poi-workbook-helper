package com.wesleyhome.poi.api.internal;

import org.apache.poi.hssf.usermodel.HSSFPalette;
import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.HorizontalAlignment;

/**
 * How a cell looks, independent of any workbook. A component that is null does not say anything, so it leaves what an
 * earlier style says when styles are put on top of each other.
 *
 * @param alignment    where the text goes within the width of the cell
 * @param wrappedText  whether long text continues on another line
 * @param numberFormat a number format of Excel, such as {@code #,##0.00}
 * @param background   the color behind the text
 * @param font         the look of the text, never null
 * @param borders      the lines around the cell, never null
 */
public record CellStyleSpec(HorizontalAlignment alignment, Boolean wrappedText, String numberFormat,
                            Background background, Font font, Borders borders) {

    /** Says nothing at all. */
    public static final CellStyleSpec EMPTY = new CellStyleSpec(null, null, null, null, null, null);

    /** Takes null for a font or borders that say nothing. */
    public CellStyleSpec {
        font = either(font, Font.EMPTY);
        borders = either(borders, Borders.EMPTY);
    }

    /** Returns this style with everything that the other one says on top. */
    public CellStyleSpec merge(CellStyleSpec top) {
        return new CellStyleSpec(either(top.alignment, alignment), either(top.wrappedText, wrappedText),
            either(top.numberFormat, numberFormat), either(top.background, background),
            font.merge(top.font), borders.merge(top.borders));
    }

    /** Returns this style with another alignment. */
    public CellStyleSpec withAlignment(HorizontalAlignment alignment) {
        return new CellStyleSpec(alignment, wrappedText, numberFormat, background, font, borders);
    }

    /** Returns this style with or without wrapped text. */
    public CellStyleSpec withWrappedText(Boolean wrappedText) {
        return new CellStyleSpec(alignment, wrappedText, numberFormat, background, font, borders);
    }

    /** Returns this style with another number format. */
    public CellStyleSpec withNumberFormat(String numberFormat) {
        return new CellStyleSpec(alignment, wrappedText, numberFormat, background, font, borders);
    }

    /** Returns this style with another background. */
    public CellStyleSpec withBackground(Background background) {
        return new CellStyleSpec(alignment, wrappedText, numberFormat, background, font, borders);
    }

    /** Returns this style with another font. */
    public CellStyleSpec withFont(Font font) {
        return new CellStyleSpec(alignment, wrappedText, numberFormat, background, font, borders);
    }

    /** Returns this style with other borders. */
    public CellStyleSpec withBorders(Borders borders) {
        return new CellStyleSpec(alignment, wrappedText, numberFormat, background, font, borders);
    }

    /**
     * Returns this style without what it only says to turn something of an earlier style off. Two styles look the same
     * if this is equal for both.
     */
    public CellStyleSpec resolved() {
        return new CellStyleSpec(alignment, trueOrNull(wrappedText), numberFormat,
            Background.NONE.equals(background) ? null : background,
            new Font(font.color, font.size, trueOrNull(font.bold), trueOrNull(font.italic), trueOrNull(font.underlined)), borders);
    }

    /** Returns this style with every color replaced by the nearest one that a file in the old format can have. */
    CellStyleSpec in(HSSFPalette palette) {
        return new CellStyleSpec(alignment, wrappedText, numberFormat,
            background == null ? null : new Background(in(background.color, palette)), font.withColor(in(font.color, palette)),
            new Borders(in(borders.top, palette), in(borders.bottom, palette), in(borders.left, palette), in(borders.right, palette)));
    }

    private static StyleColor in(StyleColor color, HSSFPalette palette) {
        return color == null ? null : color.in(palette);
    }

    private static Border in(Border border, HSSFPalette palette) {
        return border == null ? null : new Border(border.style, in(border.color, palette));
    }

    private static Boolean trueOrNull(Boolean value) {
        return Boolean.TRUE.equals(value) ? true : null;
    }

    private static <T> T either(T first, T second) {
        return first != null ? first : second;
    }

    /**
     * The color behind the text.
     *
     * @param color null for no color, whatever an earlier style says
     */
    public record Background(StyleColor color) {

        /** Removes the color of an earlier style. */
        public static final Background NONE = new Background(null);
    }

    /**
     * The look of the text. A component that is null does not say anything.
     *
     * @param color      the color of the text
     * @param size       the height in points
     * @param bold       whether the text is bold
     * @param italic     whether the text is italic
     * @param underlined whether the text has a line below it
     */
    public record Font(StyleColor color, Integer size, Boolean bold, Boolean italic, Boolean underlined) {

        /** Says nothing at all. */
        public static final Font EMPTY = new Font(null, null, null, null, null);

        Font merge(Font top) {
            return new Font(either(top.color, color), either(top.size, size), either(top.bold, bold),
                either(top.italic, italic), either(top.underlined, underlined));
        }

        /** Returns this font with another color. */
        public Font withColor(StyleColor color) {
            return new Font(color, size, bold, italic, underlined);
        }

        /** Returns this font with another height in points. */
        public Font withSize(Integer size) {
            return new Font(color, size, bold, italic, underlined);
        }

        /** Returns this font in bold or not. */
        public Font withBold(Boolean bold) {
            return new Font(color, size, bold, italic, underlined);
        }

        /** Returns this font in italic or not. */
        public Font withItalic(Boolean italic) {
            return new Font(color, size, bold, italic, underlined);
        }

        /** Returns this font with or without an underline. */
        public Font withUnderlined(Boolean underlined) {
            return new Font(color, size, bold, italic, underlined);
        }
    }

    /**
     * The line on one side of a cell. A component that is null does not say anything.
     *
     * @param style how the line is drawn
     * @param color the color of the line
     */
    public record Border(BorderStyle style, StyleColor color) {

        private static Border merge(Border bottom, Border top) {
            return bottom == null || top == null ? either(top, bottom)
                : new Border(either(top.style, bottom.style), either(top.color, bottom.color));
        }
    }

    /**
     * The lines around a cell. A side that is null does not say anything.
     *
     * @param top    the line above the cell
     * @param bottom the line below the cell
     * @param left   the line on the left of the cell
     * @param right  the line on the right of the cell
     */
    public record Borders(Border top, Border bottom, Border left, Border right) {

        /** Says nothing at all. */
        public static final Borders EMPTY = new Borders(null, null, null, null);

        Borders merge(Borders over) {
            return new Borders(Border.merge(top, over.top), Border.merge(bottom, over.bottom),
                Border.merge(left, over.left), Border.merge(right, over.right));
        }

        /** Returns these borders with another line above the cell. */
        public Borders withTop(Border top) {
            return new Borders(top, bottom, left, right);
        }

        /** Returns these borders with another line below the cell. */
        public Borders withBottom(Border bottom) {
            return new Borders(top, bottom, left, right);
        }

        /** Returns these borders with another line on the left of the cell. */
        public Borders withLeft(Border left) {
            return new Borders(top, bottom, left, right);
        }

        /** Returns these borders with another line on the right of the cell. */
        public Borders withRight(Border right) {
            return new Borders(top, bottom, left, right);
        }
    }
}
