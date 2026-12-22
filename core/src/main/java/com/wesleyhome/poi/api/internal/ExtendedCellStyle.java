package com.wesleyhome.poi.api.internal;

import lombok.*;
import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.VerticalAlignment;

import java.util.function.Consumer;
import java.util.function.Function;
import java.util.function.Supplier;

import static lombok.AccessLevel.PACKAGE;

/**
 * This will hold all the cell style information and can be used to manage cell styles for the workbook
 */
@Getter
@AllArgsConstructor(access = PACKAGE)
@NoArgsConstructor(access = PACKAGE)
@EqualsAndHashCode
@Builder(toBuilder = true)
@ToString
public class ExtendedCellStyle {

    private HorizontalAlignment horizontalAlignment;
    private BorderStyle topBorderStyle;
    private IndexedColors topBorderColor;
    private BorderStyle bottomBorderStyle;
    private IndexedColors bottomBorderColor;
    private BorderStyle leftBorderStyle;
    private IndexedColors leftBorderColor;
    private BorderStyle rightBorderStyle;
    private IndexedColors rightBorderColor;
    private Short dataFormat;
    private String dataFormatString;
    private IndexedColors backgroundColor;
    private IndexedColors fontColor;
    private String fontName;
    private Integer fontHeightInPoints;
    // Null means that the style does not say, so that merging keeps what the other style says.
    @Getter(AccessLevel.NONE)
    private Boolean italic;
    @Getter(AccessLevel.NONE)
    private Boolean bold;
    @Getter(AccessLevel.NONE)
    private Boolean wrappedText;
    private VerticalAlignment verticalAlignment;
    private boolean immutable;
    @Getter(AccessLevel.NONE)
    private Boolean underline;
    /** True when the background was removed, as opposed to never set. */
    @Getter(AccessLevel.NONE)
    private boolean backgroundCleared;

    public boolean isItalic() {
        return Boolean.TRUE.equals(italic);
    }

    public boolean isBold() {
        return Boolean.TRUE.equals(bold);
    }

    public boolean isWrappedText() {
        return Boolean.TRUE.equals(wrappedText);
    }

    public boolean isUnderline() {
        return Boolean.TRUE.equals(underline);
    }

    ExtendedCellStyle withHorizontalAlignment(HorizontalAlignment horizontalAlignment) {
        return checkImmutable(t -> this.horizontalAlignment = horizontalAlignment);
    }

    private ExtendedCellStyle checkImmutable(Consumer<ExtendedCellStyle> consumer) {
        if (immutable) {
            throw new IllegalArgumentException("Cannot update an immutable style");
        }
        consumer.accept(this);
        return this;
    }

    ExtendedCellStyle withWrappedText() {
        return checkImmutable(t -> t.wrappedText = true);
    }

    ExtendedCellStyle withoutWrappedText() {
        return checkImmutable(t -> t.wrappedText = false);
    }

    private ExtendedCellStyle withVerticalAlignment(VerticalAlignment verticalAlignment) {
        return checkImmutable(t -> t.verticalAlignment = verticalAlignment);
    }

    ExtendedCellStyle withTopBorder(BorderStyle topBorderStyle, IndexedColors topBorderColor) {
        return checkImmutable(t -> {
            t.topBorderStyle = topBorderStyle;
            t.topBorderColor = topBorderColor;
        });
    }

    ExtendedCellStyle withBottomBorder(BorderStyle bottomBorderStyle, IndexedColors bottomBorderColor) {
        return checkImmutable(t -> {
            t.bottomBorderStyle = bottomBorderStyle;
            t.bottomBorderColor = bottomBorderColor;
        });
    }

    ExtendedCellStyle withLeftBorder(BorderStyle leftBorderStyle, IndexedColors leftBorderColor) {
        return checkImmutable(t -> {
            t.leftBorderStyle = leftBorderStyle;
            t.leftBorderColor = leftBorderColor;
        });
    }

    ExtendedCellStyle withRightBorder(BorderStyle rightBorderStyle, IndexedColors rightBorderColor) {
        return checkImmutable(t -> {
            t.rightBorderStyle = rightBorderStyle;
            t.rightBorderColor = rightBorderColor;
        });
    }

    ExtendedCellStyle withBackgroundColor(IndexedColors backgroundColor) {
        return checkImmutable(t -> {
            t.backgroundColor = backgroundColor;
            t.backgroundCleared = false;
        });
    }

    public ExtendedCellStyle noBackgroundColor() {
        return checkImmutable(t -> {
            t.backgroundColor = null;
            t.backgroundCleared = true;
        });
    }


    // Font Properties
    ExtendedCellStyle withFontColor(IndexedColors fontColor) {
        return checkImmutable(t -> t.fontColor = fontColor);
    }

    ExtendedCellStyle withFontSize(int fontHeightInPoints) {
        return checkImmutable(t -> t.fontHeightInPoints = fontHeightInPoints);
    }

    ExtendedCellStyle withBoldFont() {
        return checkImmutable(t -> t.bold = true);
    }

    public ExtendedCellStyle withItalicFont() {
        return checkImmutable(t -> t.italic = true);
    }


    public ExtendedCellStyle withUnderline() {
        return checkImmutable(t->t.underline = true);
    }


    ExtendedCellStyle withoutBold() {
        return checkImmutable(t -> t.bold = false);
    }

    ExtendedCellStyle withFontName(String fontName) {
        return checkImmutable(t -> t.fontName = fontName);
    }

    public ExtendedCellStyle withDataFormat(int index) {
        return checkImmutable(t -> {
            t.dataFormatString = null;
            t.dataFormat = (short)index;
        });
    }

    public ExtendedCellStyle withDataFormatString(String dfs) {
        return checkImmutable(t -> {
            t.dataFormat = null;
            t.dataFormatString = dfs;
        });
    }

    void markImmutable() {
        this.immutable = true;
    }

    public ExtendedCellStyle copy() {
        return toBuilder()
            .immutable(false)
            .build();
    }

    ExtendedCellStyle withoutBorders() {
        return toBuilder()
            .topBorderStyle(null).topBorderColor(null)
            .bottomBorderStyle(null).bottomBorderColor(null)
            .leftBorderStyle(null).leftBorderColor(null)
            .rightBorderStyle(null).rightBorderColor(null)
            .build();
    }

    /** The style of one of several merged cells next to each other, of which only the first one's content is shown. */
    ExtendedCellStyle partOfMergedCells(boolean first, boolean last) {
        ExtendedCellStyleBuilder b = first ? withoutBorders().toBuilder() : builder();
        b.topBorderStyle(topBorderStyle).topBorderColor(topBorderColor)
            .bottomBorderStyle(bottomBorderStyle).bottomBorderColor(bottomBorderColor);
        if (first) {
            b.leftBorderStyle(leftBorderStyle).leftBorderColor(leftBorderColor);
        }
        if (last) {
            b.rightBorderStyle(rightBorderStyle).rightBorderColor(rightBorderColor);
        }
        return b.build();
    }

    /** Without the differences that only matter for merging, so that styles that look the same are equal. */
    ExtendedCellStyle resolved() {
        return toBuilder()
            .immutable(false)
            .backgroundCleared(false)
            .bold(isBold())
            .italic(isItalic())
            .underline(isUnderline())
            .wrappedText(isWrappedText())
            .build();
    }

    /** Returns this style with everything that the other style sets, or explicitly turns off, on top. */
    public ExtendedCellStyle merge(ExtendedCellStyle c) {
        ExtendedCellStyleBuilder b = this.toBuilder();
        if (c.backgroundColor != null || c.backgroundCleared) {
            b.backgroundColor(c.backgroundColor).backgroundCleared(c.backgroundCleared);
        }
        if (c.dataFormat != null || c.dataFormatString != null) {
            b.dataFormat(c.dataFormat).dataFormatString(c.dataFormatString);
        }
        applyIf(b::bold, () -> c.bold)
            .applyIf(b::bottomBorderColor, c::getBottomBorderColor)
            .applyIf(b::bottomBorderStyle, c::getBottomBorderStyle)
            .applyIf(b::fontColor, c::getFontColor)
            .applyIf(b::fontHeightInPoints, c::getFontHeightInPoints)
            .applyIf(b::fontName, c::getFontName)
            .applyIf(b::horizontalAlignment, c::getHorizontalAlignment)
            .applyIf(b::italic, () -> c.italic)
            .applyIf(b::underline, () -> c.underline)
            .applyIf(b::leftBorderColor, c::getLeftBorderColor)
            .applyIf(b::leftBorderStyle, c::getLeftBorderStyle)
            .applyIf(b::rightBorderColor, c::getRightBorderColor)
            .applyIf(b::rightBorderStyle, c::getRightBorderStyle)
            .applyIf(b::topBorderColor, c::getTopBorderColor)
            .applyIf(b::topBorderStyle, c::getTopBorderStyle)
            .applyIf(b::verticalAlignment, c::getVerticalAlignment)
            .applyIf(b::wrappedText, () -> c.wrappedText);
        return b.build();
    }

    private <T> ExtendedCellStyle applyIf(Function<T, ExtendedCellStyleBuilder> consumer, Supplier<T> supplier) {
        if (supplier.get() != null) {
            consumer.apply(supplier.get());
        }
        return this;
    }

    /** Lombok fills this in. It is declared because Javadoc does not see what Lombok generates. */
    public static class ExtendedCellStyleBuilder {
    }
}
