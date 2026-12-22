package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.internal.CellStyleSpec.Background;
import com.wesleyhome.poi.api.internal.CellStyleSpec.Border;
import com.wesleyhome.poi.api.internal.CellStyleSpec.Borders;
import com.wesleyhome.poi.api.internal.CellStyleSpec.Font;
import com.wesleyhome.poi.api.RgbColor;
import com.wesleyhome.poi.api.Styleable;
import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.IndexedColors;

import java.util.function.UnaryOperator;

/** Turns every styling method into a change of a {@link CellStyleSpec}. */
interface SpecStyleable<T extends Styleable<T>> extends Styleable<T> {

    int MAX_FONT_SIZE = 409;

    /** Replaces the styling so far. */
    T change(UnaryOperator<CellStyleSpec> change);

    private T changeFont(UnaryOperator<Font> change) {
        return change(style -> style.withFont(change.apply(style.font())));
    }

    private T changeBorders(UnaryOperator<Borders> change) {
        return change(style -> style.withBorders(change.apply(style.borders())));
    }

    /** Does not check the format. */
    private T withKnownFormat(String format) {
        return change(style -> style.withNumberFormat(format));
    }

    @Override
    default T withNumberFormat(String format) {
        NumberFormatRules.check(format);
        // An empty one hides the value in an .xls file, but not in an .xlsx file.
        return withKnownFormat(format.isEmpty() ? "General" : format);
    }

    @Override
    default T withHorizontalAlignment(HorizontalAlignment horizontalAlignment) {
        return change(style -> style.withAlignment(horizontalAlignment));
    }

    @Override
    default T withWrappedText() {
        return change(style -> style.withWrappedText(true));
    }

    @Override
    default T withoutWrappedText() {
        return change(style -> style.withWrappedText(false));
    }

    @Override
    default T withDateFormat() {
        return withKnownFormat("m/d/yy");
    }

    @Override
    default T withDateTimeFormat() {
        return withKnownFormat("m/d/yy h:mm AM/PM");
    }

    @Override
    default T withIntegerFormat() {
        return withKnownFormat("0");
    }

    @Override
    default T withNumericFormat() {
        return withKnownFormat("#,##0.00");
    }

    @Override
    default T withCurrencyFormat() {
        return withKnownFormat("\"$\"#,##0_);(\"$\"#,##0)");
    }

    @Override
    default T withAccountingFormat() {
        return withKnownFormat("_(\"$\"* #,##0.00_);_(\"$\"* (#,##0.00);_(\"$\"* \"-\"??_);_(@_)");
    }

    @Override
    default T withFractionFormat() {
        return withKnownFormat("# ?/?");
    }

    @Override
    default T withScientificFormat() {
        return withKnownFormat("0.00E+00");
    }

    @Override
    default T withZipCodeFormat() {
        return withKnownFormat("[<=99999]00000;00000-0000");
    }

    @Override
    default T withBackgroundColor(IndexedColors color) {
        return withBackgroundColor(StyleColor.of(color));
    }

    @Override
    default T withBackgroundColor(RgbColor color) {
        return withBackgroundColor(StyleColor.of(color));
    }

    private T withBackgroundColor(StyleColor color) {
        return change(style -> style.withBackground(color == null ? null : new Background(color)));
    }

    @Override
    default T withNoBackgroundColor() {
        return change(style -> style.withBackground(Background.NONE));
    }

    @Override
    default T withFontColor(IndexedColors color) {
        return withFontColor(StyleColor.of(color));
    }

    @Override
    default T withFontColor(RgbColor color) {
        return withFontColor(StyleColor.of(color));
    }

    private T withFontColor(StyleColor color) {
        return changeFont(font -> font.withColor(color));
    }

    @Override
    default T withFontSize(int fontSize) {
        if (fontSize < 1 || fontSize > MAX_FONT_SIZE) {
            throw new IllegalArgumentException(String.format("Excel allows font sizes of 1 to %d, not %d", MAX_FONT_SIZE, fontSize));
        }
        return changeFont(font -> font.withSize(fontSize));
    }

    @Override
    default T withBoldFont() {
        return changeFont(font -> font.withBold(true));
    }

    @Override
    default T notBold() {
        return changeFont(font -> font.withBold(false));
    }

    @Override
    default T withItalicFont() {
        return changeFont(font -> font.withItalic(true));
    }

    @Override
    default T notItalic() {
        return changeFont(font -> font.withItalic(false));
    }

    @Override
    default T withUnderline() {
        return changeFont(font -> font.withUnderlined(true));
    }

    @Override
    default T notUnderlined() {
        return changeFont(font -> font.withUnderlined(false));
    }

    @Override
    default T withAllBorders(BorderStyle borderStyle, IndexedColors color) {
        return withAllBorders(borderStyle, StyleColor.of(color));
    }

    @Override
    default T withAllBorders(BorderStyle borderStyle, RgbColor color) {
        return withAllBorders(borderStyle, StyleColor.of(color));
    }

    private T withAllBorders(BorderStyle borderStyle, StyleColor color) {
        Border border = new Border(borderStyle, color);
        return changeBorders(borders -> new Borders(border, border, border, border));
    }

    @Override
    default T withTopBorder(BorderStyle borderStyle, IndexedColors color) {
        return withTopBorder(borderStyle, StyleColor.of(color));
    }

    @Override
    default T withTopBorder(BorderStyle borderStyle, RgbColor color) {
        return withTopBorder(borderStyle, StyleColor.of(color));
    }

    private T withTopBorder(BorderStyle borderStyle, StyleColor color) {
        return changeBorders(borders -> borders.withTop(new Border(borderStyle, color)));
    }

    @Override
    default T withBottomBorder(BorderStyle borderStyle, IndexedColors color) {
        return withBottomBorder(borderStyle, StyleColor.of(color));
    }

    @Override
    default T withBottomBorder(BorderStyle borderStyle, RgbColor color) {
        return withBottomBorder(borderStyle, StyleColor.of(color));
    }

    private T withBottomBorder(BorderStyle borderStyle, StyleColor color) {
        return changeBorders(borders -> borders.withBottom(new Border(borderStyle, color)));
    }

    @Override
    default T withLeftBorder(BorderStyle borderStyle, IndexedColors color) {
        return withLeftBorder(borderStyle, StyleColor.of(color));
    }

    @Override
    default T withLeftBorder(BorderStyle borderStyle, RgbColor color) {
        return withLeftBorder(borderStyle, StyleColor.of(color));
    }

    private T withLeftBorder(BorderStyle borderStyle, StyleColor color) {
        return changeBorders(borders -> borders.withLeft(new Border(borderStyle, color)));
    }

    @Override
    default T withRightBorder(BorderStyle borderStyle, IndexedColors color) {
        return withRightBorder(borderStyle, StyleColor.of(color));
    }

    @Override
    default T withRightBorder(BorderStyle borderStyle, RgbColor color) {
        return withRightBorder(borderStyle, StyleColor.of(color));
    }

    private T withRightBorder(BorderStyle borderStyle, StyleColor color) {
        return changeBorders(borders -> borders.withRight(new Border(borderStyle, color)));
    }
}
