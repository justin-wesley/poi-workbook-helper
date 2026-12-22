package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.internal.CellStyleSpec.Background;
import com.wesleyhome.poi.api.internal.CellStyleSpec.Border;
import com.wesleyhome.poi.api.internal.CellStyleSpec.Borders;
import com.wesleyhome.poi.api.internal.CellStyleSpec.Font;
import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.junit.jupiter.api.Test;

import static com.wesleyhome.poi.api.internal.CellStyleSpec.EMPTY;
import static org.assertj.core.api.Assertions.assertThat;

class CellStyleSpecTest {

    private static final CellStyleSpec RED = everything(HorizontalAlignment.LEFT, true, "0", StyleColor.of(IndexedColors.RED), 10, BorderStyle.THIN);
    private static final CellStyleSpec BLUE = everything(HorizontalAlignment.RIGHT, false, "0.00", StyleColor.of(IndexedColors.BLUE), 20, BorderStyle.THICK);

    @Test
    void takesEverythingThatTheUpperStyleSays() {
        assertThat(RED.merge(BLUE)).isEqualTo(BLUE);
        assertThat(EMPTY.merge(BLUE)).isEqualTo(BLUE);
    }

    @Test
    void keepsWhatTheUpperStyleDoesNotSay() {
        assertThat(RED.merge(EMPTY)).isEqualTo(RED);
        CellStyleSpec bold = EMPTY.withFont(Font.EMPTY.withBold(false));
        assertThat(RED.merge(bold)).isEqualTo(RED.withFont(RED.font().withBold(false)));
    }

    @Test
    void mergesTheStyleAndTheColorOfABorderSeparately() {
        CellStyleSpec thin = EMPTY.withBorders(Borders.EMPTY.withTop(new Border(BorderStyle.THIN, null)));
        CellStyleSpec red = EMPTY.withBorders(Borders.EMPTY.withTop(new Border(null, StyleColor.of(IndexedColors.RED))));

        assertThat(thin.merge(red)).isEqualTo(red.merge(thin))
            .isEqualTo(EMPTY.withBorders(Borders.EMPTY.withTop(new Border(BorderStyle.THIN, StyleColor.of(IndexedColors.RED)))));
    }

    @Test
    void looksLikeNothingWhenItOnlyTurnsThingsOff() {
        CellStyleSpec off = new CellStyleSpec(null, false, null, Background.NONE, new Font(null, null, false, false, false), null);

        assertThat(off.resolved()).isEqualTo(EMPTY);
        assertThat(RED.resolved()).isEqualTo(RED);
    }

    private static CellStyleSpec everything(HorizontalAlignment alignment, boolean on, String format, StyleColor color,
                                            int size, BorderStyle borderStyle) {
        Border border = new Border(borderStyle, color);
        return new CellStyleSpec(alignment, on, format, new Background(color), new Font(color, size, on, on, on),
            new Borders(border, border, border, border));
    }
}
