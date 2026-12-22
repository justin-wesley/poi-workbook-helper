package com.wesleyhome.poi.api;

import com.wesleyhome.test.jupiter.annotations.GeneratedParametersTest;
import com.wesleyhome.test.jupiter.annotations.GenerationStrategy;
import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellRangeAddress;
import org.junit.jupiter.api.Test;

import java.io.IOException;
import java.util.EnumMap;
import java.util.List;
import java.util.Map;

import static com.wesleyhome.poi.api.CellNameHelper.convertToCell;
import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;

class BorderTest {

    enum Side {TOP, BOTTOM, LEFT, RIGHT}

    @GeneratedParametersTest(strategy = GenerationStrategy.PAIRWISE)
    void appliesToOneSideOnly(WorkbookType type, Side side, BorderStyle border, boolean named) {
        SheetGenerator generator = WorkbookGenerator.createSheet(type);
        CellGenerator cell = generator.nextCell();
        if (named) {
            CellStyler styler = generator.cellStyler().reset();
            switch (side) {
                case TOP -> styler.withTopBorder(border, IndexedColors.RED);
                case BOTTOM -> styler.withBottomBorder(border, IndexedColors.RED);
                case LEFT -> styler.withLeftBorder(border, IndexedColors.RED);
                case RIGHT -> styler.withRightBorder(border, IndexedColors.RED);
            }
            styler.as("border");
            cell.usingStyle("border");
        } else {
            switch (side) {
                case TOP -> cell.withTopBorder(border, IndexedColors.RED);
                case BOTTOM -> cell.withBottomBorder(border, IndexedColors.RED);
                case LEFT -> cell.withLeftBorder(border, IndexedColors.RED);
                case RIGHT -> cell.withRightBorder(border, IndexedColors.RED);
            }
        }

        CellStyle style = styleOfA1(generator);
        Map<Side, BorderStyle> borders = new EnumMap<>(Map.of(
            Side.TOP, style.getBorderTop(), Side.BOTTOM, style.getBorderBottom(),
            Side.LEFT, style.getBorderLeft(), Side.RIGHT, style.getBorderRight()));
        Map<Side, Short> colors = Map.of(
            Side.TOP, style.getTopBorderColor(), Side.BOTTOM, style.getBottomBorderColor(),
            Side.LEFT, style.getLeftBorderColor(), Side.RIGHT, style.getRightBorderColor());
        assertThat(borders.remove(side)).isEqualTo(border);
        assertThat(colors.get(side)).isEqualTo(IndexedColors.RED.getIndex());
        assertThat(borders.values()).containsOnly(BorderStyle.NONE);
    }

    static boolean appliesToOneSideOnly_filter(BorderStyle border) {
        return border != BorderStyle.NONE;
    }

    @Test
    void appliesToAllSides() {
        SheetGenerator generator = WorkbookGenerator.createSheet();
        generator.nextCell().withAllBorders(BorderStyle.HAIR, IndexedColors.RED);

        CellStyle style = styleOfA1(generator);
        assertThat(List.of(style.getBorderTop(), style.getBorderBottom(), style.getBorderLeft(), style.getBorderRight()))
            .containsOnly(BorderStyle.HAIR);
        assertThat(List.of(style.getTopBorderColor(), style.getBottomBorderColor(), style.getLeftBorderColor(),
            style.getRightBorderColor())).containsOnly(IndexedColors.RED.getIndex());
    }

    @GeneratedParametersTest
    void goesAroundMergedCells(WorkbookType type, boolean innerCellTouched, boolean innerCellStyled) {
        SheetGenerator generator = WorkbookGenerator.createSheet(type);
        generator.cell("A1").mergeWithNextXCells(2)
            .withTopBorder(BorderStyle.THIN, IndexedColors.RED)
            .withBottomBorder(BorderStyle.THICK, IndexedColors.BLUE)
            .withLeftBorder(BorderStyle.DASHED, IndexedColors.GREEN)
            .withRightBorder(BorderStyle.DOUBLE, IndexedColors.ORANGE)
            .withBackgroundColor(IndexedColors.YELLOW);
        if (innerCellTouched) {
            generator.cell("B1");
            generator.cell("C1");
        }
        if (innerCellStyled) {
            generator.cell("C1").withAllBorders(BorderStyle.HAIR, IndexedColors.PINK);
        }

        Sheet sheet = saveAndReopen(generator.createWorkbook()).getSheetAt(0);
        for (String name : List.of("A1", "B1", "C1")) {
            CellStyle style = convertToCell(sheet, name).getCellStyle();
            assertThat(style.getBorderTop()).isEqualTo(BorderStyle.THIN);
            assertThat(style.getTopBorderColor()).isEqualTo(IndexedColors.RED.getIndex());
            assertThat(style.getBorderBottom()).isEqualTo(BorderStyle.THICK);
            assertThat(style.getBottomBorderColor()).isEqualTo(IndexedColors.BLUE.getIndex());
        }
        CellStyle first = convertToCell(sheet, "A1").getCellStyle();
        CellStyle last = convertToCell(sheet, "C1").getCellStyle();
        assertThat(first.getFillForegroundColor()).isEqualTo(IndexedColors.YELLOW.getIndex());
        assertThat(first.getBorderLeft()).isEqualTo(BorderStyle.DASHED);
        assertThat(first.getLeftBorderColor()).isEqualTo(IndexedColors.GREEN.getIndex());
        assertThat(first.getBorderRight()).isEqualTo(BorderStyle.NONE);
        assertThat(last.getBorderLeft()).isEqualTo(BorderStyle.NONE);
        assertThat(last.getBorderRight()).isEqualTo(BorderStyle.DOUBLE);
        assertThat(last.getRightBorderColor()).isEqualTo(IndexedColors.ORANGE.getIndex());
    }

    @Test
    void goesAroundARangeOfAFinishedWorkbook() throws IOException {
        SheetGenerator generator = WorkbookGenerator.createSheet();
        generator.cellStyler().reset().withBackgroundColor(IndexedColors.YELLOW)
            .withTopBorder(BorderStyle.THIN, IndexedColors.RED)
            .withBottomBorder(BorderStyle.THICK, IndexedColors.BLUE)
            .withLeftBorder(BorderStyle.DASHED, IndexedColors.GREEN)
            .withRightBorder(BorderStyle.DOUBLE, IndexedColors.ORANGE).as("box")
            .reset().withTopBorder(BorderStyle.THIN, (IndexedColors) null).as("line");
        try (Workbook workbook = generator.createWorkbook()) {
            Sheet sheet = workbook.getSheetAt(0);
            generator.cellStyler().applyCellStyle(CellRangeAddress.valueOf("B2:D4"), sheet, "box");
            generator.cellStyler().applyCellStyle(CellRangeAddress.valueOf("F2:G3"), sheet, "line");

            CellStyle first = convertToCell(sheet, "B2").getCellStyle();
            assertThat(first.getFillForegroundColor()).isEqualTo(IndexedColors.YELLOW.getIndex());
            assertThat(first.getBorderTop()).isEqualTo(BorderStyle.THIN);
            assertThat(first.getTopBorderColor()).isEqualTo(IndexedColors.RED.getIndex());
            assertThat(first.getBorderLeft()).isEqualTo(BorderStyle.DASHED);
            assertThat(first.getLeftBorderColor()).isEqualTo(IndexedColors.GREEN.getIndex());
            assertThat(first.getBorderBottom()).isEqualTo(BorderStyle.NONE);
            assertThat(first.getBorderRight()).isEqualTo(BorderStyle.NONE);
            CellStyle last = convertToCell(sheet, "D4").getCellStyle();
            assertThat(last.getBorderBottom()).isEqualTo(BorderStyle.THICK);
            assertThat(last.getBottomBorderColor()).isEqualTo(IndexedColors.BLUE.getIndex());
            assertThat(last.getBorderRight()).isEqualTo(BorderStyle.DOUBLE);
            assertThat(last.getRightBorderColor()).isEqualTo(IndexedColors.ORANGE.getIndex());
            assertThat(last.getBorderTop()).isEqualTo(BorderStyle.NONE);
            assertThat(convertToCell(sheet, "G2").getCellStyle().getBorderTop()).isEqualTo(BorderStyle.THIN);
        }
    }

    private static CellStyle styleOfA1(SheetGenerator generator) {
        return convertToCell(saveAndReopen(generator.createWorkbook()).getSheetAt(0), "A1").getCellStyle();
    }
}
