package com.wesleyhome.poi.api;

import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Workbook;
import org.junit.jupiter.api.Tag;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.EnumSource;

import java.io.IOException;
import java.util.HashSet;
import java.util.List;
import java.util.Set;
import java.util.function.Consumer;
import java.util.stream.Stream;

import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalStateException;

/** Excel limits the cell styles and fonts of a workbook, so cells that look the same must share them. */
class StyleSharingTest {

    /** Colors that differ from each other in the file. */
    private static final List<IndexedColors> COLORS = Stream.of(IndexedColors.values())
        .filter(color -> color.index >= 8 && color.index < 64).toList();

    private static final HorizontalAlignment[] ALIGNMENTS = HorizontalAlignment.values();

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void needsOneStylePerLookHoweverManyCellsThereAre(WorkbookType type) throws IOException {
        int looks = 5;
        assertThat(stylesAddedBy(type, generator -> {
            for (int row = 0; row < 1_000; row++) {
                generator.nextRow().nextCell().havingValue(row).withBackgroundColor(COLORS.get(row % looks));
            }
        })).isEqualTo(looks);
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void sharesStylesBetweenNamedAndInlineStylingAndBetweenSheets(WorkbookType type) throws IOException {
        assertThat(stylesAddedBy(type, generator -> {
            generator.cellStyler().reset().withBackgroundColor(IndexedColors.RED).withBoldFont().as("alert");
            generator.cellStyler().reset().withBoldFont().withBackgroundColor(IndexedColors.RED).as("same look");
            generator.nextCell().usingStyle("alert");
            generator.nextCell().usingStyle("same look");
            generator.nextCell().withBoldFont().withBackgroundColor(IndexedColors.RED);
            generator.sheet("Other").nextCell().withBackgroundColor(IndexedColors.RED).withBoldFont();
        })).isEqualTo(1);
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void needsAtMostThreeStylesForMergedCellsWithBorders(WorkbookType type) throws IOException {
        assertThat(stylesAddedBy(type, generator -> {
            for (int row = 0; row < 100; row++) {
                CellGenerator cell = generator.nextRow().nextCell().havingValue(row).mergeWithNextXCells(4);
                cell.withAllBorders(BorderStyle.THIN, IndexedColors.BLUE);
            }
        })).isEqualTo(3);
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void sharesFontsBetweenStylesThatDifferInOtherWays(WorkbookType type) throws IOException {
        try (Workbook workbook = workbookWith(type, generator -> {
            for (IndexedColors color : COLORS) {
                generator.nextRow().nextCell().withBoldFont().withBackgroundColor(color);
                generator.row().nextCell().withFontColor(IndexedColors.RED).withFontSize(20).withBackgroundColor(color);
            }
        })) {
            Set<Integer> fonts = new HashSet<>();
            workbook.getSheetAt(0).forEach(row -> row.forEach(cell -> fonts.add(cell.getCellStyle().getFontIndex())));

            assertThat(fonts).hasSize(2);
        }
    }

    @Test
    @Tag("slow")
    void keepsTheLookOfEveryCellPastTheStylesThatFitIntoAShort() throws IOException {
        int looks = Short.MAX_VALUE + 500;
        Workbook reopened = saveAndReopen(workbookWith(WorkbookType.EXCEL_OPEN, generator -> addLooks(generator, looks)));

        int checked = 0;
        for (Row row : reopened.getSheetAt(0)) {
            for (Cell cell : row) {
                int look = (int) cell.getNumericCellValue();
                assertThat(cell.getCellStyle().getFillForegroundColor()).as("look %d", look).isEqualTo(fill(look).index);
                assertThat(cell.getCellStyle().getTopBorderColor()).as("look %d", look).isEqualTo(top(look).index);
                assertThat(cell.getCellStyle().getAlignment()).as("look %d", look).isEqualTo(alignment(look));
                checked++;
            }
        }
        assertThat(checked).isEqualTo(looks);
    }

    @Test
    void saysSoWhenAnXlsFileHasTooManyStyles() {
        assertThatIllegalStateException()
            .isThrownBy(() -> workbookWith(WorkbookType.EXCEL_BIN, generator -> addLooks(generator, 4_100)))
            .withMessageContaining("4000 styles in a .xls workbook");
    }

    @Test
    @Tag("slow")
    void saysSoWhenAnXlsxFileHasTooManyStyles() {
        assertThatIllegalStateException()
            .isThrownBy(() -> workbookWith(WorkbookType.EXCEL_OPEN, generator -> addLooks(generator, 64_100)))
            .withMessageContaining("64000 style in a .xlsx Workbook");
    }

    /** Few borders, because POI compares each new one with all others. */
    private static void addLooks(SheetGenerator generator, int count) {
        for (int look = 0; look < count; look++) {
            RowGenerator row = look % 100 == 0 ? generator.nextRow() : generator.row();
            CellGenerator cell = row.nextCell().havingValue(look).withBackgroundColor(fill(look))
                .withTopBorder(BorderStyle.THIN, top(look)).withHorizontalAlignment(alignment(look));
            if (look / COLORS.size() / ALIGNMENTS.length % 2 == 1) {
                cell.withWrappedText();
            }
            if (look / COLORS.size() / ALIGNMENTS.length / 2 % 2 == 1) {
                cell.withBoldFont();
            }
        }
    }

    private static IndexedColors fill(int look) {
        return COLORS.get(look % COLORS.size());
    }

    private static IndexedColors top(int look) {
        return COLORS.get(look / COLORS.size() / ALIGNMENTS.length / 4);
    }

    private static HorizontalAlignment alignment(int look) {
        return ALIGNMENTS[look / COLORS.size() % ALIGNMENTS.length];
    }

    private static int stylesAddedBy(WorkbookType type, Consumer<SheetGenerator> content) throws IOException {
        try (Workbook empty = workbookWith(type, generator -> { });
             Workbook workbook = workbookWith(type, content)) {
            return workbook.getNumCellStyles() - empty.getNumCellStyles();
        }
    }

    private static Workbook workbookWith(WorkbookType type, Consumer<SheetGenerator> content) {
        SheetGenerator generator = WorkbookGenerator.createSheet(type);
        content.accept(generator);
        return generator.createWorkbook();
    }
}
