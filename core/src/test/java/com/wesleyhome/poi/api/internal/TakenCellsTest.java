package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.DefaultTableConfiguration;
import com.wesleyhome.poi.api.TableStyle;
import com.wesleyhome.poi.api.TableTotals;
import com.wesleyhome.poi.api.WorkbookGenerator;
import org.junit.jupiter.api.Test;

import java.io.IOException;
import java.util.List;
import java.util.stream.IntStream;

import static org.assertj.core.api.Assertions.assertThat;

class TakenCellsTest {
    private final DefaultSheetGenerator sheet = (DefaultSheetGenerator) WorkbookGenerator.createSheet();

    /** The columns up to H that are taken. */
    private List<Integer> takenIn(int rowNum) {
        return IntStream.range(0, 8).filter(column -> sheet.isTaken(rowNum, column)).boxed().toList();
    }

    @Test
    void areThoseWithAValue() {
        sheet.cell("B2").havingValue("value").cell("C2").withFormula("1+1").cell("D2");

        assertThat(takenIn(0)).isEmpty();
        assertThat(takenIn(1)).containsExactly(1, 2);
    }

    @Test
    void areCellsUnderMergedOnes() {
        sheet.cell("B1").havingValue("wide").mergeWithNextXCells(2).cell("C1").cell("F1").mergeWithNextXCells(1).cell("A1").mergeWithNextXCells(0);

        assertThat(takenIn(0)).containsExactly(1, 2, 3, 6);
    }

    @Test
    void canBeTheStartOfMergedOnes() {
        sheet.cell("B1").mergeWithNextXCells(2).cell("F1").mergeWithNextXCells(0);

        assertThat(IntStream.range(0, 8).filter(column -> sheet.startsMergedCells(0, column))).containsExactly(1);
        assertThat(sheet.startsMergedCells(1, 1)).isFalse();
    }

    @Test
    void areAlsoTheBlankCellsOfATable() {
        sheet.cell("B1").startTable().havingValue("a").cell("C1").havingValue("b").cell("C2")
            .endTable(new DefaultTableConfiguration(TableStyle.NONE, TableTotals.labeled("Total")));

        for (int row = 0; row < 3; row++) {
            assertThat(takenIn(row)).containsExactly(1, 2);
        }
        assertThat(takenIn(3)).isEmpty();
    }

    @Test
    void areAlsoKnownInAStreamedRow() throws IOException {
        sheet.cell("A1").havingValue("above");
        sheet.streamRows(List.of("item"), (row, item) -> {
            row.cell(2).havingValue(item).mergeWithNextXCells(1);

            assertThat(takenIn(1)).containsExactly(2, 3);
            assertThat(takenIn(0)).containsExactly(0);
            assertThat(sheet.startsMergedCells(1, 2)).isTrue();
        });

        sheet.createWorkbook().close();
        assertThat(takenIn(1)).isEmpty();
    }
}
