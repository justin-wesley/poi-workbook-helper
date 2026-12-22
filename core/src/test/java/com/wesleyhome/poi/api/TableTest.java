package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.internal.DefaultTableConfiguration;
import org.junit.jupiter.api.Test;

import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;

class TableTest {

    @Test
    void refusesATableWithOnlyAHeader() {
        CellGenerator table = WorkbookGenerator.createSheet("Report").nextCell().startTable().havingValue("Header")
            .endTable(DefaultTableConfiguration.builder().tableStyle(TableStyle.TABLE_STYLE_LIGHT_1).build());

        assertThatIllegalArgumentException().isThrownBy(table::createWorkbook).withMessageContaining("Report");
    }
}
