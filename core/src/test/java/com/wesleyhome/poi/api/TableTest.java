package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.internal.DefaultTableConfiguration;
import com.wesleyhome.poi.api.internal.TableConfiguration;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.junit.jupiter.api.Test;

import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;

class TableTest {

    private static final TableConfiguration CONFIGURATION =
        DefaultTableConfiguration.builder().tableStyle(TableStyle.TABLE_STYLE_LIGHT_1).build();

    @Test
    void refusesATableWithOnlyAHeader() {
        CellGenerator table = WorkbookGenerator.createSheet("Report").nextCell().startTable().havingValue("Header")
            .endTable(CONFIGURATION);

        assertThatIllegalArgumentException().isThrownBy(table::createWorkbook).withMessageContaining("Report");
    }

    @Test
    void canBeMarkedFromBottomToTop() {
        SheetGenerator generator = WorkbookGenerator.createSheet();
        generator.row(2).nextCell().havingValue("last").startTable();
        generator.row(1).nextCell().havingValue("middle");
        generator.row(0).nextCell().havingValue("Header").endTable(CONFIGURATION);

        XSSFSheet sheet = (XSSFSheet) saveAndReopen(generator.createWorkbook()).getSheetAt(0);

        assertThat(sheet.getTables()).singleElement()
            .satisfies(table -> assertThat(table.getArea().formatAsString()).isEqualTo("A1:A3"));
    }
}
