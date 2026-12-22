package com.wesleyhome.poi.api.report.annotations;

import com.wesleyhome.poi.api.report.ReportGenerator;
import org.junit.jupiter.api.Test;

import java.util.List;

import static org.assertj.core.api.Assertions.assertThat;

class PlainRecordElsewhereTest {

    private record Hidden(String name) {
    }

    /** The library is in another package, like this class to its users. */
    @Test
    void readsARecordThatIsNotPublic() {
        assertThat(ReportGenerator.createReport(List.of(new Hidden("Ada")), Hidden.class).createWorkbook()
            .getSheet("Hidden").getRow(3).getCell(0).getStringCellValue()).isEqualTo("Ada");
    }
}
