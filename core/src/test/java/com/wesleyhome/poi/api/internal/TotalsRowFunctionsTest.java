package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.report.annotations.TotalsRowFunction;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;

import static org.assertj.core.api.Assertions.assertThat;

class TotalsRowFunctionsTest {

    /** The names in the file format, as the specification has them. */
    @ParameterizedTest
    @CsvSource({"NONE, none", "SUM, sum", "MIN, min", "MAX, max", "AVERAGE, average", "COUNT, count", "STD_DEV, stdDev"})
    void translatesToTheFileFormat(TotalsRowFunction function, String name) {
        assertThat(TotalsRowFunctions.toFileFormat(function)).hasToString(name);
    }
}
