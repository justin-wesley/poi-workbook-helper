package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.TableTotals;
import com.wesleyhome.poi.api.internal.DefaultTableTotals.Total;
import com.wesleyhome.poi.api.report.annotations.TotalsRowFunction;
import org.junit.jupiter.api.Test;

import java.util.List;
import java.util.Map;
import java.util.SortedMap;

import static org.assertj.core.api.Assertions.assertThat;

class DefaultTableTotalsTest {

    private static SortedMap<Integer, Total> resolved(TableTotals totals) {
        return ((DefaultTableTotals) totals).resolve(List.of("Region", "Stra\u00DFe", "Amount"));
    }

    @Test
    void placeTheirCellsByHeaderOrPosition() {
        assertThat(resolved(TableTotals.labeled("Total").with("STRASSE", TotalsRowFunction.COUNT).withFormula(2, "1+1")))
            .containsExactly(Map.entry(0, Total.ofLabel("Total")), Map.entry(1, Total.of(TotalsRowFunction.COUNT)), Map.entry(2, Total.ofFormula("=1+1")));
        assertThat(resolved(TableTotals.labeled("Total").with("Region", TotalsRowFunction.NONE))).isEmpty();
    }
}
