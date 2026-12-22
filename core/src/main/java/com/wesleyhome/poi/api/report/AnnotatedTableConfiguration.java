package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.TableConfiguration;
import com.wesleyhome.poi.api.TableStyle;
import com.wesleyhome.poi.api.report.annotations.TotalsRowFunction;

import java.util.List;

/** The table that the annotations of a report class describe. */
record AnnotatedTableConfiguration(TableStyle getTableStyle, List<TotalsRowFunction> getTotalRowFunctions) implements TableConfiguration {
}
