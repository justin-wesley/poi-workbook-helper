package com.wesleyhome.poi.kotlin

import org.assertj.core.api.Assertions.assertThat
import org.junit.jupiter.api.Test
import java.util.stream.Stream

/** The class of a report follows from its records, also if a builder makes them. */
class ReportInferenceTest {
    data class City(val name: String)

    private val oslo = City("Oslo")

    private fun assertReport(block: WorkbookScope.() -> Unit) {
        assertThat(workbook(block = block).reopen().getSheet("City").contents()).containsEntry("A3", "NAME").containsEntry("A4", "Oslo")
    }

    @Test
    fun `from a builder`() {
        assertReport { report(buildList { add(oslo) }) }
        assertReport { report(Iterable { iterator { yield(oslo) } }) }
        assertReport { streamedReport(buildList { add(oslo) }) }
        assertReport { streamedReport(sequence { yield(oslo) }) }
        assertReport { streamedReport(Iterable { iterator { yield(oslo) } }) }
        assertReport { streamedReportFrom({ buildList { add(oslo) }.stream() }) }
    }

    @Test
    fun `from the type of the records or an argument`() {
        val records: Collection<City> = setOf(oslo)
        assertReport { report(records) }
        assertReport { report<City>(records) }
        assertReport { streamedReport(records) }
        assertReport { streamedReport<City>(records) }
        assertReport { streamedReport<City>(records.asSequence()) }
        assertReport { streamedReportFrom({ records.stream() }) }
        assertReport { streamedReportFrom(records::stream) }
        assertReport { streamedReportFrom { Stream.of(oslo) } }
        assertReport { streamedReportFrom<City>({ records.stream() }) }
    }
}
