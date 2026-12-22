package com.wesleyhome.poi.kotlin

import com.wesleyhome.poi.kotlin.samples.*
import org.junit.jupiter.api.Test
import java.nio.file.Files
import java.nio.file.Path
import java.time.LocalDate
import java.time.YearMonth

/** Writes the samples to build/samples. The real tests come with the rest of the DSL. */
class SamplesTest {
    private val directory: Path = Files.createDirectories(Path.of("build/samples"))

    @Test
    fun `every sample can be written`() {
        invoice(listOf(Item("Desk", 2, 249.5), Item("Lamp", 3, 39.0)), 0.1).writeTo(directory.resolve("invoice.xlsx"))
        sales(listOf(Sale("North", LocalDate.of(2026, 1, 5), 4, 300.0), Sale("South", LocalDate.of(2026, 1, 9), 1, 950.0)))
            .writeTo(directory.resolve("sales.xlsx"))
        orders(listOf(Order("A 1", "Ann", 2, 9.5), Order("A 2", null, 1, 20.0)), listOf(Customer("Ann", null), Customer("Bo", "Oslo")))
            .writeTo(directory.resolve("orders.xlsx"))
        timesheet(listOf("Ann", "Bo", "Cy")).writeTo(directory.resolve("timesheet.xlsx"))
        budget(mapOf("Jan" to listOf("Rent" to 900, "Food" to 300), "Feb" to listOf("Rent" to 900)), 0.9).writeTo(directory.resolve("budget.xlsx"))
        status(mapOf("Mail" to true, "Web" to false, "Print" to null)).writeTo(directory.resolve("status.xlsx"))
        calendar(YearMonth.of(2026, 12)).writeTo(directory.resolve("calendar.xlsx"))
        mixed().writeTo(directory.resolve("mixed.xlsx"))
    }
}
