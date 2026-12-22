package com.wesleyhome.poi.examples.kotlin

// readme:start
import com.wesleyhome.poi.api.TableStyle
import com.wesleyhome.poi.kotlin.CellRef
import com.wesleyhome.poi.kotlin.rgb
import com.wesleyhome.poi.kotlin.workbook
import java.nio.file.Path

fun writeSales(file: Path) {
    val sales = mapOf("North" to 1200, "South" to 950, "West" to null)

    workbook {
        val title = style("title") { bold(); fontSize(16); fontColor(rgb("#1F4E79")) }
        val rate: CellRef

        sheet("Rates") {
            row { cell("Euros for a dollar"); rate = cell(0.92) }
        }
        sheet("Sales") {
            row { cell("January sales", title) }
            skipRows()
            table("Sales", TableStyle.TABLE_STYLE_MEDIUM_2) {
                header("Region", "Dollars", "Euros")
                for ((region, amount) in sales) {
                    row {
                        cell(region)
                        val dollars = cell(amount) { currency() }
                        formula("$dollars*$rate") { format("#,##0.00") }
                    }
                }
                totals("Total") { sum("Dollars"); sum("Euros") }
            }
            autosize()
        }
    }.writeTo(file)
}
// readme:end
