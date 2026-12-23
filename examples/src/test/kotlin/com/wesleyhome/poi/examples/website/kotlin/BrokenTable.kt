package com.wesleyhome.poi.examples.website.kotlin

import com.wesleyhome.poi.kotlin.workbook
import java.nio.file.Path

object BrokenTable {
    fun writeTo(file: Path) {
        workbook {
            sheet("Sales") {
                // website:start
                table {
                    header("Region", "Amount", "amount")
                    row { cell("North"); cell(1200); cell(950) }
                }
                // website:end
            }
        }.writeTo(file)
    }
}
