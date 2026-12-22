package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import com.wesleyhome.poi.api.report.annotations.TotalsRowFunction;

import java.time.LocalDate;
import java.time.LocalDateTime;

@Report(sheetName = "MySheet", title = "My Title", description = "MySheet")
class Person {

    @ReportColumn(columnIdentifier = "A")
    private final Integer id;
    @ReportColumn(columnIdentifier = "B")
    private final String name;
    @ReportColumn(columnIdentifier = "C")
    private final LocalDate birthdate;
    @ReportColumn(columnIdentifier = "D")
    private final LocalDateTime now;
    @ReportColumn(columnIdentifier = "E")
    private final boolean old;
    @ReportColumn(columnIdentifier = "F", totalFunction = TotalsRowFunction.F_SUM)
    private final Double averageScore;
    @ReportColumn(columnIdentifier = "G", totalFunction = TotalsRowFunction.F_AVERAGE)
    private final Double bankBalance;
    @ReportColumn(display = false)
    private final String searchEngineSite;
    @ReportColumn(columnIdentifier = "H", columnType = ColumnType.URL, urlFormattingText = "${searchEngineSite}${this}")
    private final String searchTerm;

    Person(int id, String name, LocalDate birthdate, LocalDateTime now, double averageScore, double bankBalance, String searchTerm) {
        this.id = id;
        this.name = name;
        this.birthdate = birthdate;
        this.now = now;
        this.old = birthdate.isBefore(now.toLocalDate().minusYears(30));
        this.averageScore = averageScore;
        this.bankBalance = bankBalance;
        this.searchEngineSite = "https://www.bing.com/search?q=";
        this.searchTerm = searchTerm;
    }
}
