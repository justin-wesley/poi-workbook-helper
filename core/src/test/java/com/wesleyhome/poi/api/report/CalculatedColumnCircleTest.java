package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.report.annotations.CalculatedColumn;
import com.wesleyhome.poi.api.report.annotations.Report;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;

import java.util.List;

import static com.wesleyhome.poi.api.report.ReportSheets.generate;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatThrownBy;

/** What Excel makes of formulas in the calculated column S, in a table whose name is also that of the sheet. */
class CalculatedColumnCircleTest {

    @Report(sheetName = "Orders", title = "", tableName = "Orders")
    record Order(int a, int b) {
    }

    enum InExcel {
        /** Excel shows a value, so the report must accept the formula. */
        VALUE,
        /** Excel reports a circular reference, and so does the report. */
        CIRCLE,
        /** Excel reports a circular reference, which the report does not find. */
        MISSED
    }

    @ParameterizedTest
    @CsvSource(delimiter = '|', quoteCharacter = '`', ignoreLeadingAndTrailingWhitespace = true, textBlock = """
        VALUE  | [@A]*2
        CIRCLE | [@S]+1
        VALUE  | SUM(INDEX([A],1):[@A])
        VALUE  | SUM(Orders[[#Headers],[A]]:[@A])
        VALUE  | N(OFFSET([@S],-1,0))+[@A]
        MISSED | SUM(OFFSET([[#Headers],[S]],1,0,1))*0+[@A]
        VALUE  | IF(ROW()=2,[@A],OFFSET([@S],-1,0)+[@A])
        VALUE  | ROWS(INDEX([S],1):[@S])
        VALUE  | ROWS(Orders[[#Headers],[S]]:[@S])
        VALUE  | ROWS([[#Headers],[S]]:[@S])-1
        VALUE  | COLUMNS([@A]:[@S])
        VALUE  | COLUMNS(Orders[[A]:[S]])
        VALUE  | ROW([@S])-ROW([#Headers])
        VALUE  | ROW((Orders[@S]))
        VALUE  | INDEX(([A],[S]),1,1,1)
        VALUE  | Orders!$A$2+[@A]
        VALUE  | Orders!$A$2*2
        VALUE  | SUM('Orders'!$A$2:$A$3)
        VALUE  | ROWS(Orders)
        VALUE  | ROWS(Orders[])
        CIRCLE | COUNTA([S])
        VALUE  | LEN("[@S] and ""[S]""\")+[@A]
        VALUE  | [@A]&"it's [@S]"
        VALUE  | IFERROR([@A]/0,[@A])
        VALUE  | IF(TRUE,[@A],[@S])
        VALUE  | _xlfn.IFS([@A]>0,[@A],TRUE,[@S])
        VALUE  | CHOOSE(1,[@A],[@S])
        VALUE  | AND([@A]>0,ISREF([@S]))
        VALUE  | SUMPRODUCT(--(ROW([S])<=ROW()),[A])
        VALUE  | SUM(INDEX([A],1):INDEX([A],ROW()-ROW([#Headers])))
        VALUE  | SUBTOTAL(109,[A])
        VALUE  | COUNTIF([A],"<="&[@A])
        VALUE  | CELL("row",[@S])
        VALUE  | CELL("col",[S])
        VALUE  | FORMULATEXT([@S])
        VALUE  | _xlfn.FORMULATEXT([@S])
        VALUE  | _xlfn.ISFORMULA([@S])
        VALUE  | _xlfn.SHEET([@S])
        VALUE  | SHEET(Orders)
        VALUE  | AREAS(([S],[A]))
        VALUE  | OFFSET([S],0,-1,1,1)
        VALUE  | OFFSET([@[A]:[S]],0,0,1,1)
        VALUE  | SUM(OFFSET(Orders,0,0,1,1))
        VALUE  | SUM(INDEX(Orders,1,1))
        VALUE  | SUM(INDEX(Orders[],0,1))
        VALUE  | INDEX(Orders[#All],1,1)
        VALUE  | INDEX(Orders[@],1)
        VALUE  | SUM(Orders[@[A]:[B]])
        VALUE  | SUM([@[B]:[A]])
        VALUE  | SUM(INDEX([@],1):INDEX([@],2))
        VALUE  | SUM(INDIRECT("Orders[A]"))
        VALUE  | SUMIF([A],">10",[B])
        VALUE  | ROW(INDEX([S],1))
        VALUE  | MAX(ROW([S]))
        VALUE  | ROW(OFFSET([@S],1,0))
        VALUE  | COLUMN(Orders[S])-COLUMN(Orders)
        VALUE  | COLUMN(Orders[[#Headers],[S]])
        VALUE  | SUM([[#Headers],[A]:[S]])
        VALUE  | MATCH("S",[#Headers],0)
        VALUE  | VLOOKUP([@A],Orders[[A]:[B]],2,FALSE)
        VALUE  | SUM(Orders[[#Data],[A]])
        VALUE  | SUM(ROW([@S]),[@A])
        VALUE  | TYPE([@A])
        VALUE  | ROWS( [S] )
        VALUE  | SUM(ROWS([S]))
        VALUE  | COLUMNS(Orders[[B]:[S]])
        VALUE  | INDEX([A],MATCH([@B],[B],0))
        VALUE  | ROW(Orders[[#This Row],[S]])
        VALUE  | HYPERLINK("#Orders[S]","x")
        CIRCLE | COUNTBLANK([S])
        VALUE  | SUM([S] $A$2:$A$2)
        VALUE  | SUM(Orders $A$2:$A$4)
        VALUE  | SUM(Orders ($A$2:$A$4))
        VALUE  | SUM(INDEX($A$2:$C$4,0,1) Orders)
        VALUE  | SUM([[A]:[S]] $A$2:$B$4)
        MISSED | SUMIF([@A],">0",[@S])
        VALUE  | XLOOKUP([@A],[A],[B],[@S])
        VALUE  | _xlfn.XLOOKUP([@A],[A],[B],[@S])
        VALUE  | ISERROR([@A])
        MISSED | INDEX([A],1)+INDEX([S],1)*0
        CIRCLE | SUM([S])-[@S]
        CIRCLE | SUMPRODUCT([A],[S])
        CIRCLE | AND(FALSE,[@S])
        CIRCLE | ([@S]+1)*2
        CIRCLE | SUM([S]  ,1)
        CIRCLE | -[@S]
        CIRCLE | [@S]%
        CIRCLE | 0*[@S]
        CIRCLE | [S]
        CIRCLE | ROUND([@S],2)
        VALUE  | _xlfn.SHEETS([S])
        VALUE  | SUMIF([A],">999",[S])
        VALUE  | SUMIFS([S],[A],"<"&[@A])
        VALUE  | VLOOKUP([@A],Orders[[A]:[S]],1,FALSE)
        VALUE  | HLOOKUP("A",Orders[#All],2,FALSE)
        VALUE  | DSUM(Orders[[#All],[A]:[S]],"A",$A$1:$A$2)
        MISSED | _xlfn.XLOOKUP([@A],[A],[S])
        MISSED | IF([@S]=1,1,2)
        MISSED | (([S]))+1
        """)
    void refusesOnlyWhatExcelCannotCalculate(InExcel inExcel, String formula) {
        AnnotatedReportConfiguration<Order> report = new AnnotatedReportConfiguration<>(Order.class) {
            @Override
            List<CalculatedColumn> calculatedColumns() {
                return List.of(new Calculated("S", formula));
            }
        };
        List<Order> orders = List.of(new Order(10, 1), new Order(20, 2), new Order(30, 3));

        if (inExcel == InExcel.CIRCLE) {
            assertThatThrownBy(() -> ReportGenerator.createReport(orders, report)).isInstanceOf(IllegalArgumentException.class)
                .hasMessage("The calculated column 'S' refers to itself, which Excel cannot calculate: '" + formula + "'");
        } else {
            assertThat(generate(ReportGenerator.createReport(orders, report)).getSheet("Orders").getRow(1).getCell(2).getCellFormula()).isNotEmpty();
        }
    }
}
