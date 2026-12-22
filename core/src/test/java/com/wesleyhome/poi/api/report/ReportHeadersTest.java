package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.report.CodedColumn.CodedReport;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.Arguments;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.MethodSource;
import org.junit.jupiter.params.provider.ValueSource;

import java.util.Arrays;
import java.util.List;
import java.util.stream.Stream;

import static com.wesleyhome.poi.api.report.ReportSheets.*;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatThrownBy;
import static org.junit.jupiter.params.provider.Arguments.arguments;

/** Excel does not open a file with a table header that it refuses. What it refuses was tried in Excel. */
class ReportHeadersTest {

    static Stream<Arguments> equalHeaders() {
        return Stream.of(
            arguments("Name", "NAME"),
            arguments("Straße", "STRASSE"),
            arguments("STRAẞE", "strasse"),
            arguments("ς", "σ"),
            arguments("ﬁt", "FIT"),
            arguments("\u212a", "k"),
            arguments("caf\u00e9", "cafe\u0301"));
    }

    @ParameterizedTest
    @MethodSource("equalHeaders")
    void rejectsHeadersThatExcelTakesForTheSame(String first, String second) {
        assertThatThrownBy(() -> sheetWithHeaders(first, second))
            .isInstanceOf(IllegalArgumentException.class)
            .hasMessageContaining(second).hasMessageContaining("'one'").hasMessageContaining("'two'");
    }

    @ParameterizedTest
    @CsvSource({
        "HOME URL, HOME URL, false",
        "Name, NAME, true",
        "Straße, STRASSE, true",
        "STRAẞE, strasse, true",
        "caf\u00e9, cafe\u0301, false"})
    void saysHowToSolveHeadersThatAreTheSame(String first, String second, boolean mentionsCase) {
        assertThatThrownBy(() -> sheetWithHeaders(first, second))
            .hasMessage("Column header '%s' of property 'two' is the same to Excel as that of 'one'%s. Set a different columnHeader on one of them",
                second, mentionsCase ? ", which ignores case" : "");
    }

    static Stream<Arguments> differentHeaders() {
        return Stream.of(
            arguments("a", "a "),
            arguments("\u0130l", "il"),
            arguments("resume", "résumé"),
            arguments("\uff21", "A"),
            arguments("first\nline", "first\tline"),
            arguments("a\nb", "A_x000a_B"),
            arguments("A", "_x0041_"),
            arguments("x".repeat(255), "\ud83d\ude00"));
    }

    @ParameterizedTest
    @MethodSource("differentHeaders")
    void acceptsHeadersThatExcelTellsApart(String first, String second) {
        XSSFSheet sheet = sheetWithHeaders(first, second);

        assertThat(cell(sheet, "A1").getStringCellValue()).isEqualTo(first);
        assertThat(cell(sheet, "B1").getStringCellValue()).isEqualTo(second);
    }

    @ParameterizedTest
    @ValueSource(strings = {"a\u0000b", "a\u0001b", "a\u001fb", "a\uffffb", "a\ud83db"})
    void rejectsAHeaderWithACharacterThatExcelRefuses(String header) {
        assertThatThrownBy(() -> sheetWithHeaders("fine", header))
            .isInstanceOf(IllegalArgumentException.class)
            .hasMessageContaining(header).hasMessageContaining("'two'").hasMessageContaining("character");
    }

    @Test
    void rejectsAHeaderOfMoreThan255Characters() {
        String header = "x".repeat(256);

        assertThatThrownBy(() -> sheetWithHeaders("fine", header))
            .isInstanceOf(IllegalArgumentException.class)
            .hasMessageContaining(header).hasMessageContaining("'two'").hasMessageContaining("255");
    }

    @Test
    void generatesAHeaderInPlaceOfNull() {
        assertThat(headers(sheetWithHeaders("COLUMN2", null))).containsExactly("COLUMN2", "Column3");
    }

    @Test
    void saysWhenThereAreFewerHeadersThanColumns() {
        assertThatThrownBy(() -> sheetWithHeaders("only"))
            .isInstanceOf(IllegalArgumentException.class)
            .hasMessageContaining("columnHeaders()").hasMessageContaining("1").hasMessageContaining("2");
    }

    private static XSSFSheet sheetWithHeaders(String... headers) {
        return sheetOf(new CodedReport(CodedColumn.at("A", "one"), CodedColumn.at("B", "two")) {
            @Override
            public List<String> columnHeaders() {
                return Arrays.asList(headers);
            }
        }, List.of("record"));
    }
}
