package com.wesleyhome.poi.api;

import org.apache.poi.ss.usermodel.Cell;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.EnumSource;
import org.junit.jupiter.params.provider.NullAndEmptySource;
import org.junit.jupiter.params.provider.ValueSource;

import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;

/** The addresses that links can have. Excel was asked which ones it opens. */
class LinkAddressTest {

    @ParameterizedTest
    @ValueSource(strings = {"https://a%20b/x", "https://a b/x", "//a%20b/x", "https://user:pw@a%20b/x", "https://a%20b"})
    void cannotHaveAnEscapedHost(String address) {
        assertRefused(address, "host");
    }

    @ParameterizedTest
    @ValueSource(strings = {"https://e.com/a\uD83Db", "https://e.com/a\uDE00b", "https://e.com/a\uFFFFb", "https://e.com/a\uFFFEb"})
    void cannotHaveCharactersThatAreNotAllowedInAFile(String address) {
        assertRefused(address, "character");
    }

    @Test
    void cannotHaveMoreThan8192Characters() {
        assertRefused("https://e.com/" + "x".repeat(8179), "8192");
        // Spaces are written as three characters.
        assertRefused("https://e.com/" + " ".repeat(2727), "8192");
    }

    @Test
    void isShortenedInTheMessageAfter200Characters() {
        String longest = "x|" + "x".repeat(198);

        assertRefused(longest, "'" + longest + "'");
        assertRefused(longest + "x", "'" + longest.substring(0, 197) + "...'");
    }

    @Test
    void canHave8192Characters() {
        String address = "https://e.com/" + "x".repeat(8178);

        assertThat(write(WorkbookType.EXCEL_OPEN, address).getHyperlink().getAddress()).isEqualTo(address);
    }

    @ParameterizedTest
    @ValueSource(strings = {"https://user:p%40ss@e.com:8080/x", "https://b\u00FCcher.example/\uD83D\uDE00", "https://e.com?q=%20", "https://e.com#%20",
        "mailto:a%20b@e.com", "file:///C:/a%20b.txt", "#Sheet!A1", "a%20b.txt"})
    void canHaveEscapesElsewhere(String address) {
        assertThat(write(WorkbookType.EXCEL_OPEN, address).getHyperlink().getAddress()).isEqualTo(address);
    }

    @ParameterizedTest
    @ValueSource(strings = {"https://a%20b/x", "https://e.com/a|b", "https://e.com/100%"})
    void canBeAnythingInTheOldFormat(String address) {
        assertThat(write(WorkbookType.EXCEL_BIN, address).getHyperlink().getAddress()).isEqualTo(address);
    }

    @ParameterizedTest
    @NullAndEmptySource
    void leavesOnlyTheTextWithoutAnAddress(String address) {
        Cell cell = write(WorkbookType.EXCEL_OPEN, address);

        assertThat(cell.getStringCellValue()).isEqualTo("link");
        assertThat(cell.getHyperlink()).isNull();
    }

    @ParameterizedTest
    @EnumSource(value = WorkbookType.class, names = {"EXCEL_OPEN", "EXCEL_STREAM"})
    void namesTheCell(WorkbookType type) {
        assertThatIllegalArgumentException().isThrownBy(() -> write(type, "https://a%20b/x"))
            .withMessageContaining("B3").withMessageContaining("Links").withMessageContaining("https://a%20b/x");
    }

    private static void assertRefused(String address, String problem) {
        assertThatIllegalArgumentException().isThrownBy(() -> write(WorkbookType.EXCEL_OPEN, address))
            .withMessageContaining("B3").withMessageContaining(problem);
    }

    private static Cell write(WorkbookType type, String address) {
        SheetGenerator generator = WorkbookGenerator.createSheet(type, "Links");
        generator.cell("B3").havingValue(new Link(address, "link"));
        return saveAndReopen(generator.createWorkbook()).getSheet("Links").getRow(2).getCell(1);
    }
}
