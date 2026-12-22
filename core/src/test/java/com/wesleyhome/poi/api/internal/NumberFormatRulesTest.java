package com.wesleyhome.poi.api.internal;

import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.MethodSource;
import org.junit.jupiter.params.provider.ValueSource;

import java.io.BufferedReader;
import java.io.IOException;
import java.io.InputStreamReader;
import java.nio.charset.StandardCharsets;
import java.util.List;
import java.util.Optional;
import java.util.stream.Stream;

import static org.assertj.core.api.Assertions.assertThat;

class NumberFormatRulesTest {

    /**
     * Whether Excel opened a file with the format. "missed" is a format that it refused and that is not found here, which is
     * better than to refuse one that works.
     */
    private static Stream<String> formats(String outcome) throws IOException {
        try (BufferedReader reader = new BufferedReader(new InputStreamReader(
            NumberFormatRulesTest.class.getResourceAsStream("/com/wesleyhome/poi/api/number-formats.txt"), StandardCharsets.UTF_8))) {
            List<String> lines = reader.lines().toList();
            return lines.stream().filter(line -> line.startsWith(outcome)).map(line -> line.substring(9));
        }
    }

    static Stream<String> accepted() throws IOException {
        return formats("accepted");
    }

    static Stream<String> refused() throws IOException {
        return formats("refused");
    }

    static Stream<String> missed() throws IOException {
        return formats("missed");
    }

    @ParameterizedTest
    @MethodSource({"accepted", "missed"})
    void allowWhatExcelOpens(String format) {
        assertThat(NumberFormatRules.problemOf(format)).isEmpty();
    }

    @ParameterizedTest
    @MethodSource("refused")
    void refuseWhatExcelDoesNotOpen(String format) {
        assertThat(NumberFormatRules.problemOf(format)).isPresent();
    }

    @ParameterizedTest
    @CsvSource(delimiter = '|', quoteCharacter = '`', value = {
        "0 kg            | has the letter g next to digits, where it stands for a part of a date or time. Put text in quotes, as in 0 \"kg\"",
        "0 min           | has the letter n outside of quotes, which Excel does not allow. Put text in quotes, as in 0 \"min\"",
        "EEE, d mmm      | has the letter E outside of quotes, which Excel does not allow. Put text in quotes, as in 0 \"min\"",
        "0 \"kg          | has a quote that is not closed",
        "0;[Red          | has a bracket that is not closed",
        "[Rot]0          | has [Rot], which Excel does not know. In brackets it takes colors in English such as [Red], conditions such as [>=100], and [h], [m] or [s]",
        "0\\             | ends with \\, which needs a character after it",
        "0_              | ends with _, which needs a character after it",
        "0;0;0;@;        | has more than four parts, which are for positive and negative numbers, zero and texts",
        "0;0;0;0         | has digits or a date in its fourth part, which is for texts. Use @ there",
        "General0        | has General next to digits. Use one of them",
        "0;0@            | has @, which stands for a text, next to digits or a date",
        "@;0             | has @, which stands for a text, before the last part",
        "TT.MM.JJJJ      | has the letter M after a point or slash, where it stands for a part of a date or time. Excel takes only English letters for them, as in dd.mm.yyyy",
        "jj/mm/aaaa      | has the letter m after a point or slash, where it stands for a part of a date or time. Excel takes only English letters for them, as in dd.mm.yyyy",
        "0:00            | has a colon before digits, which is only for times. Put it in quotes, as in 00\":\"00"
    })
    void sayWhatIsWrong(String format, String problem) {
        assertThat(NumberFormatRules.problemOf(format)).hasValue(problem);
    }

    @Test
    void limitTheTextInAFormat() {
        String text = "x".repeat(60);

        assertThat(NumberFormatRules.problemOf("0\"" + text + "\"\\x\\x" + "x".repeat(63))).isEmpty();
        assertThat(NumberFormatRules.problemOf("0\"" + text + "\"\\x\\x" + "x".repeat(64))).isEqualTo(Optional.of("has 126 characters of text, but Excel allows only 125"));
    }

    @Test
    void limitTheLength() {
        assertThat(NumberFormatRules.problemOf("0".repeat(255))).isEmpty();
        assertThat(NumberFormatRules.problemOf("0".repeat(256))).hasValue("has 256 characters, but Excel reads only 255");
    }

    @ParameterizedTest
    @ValueSource(strings = {"0\"\u0001\"", "0\"\uFFFE\""})
    void refuseCharactersThatNoFileCanHave(String format) {
        assertThat(NumberFormatRules.problemOf(format)).hasValue("has a character that Excel does not allow");
    }

    @ParameterizedTest
    @ValueSource(strings = {"", " ", "0 ", "0\t0", "0\"a\nb\"", "0\u00A0\"x\"", "0\\n"})
    void allowBlanksAndLineBreaks(String format) {
        assertThat(NumberFormatRules.problemOf(format)).isEmpty();
    }
}
