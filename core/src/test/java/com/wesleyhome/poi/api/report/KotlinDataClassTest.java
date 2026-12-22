package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.report.annotations.CalculatedColumn;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import kotlin.Metadata;
import kotlin.Pair;
import kotlin.Triple;
import kotlin.time.TimedValue;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.ValueSource;

import java.util.List;

import static com.wesleyhome.poi.api.report.ReportSheets.headers;
import static com.wesleyhome.poi.api.report.ReportSheets.rowTexts;
import static com.wesleyhome.poi.api.report.ReportSheets.sheetOf;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;

/** Classes with the members that the Kotlin compiler writes for a data class. */
class KotlinDataClassTest {

    static class Base {
        private final int id = 7;
    }

    /**
     * <pre>{@code
     * data class OrderLine(val product: String, internal val quantity: Int?, private val price: Double) : Base() {
     *     val stored = 1
     *     companion object
     * }
     * }</pre>
     */
    @Metadata
    static final class OrderLine extends Base {
        public static final Object Companion = new Object();
        private final String product;
        private final Integer quantity;
        private final double price;
        private final int stored = 1;

        OrderLine(String product, Integer quantity, double price) {
            this.product = product;
            this.quantity = quantity;
            this.price = price;
        }

        public String component1() {
            return product;
        }

        public Integer component2$core() {
            return quantity;
        }

        private double component3() {
            return price;
        }

        public OrderLine copy(String product, Integer quantity, double price) {
            return new OrderLine(product, quantity, price);
        }

        public static OrderLine copy$default(OrderLine line, String product, Integer quantity, double price, int mask, Object marker) {
            return line;
        }
    }

    @Test
    void writesThePropertiesOfThePrimaryConstructorInOrder() {
        XSSFSheet sheet = sheetOf(OrderLine.class, new OrderLine("Keyboard", 3, 79.5), new OrderLine("Monitor", null, 249));

        assertThat(sheet.getSheetName()).isEqualTo("Order Line");
        assertThat(headers(sheet)).containsExactly("PRODUCT", "QUANTITY", "PRICE");
        assertThat(rowTexts(sheet, 4)).containsExactly("Keyboard", "3", "79.50");
        assertThat(rowTexts(sheet, 5)).containsExactly("Monitor", "", "249.00");
    }

    /** {@code @Report(...) @CalculatedColumn(...) data class Priced(val quantity: Int, val price: Int)} */
    @Metadata
    @Report(sheetName = "Prices", title = "")
    @CalculatedColumn(header = "AMOUNT", formula = "[@QUANTITY]*[@PRICE]")
    record PricedLikeARecord(int quantity, int price) {
    }

    @Metadata
    @Report(sheetName = "Prices", title = "")
    @CalculatedColumn(header = "AMOUNT", formula = "[@QUANTITY]*[@PRICE]")
    static final class Priced {
        private final int quantity;
        private final int price;

        Priced(int quantity, int price) {
            this.quantity = quantity;
            this.price = price;
        }

        public int component1() {
            return quantity;
        }

        public int component2() {
            return price;
        }

        public Priced copy(int quantity, int price) {
            return new Priced(quantity, price);
        }
    }

    @Test
    void addsCalculatedColumnsAsToARecord() {
        assertThat(headers(sheetOf(Priced.class, new Priced(2, 3)))).containsExactly("QUANTITY", "PRICE", "AMOUNT")
            .isEqualTo(headers(sheetOf(PricedLikeARecord.class, new PricedLikeARecord(2, 3))));
    }

    /** {@code data class PartlyAnnotated(val secret: String, @ReportColumn val name: String)} */
    @Metadata
    static final class PartlyAnnotated {
        private final String secret = "hidden";
        @ReportColumn
        private final String name = "Ada";

        public String component1() {
            return secret;
        }

        public String component2() {
            return name;
        }

        public PartlyAnnotated copy(String secret, String name) {
            return this;
        }
    }

    @Test
    void writesOnlyTheAnnotatedPropertiesIfThereAreAny() {
        assertThat(headers(sheetOf(PartlyAnnotated.class, new PartlyAnnotated()))).containsExactly("NAME");
    }

    /** {@code data class Extended(val first: String, val second: String) { val third = 3; operator fun component3() = third; fun copy(first: String) = this }} */
    @Metadata
    static final class Extended {
        private final String first = "a";
        private final String second = "b";
        private final int third = 3;

        public int component3() {
            return third;
        }

        public String component1() {
            return first;
        }

        public String component2() {
            return second;
        }

        public Extended copy(String first) {
            return this;
        }

        public Extended copy(String first, String second) {
            return this;
        }

        public Extended copy(String first, String second, String other) {
            return this;
        }

        public String copy(String first, String second, int third) {
            return first;
        }
    }

    @Test
    void ignoresFunctionsThatTheClassAdds() {
        assertThat(headers(sheetOf(Extended.class, new Extended()))).containsExactly("FIRST", "SECOND");
    }

    /** From the library of Kotlin itself, so with what the compiler really writes. */
    @Test
    void writesClassesOfTheKotlinCompiler() {
        XSSFSheet pairs = sheetOf(Pair.class, new Pair<>("a", null));

        assertThat(headers(pairs)).containsExactly("FIRST", "SECOND");
        assertThat(rowTexts(pairs, 4)).startsWith("a");
        assertThat(headers(sheetOf(Triple.class, new Triple<>(1, 2, 3)))).containsExactly("FIRST", "SECOND", "THIRD");
    }

    /** Java sees a Duration as a long, which is neither seconds nor any other unit. */
    @Test
    void refusesAValueClass() {
        assertThatIllegalArgumentException().isThrownBy(() -> ReportGenerator.createReport(List.of(), TimedValue.class))
            .withMessage("The property 'duration' of kotlin.time.TimedValue is an unsigned number or of another Kotlin value class, "
                + "which Java cannot tell from the value inside. Add @ReportColumn to the other properties, and to a function that returns this one as another type");
    }

    @CalculatedColumn(header = "NOW", formula = "NOW()")
    static class JavaClass {
        private final String name = "a";

        public String component1() {
            return name;
        }

        public JavaClass copy(String name) {
            return this;
        }
    }

    @Metadata
    static class KotlinClass {
        private final String name = "a";

        public String component1() {
            return name;
        }

        public KotlinClass copy() {
            return this;
        }
    }

    @Metadata
    static class KotlinClassWithoutComponents {
        private final String name = "a";

        public KotlinClassWithoutComponents copy(String name) {
            return this;
        }
    }

    @ParameterizedTest
    @ValueSource(classes = {JavaClass.class, KotlinClass.class, KotlinClassWithoutComponents.class})
    void refusesAnyOtherClassWithoutAnnotations(Class<?> other) {
        assertThatIllegalArgumentException().isThrownBy(() -> ReportGenerator.createReport(List.of(), other))
            .withMessage(other.getName() + " needs a @Report annotation, because it is not a record or a Kotlin data class");
    }
}
