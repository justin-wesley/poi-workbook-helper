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
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.ValueSource;

import java.io.IOException;
import java.io.InputStream;
import java.util.List;

import static com.wesleyhome.poi.api.report.ReportSheets.headers;
import static com.wesleyhome.poi.api.report.ReportSheets.rowTexts;
import static com.wesleyhome.poi.api.report.ReportSheets.sheetOf;
import static java.nio.charset.StandardCharsets.ISO_8859_1;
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

        public static Priced copy$default(Priced self, int quantity, int price, int mask, Object marker) {
            return self;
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
        private final String secret;
        @ReportColumn
        private final String name;

        PartlyAnnotated(String secret, String name) {
            this.secret = secret;
            this.name = name;
        }

        public String component1() {
            return secret;
        }

        public String component2() {
            return name;
        }

        public static PartlyAnnotated copy$default(PartlyAnnotated self, String secret, String name, int mask, Object marker) {
            return self;
        }
    }

    @Test
    void writesOnlyTheAnnotatedPropertiesIfThereAreAny() {
        assertThat(headers(sheetOf(PartlyAnnotated.class, new PartlyAnnotated("hidden", "Ada")))).containsExactly("NAME");
    }

    /**
     * <pre>{@code
     * data class Extended(val first: String, val second: Int) {
     *     val third = 3
     *     operator fun component3() = third
     *     fun copy(first: String, second: Int, third: Int = 3) = this
     *     fun copy(first: String = "a") = this
     * }
     * }</pre>
     */
    @Metadata
    static final class Extended {
        private final String first;
        private final int second;
        private final int third = 3;

        Extended(String first, int second) {
            this.first = first;
            this.second = second;
        }

        Extended(String first) {
            this(first, 0);
        }

        public String component1() {
            return first;
        }

        public int component2() {
            return second;
        }

        public int component3() {
            return third;
        }

        public static Extended copy$default(Extended self, String first, int second, int mask, Object marker) {
            return self;
        }

        public static Extended copy$default(Extended self, String first, int second, int third, int mask, Object marker) {
            return self;
        }

        public static Extended copy$default(Extended self, String first, int mask, Object marker) {
            return self;
        }
    }

    @Test
    void ignoresFunctionsThatTheClassAdds() {
        assertThat(headers(sheetOf(Extended.class, new Extended("a", 2)))).containsExactly("FIRST", "SECOND");
    }

    @Test
    void ignoresTheFieldOfAnInterfaceDelegation() throws Exception {
        assertThat(headers(sheetOf(compiledByKotlin(Team.class)))).containsExactly("MEMBERS", "GUESTS");
    }

    /** {@code data class Counter internal constructor(val name: String, val count: UInt)}, compiled with -Xjvm-expose-boxed. */
    @Metadata
    static final class Counter {
        private final String name;
        private final int count;

        Counter(String name, int count) {
            this.name = name;
            this.count = count;
        }

        public String component1() {
            return name;
        }

        public int component2_pVg5ArA() {
            return count;
        }

        public Object component2() {
            return count;
        }

        public static Counter copy_Qn1smSk$default(Counter self, String name, int count, int mask, Object marker) {
            return self;
        }
    }

    @Test
    void refusesAnUnsignedNumberWithAFunctionForJava() throws Exception {
        Class<?> counter = compiledByKotlin(Counter.class);

        assertThatIllegalArgumentException().isThrownBy(() -> ReportGenerator.createReport(List.of(), counter))
            .withMessageStartingWith("The property 'count' of " + Counter.class.getName() + " is an unsigned number");
    }

    /** Loads the class with what cannot be written in Java: hyphens in names, and a synthetic field in place of a transient volatile one. */
    private static Class<?> compiledByKotlin(Class<?> type) throws IOException {
        try (InputStream in = type.getResourceAsStream(type.getName().replaceAll(".*\\.", "") + ".class")) {
            byte[] bytes = new String(in.readAllBytes(), ISO_8859_1).replace("component2_", "component2-").replace("copy_", "copy-")
                // The flags of a field, its name, its type and no attributes.
                .replaceAll("(?s)\0\u00c2(.{4})\0\0", "\u0010\u0012$1\0\0").getBytes(ISO_8859_1);
            return new ClassLoader(type.getClassLoader()) {
                Class<?> define() {
                    return defineClass(type.getName(), bytes, 0, bytes.length);
                }
            }.define();
        }
    }

    /** {@code data class Local(val name: String) { fun prefixed() = prefix + name }} */
    @Test
    void writesALocalClassThatUsesAVariable() {
        String prefix = String.valueOf(1);
        @Metadata
        final class Local {
            private final String name;

            Local(String name) {
                this.name = name;
            }

            public String prefixed() {
                return prefix + name;
            }

            public String component1() {
                return name;
            }

            public static Local copy$default(Local self, String name, int mask, Object marker) {
                return self;
            }
        }

        assertThat(headers(sheetOf(Local.class, new Local("a")))).containsExactly("NAME");
    }

    /** One int says which of 32 parameters are given. */
    @ParameterizedTest
    @CsvSource({"1, 4", "31, 34", "32, 35", "33, 37", "64, 68", "65, 70"})
    void countsTheParametersOfCopy(int copy, int copyDefault) {
        assertThat(KotlinDataClass.countToCopy(copyDefault)).isEqualTo(copy);
    }

    /** {@code data class Hidden internal constructor(val name: String)} with a copy that is internal as well. */
    @Metadata
    static final class Hidden {
        private final String name;

        Hidden(String name) {
            this.name = name;
        }

        public String component1() {
            return name;
        }

        public static Hidden copy$core$default(Hidden self, String name, int mask, Object marker) {
            return self;
        }
    }

    @Test
    void writesADataClassWithAnInternalCopy() {
        assertThat(headers(sheetOf(Hidden.class, new Hidden("a")))).containsExactly("NAME");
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
        private final String name;

        JavaClass(String name) {
            this.name = name;
        }

        public String component1() {
            return name;
        }

        public static JavaClass copy$default(JavaClass self, String name, int mask, Object marker) {
            return self;
        }
    }

    /** {@code class Destructured(val name: String) { operator fun component1() = name; fun copy(name: String) = Destructured(name) }} */
    @Metadata
    static class Destructured {
        private final String name;

        Destructured(String name) {
            this.name = name;
        }

        public String component1() {
            return name;
        }

        public Destructured copy(String name) {
            return new Destructured(name);
        }
    }

    /** {@code class Cached(start: Int, val end: Int) { val first = start; operator fun component1() = end; fun copy(end: Int = this.end) = Cached(1, end) }} */
    @Metadata
    static class Cached {
        private final int end;
        private final int first;

        Cached(int start, int end) {
            this.first = start;
            this.end = end;
        }

        public int component1() {
            return end;
        }

        public static Cached copy$default(Cached self, int end, int mask, Object marker) {
            return self;
        }
    }

    /** {@code class Copied(val name: String) { fun copy(name: String = this.name) = Copied(name) }} */
    @Metadata
    static class Copied {
        private final String name;

        Copied(String name) {
            this.name = name;
        }

        public static Copied copy$default(Copied self, String name, int mask, Object marker) {
            return self;
        }
    }

    /** {@code class Shuffled(name: String) { val length = name.length; operator fun component1() = name; fun copy(name: String = "") = Shuffled(name) }} */
    @Metadata
    static class Shuffled {
        private final int length;

        Shuffled(String name) {
            this.length = name.length();
        }

        public int component1() {
            return length;
        }

        public static Shuffled copy$default(Shuffled self, String name, int mask, Object marker) {
            return self;
        }
    }

    @ParameterizedTest
    @ValueSource(classes = {JavaClass.class, Destructured.class, Cached.class, Copied.class, Shuffled.class})
    void refusesAnyOtherClassWithoutAnnotations(Class<?> other) {
        assertThatIllegalArgumentException().isThrownBy(() -> ReportGenerator.createReport(List.of(), other))
            .withMessage(other.getName() + " needs a @Report annotation, because it is not a record or a Kotlin data class");
    }
}

// Not nested, because the class loader of compiledByKotlin could not find the outer class.
/** {@code data class Team(val members: List<String>, val guests: List<String>) : List<String> by (members + guests)} */
@Metadata
final class Team {
    // Becomes synthetic in compiledByKotlin.
    private transient volatile Object $$delegate_0;
    private final List<String> members;
    private final List<String> guests;

    Team(List<String> members, List<String> guests) {
        this.members = members;
        this.guests = guests;
    }

    public List<String> component1() {
        return members;
    }

    public List<String> component2() {
        return guests;
    }

    public static Team copy$default(Team self, List<String> members, List<String> guests, int mask, Object marker) {
        return self;
    }
}
