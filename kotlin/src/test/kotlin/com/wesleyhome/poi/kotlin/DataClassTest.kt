package com.wesleyhome.poi.kotlin

import com.wesleyhome.poi.api.report.annotations.Report
import com.wesleyhome.poi.api.report.annotations.ReportColumn
import org.assertj.core.api.Assertions.assertThat
import org.assertj.core.api.Assertions.assertThatIllegalArgumentException
import org.junit.jupiter.api.Test
import kotlin.time.Duration
import kotlin.time.Duration.Companion.hours

/** What the core makes of classes as the Kotlin compiler writes them. */
class DataClassTest {

    private inline fun <reified T : Any> textsOf(record: T): List<List<String>> =
        workbook { report(listOf(record)) }.reopen().getSheetAt(0).drop(1).map { row -> row.map { it.toString() } }.filter { it.isNotEmpty() }

    private inline fun <reified T : Any> assertRefused(record: T, property: String) {
        assertThatIllegalArgumentException().isThrownBy { textsOf(record) }
            .withMessageStartingWith("The property '$property' of ${T::class.java.name} is an unsigned number or of another Kotlin value class")
    }

    open class Entity {
        val id = 7
    }

    data class Line(val product: String, internal val quantity: Int?, private val price: Double) : Entity() {
        val stored = 1
        val amount get() = price * (quantity ?: 0)
        lateinit var later: String

        companion object
    }

    @Test
    fun `the columns are the properties in the constructor`() {
        assertThat(textsOf(Line("Lamp", null, 2.5))).containsExactly(listOf("PRODUCT", "QUANTITY", "PRICE"), listOf("Lamp", "", "2.5"))
    }

    interface Named {
        val name: String
    }

    data class Person(override val name: String) : Named
    data class Pair(val left: Named, val right: Named) : Named by left
    data class Outer(val before: Int, val inner: Named, val after: Int) : Named by inner

    @Test
    fun `an interface that is delegated to a property adds no column`() {
        val (ada, bob) = listOf(Person("Ada"), Person("Bob"))

        assertThat(textsOf(Pair(ada, bob))).containsExactly(listOf("LEFT", "RIGHT"), listOf("Person(name=Ada)", "Person(name=Bob)"))
        assertThat(textsOf(Outer(1, ada, 2))).containsExactly(listOf("BEFORE", "INNER", "AFTER"), listOf("1.0", "Person(name=Ada)", "2.0"))
    }

    data class Team(val members: List<String>, val guests: List<String>) : List<String> by (members + guests)

    @Test
    fun `an interface that is delegated to something else adds no column`() {
        assertThat(textsOf(Team(listOf("Ada"), listOf("Bob")))).containsExactly(listOf("MEMBERS", "GUESTS"), listOf("[Ada]", "[Bob]"))
    }

    @JvmInline
    value class Email(val text: String)

    data class Unsigned(val name: String, val count: UInt)
    data class Timed(val time: Duration, val name: String)
    data class Contact(val email: Email)
    data class MaybeCounted(val count: UInt?)
    data class MaybeContact(val name: String, val email: Email?)

    @OptIn(ExperimentalStdlibApi::class)
    @JvmExposeBoxed
    data class Boxed(val name: String, val count: UInt)

    @Test
    fun `value classes are refused`() {
        assertRefused(Unsigned("a", 1u), "count")
        assertRefused(Timed(1.hours, "a"), "time")
        assertRefused(Contact(Email("a@example.com")), "email")
        assertRefused(MaybeCounted(null), "count")
        assertRefused(MaybeContact("a", null), "email")
        assertRefused(Boxed("a", 1u), "count")
    }

    data class Counted(@ReportColumn val name: String, val count: UInt) {
        @ReportColumn
        fun total(): Long = count.toLong()
    }

    @Test
    fun `an annotated function writes an unsigned number as another type`() {
        assertThat(textsOf(Counted("a", UInt.MAX_VALUE))).containsExactly(listOf("NAME", "TOTAL"), listOf("a", "4.294967295E9"))
    }

    data class Extended(val first: String, val second: Int) {
        val third = 3

        operator fun component3() = third
        fun copy(first: String, second: Int, third: Int = 3) = Extended(first + third, second)
        fun copy(first: String = "b") = Extended(first, second)
    }

    @Test
    fun `further functions component3 and copy add no column`() {
        assertThat(textsOf(Extended("a", 2))).containsExactly(listOf("FIRST", "SECOND"), listOf("a", "2.0"))
    }

    @ConsistentCopyVisibility
    data class Internal internal constructor(val name: String, val size: Int)

    @ConsistentCopyVisibility
    data class Private private constructor(val name: String, val size: Int) {
        companion object {
            fun of(name: String) = Private(name, name.length)
        }
    }

    @Test
    fun `the constructor can be internal or private`() {
        val expected = listOf(listOf("NAME", "SIZE"), listOf("a", "1.0"))

        assertThat(textsOf(Internal("a", 1))).isEqualTo(expected)
        assertThat(textsOf(Private.of("a"))).isEqualTo(expected)
    }

    @Suppress("LongParameterList")
    data class Wide(
        val a1: Int = 1, val a2: Int = 2, val a3: Int = 3, val a4: Int = 4, val a5: Int = 5, val a6: Int = 6, val a7: Int = 7, val a8: Int = 8,
        val a9: Int = 9, val a10: Int = 10, val a11: Int = 11, val a12: Int = 12, val a13: Int = 13, val a14: Int = 14, val a15: Int = 15,
        val a16: Int = 16, val a17: Int = 17, val a18: Int = 18, val a19: Int = 19, val a20: Int = 20, val a21: Int = 21, val a22: Int = 22,
        val a23: Int = 23, val a24: Int = 24, val a25: Int = 25, val a26: Int = 26, val a27: Int = 27, val a28: Int = 28, val a29: Int = 29,
        val a30: Int = 30, val a31: Int = 31, val a32: Int = 32, val a33: Int = 33,
    ) {
        val notAColumn = 34
    }

    @Test
    fun `more than 32 properties`() {
        assertThat(textsOf(Wide())[1]).isEqualTo((1..33).map { "$it.0" })
    }

    @Test
    fun `a local class that uses a variable`() {
        val prefix = System.lineSeparator().length

        data class Local(val name: String, val size: Int) {
            fun prefixed() = "$prefix$name"
        }

        assertThat(Local("a", 1).prefixed()).endsWith("a")
        assertThat(textsOf(Local("a", 1))).containsExactly(listOf("NAME", "SIZE"), listOf("a", "1.0"))
    }

    data class Generic<T>(val value: T, val others: List<T>)

    data object Nothing

    class HandWritten(val name: String) {
        operator fun component1() = name
        fun copy(name: String) = HandWritten(name)
    }

    @Test
    fun `other classes need an annotation`() {
        assertThat(textsOf(Generic("a", listOf("b")))).containsExactly(listOf("VALUE", "OTHERS"), listOf("a", "[b]"))
        for (type in listOf(HandWritten::class.java, Nothing::class.java, Entity::class.java)) {
            assertThatIllegalArgumentException().isThrownBy { workbook { report(emptyList(), type) } }
                .withMessage("${type.name} needs a @Report annotation, because it is not a record or a Kotlin data class")
        }
    }

    @JvmRecord
    data class AsRecord(val name: String, val size: Int)

    @Report
    class Annotated(@ReportColumn val name: String, val hidden: String)

    @Test
    fun `records and annotated classes`() {
        assertThat(textsOf(AsRecord("a", 1))).containsExactly(listOf("NAME", "SIZE"), listOf("a", "1.0"))
        assertThat(textsOf(Annotated("a", "b"))).containsExactly(listOf("NAME"), listOf("a"))
    }
}
