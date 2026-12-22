package com.wesleyhome.poi.kotlin

import com.wesleyhome.poi.api.BuiltInStyles
import com.wesleyhome.poi.api.CellGenerator
import com.wesleyhome.poi.api.Link
import com.wesleyhome.poi.api.RowGenerator
import org.apache.poi.ss.util.CellReference
import java.math.BigInteger
import java.nio.file.Path

/**
 * A row. Every cell goes after the last one.
 *
 * @property generator the Java API, for what this one does not cover. Its columns count from 0, and this one does not know of
 * cells that are added there: use [skip] to go on after them.
 */
@WorkbookDsl
public class RowScope internal constructor(
    private val sheet: SheetScope,
    public val generator: RowGenerator,
    private var nextColumn: Int,
    /** The column after the last one of the table around this row, which has taken its cells already. Null without a table. */
    private val tableEnd: Int?,
) {

    /** The number that Excel shows, for formulas such as `"B$number*C$number"`. */
    public val number: Int get() = generator.rowNum() + 1

    /** Sets the height in points. Excel uses 15 by default. */
    public fun height(points: Number) {
        generator.height(points.toFloat())
    }

    /** Leaves cells free before the next one. */
    public fun skip(count: Int = 1) {
        require(count in 0..sheet.columnsFrom(nextColumn)) { "Cannot skip $count cells" }
        nextColumn += count
    }

    /**
     * Adds a cell with a value, or a blank one for null. The last of the [styles] counts most, and [block] more than all of them.
     *
     * Numbers, dates, booleans and links stay what they are, and most other objects become their text.
     *
     * Unless a style has a number format, dates look like 1/15/26, 1/15/26 13:45 or 13:45, depending on the type of the value.
     * An `Instant` of Java or Kotlin becomes a text such as 2026-01-15T13:45:00Z, because its date depends on the time zone.
     * Use `instant.atZone(zone)`, for one of Kotlin after `toJavaInstant()`. A Kotlin `Duration` is an object of a value class, so
     * pass for example `duration.toDouble(DurationUnit.HOURS)`.
     *
     * @throws IllegalArgumentException for a list or array, which needs [cells], for an object of a value class, where you
     * can pass what is in it, and for an object without a text of its own
     */
    public fun cell(value: Any?, vararg styles: Style, block: CellScope.() -> Unit = {}): CellRef {
        val content = toCellValue(value)
        return next({ havingValue(content) }, styles, block)
    }

    /** Adds a cell with a formula, with or without an equals sign in front. */
    public fun formula(formula: String, vararg styles: Style, block: CellScope.() -> Unit = {}): CellRef =
        next({ withFormula(formula) }, styles, block)

    /** Adds a cell with a link, in blue and underlined unless there are [styles]. */
    public fun link(address: String, text: String = address, vararg styles: Style, block: CellScope.() -> Unit = {}): CellRef =
        next({ havingValue(Link(address, text)).usingStyle(BuiltInStyles.URL) }, styles, block)

    /** Adds a cell for each value, all with the same look. Write `cells(*array)` for those in an array. */
    public fun cells(vararg values: Any?, styles: List<Style> = emptyList(), block: CellScope.() -> Unit = {}) {
        cells(values.asList(), styles, block)
    }

    /** Adds a cell for each value, all with the same look. */
    public fun cells(values: Iterable<*>, styles: List<Style> = emptyList(), block: CellScope.() -> Unit = {}) {
        values.forEach { cell(it, *styles.toTypedArray(), block = block) }
    }

    private fun next(content: CellGenerator.() -> Unit, styles: Array<out Style>, block: CellScope.() -> Unit): CellRef {
        val column = nextColumn++
        if (tableEnd == null) {
            sheet.take(generator.rowNum(), column, 1)
        } else {
            check(column < tableEnd) { "${addressOf(generator.rowNum(), column)} is outside the table, which has fewer headers" }
        }
        val cell = CellScope(sheet, generator.cell(column), inTable = tableEnd != null)
        val ref = cell.write(content, styles, block)
        if (tableEnd == null) nextColumn += cell.span - 1
        return ref
    }
}

/**
 * A cell and its look.
 *
 * @property generator the Java API, for what this one does not cover
 */
@WorkbookDsl
public class CellScope internal constructor(
    private val sheet: SheetScope,
    public val generator: CellGenerator,
    private val inTable: Boolean,
) : StyleScope(generator) {
    init {
        check(!generator.hasValue()) { sheet.taken(generator.rowNum(), generator.columnNum()) }
    }

    /** How many columns the cell covers, also if the Java API has merged it. */
    internal val span get() = generator.mergedCells + 1

    /**
     * Merges this cell with the next ones, so that it covers this many columns.
     *
     * @throws IllegalStateException in a table, which cannot have merged cells, or if one of the cells is taken already
     */
    public fun span(columns: Int) {
        require(columns >= 1) { "A cell cannot cover $columns columns" }
        check(!inTable) { "A table cannot have merged cells" }
        check(span == 1) { "The cell already covers $span columns" }
        sheet.takeUnmerged(generator.rowNum(), generator.columnNum() + 1, columns - 1)
        generator.mergeWithNextXCells(columns - 1)
    }

    /** Sets the width of the whole column in characters. */
    public fun width(characters: Number) {
        generator.cellWidth(characters.toFloat())
    }

    internal fun write(content: CellGenerator.() -> Unit, styles: Array<out Style>, block: CellScope.() -> Unit): CellRef {
        generator.content()
        if (styles.isNotEmpty()) generator.usingStyles(styles.map(sheet.workbook::nameOf))
        block()
        return CellRef(sheet, generator.rowNum() + 1, CellReference.convertNumToColString(generator.columnNum()))
    }
}

/** The value as the Java API takes it, which does not know the types of Kotlin. */
internal fun toCellValue(value: Any?): Any? = when (value) {
    null, is String, is Number, is Boolean -> value
    is UInt -> value.toLong()
    is ULong -> BigInteger(value.toString())
    is UShort -> value.toInt()
    is UByte -> value.toInt()
    is CellRef -> throw IllegalArgumentException("A cell cannot have the cell $value as its value. Use formula(\"$value\")")
    is CellRange -> throw IllegalArgumentException("A cell cannot have the cells $value as its value. Use a formula such as SUM($value)")
    // These are iterable, but have a text.
    is Path, is Throwable -> value
    is Iterable<*>, is Map<*, *>, is Sequence<*> -> throw IllegalArgumentException("A cell has one value, not those of ${value.javaClass.name}. Use cells(...) with a list")
    else -> {
        require(!value.javaClass.isArray) { "A cell has one value, not an array. Use cells(*array)" }
        require(value != Unit && value !is Function<*> && value.javaClass.getMethod("toString").declaringClass != Any::class.java) {
            "A ${value.javaClass.name} has no text for a cell"
        }
        require(!value.javaClass.isAnnotationPresent(JvmInline::class.java)) {
            "${value.javaClass.simpleName} is a value class, so it is not clear what the cell should show. Pass the value in it, or its text"
        }
        value
    }
}
