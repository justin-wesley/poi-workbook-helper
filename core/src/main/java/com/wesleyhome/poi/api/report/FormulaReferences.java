package com.wesleyhome.poi.api.report;

import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.util.CellReference;

import java.util.ArrayDeque;
import java.util.ArrayList;
import java.util.Deque;
import java.util.List;
import java.util.Locale;
import java.util.Set;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * What the formula of a column in a table refers to by name.
 *
 * @param toOwnValues the references to its own table whose values Excel needs for certain, as the text in their brackets. It is empty
 *                    for the whole table. Others are left out: a circle that is not found is better than a formula refused for no reason
 * @param toOthers    whether there are names of anything else, such as another table or sheet
 */
record FormulaReferences(List<String> toOwnValues, boolean toOthers) {
    /** Brackets can have other brackets inside. An apostrophe in brackets escapes. */
    private static final String BRACKETS = "\\[(?:'.|[^\\[\\]']++|\\[(?:'.|[^\\[\\]']++)*+])*+]";
    private static final String NAME = "(?<![\\p{L}\\d_.\\\\$])[\\p{L}_\\\\][\\p{L}\\d_.\\\\]*+";
    private static final Pattern TOKEN = Pattern.compile("\"[^\"]*\"|(?<sheet>'[^']*'|" + NAME + "!)"
        + "|(?<name>" + NAME + ")(?:(?<function>\\()|(?<ofName>" + BRACKETS + "))?+"
        + "|(?<ofOwnTable>" + BRACKETS + ")|[()]", Pattern.DOTALL);
    private static final Pattern CELL = Pattern.compile("([A-Za-z]{1,3})(\\d{1,7})");
    /**
     * These need the values of all their arguments. Many others do not, or not always: ROWS, OFFSET, IF, VLOOKUP, SUMIFS and
     * the like can take a reference to their own column.
     */
    private static final Set<String> NEED_VALUES = Set.of("SUM", "AVERAGE", "MEDIAN", "MIN", "MAX", "PRODUCT", "SUMPRODUCT", "SUBTOTAL", "COUNT",
        "COUNTA", "COUNTBLANK", "ABS", "INT", "MOD", "ROUND", "ROUNDUP", "ROUNDDOWN", "AND", "OR", "NOT", "ISBLANK", "ISERROR", "ISNUMBER", "ISTEXT",
        "N", "T", "VALUE", "TEXT", "LEN", "CONCATENATE");
    /**
     * The start of the formula or an argument, or an operator that calculates. Not a colon, a space or the end of another
     * reference, which make another reference.
     */
    private static final String BEFORE_VALUES = "(,;+-*/^&=<>%";
    /** The same for the end. */
    private static final String AFTER_VALUES = "),;+-*/^&=<>%";

    /** Reads the formula of a column in a table with this name, which is null if it is not known. */
    static FormulaReferences of(String formula, String tableName) {
        List<String> toOwnValues = new ArrayList<>();
        boolean toOthers = false;
        Deque<String> openFunctions = new ArrayDeque<>();
        Matcher token = TOKEN.matcher(formula);
        while (token.find()) {
            String name = token.group("name");
            String brackets = token.group(name == null ? "ofOwnTable" : "ofName");
            if (token.group("function") != null) {
                openFunctions.push(name.toUpperCase(Locale.ROOT));
            } else if (token.group().equals("(")) {
                openFunctions.push("");
            } else if (token.group().equals(")")) {
                openFunctions.poll();
            } else if (name == null ? brackets != null : name.equalsIgnoreCase(tableName)) {
                if (needsValues(openFunctions, formula.substring(0, token.start()).stripTrailing(), formula.substring(token.end()).stripLeading())) {
                    toOwnValues.add(brackets == null ? "" : brackets.substring(1, brackets.length() - 1));
                }
            } else if (token.group("sheet") != null || name != null && (brackets != null || !isCellOrConstant(name))) {
                toOthers = true;
            }
        }
        // A bracket that is left has no other one, which is wrong in any case.
        return new FormulaReferences(toOwnValues, toOthers && !TOKEN.matcher(formula).replaceAll(" ").contains("["));
    }

    private static boolean needsValues(Deque<String> openFunctions, String before, String after) {
        char previous = before.isEmpty() ? '(' : before.charAt(before.length() - 1);
        char next = after.isEmpty() ? ')' : after.charAt(0);
        // Alone in parentheses of its own, it is still a reference, as in ([S]) $A$2:$A$3 or ([A],[S]).
        boolean alone = "".equals(openFunctions.peek()) && "(,".indexOf(previous) >= 0 && "),".indexOf(next) >= 0;
        return !alone && BEFORE_VALUES.indexOf(previous) >= 0 && AFTER_VALUES.indexOf(next) >= 0
            && openFunctions.stream().allMatch(function -> function.isEmpty() || NEED_VALUES.contains(function));
    }

    private static boolean isCellOrConstant(String name) {
        Matcher cell = CELL.matcher(name);
        return cell.matches() && CellReference.cellReferenceIsWithinRange(cell.group(1), cell.group(2), SpreadsheetVersion.EXCEL2007)
            || name.equalsIgnoreCase("TRUE") || name.equalsIgnoreCase("FALSE");
    }
}
