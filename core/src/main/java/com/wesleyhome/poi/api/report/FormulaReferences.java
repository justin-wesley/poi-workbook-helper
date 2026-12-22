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
 * @param toOwnValues the references to its own table that Excel cannot do without, as the text in their brackets. It is empty for the whole table
 * @param toOthers    whether there are names of anything else, such as another table or sheet
 */
record FormulaReferences(List<String> toOwnValues, boolean toOthers) {
    /** Brackets can have other brackets inside. An apostrophe in brackets escapes. */
    private static final String BRACKETS = "\\[(?:'.|[^\\[\\]']++|\\[(?:'.|[^\\[\\]']++)*+])*+]";
    private static final Pattern TOKEN = Pattern.compile("\"[^\"]*\"|(?<sheet>'[^']*')"
        + "|(?<name>(?<![\\p{L}\\d_.\\\\$])[\\p{L}_\\\\][\\p{L}\\d_.\\\\]*+)(?:(?<function>\\()|(?<ofName>" + BRACKETS + "))?+"
        + "|(?<ofOwnTable>" + BRACKETS + ")|[()]", Pattern.DOTALL);
    private static final Pattern CELL = Pattern.compile("([A-Za-z]{1,3})(\\d{1,7})");
    /** Their first argument is a place. What they read there can be the value of another row. */
    private static final Set<String> TAKE_A_PLACE = Set.of("ROW", "ROWS", "COLUMN", "COLUMNS", "AREAS", "ISREF", "ISFORMULA", "FORMULATEXT",
        "SHEET", "INDEX", "OFFSET");
    /** Excel does not calculate every argument of these in every row. CELL is here because its place is the second argument. */
    private static final Set<String> MAY_NOT_NEED = Set.of("IF", "IFS", "IFERROR", "IFNA", "CHOOSE", "SWITCH", "CELL");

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
                openFunctions.push(name.toUpperCase(Locale.ROOT).replace("_XLFN.", ""));
            } else if (token.group().equals("(")) {
                openFunctions.push("");
            } else if (token.group().equals(")")) {
                openFunctions.poll();
            } else if (name == null ? brackets != null : name.equalsIgnoreCase(tableName)) {
                if (needsValues(openFunctions, formula.substring(0, token.start()))) {
                    toOwnValues.add(brackets == null ? "" : brackets.substring(1, brackets.length() - 1));
                }
            } else if (token.group("sheet") != null || name != null && (brackets != null || !isCellOrConstant(name))) {
                toOthers = true;
            }
        }
        // A bracket that is left has no other one, which is wrong in any case.
        return new FormulaReferences(toOwnValues, toOthers && !TOKEN.matcher(formula).replaceAll(" ").contains("["));
    }

    private static boolean needsValues(Deque<String> openFunctions, String before) {
        return openFunctions.stream().noneMatch(MAY_NOT_NEED::contains)
            && !(before.stripTrailing().endsWith("(") && TAKE_A_PLACE.contains(openFunctions.element()));
    }

    private static boolean isCellOrConstant(String name) {
        Matcher cell = CELL.matcher(name);
        return cell.matches() && CellReference.cellReferenceIsWithinRange(cell.group(1), cell.group(2), SpreadsheetVersion.EXCEL2007)
            || name.equalsIgnoreCase("TRUE") || name.equalsIgnoreCase("FALSE");
    }
}
