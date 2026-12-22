package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.DefaultTableConfiguration;
import com.wesleyhome.poi.api.RowGenerator;
import com.wesleyhome.poi.api.TableTotals;
import com.wesleyhome.poi.api.WorkbookGenerator;
import com.wesleyhome.poi.api.internal.DefaultTableTotals.Total;
import com.wesleyhome.poi.api.internal.FormulaLength;
import com.wesleyhome.poi.api.internal.TableHeaderRules;
import org.apache.poi.ss.formula.EvaluationCell;
import org.apache.poi.ss.formula.EvaluationName;
import org.apache.poi.ss.formula.EvaluationSheet;
import org.apache.poi.ss.formula.FormulaParser;
import org.apache.poi.ss.formula.FormulaType;
import org.apache.poi.ss.formula.ptg.NamePtg;
import org.apache.poi.ss.formula.ptg.Ptg;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.BaseXSSFEvaluationWorkbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.IOException;
import java.io.UncheckedIOException;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.NavigableMap;
import java.util.Optional;
import java.util.Set;
import java.util.TreeSet;
import java.util.regex.Pattern;

/** Finds formulas that cannot be read, before the workbook with the tables that they refer to is complete. */
final class FormulaRules {
    /** Null until the first formula. */
    private AnyNames workbook;

    /** What is wrong with the formula, or null. Whether a table exists is only known when the workbook is created. */
    String problemOf(String formula) {
        if (formula.contains("[")) {
            return null;
        }
        String withoutEqualsSign = formula.startsWith("=") ? formula.substring(1) : formula;
        Optional<String> tooLong = FormulaLength.problemOf(withoutEqualsSign);
        if (tooLong.isPresent()) {
            return "has a formula that " + tooLong.get();
        }
        if (workbook == null) {
            workbook = new AnyNames();
        }
        try {
            FormulaParser.parse(withoutEqualsSign, workbook, FormulaType.CELL, 0);
            return null;
        } catch (RuntimeException e) {
            // Not only FormulaParseException: a string of more than 255 characters, for one, throws something else.
            return String.format("has a formula that cannot be read: '%s'. %s", formula, e.getMessage());
        }
    }

    /**
     * The table that a report is going to be.
     *
     * @param tableName the name that was chosen for it, or null
     * @param totals    what goes below the columns, by their positions in the table
     */
    record TableOfReport(String sheetName, int headerRow, NavigableMap<Integer, String> headers, String tableName, Map<Integer, Total> totals) {
        private static final Pattern IN_BRACKETS = Pattern.compile("\\[((?:'.|[^\\[\\]'])*+)]", Pattern.DOTALL);

        /**
         * What the core has against the formula in this column, tried in a workbook with nothing but this table. Nothing if
         * the formula refers to anything else, which later reports may add.
         */
        Optional<String> problemOf(String formula, int column) {
            if (FormulaReferences.of(formula, tableName).toOthers()) {
                return Optional.empty();
            }
            WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
            RowGenerator row = workbook.sheet(sheetName).row(headerRow);
            headers.forEach((columnNum, header) -> row.cell(columnNum).havingValue(header));
            row.cell(headers.firstKey()).startTable();
            RowGenerator firstRecord = workbook.sheet(sheetName).row(headerRow + 1);
            firstRecord.cell(column).withFormula(formula);
            TableTotals totalsRow = totals.isEmpty() ? TableTotals.NONE : TableTotals.labeled("Total");
            firstRecord.cell(headers.lastKey()).endTable(new DefaultTableConfiguration(null, totalsRow, tableName));
            try (Workbook ignored = workbook.createWorkbook()) {
                return Optional.empty();
            } catch (RuntimeException e) {
                return Optional.of(e.getMessage());
            } catch (IOException e) {
                throw new UncheckedIOException(e);
            }
        }

        /** The columns whose values Excel needs to calculate this formula. */
        Set<Integer> columnsNeededFor(String formula) {
            Set<Integer> columns = new TreeSet<>();
            FormulaReferences.of(formula, tableName).toOwnValues().forEach(reference -> columns.addAll(columnsNeededForReference(reference.strip())));
            return columns;
        }

        private List<Integer> columnsNeededForReference(String reference) {
            String text = reference.startsWith("@") ? reference.substring(1).strip() : reference;
            List<String> names = text.startsWith("[") ? IN_BRACKETS.matcher(text).results().map(match -> match.group(1)).toList()
                : text.isEmpty() ? List.of() : List.of(text);
            List<String> parts = names.stream().filter(name -> name.startsWith("#")).map(part -> part.strip().toLowerCase(Locale.ROOT)).toList();
            List<Integer> columns = columnsBetween(names.subList(parts.size(), names.size()));
            if (parts.equals(List.of("#headers"))) {
                return List.of();
            }
            if (parts.equals(List.of("#totals"))) {
                return columns.stream().filter(this::hasTotalOfValues).toList();
            }
            return columns;
        }

        /** All columns if there are no names, and none if one does not exist. */
        private List<Integer> columnsBetween(List<String> names) {
            List<Integer> all = List.copyOf(headers.keySet());
            if (names.isEmpty()) {
                return all;
            }
            int first = positionOf(names.get(0));
            int last = positionOf(names.get(names.size() - 1));
            return first < 0 || last < 0 ? List.of() : all.subList(Math.min(first, last), Math.max(first, last) + 1);
        }

        private int positionOf(String name) {
            List<String> comparable = headers.values().stream().map(TableHeaderRules::toComparable).toList();
            String header = name.replaceAll("(?s)'(.)", "$1");
            int position = comparable.indexOf(TableHeaderRules.toComparable(header));
            return position >= 0 ? position : comparable.indexOf(TableHeaderRules.toComparable(header.strip()));
        }

        private boolean hasTotalOfValues(int column) {
            Total total = totals.get(headers.headMap(column).size());
            return total != null && total.function() != null;
        }
    }

    /** A workbook with every name
 that a formula asks for. */
    private static final class AnyNames extends BaseXSSFEvaluationWorkbook {

        AnyNames() {
            super(workbookWithSheet());
        }

        private static XSSFWorkbook workbookWithSheet() {
            XSSFWorkbook workbook = new XSSFWorkbook();
            workbook.createSheet();
            return workbook;
        }

        @Override
        public EvaluationName getName(String name, int sheetIndex) {
            return new AnyName(name);
        }

        @Override
        public int getSheetIndex(EvaluationSheet sheet) {
            throw new UnsupportedOperationException();
        }

        @Override
        public EvaluationSheet getSheet(int sheetIndex) {
            throw new UnsupportedOperationException();
        }

        @Override
        public Ptg[] getFormulaTokens(EvaluationCell cell) {
            throw new UnsupportedOperationException();
        }
    }

    /** Can stand for a table as well as for a function that POI does not know. */
    private record AnyName(String getNameText) implements EvaluationName {
        @Override
        public boolean isFunctionName() {
            return true;
        }

        @Override
        public boolean isRange() {
            return true;
        }

        @Override
        public boolean hasFormula() {
            return false;
        }

        @Override
        public Ptg[] getNameDefinition() {
            throw new UnsupportedOperationException();
        }

        @Override
        public NamePtg createPtg() {
            return new NamePtg(0);
        }
    }
}
