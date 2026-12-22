package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.DefaultTableConfiguration;
import com.wesleyhome.poi.api.RowGenerator;
import com.wesleyhome.poi.api.TableTotals;
import com.wesleyhome.poi.api.WorkbookGenerator;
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
import java.util.NavigableMap;
import java.util.Optional;
import java.util.regex.MatchResult;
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
        if (workbook == null) {
            workbook = new AnyNames();
        }
        try {
            FormulaParser.parse(formula.startsWith("=") ? formula.substring(1) : formula, workbook, FormulaType.CELL, 0);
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
     */
    record TableOfReport(String sheetName, int headerRow, NavigableMap<Integer, String> headers, String tableName, boolean hasTotals) {
        /** Texts, and brackets, which can have other brackets inside. An apostrophe in brackets escapes. */
        private static final Pattern WITHOUT_NAMES = Pattern.compile("\"[^\"]*\"|\\[(?:'.|[^\\[\\]']++|\\[(?:'.|[^\\[\\]']++)*+])*+]");
        /** Names that are not a function. */
        private static final Pattern NAME = Pattern.compile("(?<![\\p{L}\\d_.\\\\$])[\\p{L}_\\\\][\\p{L}\\d_.\\\\]*+(?!\\()");
        private static final Pattern CELL = Pattern.compile("[A-Za-z]{1,3}\\d+");

        /**
         * What the core has against the formula in this column, tried in a workbook with nothing but this table. Nothing if
         * the formula refers to anything else, which later reports may add.
         */
        Optional<String> problemOf(String formula, int column) {
            if (refersToOthers(formula)) {
                return Optional.empty();
            }
            WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
            RowGenerator row = workbook.sheet(sheetName).row(headerRow);
            headers.forEach((columnNum, header) -> row.cell(columnNum).havingValue(header));
            row.cell(headers.firstKey()).startTable();
            RowGenerator firstRecord = workbook.sheet(sheetName).row(headerRow + 1);
            firstRecord.cell(column).withFormula(formula);
            TableTotals totals = hasTotals ? TableTotals.labeled("Total") : TableTotals.NONE;
            firstRecord.cell(headers.lastKey()).endTable(new DefaultTableConfiguration(null, totals, tableName));
            try (Workbook ignored = workbook.createWorkbook()) {
                return Optional.empty();
            } catch (RuntimeException e) {
                return Optional.of(e.getMessage());
            } catch (IOException e) {
                throw new UncheckedIOException(e);
            }
        }

        private boolean refersToOthers(String formula) {
            String rest = WITHOUT_NAMES.matcher(formula).replaceAll(" ");
            // A bracket that is left has no other one, which is wrong in any case.
            return !rest.contains("[") && NAME.matcher(rest).results()
                .map(MatchResult::group)
                .anyMatch(name -> !name.equalsIgnoreCase(tableName) && !CELL.matcher(name).matches() && !name.equalsIgnoreCase("TRUE") && !name.equalsIgnoreCase("FALSE"));
        }
    }

    /** A workbook with every name that a formula asks for. */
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
