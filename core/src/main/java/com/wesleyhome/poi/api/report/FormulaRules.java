package com.wesleyhome.poi.api.report;

import org.apache.poi.ss.formula.EvaluationCell;
import org.apache.poi.ss.formula.EvaluationName;
import org.apache.poi.ss.formula.EvaluationSheet;
import org.apache.poi.ss.formula.FormulaParser;
import org.apache.poi.ss.formula.FormulaType;
import org.apache.poi.ss.formula.ptg.NamePtg;
import org.apache.poi.ss.formula.ptg.Ptg;
import org.apache.poi.xssf.usermodel.BaseXSSFEvaluationWorkbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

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
