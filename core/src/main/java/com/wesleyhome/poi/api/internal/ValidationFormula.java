package com.wesleyhome.poi.api.internal;

import org.apache.poi.hssf.usermodel.HSSFEvaluationWorkbook;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.formula.FormulaParser;
import org.apache.poi.ss.formula.FormulaParsingWorkbook;
import org.apache.poi.ss.formula.FormulaType;
import org.apache.poi.ss.formula.ptg.AreaPtgBase;
import org.apache.poi.ss.formula.ptg.Area3DPtg;
import org.apache.poi.ss.formula.ptg.ArrayPtg;
import org.apache.poi.ss.formula.ptg.IntersectionPtg;
import org.apache.poi.ss.formula.ptg.Ptg;
import org.apache.poi.ss.formula.ptg.Pxg;
import org.apache.poi.ss.formula.ptg.Pxg3D;
import org.apache.poi.ss.formula.ptg.RangePtg;
import org.apache.poi.ss.formula.ptg.Ref3DPtg;
import org.apache.poi.ss.formula.ptg.RefPtgBase;
import org.apache.poi.ss.formula.ptg.UnionPtg;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.streaming.SXSSFEvaluationWorkbook;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;
import org.apache.poi.xssf.usermodel.XSSFEvaluationWorkbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.util.Optional;
import java.util.regex.Pattern;

/** A formula of a validation, for the top left cell of a range. */
record ValidationFormula(String formula, Sheet sheet, CellRangeAddress range) {
    /** What an .xls file has room for. */
    private static final int MAX_BYTES = 1800;
    private static final Pattern QUOTED = Pattern.compile("\"[^\"]*+\"|'[^']*+'");

    /** Returns the text for an .xlsx file, which POI writes without reading it, or throws an exception if Excel would not take it. */
    String toWrite() {
        parse(FormulaType.CELL);
        String written = EscapedText.escape(formula);
        refuse(FormulaLength.problemOf(written));
        return written;
    }

    /**
     * Returns the parts for an .xls file, or throws an exception if Excel would not take them. POI could make them of a text, but
     * not of every one: it has no dollar signs for whole columns, and changes the corners of a range that goes over the edge.
     */
    Ptg[] toWriteInOldFormat(boolean list) {
        Ptg[] parts = parse(list ? FormulaType.DATAVALIDATION_LIST : FormulaType.CELL);
        refuse(FormulaLength.problemOf(parts, MAX_BYTES));
        makeRelativeToRange(parts);
        return parts;
    }

    private Ptg[] parse(FormulaType type) {
        Workbook workbook = sheet.getWorkbook();
        if (QUOTED.matcher(formula).replaceAll("").contains("[")) {
            throw invalid("refers to a table or another workbook, which Excel does not allow there. For a table, write INDIRECT(\"Table1[Name]\")");
        }
        Ptg[] parts;
        try {
            parts = FormulaParser.parse(formula, parsingWorkbook(workbook), type, workbook.getSheetIndex(sheet));
        } catch (RuntimeException e) {
            // Not only FormulaParseException: a text of more than 255 characters, for one, throws something else.
            throw new IllegalArgumentException(message("cannot be read: " + e.getMessage()), e);
        }
        for (Ptg part : parts) {
            check(part, workbook);
        }
        return parts;
    }

    private static FormulaParsingWorkbook parsingWorkbook(Workbook workbook) {
        if (workbook instanceof HSSFWorkbook) {
            return HSSFEvaluationWorkbook.create((HSSFWorkbook) workbook);
        }
        return workbook instanceof SXSSFWorkbook ? SXSSFEvaluationWorkbook.create((SXSSFWorkbook) workbook) : XSSFEvaluationWorkbook.create((XSSFWorkbook) workbook);
    }

    private void check(Ptg part, Workbook workbook) {
        if (part instanceof UnionPtg || part instanceof IntersectionPtg || part instanceof ArrayPtg || part instanceof Pxg3D several && several.getLastSheetName() != null) {
            throw invalid("has several areas or sheets in one reference, or a fixed array, which Excel does not allow there");
        }
        if (part instanceof RangePtg) {
            throw invalid("has a range that ends in a function or another range, which Excel does not allow there. For one that grows, "
                + "write OFFSET(Sheet1!$A$1,0,0,COUNTA(Sheet1!$A:$A),1)");
        }
        if (part instanceof Pxg other && other.getSheetName() != null && workbook.getSheetIndex(other.getSheetName()) < 0
            || part instanceof Ref3DPtg cell && isMissing(cell.getExternSheetIndex(), workbook)
            || part instanceof Area3DPtg area && isMissing(area.getExternSheetIndex(), workbook)) {
            throw invalid("refers to a sheet that does not exist");
        }
    }

    private static boolean isMissing(int externalIndex, Workbook workbook) {
        return HSSFEvaluationWorkbook.create((HSSFWorkbook) workbook).convertFromExternSheetIndex(externalIndex) < 0;
    }

    /** An .xls file has the distances from the top left cell here, for which POI takes the numbers of the rows and columns. */
    private void makeRelativeToRange(Ptg[] parts) {
        for (Ptg part : parts) {
            if (part instanceof RefPtgBase cell) {
                cell.setRow(rowDistance(cell.getRow(), cell.isRowRelative()));
                cell.setColumn(columnDistance(cell.getColumn(), cell.isColRelative()));
            } else if (part instanceof AreaPtgBase area) {
                // As in A:A, but not $A1:$A$65536, of which only one end moves.
                boolean allRows = area.isFirstRowRelative() && area.isLastRowRelative()
                    && area.getFirstRow() == 0 && area.getLastRow() == SpreadsheetVersion.EXCEL97.getLastRowIndex();
                boolean allColumns = area.isFirstColRelative() && area.isLastColRelative()
                    && area.getFirstColumn() == 0 && area.getLastColumn() == SpreadsheetVersion.EXCEL97.getLastColumnIndex();
                area.setFirstRowRelative(area.isFirstRowRelative() && !allRows);
                area.setLastRowRelative(area.isLastRowRelative() && !allRows);
                area.setFirstColRelative(area.isFirstColRelative() && !allColumns);
                area.setLastColRelative(area.isLastColRelative() && !allColumns);
                area.setFirstRow(rowDistance(area.getFirstRow(), area.isFirstRowRelative()));
                area.setLastRow(rowDistance(area.getLastRow(), area.isLastRowRelative()));
                area.setFirstColumn(columnDistance(area.getFirstColumn(), area.isFirstColRelative()));
                area.setLastColumn(columnDistance(area.getLastColumn(), area.isLastColRelative()));
            }
        }
    }

    private int rowDistance(int row, boolean relative) {
        return relative ? Math.floorMod(row - range.getFirstRow(), SpreadsheetVersion.EXCEL97.getMaxRows()) : row;
    }

    private int columnDistance(int column, boolean relative) {
        return relative ? Math.floorMod(column - range.getFirstColumn(), SpreadsheetVersion.EXCEL97.getMaxColumns()) : column;
    }

    private void refuse(Optional<String> problem) {
        problem.ifPresent(text -> {
            throw invalid(text);
        });
    }

    private IllegalArgumentException invalid(String problem) {
        return new IllegalArgumentException(message(problem));
    }

    private String message(String problem) {
        return String.format("The formula '%s' of the validation of %s on sheet '%s' %s", LinkAddressRules.abbreviate(formula), range.formatAsString(),
            sheet.getSheetName(), problem);
    }
}
