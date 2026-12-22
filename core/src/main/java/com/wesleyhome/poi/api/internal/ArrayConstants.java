package com.wesleyhome.poi.api.internal;

import org.apache.poi.hssf.record.CellValueRecordInterface;
import org.apache.poi.hssf.record.aggregates.FormulaRecordAggregate;
import org.apache.poi.hssf.usermodel.HSSFSheet;
import org.apache.poi.ss.formula.ptg.AbstractFunctionPtg;
import org.apache.poi.ss.formula.ptg.ArrayPtg;
import org.apache.poi.ss.formula.ptg.AttrPtg;
import org.apache.poi.ss.formula.ptg.ControlPtg;
import org.apache.poi.ss.formula.ptg.MemAreaPtg;
import org.apache.poi.ss.formula.ptg.MemFuncPtg;
import org.apache.poi.ss.formula.ptg.OperationPtg;
import org.apache.poi.ss.formula.ptg.Ptg;
import org.apache.poi.ss.usermodel.Cell;

import java.util.ArrayDeque;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Deque;
import java.util.Iterator;
import java.util.List;

/**
 * Corrects array constants such as {1,2,3} in the formulas of an .xls file, which POI writes in a way that Excel shows as
 * #N/A, or of which it takes only the first value. The parts of a formula are in reverse Polish notation there.
 */
final class ArrayConstants {
    /** Without the values, which come after all parts of the formula. */
    private static final int SIZE_OF_ARRAY = 8;

    private ArrayConstants() {
    }

    static void correct(HSSFSheet sheet) {
        for (Iterator<CellValueRecordInterface> cells = sheet.getSheet().getCellValueIterator(); cells.hasNext(); ) {
            if (cells.next() instanceof FormulaRecordAggregate formula) {
                Ptg[] parts = formula.getFormulaTokens();
                if (Arrays.stream(parts).anyMatch(ArrayPtg.class::isInstance)) {
                    checkHasNoUnion(parts, formula, sheet);
                    correctClasses(parts);
                    correctJumps(parts);
                    formula.setParsedExpression(parts);
                }
            }
        }
    }

    /** For ranges such as (A1,B2), POI leaves out data that comes before the values of constants, and then Excel crashes. */
    private static void checkHasNoUnion(Ptg[] parts, FormulaRecordAggregate formula, HSSFSheet sheet) {
        if (Arrays.stream(parts).anyMatch(MemAreaPtg.class::isInstance)) {
            Cell cell = sheet.getRow(formula.getRow()).getCell(formula.getColumn());
            throw new IllegalArgumentException(String.format("The formula '%s' in cell %s on sheet '%s' has both an array such as {1,2} and "
                + "several ranges in parentheses such as (A1,B2), which cannot be written to an .xls file. Put one of them in another cell",
                LinkAddressRules.abbreviate(cell.getCellFormula()), cell.getAddress(), sheet.getSheetName()));
        }
    }

    /**
     * Says of each constant whether it is meant as an array, or as a single value. Like in Excel, it is an array if a
     * function around it can take one, also if there are others in between, as in SUM(ABS({-3,2})).
     */
    private static void correctClasses(Ptg[] parts) {
        // For each operand so far, the constants that it consists of and that no function has taken as an array yet.
        Deque<List<ArrayPtg>> operands = new ArrayDeque<>();
        for (Ptg part : parts) {
            if (part instanceof OperationPtg operation) {
                List<ArrayPtg> open = new ArrayList<>();
                for (int i = operation.getNumberOfOperands() - 1; i >= 0; i--) {
                    boolean single = !(operation instanceof AbstractFunctionPtg function) || function.getParameterClass(i) == Ptg.CLASS_VALUE;
                    take(operands.pop(), single, open);
                }
                operands.push(open);
            } else if (part instanceof AttrPtg && ((AttrPtg) part).isSum()) {
                List<ArrayPtg> open = new ArrayList<>();
                take(operands.pop(), false, open);
                operands.push(open);
            } else if (part instanceof ArrayPtg) {
                operands.push(List.of((ArrayPtg) part));
            } else if (!(part instanceof ControlPtg || part instanceof MemFuncPtg)) {
                operands.push(List.of());
            }
        }
        operands.pop().forEach(array -> array.setClass(Ptg.CLASS_VALUE));
    }

    private static void take(List<ArrayPtg> operand, boolean single, List<ArrayPtg> open) {
        if (single) {
            open.addAll(operand);
        } else {
            operand.forEach(array -> array.setClass(Ptg.CLASS_ARRAY));
        }
    }

    /**
     * IF jumps over the part that does not apply. POI counts the values of constants as well, which are not there. Its
     * evaluator expects that, and throws for the right distance, also in files that Excel saved.
     */
    private static void correctJumps(Ptg[] parts) {
        for (int i = 0; i < parts.length; i++) {
            if (parts[i] instanceof AttrPtg jump && (jump.isOptimizedIf() || jump.isSkip())) {
                // The jump to the end of the function goes to the byte before.
                int extra = jump.isSkip() ? 1 : 0;
                int valuesOnTheWay = 0;
                int left = jump.getData() + extra;
                for (int next = i + 1; next < parts.length && left > 0; next++) {
                    left -= parts[next].getSize();
                    if (parts[next] instanceof ArrayPtg) {
                        valuesOnTheWay += parts[next].getSize() - SIZE_OF_ARRAY;
                    }
                }
                int distance = jump.getData() - valuesOnTheWay;
                parts[i] = jump.isSkip() ? AttrPtg.createSkip(distance) : AttrPtg.createIf(distance);
            }
        }
    }
}
