package com.wesleyhome.poi.api.internal;

import org.apache.poi.hssf.record.CellValueRecordInterface;
import org.apache.poi.hssf.record.aggregates.FormulaRecordAggregate;
import org.apache.poi.hssf.usermodel.HSSFSheet;
import org.apache.poi.ss.formula.ptg.AbstractFunctionPtg;
import org.apache.poi.ss.formula.ptg.AreaPtgBase;
import org.apache.poi.ss.formula.ptg.ArrayPtg;
import org.apache.poi.ss.formula.ptg.AttrPtg;
import org.apache.poi.ss.formula.ptg.ControlPtg;
import org.apache.poi.ss.formula.ptg.MemAreaPtg;
import org.apache.poi.ss.formula.ptg.OperationPtg;
import org.apache.poi.ss.formula.ptg.ParenthesisPtg;
import org.apache.poi.ss.formula.ptg.Ptg;
import org.apache.poi.ss.formula.ptg.RefPtgBase;
import org.apache.poi.ss.formula.ptg.ScalarConstantPtg;
import org.apache.poi.ss.formula.ptg.ValueOperatorPtg;
import org.apache.poi.ss.usermodel.Cell;

import java.util.ArrayDeque;
import java.util.Arrays;
import java.util.Deque;
import java.util.Iterator;
import java.util.LinkedList;
import java.util.List;
import java.util.Set;
import java.util.stream.IntStream;

/**
 * Corrects array constants such as {1,2,3} in the formulas of an .xls file, which POI writes in a way that Excel shows as
 * #N/A, or of which it takes only the first value.
 * <p>
 * This is only for formulas in which every part is known to give the result that Excel gives in an .xlsx file. All others
 * stay as POI writes them, because a correction that is not complete can turn #N/A, or even the right result, into a wrong
 * number.
 */
final class ArrayConstants {
    /** Without the values, which come after all parts of the formula. */
    private static final int SIZE_OF_ARRAY = 8;
    /** Compared with Excel. Do not add one without that: OFFSET, N, T and TRANSPOSE, for example, need more than this. */
    private static final Set<String> FUNCTIONS = Set.of("SUM", "SUMPRODUCT", "MIN", "MAX", "AVERAGE", "COUNT", "COUNTA", "PRODUCT",
        "MATCH", "LOOKUP", "VLOOKUP", "HLOOKUP", "INDEX", "LARGE", "SMALL", "COUNTIF", "SUMIF", "AND", "OR", "IF");

    private ArrayConstants() {
    }

    static void correct(HSSFSheet sheet) {
        for (Iterator<CellValueRecordInterface> cells = sheet.getSheet().getCellValueIterator(); cells.hasNext(); ) {
            if (cells.next() instanceof FormulaRecordAggregate formula) {
                Ptg[] parts = formula.getFormulaTokens();
                if (Arrays.stream(parts).anyMatch(ArrayPtg.class::isInstance)) {
                    checkCombinesNoRanges(parts, formula, sheet);
                    Expression expression = Expression.of(parts);
                    if (expression.isKnown()) {
                        expression.correctClasses(false);
                        correctJumps(parts);
                        formula.setParsedExpression(parts);
                    }
                }
            }
        }
    }

    /** For ranges such as (A1,B2), POI leaves out data that comes before the values of constants, and then Excel crashes. */
    private static void checkCombinesNoRanges(Ptg[] parts, FormulaRecordAggregate formula, HSSFSheet sheet) {
        if (Arrays.stream(parts).anyMatch(MemAreaPtg.class::isInstance)) {
            Cell cell = sheet.getRow(formula.getRow()).getCell(formula.getColumn());
            throw new IllegalArgumentException(String.format("The formula '%s' in cell %s on sheet '%s' has both an array such as {1,2} and "
                + "ranges that are combined, such as (A1,B2) or (A1:B2 B1:B3), which cannot be written to an .xls file. Put one of them in "
                + "another cell", LinkAddressRules.abbreviate(cell.getCellFormula()), cell.getAddress(), sheet.getSheetName()));
        }
    }

    /**
     * IF jumps over the part that does not apply. POI counts the values of constants as well, which are not there. Its
     * evaluator expects that, and throws for the right distance, also in files that Excel saved.
     */
    private static void correctJumps(Ptg[] parts) {
        for (int i = 0; i < parts.length; i++) {
            if (parts[i] instanceof AttrPtg jump && (jump.isOptimizedIf() || jump.isSkip())) {
                int valuesOnTheWay = 0;
                int left = jump.getData();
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

    /** A constant, a reference, or a function or operator with what it is applied to. */
    private record Expression(Ptg part, List<Expression> operands) {

        /** The parts of a formula are in reverse Polish notation: a function comes after its operands. */
        static Expression of(Ptg[] parts) {
            Deque<Expression> expressions = new ArrayDeque<>();
            for (Ptg part : parts) {
                boolean hasOne = part instanceof ParenthesisPtg || part instanceof AttrPtg attribute && attribute.isSum();
                if (hasOne || !(part instanceof ControlPtg)) {
                    int count = hasOne ? 1 : part instanceof OperationPtg operation ? operation.getNumberOfOperands() : 0;
                    LinkedList<Expression> operands = new LinkedList<>();
                    for (int i = 0; i < count; i++) {
                        operands.addFirst(expressions.pop());
                    }
                    expressions.push(new Expression(part, operands));
                }
            }
            return expressions.pop();
        }

        boolean isKnown() {
            if (part instanceof AbstractFunctionPtg function) {
                return FUNCTIONS.contains(function.getName())
                    && IntStream.range(0, operands.size()).allMatch(i -> isKnownOperand(function.getName(), i));
            }
            if (part instanceof ParenthesisPtg && (operands.get(0).isReference() || operands.get(0).part instanceof AbstractFunctionPtg)) {
                return false; // POI does not say of these what the function around the parentheses needs.
            }
            return (operands.isEmpty() ? isReference() || isArray() || part instanceof ScalarConstantPtg
                : part instanceof ValueOperatorPtg || part instanceof ControlPtg) && operands.stream().allMatch(Expression::isKnown);
        }

        private boolean isKnownOperand(String function, int index) {
            Expression operand = operands.get(index);
            if (isTable(function, index)) {
                return operand.isReference() || operand.isArray() || function.equals("VLOOKUP") && operand.isChoiceOfRanges();
            }
            boolean mustBeSingle = switch (function) {
                case "INDEX" -> true;
                case "VLOOKUP", "HLOOKUP" -> index == 0;
                case "MATCH" -> index == 2;
                default -> false;
            };
            return operand.isKnown() && !(mustBeSingle && operand.hasSeveralValues());
        }

        /** Whether the function looks for something in this operand. */
        private static boolean isTable(String function, int index) {
            return switch (function) {
                case "VLOOKUP", "HLOOKUP", "MATCH" -> index == 1;
                case "LOOKUP" -> index > 0;
                case "INDEX" -> index == 0;
                default -> false;
            };
        }

        /** As in VLOOKUP(3,CHOOSE({1,2},B1:B3,A1:A3),2), which looks to the left. */
        private boolean isChoiceOfRanges() {
            return part instanceof AbstractFunctionPtg function && function.getName().equals("CHOOSE")
                && operands.get(0).isArray() && operands.stream().skip(1).allMatch(Expression::isReference);
        }

        private boolean isReference() {
            return part instanceof RefPtgBase || part instanceof AreaPtgBase;
        }

        private boolean isArray() {
            return part instanceof ArrayPtg;
        }

        private boolean hasSeveralValues() {
            String function = part instanceof AbstractFunctionPtg called ? called.getName() : "";
            return isArray() || part instanceof AreaPtgBase || IntStream.range(0, operands.size())
                .anyMatch(i -> !isTable(function, i) && operands.get(i).hasSeveralValues());
        }

        /**
         * Says of each constant whether it is meant as an array, or as a single value. Like in Excel, it is an array if a
         * function around it can take one, also if there are others in between, as in SUM(COUNTIF(A1:A3,{1,2})).
         */
        void correctClasses(boolean asArray) {
            if (isArray()) {
                part.setClass(asArray ? Ptg.CLASS_ARRAY : Ptg.CLASS_VALUE);
            }
            for (int i = 0; i < operands.size(); i++) {
                boolean takesArray = part instanceof AttrPtg
                    || part instanceof AbstractFunctionPtg function && function.getParameterClass(i) != Ptg.CLASS_VALUE;
                operands.get(i).correctClasses(asArray || takesArray);
            }
        }
    }
}
