package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.*;
import org.apache.poi.common.usermodel.HyperlinkType;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellAddress;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellUtil;

import java.sql.Time;
import java.sql.Timestamp;
import java.time.*;
import java.time.temporal.Temporal;
import java.util.ArrayList;
import java.util.Calendar;
import java.util.Collections;
import java.util.Date;
import java.util.List;
import java.util.Objects;
import java.util.function.UnaryOperator;
import java.util.stream.Collectors;
import java.util.stream.Stream;

import static com.wesleyhome.poi.api.creator.WorkbookCreator.formatCellRange;
import static com.wesleyhome.poi.api.internal.DefaultCellGenerator.GeneratorCellType.*;

public class DefaultCellGenerator implements CellGenerator, SpecStyleable<CellGenerator> {
    private static final LocalDateTime FIRST_MOMENT_OF_EXCEL = LocalDate.of(1900, 1, 1).atStartOfDay();
    /** Excel rounds to seconds. From here on that is a day which it does not have, and it shows only ####. */
    private static final LocalDateTime END_OF_EXCEL = LocalDateTime.of(9999, 12, 31, 23, 59, 59, 500_000_000);
    private final DefaultRowGenerator rowGenerator;
    private final int columnNum;
    /** Styling of this cell alone, on top of the named styles. Null if there is none. */
    private CellStyleSpec inlineStyle;
    private int cellsToMerge = 0;
    private Object cellValue;
    private GeneratorCellType cellType;
    private Float cellWidth;
    /** Each one is put on top of the ones before it. They are looked up when the cell is written. */
    private List<String> cellStyleNames = List.of();
    /** The number format of the column that this cell sums up, below all other styling, or null. */
    private String inheritedFormat;

    enum GeneratorCellType {
        DATE,
        BOOLEAN,
        INTEGER,
        URL,
        NUMERIC,
        STRING,
        FORMULA
    }

    DefaultCellGenerator(DefaultRowGenerator rowGenerator, int columnNum) {
        this.rowGenerator = rowGenerator;
        this.columnNum = columnNum;
    }

    private CellStyleManager cellStyleManager() {
        return rowGenerator.cellStyleManager();
    }

    @Override
    public CellGenerator change(UnaryOperator<CellStyleSpec> change) {
        rowGenerator.checkCanChange();
        inlineStyle = change.apply(inlineStyle == null ? CellStyleSpec.EMPTY : inlineStyle);
        return this;
    }

    @Override
    public int columnNum() {
        return columnNum;
    }

    @Override
    public CellAddress cellAddress() {
        return new CellAddress(this.rowNum(), this.columnNum());
    }

    @Override
    public int rowNum() {
        return rowGenerator.rowNum();
    }

    @Override
    public SheetGenerator sheet() {
        return rowGenerator.sheet();
    }

    @Override
    public CellGenerator autosize() {
        this.sheet().autosize(this.columnNum);
        return this;
    }

    @Override
    public CellGenerator hide() {
        this.sheet().hide(this.columnNum);
        return this;
    }

    @Override
    public CellGenerator havingValue(Object cellValue) {
        rowGenerator.checkCanChange();
        this.cellValue = DateKind.unchanging(cellValue);
        this.cellType = typeOf(cellValue);
        return this;
    }

    private static GeneratorCellType typeOf(Object cellValue) {
        if (cellValue instanceof Integer) {
            return INTEGER;
        } else if (cellValue instanceof Number) {
            return NUMERIC;
        } else if (cellValue instanceof Boolean) {
            return BOOLEAN;
        } else if (cellValue instanceof Link) {
            return URL;
        }
        return dateKindOf(cellValue) == null ? GeneratorCellType.STRING : DATE;
    }

    private static DateKind dateKindOf(Object cellValue) {
        return cellValue == null ? null : DateKind.of(cellValue.getClass());
    }

    @Override
    public CellGenerator startTable() {
        return ((DefaultWorkbookGenerator) workbook()).startTable(this);
    }

    @Override
    public CellGenerator endTable(TableConfiguration tableConfiguration) {
        return ((DefaultWorkbookGenerator) workbook()).endTable(this, tableConfiguration);
    }

    @Override
    public CellGenerator sumOfPreviousXRows(int numberOfRows) {

        int teamRowNum = this.rowGenerator.rowNum();
        int columnNum = this.columnNum;
        int startRow = teamRowNum - numberOfRows;
        int endRow = teamRowNum - 1;
        CellRangeAddress cellAddress = new CellRangeAddress(startRow, endRow, columnNum, columnNum);
        String cellRange = formatCellRange(cellAddress);
        return withFormula("SUM(%s)", cellRange);
    }

    @Override
    public CellRangeAddress rangeAddress(int endRow, int endColumn) {
        return new CellRangeAddress(rowNum(), endRow, columnNum(), endColumn);
    }

    @Override
    public CellGenerator withFormula(String formulaTemplate, Object... args) {
        rowGenerator.checkCanChange();
        String formula = args.length == 0 ? formulaTemplate : String.format(formulaTemplate, args);
        this.cellValue = formula.startsWith("=") ? formula.substring(1) : formula;
        this.cellType = GeneratorCellType.FORMULA;
        return this;
    }

    @Override
    public CellGenerator mergeWithNextXCells(int numberOfCellsToMerge) {
        rowGenerator.checkCanChange();
        this.cellsToMerge = numberOfCellsToMerge;
        rowGenerator.noteMergedCells(numberOfCellsToMerge);
        return this;
    }

    boolean hasWidth() {
        return cellWidth != null;
    }

    public int getCellsToMerge() {
        return cellsToMerge;
    }

    /** The last of the merged cells, or this one. */
    int lastColumn() {
        return columnNum + cellsToMerge;
    }

    CellRangeAddress mergedCells() {
        return new CellRangeAddress(rowNum(), rowNum(), columnNum, lastColumn());
    }

    @Override
    public CellGenerator usingStyles(Iterable<String> styles) {
        rowGenerator.checkCanChange();
        List<String> names = new ArrayList<>();
        styles.forEach(names::add);
        this.cellStyleNames = cellStyleManager().shareNames(names);
        return this;
    }

    @Override
    public CellGenerator usingStyles(String firstStyle, String... otherStyles) {
        return usingStyles(Stream.concat(Stream.of(firstStyle), Stream.of(otherStyles)).collect(Collectors.toList()));
    }

    @Override
    public CellGenerator usingStyle(String cellStyle) {
        return usingStyles(Collections.singletonList(cellStyle));
    }

    @Override
    public CellGenerator as(String cellStyleName) {
        // Without the format of a date, which follows from the value and not from any styling.
        cellStyleManager().saveStyle(cellStyleName, look(null));
        return this;
    }

    @Override
    public CellGenerator withoutOwnStyling() {
        rowGenerator.checkCanChange();
        this.inlineStyle = null;
        return this;
    }

    /** The number format if no style has one, or null. */
    private String defaultFormat() {
        return cellType == DATE ? dateKindOf(cellValue).defaultFormat() : inheritedFormat;
    }

    private CellStyleSpec look() {
        return look(defaultFormat());
    }

    /** The complete look of the cell: the named styles on top of each other, and its own styling on top of those. */
    private CellStyleSpec look(String defaultFormat) {
        CellStyleSpec look = CellStyleSpec.EMPTY.withNumberFormat(defaultFormat);
        for (String name : cellStyleNames) {
            CellStyleSpec style = cellStyleManager().getStyle(name);
            if (style == null) {
                throw new IllegalArgumentException(String.format(
                    "The style '%s' of cell %s on sheet '%s' does not exist in this %s", name, cellAddress(), sheet(), cellStyleManager().owner()));
            }
            look = look.merge(style);
        }
        return inlineStyle == null ? look : look.merge(inlineStyle);
    }

    /** The cells that use a built-in style this way share it, and follow the workbook if it defines the style anew. */
    private CellGenerator addStyle(String cellStyle) {
        rowGenerator.checkCanChange();
        CellStyleSpec style = cellStyleManager().getStyle(cellStyle);
        inlineStyle = inlineStyle == null ? style : inlineStyle.merge(style);
        return this;
    }

    @Override
    public CellGenerator withDateFormat() {
        return addStyle(BuiltInStyles.DATE);
    }

    @Override
    public CellGenerator withDateTimeFormat() {
        return addStyle(BuiltInStyles.DATE_TIME);
    }

    @Override
    public CellGenerator withIntegerFormat() {
        return addStyle(BuiltInStyles.INTEGER);
    }

    @Override
    public CellGenerator withNumericFormat() {
        return addStyle(BuiltInStyles.NUMERIC);
    }

    @Override
    public CellGenerator withCurrencyFormat() {
        return addStyle(BuiltInStyles.CURRENCY);
    }

    @Override
    public CellGenerator withAccountingFormat() {
        return addStyle(BuiltInStyles.ACCOUNTING);
    }

    @Override
    public CellGenerator withFractionFormat() {
        return addStyle(BuiltInStyles.FRACTION);
    }

    @Override
    public CellGenerator withScientificFormat() {
        return addStyle(BuiltInStyles.SCI_NOTATION);
    }

    @Override
    public CellGenerator withZipCodeFormat() {
        return addStyle(BuiltInStyles.ZIP);
    }

    @Override
    public CellGenerator withWrappedText() {
        return addStyle(BuiltInStyles.WRAPPED_TEXT);
    }

    @Override
    public CellGenerator withNoBackgroundColor() {
        return addStyle(BuiltInStyles.NO_BACKGROUND_COLOR);
    }

    @Override
    public CellGenerator cellWidth(float cellWidth) {
        rowGenerator.checkCanChange();
        this.cellWidth = cellWidth;
        return this;
    }

    @Override
    public Workbook createWorkbook() {
        return this.rowGenerator.createWorkbook();
    }

    @Override
    public WorkbookGenerator workbook() {
        return this.rowGenerator.workbook();
    }

    @Override
    public SheetGenerator sheet(String sheetName) {
        return this.rowGenerator.sheet(sheetName);
    }

    @Override
    public RowGenerator nextRow() {
        return this.rowGenerator.nextRow();
    }

    @Override
    public RowGenerator row() {
        return rowGenerator;
    }

    @Override
    public CellGenerator cell() {
        return this;
    }

    @Override
    public RowGenerator row(int rowNum) {
        return this.rowGenerator.row(rowNum);
    }

    @Override
    public CellGenerator nextCell() {
        return this.rowGenerator.nextCell();
    }

    @Override
    public CellGenerator cell(int rowNum, int columnNumber) {
        return this.rowGenerator.cell(rowNum, columnNumber);
    }

    @Override
    public CellStyler cellStyler() {
        return this.rowGenerator.cellStyler();
    }

    public void applyCell(Row row) {
        Cell cell = CellUtil.getCell(row, columnNum);
        if (hasValue()) {
            switch (cellType) {
                case DATE:
                    setDateValue(cell);
                    break;
                case INTEGER:
                case NUMERIC:
                    cell.setCellValue(((Number) cellValue).doubleValue());
                    break;
                case FORMULA:
                    ((DefaultSheetGenerator) sheet()).applyFormula(cell, this);
                    break;
                case BOOLEAN:
                    cell.setCellValue((Boolean) cellValue);
                    break;
                case URL:
                    applyHyperlink(cell);
                    break;
                default:
                    EscapedText.setText(cell, cellValue.toString());
                    break;
            }
        }
        if (cellWidth != null) {
            int v = (int) (cellWidth * 256);
            cell.getRow().getSheet().setColumnWidth(columnNum, v);
        }
        if (cellsToMerge <= 0) {
            cellStyleManager().applyCellStyle(cell, defaultFormat(), cellStyleNames, inlineStyle, this::look);
        }
    }

    /** Merges cells after all cells of the row were written, because the others may be generated as well. */
    void applyMerge(Row row) {
        // POI's own check compares every merged range with all others of the sheet. The row has done that already.
        row.getSheet().addMergedRegionUnsafe(mergedCells());
        cellStyleManager().applyMergedCellStyle(row, columnNum, lastColumn(), look());
    }

    private void applyHyperlink(Cell cell) {
        Link value = (Link) cellValue;
        EscapedText.setText(cell, value.text());
        String address = value.address();
        if (address == null || address.isEmpty() || !((DefaultSheetGenerator) sheet()).addHyperlink()) {
            return;
        }
        // The old file format takes any address.
        if (getWorkbookType() != WorkbookType.EXCEL_BIN) {
            LinkAddressRules.problemOf(address).ifPresent(problem -> {
                throw new IllegalArgumentException(String.format("The link in cell %s on sheet '%s' %s",
                    cellAddress(), cell.getSheet().getSheetName(), problem));
            });
        }
        Hyperlink hyperlink = cell.getSheet().getWorkbook().getCreationHelper().createHyperlink(HyperlinkType.URL);
        hyperlink.setAddress(LinkAddressRules.toWritten(address));
        cell.setHyperlink(hyperlink);
    }

    @Override
    public boolean hasValue() {
        return cellValue != null;
    }

    /** Whether the value is something else than an empty text. */
    boolean hasText() {
        return hasValue() && !text().isEmpty();
    }

    boolean hasDate() {
        return cellType == DATE;
    }

    /** Whether the cell holds this text, or this formula. */
    boolean contains(String content, boolean formula) {
        return content.equals(cellValue) && formula == (cellType == GeneratorCellType.FORMULA);
    }

    /** Returns what the cell shows, or the formula. Never null. */
    String text() {
        // A link without a text is not the only object that can return null here.
        return cellValue == null ? "" : Objects.requireNonNullElse(cellValue.toString(), "");
    }

    String numberFormat() {
        return look().numberFormat();
    }

    void inheritFormat(String numberFormat) {
        this.inheritedFormat = numberFormat;
    }

    private void setDateValue(Cell cell) {
        if (dateKindOf(cellValue) == DateKind.TIME) {
            LocalTime time = cellValue instanceof Time ? LocalTime.from(localDate()) : (LocalTime) cellValue;
            cell.setCellValue((double) time.toNanoOfDay() / Duration.ofDays(1).toNanos());
            return;
        }
        Temporal date = localDate();
        // Excel knows no time zones, so this is the time that a clock there showed.
        LocalDateTime moment = date instanceof LocalDate ? ((LocalDate) date).atStartOfDay() : LocalDateTime.of(LocalDate.from(date), LocalTime.from(date));
        if (moment.isBefore(FIRST_MOMENT_OF_EXCEL) || !moment.isBefore(END_OF_EXCEL)) {
            cell.setCellValue(date.toString());
        } else if (cellValue instanceof Date) {
            cell.setCellValue((Date) cellValue);
        } else {
            cell.setCellValue(moment);
        }
    }

    private Temporal localDate() {
        if (cellValue instanceof Temporal) {
            return (Temporal) cellValue;
        } else if (cellValue instanceof java.sql.Date) {
            return ((java.sql.Date) cellValue).toLocalDate();
        } else if (cellValue instanceof Calendar) {
            Calendar calendar = (Calendar) cellValue;
            return LocalDateTime.ofInstant(calendar.toInstant(), calendar.getTimeZone().toZoneId());
        }
        return new Timestamp(((Date) cellValue).getTime()).toLocalDateTime();
    }

    @Override
    public String toString() {
        return String.format("[%s]->%s", this.cellAddress().formatAsString(), Objects.toString(this.cellValue, ""));
    }


    @Override
    public WorkbookType getWorkbookType() {
        return this.rowGenerator.getWorkbookType();
    }

}
