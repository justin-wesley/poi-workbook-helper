package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.*;
import org.apache.poi.common.usermodel.HyperlinkType;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellAddress;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellUtil;

import java.sql.Timestamp;
import java.time.*;
import java.time.temporal.ChronoField;
import java.time.temporal.Temporal;
import java.util.ArrayList;
import java.util.Collections;
import java.util.Date;
import java.util.List;
import java.util.Objects;
import java.util.function.Function;
import java.util.stream.Collectors;
import java.util.stream.Stream;

import static com.wesleyhome.poi.api.creator.WorkbookCreator.formatCellRange;
import static com.wesleyhome.poi.api.internal.DefaultCellGenerator.GeneratorCellType.*;

public class DefaultCellGenerator implements CellGenerator, Comparable<DefaultCellGenerator> {
    private static final int FIRST_YEAR_OF_EXCEL = 1900;
    private final RowGenerator rowGenerator;
    private final int columnNum;
    /** Styling of this cell alone, on top of the named styles. Null if there is none, and never changed in place. */
    private ExtendedCellStyle inlineStyle;
    private int cellsToMerge = 0;
    private Object cellValue;
    private GeneratorCellType cellType;
    private Float cellWidth;
    /** Each one is put on top of the ones before it. They are looked up when the cell is written. */
    private List<String> cellStyleNames = List.of();

    enum GeneratorCellType {
        DATE,
        TIMESTAMP,
        BOOLEAN,
        INTEGER,
        URL,
        //        CURRENCY,
        NUMERIC,
        STRING,
        FORMULA
    }

    public DefaultCellGenerator(RowGenerator rowGenerator, int columnNum) {
        this.rowGenerator = rowGenerator;
        this.columnNum = columnNum;
    }

    private CellStyleManager cellStyleManager() {
        return ((DefaultCellStyler) rowGenerator.cellStyler()).cellStyleManager;
    }

    private CellStyler inlineStyler() {
        return new InlineCellStyler();
    }

    /**
     * A styler whose changes, however the calls are chained, end up on this cell and in no shared style. It has no
     * styling of its own, so that cells need no memory for it.
     */
    private class InlineCellStyler extends DefaultCellStyler {

        InlineCellStyler() {
            super(cellStyleManager(), DEFAULT_STYLE_NAME, DEFAULT_STYLE);
        }

        @Override
        CellStyler applyCellStyle(Function<ExtendedCellStyle, ExtendedCellStyle> change) {
            inlineStyle = change.apply((inlineStyle == null ? DEFAULT_STYLE : inlineStyle).copy());
            return this;
        }

        /** The complete look of the cell. */
        @Override
        public ExtendedCellStyle getCellStyle() {
            return cellStyleManager.combine(cellStyleNames, inlineStyle);
        }

        @Override
        public String name() {
            return DEFAULT_STYLE_NAME.equals(styleName) && cellStyleNames.size() == 1 ? cellStyleNames.get(0) : styleName;
        }

        @Override
        public CellStyler as(String cellStyleName) {
            this.styleName = cellStyleName;
            cellStyleManager.saveStyle(cellStyleName, getCellStyle().copy());
            return this;
        }

        @Override
        public CellStyler reset() {
            inlineStyle = null;
            return new InlineCellStyler();
        }

        @Override
        public CellStyler immutable() {
            return this;
        }

        @Override
        public CellStyler usingStyle(String cellStyle) {
            DefaultCellGenerator.this.usingStyle(cellStyle);
            return this;
        }

        @Override
        public CellStyler usingStyles(Iterable<String> styles) {
            DefaultCellGenerator.this.usingStyles(styles);
            return this;
        }

        @Override
        public CellStyler mergeWith(CellStyler that) {
            addStyle(that.getCellStyle());
            return this;
        }
    }

    private void addStyle(ExtendedCellStyle style) {
        if (inlineStyle != null) {
            inlineStyle = inlineStyle.merge(style);
        } else {
            // Many cells can share a named style, which never changes.
            inlineStyle = style.isImmutable() ? style : style.copy();
        }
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
        this.cellValue = cellValue;
        this.cellType = typeOf(cellValue);
        return this;
    }

    private static GeneratorCellType typeOf(Object cellValue) {
        if (cellValue instanceof Integer) {
            return INTEGER;
        } else if (cellValue instanceof Number) {
            return NUMERIC;
        } else if (cellValue instanceof Timestamp || cellValue instanceof LocalDateTime) {
            return TIMESTAMP;
        } else if (cellValue instanceof Date || cellValue instanceof LocalDate) {
            return DATE;
        } else if (cellValue instanceof Boolean) {
            return BOOLEAN;
        } else if (cellValue instanceof Hyperlink) {
            return URL;
        }
        return GeneratorCellType.STRING;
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
        String formula = args.length == 0 ? formulaTemplate : String.format(formulaTemplate, args);
        this.cellValue = formula.startsWith("=") ? formula.substring(1) : formula;
        this.cellType = GeneratorCellType.FORMULA;
        return this;
    }

    @Override
    public CellGenerator mergeWithNextXCells(int numberOfCellsToMerge) {
        this.cellsToMerge = numberOfCellsToMerge;
        return this;
    }

    int getCellsToMerge() {
        return cellsToMerge;
    }

    @Override
    public CellStyler withHorizontalAlignment(HorizontalAlignment horizontalAlignment) {
        return inlineStyler().withHorizontalAlignment(horizontalAlignment);
    }

    @Override
    public CellGenerator usingStyles(Iterable<String> styles) {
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

    private CellGenerator addStyle(String cellStyle) {
        addStyle(cellStyleManager().getStyle(cellStyle));
        return this;
    }

    @Override
    public CellGenerator withDateFormat() {
        return addStyle(DefaultWorkbookGenerator.BuiltinStyles.DATE);
    }

    @Override
    public CellGenerator withDateTimeFormat() {
        return addStyle(DefaultWorkbookGenerator.BuiltinStyles.DATE_TIME);
    }

    @Override
    public CellGenerator withIntegerFormat() {
        return addStyle(DefaultWorkbookGenerator.BuiltinStyles.INTEGER);
    }

    @Override
    public CellGenerator withAccountingFormat() {
        return addStyle(DefaultWorkbookGenerator.BuiltinStyles.ACCOUNTING);
    }

    @Override
    public CellGenerator withCurrencyFormat() {
        return addStyle(DefaultWorkbookGenerator.BuiltinStyles.CURRENCY);
    }

    @Override
    public CellGenerator withNumericStyle() {
        return addStyle(DefaultWorkbookGenerator.BuiltinStyles.NUMERIC);
    }


    @Override
    public CellStyler withAllBorders(BorderStyle borderStyle, IndexedColors color) {
        return this.withTopBorder(borderStyle, color)
            .withBottomBorder(borderStyle, color)
            .withLeftBorder(borderStyle, color)
            .withRightBorder(borderStyle, color);
    }

    @Override
    public CellStyler withTopBorder(BorderStyle borderStyle, IndexedColors color) {
        return inlineStyler().withTopBorder(borderStyle, color);
    }

    @Override
    public CellStyler withBottomBorder(BorderStyle borderStyle, IndexedColors color) {
        return inlineStyler().withBottomBorder(borderStyle, color);
    }

    @Override
    public CellStyler withLeftBorder(BorderStyle borderStyle, IndexedColors color) {
        return inlineStyler().withLeftBorder(borderStyle, color);
    }

    @Override
    public CellStyler withRightBorder(BorderStyle borderStyle, IndexedColors color) {
        return inlineStyler().withRightBorder(borderStyle, color);
    }

    @Override
    public CellStyler withBackgroundColor(IndexedColors color) {
        return inlineStyler().withBackgroundColor(color);
    }

    @Override
    public CellStyler withFontColor(IndexedColors color) {
        return inlineStyler().withFontColor(color);
    }

    @Override
    public CellStyler isBold() {
        return inlineStyler().withBoldFont();
    }

    @Override
    public CellStyler notBold() {
        return inlineStyler().notBold();
    }

    @Override
    public CellGenerator withNoBackgroundColor() {
        return addStyle(DefaultWorkbookGenerator.BuiltinStyles.NO_BACKGROUND_COLOR);
    }

    @Override
    public CellGenerator cellWidth(float cellWidth) {
        this.cellWidth = cellWidth;
        return this;
    }

    @Override
    public CellGenerator as(String cellStyleName) {
        inlineStyler().as(cellStyleName);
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
    public CellGenerator withWrappedText() {
        return addStyle(DefaultWorkbookGenerator.BuiltinStyles.WRAPPED_TEXT);
    }

    @Override
    public CellGenerator withoutWrappedText() {
        inlineStyler().withoutWrappedText();
        return this;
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
                case TIMESTAMP:
                case DATE:
                    setDateValue(cell);
                    break;
                case INTEGER:
                case NUMERIC:
                    cell.setCellValue(((Number) cellValue).doubleValue());
                    break;
                case FORMULA:
                    cell.setCellFormula(this.cellValue.toString());
                    break;
                case BOOLEAN:
                    cell.setCellValue((Boolean) cellValue);
                    break;
                case URL:
                    applyHyperlink(cell);
                    break;
                default:
                    cell.setCellValue(cellValue.toString());
                    break;
            }
        }
        if (cellWidth != null) {
            int v = (int) (cellWidth * 256);
            cell.getRow().getSheet().setColumnWidth(columnNum, v);
        }
        if (cellsToMerge <= 0) {
            cellStyleManager().applyCellStyle(cell, cellStyleNames, inlineStyle);
        }
    }

    /** Merges cells after all cells of the row were written, because the others may be generated as well. */
    void applyMerge(Row row) {
        int lastColumn = columnNum + cellsToMerge;
        // POI's own check compares every merged range with all others of the sheet. The row has done that already.
        row.getSheet().addMergedRegionUnsafe(new CellRangeAddress(rowNum(), rowNum(), columnNum, lastColumn));
        CellStyleManager styles = cellStyleManager();
        styles.applyMergedCellStyle(row, columnNum, lastColumn, styles.combine(cellStyleNames, inlineStyle));
    }

    private void applyHyperlink(Cell cell) {
        Hyperlink value = (Hyperlink) cellValue;
        cell.setCellValue(value.getLinkText());
        String address = value.getUrl();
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
        org.apache.poi.ss.usermodel.Hyperlink hyperlink = cell.getSheet().getWorkbook().getCreationHelper().createHyperlink(HyperlinkType.URL);
        hyperlink.setAddress(LinkAddressRules.toWritten(address));
        cell.setHyperlink(hyperlink);
    }

    @Override
    public boolean hasValue() {
        return cellValue != null;
    }

    private void setDateValue(Cell cell) {
        Temporal date = localDate();
        if (date.get(ChronoField.YEAR) < FIRST_YEAR_OF_EXCEL) {
            cell.setCellValue(date.toString());
        } else if (cellValue instanceof LocalDate) {
            cell.setCellValue((LocalDate) cellValue);
        } else if (cellValue instanceof LocalDateTime) {
            cell.setCellValue((LocalDateTime) cellValue);
        } else {
            cell.setCellValue((Date) cellValue);
        }
    }

    private Temporal localDate() {
        if (cellValue instanceof Temporal) {
            return (Temporal) cellValue;
        } else if (cellValue instanceof java.sql.Date) {
            return ((java.sql.Date) cellValue).toLocalDate();
        }
        return new Timestamp(((Date) cellValue).getTime()).toLocalDateTime();
    }

    @Override
    public int compareTo(DefaultCellGenerator o) {
        return Integer.compare(this.columnNum, o.columnNum);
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
