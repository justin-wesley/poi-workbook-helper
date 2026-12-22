package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.*;
import org.apache.poi.common.usermodel.HyperlinkType;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellAddress;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellUtil;

import java.sql.Timestamp;
import java.time.*;
import java.util.ArrayList;
import java.util.Collections;
import java.util.Date;
import java.util.List;
import java.util.Objects;
import java.util.stream.Collectors;
import java.util.stream.Stream;

import static com.wesleyhome.poi.api.creator.WorkbookCreator.formatCellRange;
import static com.wesleyhome.poi.api.internal.DefaultCellGenerator.GeneratorCellType.*;
import static org.apache.poi.ss.usermodel.CellType.BLANK;

public class DefaultCellGenerator implements CellGenerator, Comparable<DefaultCellGenerator> {
    private final RowGenerator rowGenerator;
    private final int columnNum;
    private final CellStyleManager cellStyleManager;
    /** Styling of this cell alone, on top of the named style. */
    private final InlineCellStyler cellStyler;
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
        this.cellStyleManager = ((DefaultCellStyler) rowGenerator.cellStyler()).cellStyleManager;
        this.cellStyler = new InlineCellStyler();
    }

    /** A styler whose changes, however the calls are chained, end up on this cell and in no shared style. */
    private class InlineCellStyler extends DefaultCellStyler {

        InlineCellStyler() {
            super(DefaultCellGenerator.this.cellStyleManager);
        }

        /** The complete look of the cell. */
        @Override
        public ExtendedCellStyle getCellStyle() {
            ExtendedCellStyle style = DEFAULT_STYLE;
            for (String name : cellStyleNames) {
                style = style.merge(cellStyleManager.get(name).getCellStyle());
            }
            return style.merge(currentCellStyle);
        }

        @Override
        public CellStyler as(String cellStyleName) {
            this.styleName = getNewName(cellStyleName);
            cellStyleManager.saveStyle(this.styleName, getCellStyle().copy());
            return this;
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
            this.currentCellStyle = this.currentCellStyle.merge(that.getCellStyle());
            return this;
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
        this.cellValue = args.length == 0 ? formulaTemplate : String.format(formulaTemplate, args);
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
        return this.cellStyler.withHorizontalAlignment(horizontalAlignment);
    }

    @Override
    public CellGenerator usingStyles(Iterable<String> styles) {
        List<String> names = new ArrayList<>();
        styles.forEach(names::add);
        this.cellStyleNames = names;
        this.cellStyler.styleName = names.size() == 1 ?
            cellStyleManager.get(names.get(0)).name() :
            DefaultCellStyler.DEFAULT_STYLE_NAME;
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
        this.cellStyler.mergeWith(cellStyleManager.get(cellStyle));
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
        return this.cellStyler.withTopBorder(borderStyle, color);
    }

    @Override
    public CellStyler withBottomBorder(BorderStyle borderStyle, IndexedColors color) {
        return this.cellStyler.withBottomBorder(borderStyle, color);
    }

    @Override
    public CellStyler withLeftBorder(BorderStyle borderStyle, IndexedColors color) {
        return this.cellStyler.withLeftBorder(borderStyle, color);
    }

    @Override
    public CellStyler withRightBorder(BorderStyle borderStyle, IndexedColors color) {
        return this.cellStyler.withRightBorder(borderStyle, color);
    }

    @Override
    public CellStyler withBackgroundColor(IndexedColors color) {
        return this.cellStyler.withBackgroundColor(color);
    }

    @Override
    public CellStyler withFontColor(IndexedColors color) {
        return this.cellStyler.withFontColor(color);
    }

    @Override
    public CellStyler isBold() {
        return this.cellStyler.withBoldFont();
    }

    @Override
    public CellStyler notBold() {
        return this.cellStyler.notBold();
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
        cellStyleManager.saveStyle(cellStyleName, this.cellStyler.getCellStyle().copy());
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
        this.cellStyler.withoutWrappedText();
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
        if (!hasValue()) {
            cell.setCellType(BLANK);
        } else {
            switch (cellType) {
                case TIMESTAMP:
                case DATE:
                    cell.setCellType(CellType.NUMERIC);
                    setDateValue(cell);
                    break;
                case INTEGER:
                case NUMERIC:
                    cell.setCellType(CellType.NUMERIC);
                    cell.setCellValue(((Number) cellValue).doubleValue());
                    break;
                case FORMULA:
                    cell.setCellFormula(this.cellValue.toString());
                    break;
                case BOOLEAN:
                    cell.setCellType(CellType.BOOLEAN);
                    cell.setCellValue((Boolean) cellValue);
                    break;
                case URL:
                    applyHyperlink(cell);
                    break;
                default:
                    cell.setCellType(CellType.STRING);
                    cell.setCellValue(cellValue.toString());
                    break;
            }
        }
        if (cellWidth != null) {
            int v = (int) (cellWidth * 256);
            cell.getRow().getSheet().setColumnWidth(columnNum, v);
        }
        if (cellsToMerge > 0) {
            CellRangeAddress cellRangeAddress = new CellRangeAddress(this.rowNum(), this.rowNum(), this.columnNum, this.columnNum + this.cellsToMerge);
            Sheet sheet = cell.getSheet();
            sheet.addMergedRegion(cellRangeAddress);
            cellStyleManager.applyCellStyle(cellRangeAddress, sheet, this.cellStyler.getCellStyle());
        } else {
            cellStyleManager.applyCellStyle(cell, this.cellStyler.getCellStyle());
        }
    }

    private void applyHyperlink(Cell cell) {
        org.apache.poi.ss.usermodel.Hyperlink hyperlink = cell.getRow().getSheet().getWorkbook().getCreationHelper().createHyperlink(HyperlinkType.URL);
        Hyperlink value = (Hyperlink) cellValue;
        String url = value.getUrl().replace(" ", "+");
        hyperlink.setAddress(url);
        cell.setHyperlink(hyperlink);
        cell.setCellValue(value.getLinkText());
    }

    @Override
    public boolean hasValue() {
        return cellValue != null;
    }

    private void setDateValue(Cell cell) {
        if (cellValue instanceof LocalDate) {
            cell.setCellValue((LocalDate) cellValue);
        } else if (cellValue instanceof LocalDateTime) {
            cell.setCellValue((LocalDateTime) cellValue);
        } else {
            cell.setCellValue((Date) cellValue);
        }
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
