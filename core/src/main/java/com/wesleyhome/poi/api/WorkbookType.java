package com.wesleyhome.poi.api;

/** The kinds of workbooks that can be written. */
public enum WorkbookType {
    /**
     * The format of Excel 97 to 2003, with 65,536 rows and 256 columns on a sheet. Tables are left out. Formulas with array constants
     * such as {@code {1,2}} show their results with common functions such as SUM, but can show #N/A or a wrong number with others,
     * because of how POI writes them. For some with IF, the formula evaluator of POI throws an exception.
     */
    EXCEL_BIN("xls"),
    /** The format of Excel since 2007. Supports everything. */
    EXCEL_OPEN("xlsx"),
    /**
     * The format of Excel since 2007, of which POI keeps only the latest rows in memory. The generators keep all of them, except those of
     * {@link SheetGenerator#streamRows}. Supports everything as well.
     * Only this type can have formulas with LET, LAMBDA or names that the workbook does not have yet. The first two need the form of the
     * file, such as {@code _xlfn.LET(_xlpm.x,1,_xlpm.x+1)}. Other formulas are checked here too. That refuses a few unusual ones that Excel
     * would open, such as {@code (A1):(B2)} or more than 128 nested parentheses.
     */
    EXCEL_STREAM("xlsx");

    private final String fileExtension;

    WorkbookType(String fileExtension) {
        this.fileExtension = fileExtension;
    }

    /** Returns the ending of the file name, without a dot. */
    public String getFileExtension() {
        return fileExtension;
    }
}
