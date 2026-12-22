package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.creator.WorkbookCreator;
import com.wesleyhome.poi.api.internal.DefaultWorkbookGenerator;

import java.util.function.BiConsumer;
import java.util.function.Consumer;

/**
 * The start of every workbook: its sheets and named styles. Nothing is created in POI before
 * {@link #createWorkbook()} or {@link #writeTo(java.nio.file.Path)}, which can also be called several times. Reports on
 * annotated classes can be added with {@link com.wesleyhome.poi.api.report.ReportGenerator#into}.
 */
public interface WorkbookGenerator extends WorkbookCreator {

    /** Calls the consumer with {@link #cellStyler()}, to define named styles within one chain of calls. */
    WorkbookGenerator generateStyles(Consumer<CellStyler> cellStyler);

    /** Calls the function with this workbook for each value. It creates the sheets with {@link #sheet(String)}. */
    default <T> WorkbookGenerator generateSheets(Iterable<T> iterable, BiConsumer<WorkbookGenerator, T> sheetGeneratorFunction) {
        iterable.forEach(value -> sheetGeneratorFunction.accept(this, value));
        return this;
    }

    /** Starts an .xlsx workbook without any sheets. */
    static WorkbookGenerator createNewWorkbook() {
        return createNewWorkbook(WorkbookType.EXCEL_OPEN);
    }

    /** Starts a workbook of this type without any sheets. */
    static WorkbookGenerator createNewWorkbook(WorkbookType workbookType) {
        return new DefaultWorkbookGenerator(workbookType);
    }

    /** Starts an .xlsx workbook with the sheet "Sheet1". */
    static SheetGenerator createSheet() {
        return createSheet(WorkbookType.EXCEL_OPEN);
    }

    /** Starts a workbook of this type with the sheet "Sheet1". */
    static SheetGenerator createSheet(WorkbookType workbookType){
        return createSheet(workbookType, "Sheet1");
    }

    /** Starts an .xlsx workbook with a sheet of this name. */
    static SheetGenerator createSheet(String sheetName) {
        return createNewWorkbook().sheet(sheetName);
    }

    /** Starts a workbook of this type with a sheet of this name. */
    static SheetGenerator createSheet(WorkbookType workbookType, String sheetName) {
        return createNewWorkbook(workbookType).sheet(sheetName);
    }
}
