package com.wesleyhome.poi.api.assertions;

import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.assertj.core.api.AbstractAssert;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.UncheckedIOException;

public class WorkbookAssert extends AbstractAssert<WorkbookAssert, Workbook> {
    private WorkbookAssert(Workbook actual) {
        super(actual, WorkbookAssert.class);
    }

    /** Asserts on the workbook as a reader of the saved file would see it. */
    public static WorkbookAssert assertThat(Workbook workbook) {
        return new WorkbookAssert(saveAndReopen(workbook));
    }

    /** Writes the workbook out, closes it, and returns what was written. */
    public static Workbook saveAndReopen(Workbook workbook) {
        try (workbook) {
            ByteArrayOutputStream out = new ByteArrayOutputStream();
            workbook.write(out);
            return WorkbookFactory.create(new ByteArrayInputStream(out.toByteArray()));
        } catch (IOException e) {
            throw new UncheckedIOException(e);
        }
    }

    public SheetAssert hasSheet(String sheetName) {
        isNotNull();
        Sheet sheet = actual.getSheet(sheetName);
        if (sheet == null) {
            failWithMessage("Expecting workbook to contain sheet <%s> but doesn't.", sheetName);
        }
        return new SheetAssert(sheet);
    }
}
