package com.wesleyhome.poi.api.internal;

import org.apache.poi.ss.usermodel.Workbook;

import java.io.IOException;
import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;

/** Saves finished workbooks. */
public final class WorkbookWriter {

    private WorkbookWriter() {
    }

    /** Writes and closes the workbook, and deletes the file if that fails halfway. */
    public static void write(Workbook workbook, Path file) throws IOException {
        try (workbook) {
            // Outside the try below, because a file that cannot be opened is not ours to delete.
            OutputStream out = Files.newOutputStream(file);
            try (out) {
                workbook.write(out);
            } catch (Throwable e) {
                deleteAfter(e, file);
                throw e;
            }
        }
    }

    /** Writes and closes the workbook, and leaves the stream open. */
    public static void write(Workbook workbook, OutputStream out) throws IOException {
        try (workbook) {
            workbook.write(out);
        }
    }

    private static void deleteAfter(Throwable failure, Path file) {
        try {
            Files.deleteIfExists(file);
        } catch (IOException e) {
            failure.addSuppressed(e);
        }
    }
}
