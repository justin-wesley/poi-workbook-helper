package com.wesleyhome.poi.api.internal;

import org.apache.poi.ss.usermodel.Workbook;

import java.io.IOException;
import java.io.OutputStream;
import java.nio.file.AccessDeniedException;
import java.nio.file.AtomicMoveNotSupportedException;
import java.nio.file.FileSystemException;
import java.nio.file.Files;
import java.nio.file.NoSuchFileException;
import java.nio.file.Path;
import java.nio.file.StandardCopyOption;
import java.nio.file.StandardOpenOption;
import java.nio.file.attribute.PosixFileAttributeView;
import java.util.UUID;

/** Saves finished workbooks. */
public final class WorkbookWriter {
    /** As many as Linux follows. */
    private static final int MAX_LINKS = 40;

    private WorkbookWriter() {
    }

    /** Writes and closes the workbook. A file that is already there is replaced only when the new one is complete. */
    public static void write(Workbook workbook, Path file) throws IOException {
        try (workbook) {
            Path target = followLinks(file);
            check(file, target);
            if (Files.exists(target) && !Files.isRegularFile(target)) {
                // A device or a pipe, such as /dev/stdout, which must not be replaced by a file.
                try (OutputStream out = Files.newOutputStream(target)) {
                    workbook.write(out);
                }
                return;
            }
            // Not Files.createTempFile, whose files only their owner can read.
            Path temporary = target.resolveSibling("~" + UUID.randomUUID() + ".tmp");
            try {
                try (OutputStream out = Files.newOutputStream(temporary, StandardOpenOption.CREATE_NEW, StandardOpenOption.WRITE)) {
                    workbook.write(out);
                }
                copyPermissions(target, temporary);
                replace(temporary, target, file);
            } catch (Throwable e) {
                deleteAfter(e, temporary);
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

    /** Moving a file onto a link would replace the link. The file that it points to does not have to exist. */
    private static Path followLinks(Path file) throws IOException {
        Path target = file;
        for (int i = 0; i < MAX_LINKS && Files.isSymbolicLink(target); i++) {
            target = target.resolveSibling(Files.readSymbolicLink(target));
        }
        return target;
    }

    /** Refuses what replacing the file would not notice, or would report with the name of the temporary file. */
    private static void check(Path file, Path target) throws IOException {
        Path directory = target.toAbsolutePath().getParent();
        if (Files.isDirectory(target)) {
            throw new FileSystemException(file.toString(), null, "is a directory");
        }
        if (directory != null && !Files.isDirectory(directory)) {
            throw new NoSuchFileException(file.toString(), null, "there is no directory " + directory);
        }
        if (Files.exists(target) && !Files.isWritable(target)) {
            throw new AccessDeniedException(file.toString(), null, "the file cannot be written to");
        }
    }

    private static void copyPermissions(Path from, Path to) throws IOException {
        PosixFileAttributeView view = Files.getFileAttributeView(to, PosixFileAttributeView.class);
        if (view != null && Files.exists(from)) {
            view.setPermissions(Files.getPosixFilePermissions(from));
        }
    }

    private static void replace(Path temporary, Path target, Path file) throws IOException {
        try {
            try {
                Files.move(temporary, target, StandardCopyOption.ATOMIC_MOVE, StandardCopyOption.REPLACE_EXISTING);
            } catch (AtomicMoveNotSupportedException | UnsupportedOperationException e) {
                Files.move(temporary, target, StandardCopyOption.REPLACE_EXISTING);
            }
        } catch (FileSystemException e) {
            FileSystemException clearer = new FileSystemException(file.toString(), null,
                "the file could not be replaced. It may be open in another program, such as Excel");
            clearer.initCause(e);
            throw clearer;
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
