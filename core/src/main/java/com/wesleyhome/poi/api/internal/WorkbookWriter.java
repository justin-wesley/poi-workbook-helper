package com.wesleyhome.poi.api.internal;

import org.apache.poi.openxml4j.exceptions.OpenXML4JRuntimeException;
import org.apache.poi.ss.usermodel.Workbook;

import java.io.IOException;
import java.io.OutputStream;
import java.nio.file.AccessDeniedException;
import java.nio.file.AtomicMoveNotSupportedException;
import java.nio.file.FileAlreadyExistsException;
import java.nio.file.FileSystemException;
import java.nio.file.FileSystemLoopException;
import java.nio.file.Files;
import java.nio.file.NoSuchFileException;
import java.nio.file.Path;
import java.nio.file.StandardCopyOption;
import java.nio.file.StandardOpenOption;
import java.nio.file.attribute.GroupPrincipal;
import java.nio.file.attribute.PosixFileAttributeView;
import java.nio.file.attribute.PosixFileAttributes;
import java.nio.file.attribute.PosixFilePermission;
import java.nio.file.attribute.PosixFilePermissions;
import java.util.EnumSet;
import java.util.Objects;
import java.util.Set;
import java.util.UUID;
import java.util.stream.Stream;

/** Saves finished workbooks. */
public final class WorkbookWriter {
    /** As many as Linux follows. */
    private static final int MAX_LINKS = 40;

    private WorkbookWriter() {
    }

    /** Writes and closes the workbook. A file that is already there is replaced only when the new one is complete. */
    public static void write(Workbook workbook, Path file) throws IOException {
        try (workbook) {
            if (Files.exists(file) && !Files.isRegularFile(file) && !Files.isDirectory(file)) {
                // A device or a pipe, such as /dev/stdout. It must not be replaced, and its links need not lead to a path.
                try (OutputStream out = Files.newOutputStream(file)) {
                    save(workbook, out);
                }
                return;
            }
            Path target = followLinks(file);
            check(file, target);
            // Not Files.createTempFile, whose files only their owner can read.
            Path temporary = target.resolveSibling("~" + UUID.randomUUID() + ".tmp");
            try {
                try (OutputStream out = create(temporary, target, file)) {
                    save(workbook, out);
                }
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
            save(workbook, out);
        }
    }

    /** POI reports an xlsx file that it cannot write as a runtime exception, often without saying why. */
    private static void save(Workbook workbook, OutputStream out) throws IOException {
        WatchedStream watched = new WatchedStream(out);
        try {
            workbook.write(watched);
        } catch (OpenXML4JRuntimeException e) {
            if (hasProgrammingError(e)) {
                throw e;
            }
            IOException reason = watched.failure;
            IOException failure = new IOException(reason == null ? e.getMessage() : reason.getMessage(), e);
            if (reason != null) {
                failure.addSuppressed(reason);
            }
            throw failure;
        }
    }

    private static boolean hasProgrammingError(OpenXML4JRuntimeException failure) {
        return Stream.iterate(failure.getCause(), Objects::nonNull, Throwable::getCause)
            .anyMatch(RuntimeException.class::isInstance);
    }

    /** Remembers why it could not be written to, which POI only logs. */
    private static class WatchedStream extends OutputStream {
        private final OutputStream out;
        private IOException failure;

        WatchedStream(OutputStream out) {
            this.out = out;
        }

        @Override
        public void write(int b) throws IOException {
            watch(() -> out.write(b));
        }

        @Override
        public void write(byte[] bytes, int offset, int length) throws IOException {
            watch(() -> out.write(bytes, offset, length));
        }

        @Override
        public void flush() throws IOException {
            watch(out::flush);
        }

        private void watch(Write write) throws IOException {
            try {
                write.run();
            } catch (IOException e) {
                failure = e;
                throw e;
            }
        }

        private interface Write {
            void run() throws IOException;
        }
    }

    /** Moving a file onto a link would replace the link. The file that it points to does not have to exist. */
    private static Path followLinks(Path file) throws IOException {
        Path target = file;
        for (int i = 0; i < MAX_LINKS && Files.isSymbolicLink(target); i++) {
            target = target.resolveSibling(Files.readSymbolicLink(target));
        }
        if (Files.isSymbolicLink(target)) {
            throw new FileSystemLoopException(file.toString());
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

    /** Creates the temporary file with the group and permissions of the target, so that nobody else can ever read it. */
    private static OutputStream create(Path temporary, Path target, Path file) throws IOException {
        try {
            if (!Files.exists(target) || !hasPermissions(target)) {
                return Files.newOutputStream(temporary, StandardOpenOption.CREATE_NEW, StandardOpenOption.WRITE);
            }
            PosixFileAttributes attributes = Files.readAttributes(target, PosixFileAttributes.class);
            Set<PosixFilePermission> permissions = EnumSet.noneOf(PosixFilePermission.class);
            permissions.addAll(attributes.permissions());
            // Only for its owner, until it has the right group.
            Files.createFile(temporary, PosixFilePermissions.asFileAttribute(
                EnumSet.of(PosixFilePermission.OWNER_READ, PosixFilePermission.OWNER_WRITE)));
            if (!hasGroup(temporary, attributes.group())) {
                // They were meant for another group.
                permissions.removeAll(EnumSet.of(PosixFilePermission.GROUP_READ, PosixFilePermission.GROUP_WRITE,
                    PosixFilePermission.GROUP_EXECUTE));
            }
            // The owner of the target may not be allowed to write to it, but the owner of this file has to open it.
            Set<PosixFilePermission> untilOpen = EnumSet.of(PosixFilePermission.OWNER_WRITE);
            untilOpen.addAll(permissions);
            setPermissions(temporary, untilOpen);
            OutputStream out = Files.newOutputStream(temporary, StandardOpenOption.WRITE);
            try {
                setPermissions(temporary, permissions);
            } catch (Throwable e) {
                out.close();
                throw e;
            }
            return out;
        } catch (FileSystemException e) {
            throw clearer(e, file, "a temporary file could not be created in its directory: " + reason(e));
        }
    }

    /** Changes them only if necessary, because file systems without permissions of their own refuse any change. */
    private static void setPermissions(Path file, Set<PosixFilePermission> permissions) throws IOException {
        if (!Files.getPosixFilePermissions(file).equals(permissions)) {
            Files.setPosixFilePermissions(file, permissions);
        }
    }

    /** Changes the group if necessary, which only works for a group that the user belongs to. */
    private static boolean hasGroup(Path file, GroupPrincipal group) {
        try {
            PosixFileAttributeView view = Files.getFileAttributeView(file, PosixFileAttributeView.class);
            if (!view.readAttributes().group().equals(group)) {
                view.setGroup(group);
            }
            return true;
        } catch (IOException | UnsupportedOperationException e) {
            return false;
        }
    }

    private static boolean hasPermissions(Path file) {
        return Files.getFileAttributeView(file, PosixFileAttributeView.class) != null;
    }

    private static void replace(Path temporary, Path target, Path file) throws IOException {
        try {
            try {
                Files.move(temporary, target, StandardCopyOption.ATOMIC_MOVE, StandardCopyOption.REPLACE_EXISTING);
            } catch (AtomicMoveNotSupportedException | UnsupportedOperationException e) {
                Files.move(temporary, target, StandardCopyOption.REPLACE_EXISTING);
            }
        } catch (FileSystemException e) {
            // Windows has no exception of its own for a file that is in use, and gives the reason in the user's language.
            boolean unclear = e.getClass() == FileSystemException.class && !hasPermissions(target);
            boolean maybeInUse = Files.exists(target) && (e instanceof AccessDeniedException || unclear);
            throw clearer(e, file, "the file could not be written: " + reason(e)
                + (maybeInUse ? ". It may be open in another program, such as Excel" : ""));
        }
    }

    /** The same failure with the name that the caller gave instead of that of the temporary file. */
    private static FileSystemException clearer(FileSystemException e, Path file, String message) {
        FileSystemException clearer = e instanceof AccessDeniedException ? new AccessDeniedException(file.toString(), null, message)
            : new FileSystemException(file.toString(), null, message);
        clearer.initCause(e);
        return clearer;
    }

    private static String reason(FileSystemException e) {
        if (e.getReason() != null) {
            return e.getReason().strip();
        }
        if (e instanceof FileAlreadyExistsException) {
            // Even though it should be replaced, as for the device NUL of Windows.
            return "something has this name that is not a file";
        }
        return e instanceof AccessDeniedException ? "access is denied" : e.getClass().getSimpleName();
    }

    private static void deleteAfter(Throwable failure, Path file) {
        try {
            Files.deleteIfExists(file);
        } catch (IOException e) {
            failure.addSuppressed(e);
        }
    }
}
