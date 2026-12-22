package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.creator.WorkbookCreator;
import com.wesleyhome.poi.api.internal.WorkbookWriter;
import com.wesleyhome.test.jupiter.annotations.GeneratedParametersTest;
import com.wesleyhome.test.jupiter.annotations.number.IntSource;
import org.apache.poi.openxml4j.exceptions.OpenXML4JRuntimeException;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.util.DefaultTempFileCreationStrategy;
import org.apache.poi.util.TempFile;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.condition.EnabledOnOs;
import org.junit.jupiter.api.condition.OS;
import org.junit.jupiter.api.io.TempDir;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.EnumSource;
import org.junit.jupiter.params.provider.ValueSource;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.FileInputStream;
import java.io.FilterOutputStream;
import java.io.IOException;
import java.io.OutputStream;
import java.lang.reflect.InvocationTargetException;
import java.lang.reflect.Proxy;
import java.nio.file.AccessDeniedException;
import java.nio.file.FileSystem;
import java.nio.file.FileSystemException;
import java.nio.file.FileSystems;
import java.nio.file.Files;
import java.nio.file.NoSuchFileException;
import java.nio.file.Path;
import java.nio.file.attribute.PosixFilePermission;
import java.nio.file.attribute.PosixFilePermissions;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.concurrent.atomic.AtomicBoolean;

import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatCode;
import static org.assertj.core.api.Assertions.assertThatExceptionOfType;
import static org.assertj.core.api.Assertions.assertThatIOException;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;
import static org.assertj.core.api.Assertions.assertThatRuntimeException;
import static org.junit.jupiter.api.Assumptions.abort;
import static org.junit.jupiter.api.Assumptions.assumeFalse;
import static org.junit.jupiter.api.Assumptions.assumeTrue;

class WriteTest {

    @TempDir
    Path directory;

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void replacesTheFile(WorkbookType type) throws IOException {
        Path file = Files.writeString(directory.resolve("report"), "x".repeat(100_000));

        WorkbookGenerator.createSheet(type).nextCell().havingValue("saved").writeTo(file);

        try (Workbook workbook = WorkbookFactory.create(file.toFile(), null, true)) {
            assertThat(text(workbook)).isEqualTo("saved");
        }
        // Fails on Windows if anything still holds the file.
        Files.delete(file);
        assertThat(directory).isEmptyDirectory();
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void leavesTheStreamOpenButNoTemporaryFiles(WorkbookType type) throws IOException {
        AtomicBoolean closed = new AtomicBoolean();
        ByteArrayOutputStream out = new ByteArrayOutputStream() {
            @Override
            public void close() {
                closed.set(true);
            }
        };

        TempFile.withStrategy(new DefaultTempFileCreationStrategy(directory.toFile()), () -> {
            CellGenerator cell = WorkbookGenerator.createSheet(type).nextCell().havingValue("saved");
            assertThatCode(() -> cell.writeTo(out)).doesNotThrowAnyException();
            return null;
        });

        assertThat(closed).isFalse();
        assertThat(directory).isEmptyDirectory();
        try (Workbook workbook = WorkbookFactory.create(new ByteArrayInputStream(out.toByteArray()))) {
            assertThat(text(workbook)).isEqualTo("saved");
        }
    }

    @Test
    void touchesNoFileIfTheWorkbookCannotBeCreated() throws IOException {
        SheetGenerator invalid = WorkbookGenerator.createSheet().nextCell().usingStyle("missing").sheet();
        Path existing = Files.writeString(directory.resolve("existing.xlsx"), "before");
        Path missing = directory.resolve("new.xlsx");

        assertThatIllegalArgumentException().isThrownBy(() -> invalid.writeTo(existing));
        assertThatIllegalArgumentException().isThrownBy(() -> invalid.writeTo(missing));

        assertThat(existing).hasContent("before");
        assertThat(missing).doesNotExist();
    }

    /** Fails after so many bytes, as on a full disk or when a client disconnects. */
    private static class FailingStream extends FilterOutputStream {
        private final Exception failure;
        private int bytesLeft;

        FailingStream(OutputStream out, int bytesLeft, Exception failure) {
            super(out);
            this.bytesLeft = bytesLeft;
            this.failure = failure;
        }

        @Override
        public void write(int b) throws IOException {
            if (bytesLeft-- <= 0) {
                if (failure instanceof IOException e) {
                    throw e;
                }
                throw (RuntimeException) failure;
            }
            super.write(b);
        }
    }

    /** A workbook with one cell that writes to the {@link FailingStream}, whichever stream it is given. */
    private static Workbook failingWorkbook(WorkbookType type, int bytes, Exception failure, AtomicBoolean closed) {
        Workbook workbook = WorkbookGenerator.createSheet(type).nextCell().havingValue("saved").createWorkbook();
        return (Workbook) Proxy.newProxyInstance(WriteTest.class.getClassLoader(), new Class<?>[]{Workbook.class}, (proxy, method, arguments) -> {
            closed.compareAndSet(false, method.getName().equals("close"));
            try {
                return method.getName().equals("write")
                    ? method.invoke(workbook, new FailingStream((OutputStream) arguments[0], bytes, failure))
                    : method.invoke(workbook, arguments);
            } catch (InvocationTargetException e) {
                throw e.getCause();
            }
        });
    }

    @GeneratedParametersTest
    void throwsTheIOExceptionOfTheStream(WorkbookType type, @IntSource(values = {0, 100, 1500, 2500}) int bytes) {
        IOException full = new IOException("disk full");
        CellGenerator cell = WorkbookGenerator.createSheet(type).nextCell().havingValue("saved");

        assertThatIOException().isThrownBy(() -> cell.writeTo(new FailingStream(new ByteArrayOutputStream(), bytes, full)))
            .withMessage("disk full").satisfies(e -> assertThat(e == full
                || e.getCause() instanceof OpenXML4JRuntimeException && List.of(e.getSuppressed()).contains(full)).isTrue());
    }

    @GeneratedParametersTest
    void doesNotHideAProgrammingErrorInTheStream(WorkbookType type, @IntSource(values = {0, 100, 1500, 2500}) int bytes) {
        RuntimeException bug = new IllegalStateException("bug");
        CellGenerator cell = WorkbookGenerator.createSheet(type).nextCell().havingValue("saved");

        assertThatRuntimeException().isThrownBy(() -> cell.writeTo(new FailingStream(new ByteArrayOutputStream(), bytes, bug)))
            .satisfies(e -> assertThat(e == bug || e.getCause() == bug).isTrue());
    }

    @GeneratedParametersTest
    void leavesTheFileAsItWasIfWritingFailsHalfway(WorkbookType type, @IntSource(values = {0, 100, 1500, 2500}) int bytes, boolean exists)
        throws IOException {
        Path file = directory.resolve("half.xlsx");
        if (exists) {
            Files.writeString(file, "before");
        }
        AtomicBoolean closed = new AtomicBoolean();
        Workbook workbook = failingWorkbook(type, bytes, new IOException("disk full"), closed);

        assertThatIOException().isThrownBy(() -> WorkbookWriter.write(workbook, file));

        assertThat(closed).isTrue();
        if (exists) {
            assertThat(file).hasContent("before");
            Files.delete(file);
        }
        assertThat(directory).isEmptyDirectory();
    }

    @Test
    @EnabledOnOs(OS.WINDOWS)
    void saysThatTheFileMayBeOpenInAnotherProgram() throws IOException {
        Path file = Files.writeString(directory.resolve("open.xlsx"), "before");
        CellGenerator cell = WorkbookGenerator.createSheet().nextCell();

        // Like Excel, this stream does not let others replace the file.
        try (FileInputStream excel = new FileInputStream(file.toFile())) {
            assertThatExceptionOfType(FileSystemException.class).isThrownBy(() -> cell.writeTo(file))
                .withMessageStartingWith(file.toString()).withMessageContaining("open in another program");
        }

        assertThat(directory).isDirectoryNotContaining(other -> !other.equals(file));
        assertThat(file).hasContent("before");
    }

    @Test
    void doesNotReplaceAReadOnlyFile() throws IOException {
        Path file = Files.writeString(directory.resolve("read-only.xlsx"), "before");
        assertThat(file.toFile().setWritable(false)).isTrue();
        assumeFalse(Files.isWritable(file), "root can write to any file");
        CellGenerator cell = WorkbookGenerator.createSheet().nextCell();

        try {
            assertThatExceptionOfType(AccessDeniedException.class).isThrownBy(() -> cell.writeTo(file))
                .withMessageContaining(file.toString());
            assertThat(file).hasContent("before");
        } finally {
            file.toFile().setWritable(true);
        }
    }

    @ParameterizedTest
    @ValueSource(booleans = {true, false})
    void writesToTheFileThatALinkPointsTo(boolean exists) throws IOException {
        Path target = Files.createDirectory(directory.resolve("data")).resolve("target.xlsx");
        if (exists) {
            Files.writeString(target, "before");
        }
        Path link = directory.resolve("link.xlsx");
        try {
            Files.createSymbolicLink(link, Path.of("data", "target.xlsx"));
        } catch (IOException | UnsupportedOperationException e) {
            abort("This user cannot create symbolic links: " + e);
        }

        WorkbookGenerator.createSheet().nextCell().havingValue("saved").writeTo(link);

        assertThat(link).isSymbolicLink();
        try (Workbook workbook = WorkbookFactory.create(target.toFile(), null, true)) {
            assertThat(text(workbook)).isEqualTo("saved");
        }
    }

    @Test
    void keepsThePermissionsOfTheFile() throws IOException {
        assumeTrue(Files.getFileStore(directory).supportsFileAttributeView("posix"));
        Path file = Files.writeString(directory.resolve("shared.xlsx"), "before");
        Set<PosixFilePermission> permissions = PosixFilePermissions.fromString("rw-rw-rw-");
        Files.setPosixFilePermissions(file, permissions);

        WorkbookGenerator.createSheet().nextCell().writeTo(file);

        assertThat(Files.getPosixFilePermissions(file)).isEqualTo(permissions);
    }

    @Test
    void writesToOtherFileSystems() throws IOException {
        try (FileSystem zip = FileSystems.newFileSystem(directory.resolve("reports.zip"), Map.of("create", "true"))) {
            Path file = Files.writeString(zip.getPath("report.xlsx"), "before");

            WorkbookGenerator.createSheet().nextCell().havingValue("saved").writeTo(file);

            try (Workbook workbook = WorkbookFactory.create(Files.newInputStream(file))) {
                assertThat(text(workbook)).isEqualTo("saved");
            }
        }
    }

    @Test
    void saysThatThereIsNoSuchDirectoryOrThatTheFileIsOne() throws IOException {
        Path emptyDirectory = Files.createDirectory(directory.resolve("empty"));
        CellGenerator cell = WorkbookGenerator.createSheet().nextCell();

        assertThatIOException().isThrownBy(() -> cell.writeTo(emptyDirectory)).withMessageContaining(emptyDirectory.toString());
        assertThat(emptyDirectory).isDirectory();
        Path missing = directory.resolve("missing").resolve("report.xlsx");
        assertThatExceptionOfType(NoSuchFileException.class).isThrownBy(() -> cell.writeTo(missing))
            .withMessageStartingWith(missing.toString()).withMessageContaining("directory");
    }

    @Test
    void canBeCalledOnEveryGenerator() throws IOException {
        CellGenerator cell = WorkbookGenerator.createSheet().nextCell().havingValue("saved");
        for (WorkbookCreator generator : List.of(cell, cell.row(), cell.sheet(), cell.workbook())) {
            ByteArrayOutputStream out = new ByteArrayOutputStream();
            generator.writeTo(out);
            assertThat(out.size()).isPositive();
        }
    }

    private static String text(Workbook workbook) {
        return workbook.getSheetAt(0).getRow(0).getCell(0).getStringCellValue();
    }
}
