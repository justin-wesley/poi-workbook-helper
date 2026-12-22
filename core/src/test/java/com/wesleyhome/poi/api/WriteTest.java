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
import java.nio.file.FileSystemLoopException;
import java.nio.file.FileSystems;
import java.nio.file.Files;
import java.nio.file.NoSuchFileException;
import java.nio.file.Path;
import java.nio.file.attribute.GroupPrincipal;
import java.nio.file.attribute.PosixFileAttributeView;
import java.nio.file.attribute.PosixFileAttributes;
import java.nio.file.attribute.PosixFilePermission;
import java.nio.file.attribute.PosixFilePermissions;
import java.util.ArrayList;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.concurrent.atomic.AtomicBoolean;
import java.util.stream.Stream;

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

    /** Such a name is too long on Linux as well, although POI and the temporary file have no trouble with it. */
    @Test
    void saysWhyTheFileCannotGetItsName() {
        Path file = directory.resolve("x".repeat(256));
        CellGenerator cell = WorkbookGenerator.createSheet().nextCell();

        assertThatExceptionOfType(FileSystemException.class).isThrownBy(() -> cell.writeTo(file))
            .withMessageStartingWith(file + ": ")
            .satisfies(e -> assertThat(e).hasMessageContaining(((FileSystemException) e.getCause()).getReason().strip()))
            .withMessageNotContaining("Excel").withMessageNotContaining(".tmp");

        assertThat(directory).isEmptyDirectory();
    }

    @Test
    @EnabledOnOs(OS.WINDOWS)
    void saysWhyADeviceOfWindowsCannotBeReplaced() {
        Path device = directory.resolve("NUL");
        CellGenerator cell = WorkbookGenerator.createSheet().nextCell();

        assertThatExceptionOfType(FileSystemException.class).isThrownBy(() -> cell.writeTo(device))
            .withMessageStartingWith(device + ": ")
            .withMessageContaining("not a file").withMessageNotContaining("Excel").withMessageNotContaining(".tmp");

        assertThat(directory).isEmptyDirectory();
    }

    /** Only on Linux and macOS, and not as root. */
    @Test
    void namesTheFileInADirectoryThatTakesNoNewFiles() throws IOException {
        assumePosix();
        Path locked = Files.createDirectory(directory.resolve("locked"));
        Path file = Files.writeString(locked.resolve("report.xlsx"), "before");
        CellGenerator cell = WorkbookGenerator.createSheet().nextCell();
        Files.setPosixFilePermissions(locked, PosixFilePermissions.fromString("r-xr-xr-x"));
        try {
            assumeFalse(Files.isWritable(locked), "root can write to any directory");

            assertThatExceptionOfType(AccessDeniedException.class).isThrownBy(() -> cell.writeTo(file))
                .withMessageStartingWith(file + ": ").withMessageContaining("directory").withMessageContaining("access is denied")
                .withMessageNotContaining(".tmp").withMessageNotContaining("Excel");

            assertThat(file).hasContent("before");
        } finally {
            Files.setPosixFilePermissions(locked, PosixFilePermissions.fromString("rwxr-xr-x"));
        }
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
        createLink(link, Path.of("data", "target.xlsx"));

        WorkbookGenerator.createSheet().nextCell().havingValue("saved").writeTo(link);

        assertThat(link).isSymbolicLink();
        try (Workbook workbook = WorkbookFactory.create(target.toFile(), null, true)) {
            assertThat(text(workbook)).isEqualTo("saved");
        }
    }

    private static void createLink(Path link, Path target) {
        try {
            Files.createSymbolicLink(link, target);
        } catch (IOException | UnsupportedOperationException e) {
            abort("This user cannot create symbolic links: " + e);
        }
    }

    @Test
    void refusesLinksThatLeadInACircle() {
        Path one = directory.resolve("one.xlsx");
        Path two = directory.resolve("two.xlsx");
        createLink(one, two);
        createLink(two, one);
        CellGenerator cell = WorkbookGenerator.createSheet().nextCell();

        assertThatExceptionOfType(FileSystemLoopException.class).isThrownBy(() -> cell.writeTo(one))
            .withMessageContaining(one.toString());

        assertThat(directory).isDirectoryNotContaining(file -> !Files.isSymbolicLink(file));
        assertThat(one).isSymbolicLink();
    }

    private void assumePosix() throws IOException {
        assumeTrue(Files.getFileStore(directory).supportsFileAttributeView("posix"), "only Linux and macOS have these permissions");
    }

    @Test
    void namesTheFileIfTheTemporaryOneDisappears() throws IOException {
        Path file = Files.writeString(directory.resolve("report.xlsx"), "before");
        Workbook workbook = workbookThatCalls(() -> {
            try (Stream<Path> files = Files.list(directory)) {
                for (Path temporary : files.filter(f -> !f.equals(file)).toList()) {
                    Files.delete(temporary);
                }
            }
        });

        assertThatExceptionOfType(FileSystemException.class).isThrownBy(() -> WorkbookWriter.write(workbook, file))
            .withMessageStartingWith(file + ": ").withMessageContaining("NoSuchFile")
            .withMessageNotContaining(".tmp").withMessageNotContaining("Excel");

        assertThat(file).hasContent("before");
    }

    /** A file system with permissions on every operating system, but without a umask. */
    @ParameterizedTest
    @ValueSource(strings = {"rw-------", "rw-rw-rw-"})
    void hasThePermissionsOfTheFileFromTheFirstByte(String permissions) throws IOException {
        Map<String, Object> options = Map.of("create", "true", "enablePosixFileAttributes", true);
        try (FileSystem zip = FileSystems.newFileSystem(directory.resolve("reports.zip"), options)) {
            checkPermissions(zip.getPath("/"), permissions);
        }
    }

    /** Only on Linux and macOS, for a user in more than one group. */
    @Test
    void keepsTheGroupOfTheFile() throws IOException {
        assumePosix();
        Path file = Files.writeString(directory.resolve("shared.xlsx"), "before");
        PosixFileAttributeView view = Files.getFileAttributeView(file, PosixFileAttributeView.class);
        GroupPrincipal usual = view.readAttributes().group();
        GroupPrincipal other = null;
        for (String name : new String(new ProcessBuilder("id", "-Gn").start().getInputStream().readAllBytes()).trim().split(" ")) {
            GroupPrincipal group = directory.getFileSystem().getUserPrincipalLookupService().lookupPrincipalByGroupName(name);
            other = group.equals(usual) ? other : group;
        }
        assumeTrue(other != null, "the user is in one group only");
        view.setGroup(other);
        Files.setPosixFilePermissions(file, PosixFilePermissions.fromString("rw-r-----"));

        WorkbookGenerator.createSheet().nextCell().havingValue("saved").writeTo(file);

        PosixFileAttributes attributes = Files.readAttributes(file, PosixFileAttributes.class);
        assertThat(attributes.group()).isEqualTo(other);
        assertThat(attributes.permissions()).isEqualTo(PosixFilePermissions.fromString("rw-r-----"));
    }

    /** Only on Linux and macOS. The usual umask takes rights away from the second one, and leaves too many for the first one. */
    @ParameterizedTest
    @ValueSource(strings = {"rw-------", "rw-rw-rw-"})
    void hasThePermissionsOfTheFileDespiteTheUmask(String permissions) throws IOException {
        assumePosix();
        checkPermissions(directory, permissions);
    }

    private static void checkPermissions(Path directory, String text) throws IOException {
        Path file = Files.writeString(directory.resolve("shared.xlsx"), "before");
        Set<PosixFilePermission> permissions = PosixFilePermissions.fromString(text);
        Files.setPosixFilePermissions(file, permissions);
        List<Set<PosixFilePermission>> whileWriting = new ArrayList<>();

        WorkbookWriter.write(workbookThatCalls(() -> {
            try (Stream<Path> files = Files.list(directory)) {
                for (Path other : files.filter(f -> !f.equals(file)).toList()) {
                    whileWriting.add(Files.getPosixFilePermissions(other));
                }
            }
        }), file);

        assertThat(whileWriting).containsExactly(permissions);
        assertThat(Files.getPosixFilePermissions(file)).isEqualTo(permissions);
    }

    /** Only on Linux and macOS. */
    @Test
    void givesANewFileTheUsualPermissions() throws IOException {
        assumePosix();
        Path file = directory.resolve("new.xlsx");

        WorkbookGenerator.createSheet().nextCell().writeTo(file);

        assertThat(Files.getPosixFilePermissions(file))
            .isEqualTo(Files.getPosixFilePermissions(Files.createFile(directory.resolve("usual"))));
    }

    private interface Action {
        void run() throws IOException;
    }

    /** Calls the action right before the workbook is written to its stream. */
    private static Workbook workbookThatCalls(Action action) {
        Workbook workbook = WorkbookGenerator.createSheet().nextCell().createWorkbook();
        return (Workbook) Proxy.newProxyInstance(WriteTest.class.getClassLoader(), new Class<?>[]{Workbook.class}, (proxy, method, arguments) -> {
            if (method.getName().equals("write")) {
                action.run();
            }
            return method.invoke(workbook, arguments);
        });
    }

    /** What the test below starts as a program of its own. */
    static class ToStandardOutput {
        public static void main(String[] arguments) throws IOException {
            WorkbookGenerator.createSheet().nextCell().havingValue("saved").writeTo(Path.of("/dev/stdout"));
        }
    }

    @Test
    @EnabledOnOs(OS.LINUX)
    void writesToAPipe() throws IOException, InterruptedException {
        Process program = new ProcessBuilder(Path.of(System.getProperty("java.home"), "bin", "java").toString(),
            "-cp", System.getProperty("java.class.path"), ToStandardOutput.class.getName())
            .redirectError(directory.resolve("errors").toFile()).start();

        byte[] written = program.getInputStream().readAllBytes();

        assertThat(program.waitFor()).as(Files.readString(directory.resolve("errors"))).isZero();
        try (Workbook workbook = WorkbookFactory.create(new ByteArrayInputStream(written))) {
            assertThat(text(workbook)).isEqualTo("saved");
        }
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
