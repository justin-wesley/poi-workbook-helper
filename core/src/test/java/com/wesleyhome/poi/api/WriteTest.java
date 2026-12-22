package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.creator.WorkbookCreator;
import com.wesleyhome.poi.api.internal.WorkbookWriter;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.util.DefaultTempFileCreationStrategy;
import org.apache.poi.util.TempFile;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.EnumSource;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.NoSuchFileException;
import java.nio.file.Path;
import java.util.List;
import java.util.concurrent.atomic.AtomicBoolean;

import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatCode;
import static org.assertj.core.api.Assertions.assertThatExceptionOfType;
import static org.assertj.core.api.Assertions.assertThatIOException;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;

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

    /** A workbook that fails after a part of it was written, as on a full disk. */
    private static class HalfWorkbook extends XSSFWorkbook {
        private boolean closed;

        @Override
        protected void commit() throws IOException {
            throw new IOException("disk full");
        }

        @Override
        public void close() throws IOException {
            closed = true;
            super.close();
        }
    }

    @Test
    void deletesAFileThatIsNotComplete() {
        Path file = directory.resolve("half.xlsx");
        HalfWorkbook workbook = new HalfWorkbook();

        assertThatIOException().isThrownBy(() -> WorkbookWriter.write(workbook, file)).withMessage("disk full");

        assertThat(file).doesNotExist();
        assertThat(workbook.closed).isTrue();
    }

    @Test
    void doesNotDeleteWhatItCannotOpen() throws IOException {
        Path emptyDirectory = Files.createDirectory(directory.resolve("empty"));
        CellGenerator cell = WorkbookGenerator.createSheet().nextCell();

        assertThatIOException().isThrownBy(() -> cell.writeTo(emptyDirectory));
        assertThat(emptyDirectory).isDirectory();
        assertThatExceptionOfType(NoSuchFileException.class).isThrownBy(() -> cell.writeTo(directory.resolve("no/such.xlsx")));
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
