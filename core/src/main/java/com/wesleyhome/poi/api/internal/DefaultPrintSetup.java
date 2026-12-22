package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.PrintSetup;
import org.apache.poi.hssf.usermodel.HSSFSheet;
import org.apache.poi.ss.formula.SheetNameFormatter;
import org.apache.poi.ss.usermodel.HeaderFooter;
import org.apache.poi.ss.usermodel.Name;
import org.apache.poi.ss.usermodel.PageMargin;
import org.apache.poi.ss.usermodel.PaperSize;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellReference;

import java.util.IntSummaryStatistics;
import java.util.Map;
import java.util.Objects;
import java.util.TreeMap;
import java.util.function.ToIntFunction;
import java.util.regex.Pattern;
import java.util.stream.Collectors;
import java.util.stream.Stream;

/**
 * The settings of a sheet for printing. Null is what Excel does by default.
 *
 * @param repeatedRows    has no columns, which are -1
 * @param repeatedColumns has no rows, which are -1
 */
public record DefaultPrintSetup(boolean inLandscape, PaperSize paperSize, Size size, Map<PageMargin, Double> margins, CellRangeAddress area,
                                CellRangeAddress repeatedRows, CellRangeAddress repeatedColumns, boolean gridlines, Texts header, Texts footer) implements PrintSetup {
    private static final int MAX_PAGES = Short.MAX_VALUE;
    private static final int MIN_SCALE = 10;
    private static final int MAX_SCALE = 400;
    private static final int MAX_MARGIN = 49;
    /** Excel allows 255, and has a code of two characters in front of each part, and a blank instead of an empty one. */
    private static final int MAX_TEXT_LENGTH = 246;
    private static final Pattern ROWS = Pattern.compile("\\$?[1-9]\\d{0,6}(:\\$?[1-9]\\d{0,6})?");
    private static final Pattern COLUMNS = Pattern.compile("\\$?[A-Za-z]{1,3}(:\\$?[A-Za-z]{1,3})?");
    private static final String TITLES = "_xlnm.Print_Titles";

    public static PrintSetup of(boolean landscape) {
        return new DefaultPrintSetup(landscape, null, null, Map.of(), null, null, null, false, null, null);
    }

    /** @param percent 0 to fit to pages */
    private record Size(int percent, int pagesWide, int pagesTall) {
    }

    private record Texts(String left, String center, String right) {
        static Texts of(String left, String center, String right) {
            Texts texts = new Texts(Objects.requireNonNullElse(left, ""), Objects.requireNonNullElse(center, ""), Objects.requireNonNullElse(right, ""));
            int length = texts.left.length() + texts.center.length() + texts.right.length();
            if (length > MAX_TEXT_LENGTH) {
                throw new IllegalArgumentException(String.format("A header or footer can have up to %d characters, not %d", MAX_TEXT_LENGTH, length));
            }
            return texts;
        }

        void applyTo(HeaderFooter target, boolean oldFormat) {
            target.setLeft(inFile(left, oldFormat));
            target.setCenter(inFile(center, oldFormat));
            target.setRight(inFile(right, oldFormat));
        }

        /** POI writes the code of an empty part to an .xls file, where Excel takes the next code as its text. */
        private static String inFile(String text, boolean oldFormat) {
            return oldFormat && text.isEmpty() ? " " : text;
        }
    }

    private DefaultPrintSetup with(PaperSize paperSize, Size size, Map<PageMargin, Double> margins) {
        return new DefaultPrintSetup(inLandscape, paperSize, size, margins, area, repeatedRows, repeatedColumns, gridlines, header, footer);
    }

    private DefaultPrintSetup with(CellRangeAddress area, CellRangeAddress repeatedRows, CellRangeAddress repeatedColumns) {
        return new DefaultPrintSetup(inLandscape, paperSize, size, margins, area, repeatedRows, repeatedColumns, gridlines, header, footer);
    }

    private DefaultPrintSetup with(boolean gridlines, Texts header, Texts footer) {
        return new DefaultPrintSetup(inLandscape, paperSize, size, margins, area, repeatedRows, repeatedColumns, gridlines, header, footer);
    }

    @Override
    public PrintSetup withPaperSize(PaperSize paperSize) {
        return with(Objects.requireNonNull(paperSize, "paperSize"), size, margins);
    }

    @Override
    public PrintSetup fitToWidth() {
        return fitToPages(1, 0);
    }

    @Override
    public PrintSetup fitToPages(int wide, int tall) {
        if (Math.min(wide, tall) < 0 || Math.max(wide, tall) > MAX_PAGES || wide == 0 && tall == 0) {
            throw new IllegalArgumentException(String.format("Cannot fit to %d by %d pages: Excel allows 0 to %d, and not 0 for both", wide, tall, MAX_PAGES));
        }
        return with(paperSize, new Size(0, wide, tall), margins);
    }

    @Override
    public PrintSetup withScale(int percent) {
        if (percent < MIN_SCALE || percent > MAX_SCALE) {
            throw new IllegalArgumentException(String.format("Excel allows a scale of %d to %d percent, not %d", MIN_SCALE, MAX_SCALE, percent));
        }
        return with(paperSize, new Size(percent, 0, 0), margins);
    }

    @Override
    public PrintSetup withMargins(double left, double right, double top, double bottom) {
        return withMargins(Map.of(PageMargin.LEFT, left, PageMargin.RIGHT, right, PageMargin.TOP, top, PageMargin.BOTTOM, bottom));
    }

    @Override
    public PrintSetup withHeaderAndFooterMargins(double header, double footer) {
        return withMargins(Map.of(PageMargin.HEADER, header, PageMargin.FOOTER, footer));
    }

    private PrintSetup withMargins(Map<PageMargin, Double> changed) {
        changed.values().forEach(inches -> {
            if (!(inches >= 0 && inches <= MAX_MARGIN)) {
                throw new IllegalArgumentException(String.format("Excel allows margins of 0 to %d inches, not %s", MAX_MARGIN, inches));
            }
        });
        Map<PageMargin, Double> all = new TreeMap<>(margins);
        all.putAll(changed);
        return with(paperSize, size, all);
    }

    @Override
    public PrintSetup withPrintArea(String range) {
        return with(DefaultSheetGenerator.parseRange(Objects.requireNonNull(range, "range")), repeatedRows, repeatedColumns);
    }

    @Override
    public PrintSetup withRepeatedRows(String rows) {
        int[] numbers = parse(ROWS, rows, row -> Integer.parseInt(row) - 1, "'%s' are not rows such as 1:2");
        return with(area, new CellRangeAddress(numbers[0], numbers[1], -1, -1), repeatedColumns);
    }

    @Override
    public PrintSetup withRepeatedColumns(String columns) {
        int[] numbers = parse(COLUMNS, columns, CellReference::convertColStringToIndex, "'%s' are not columns such as A:B");
        return with(area, repeatedRows, new CellRangeAddress(-1, -1, numbers[0], numbers[1]));
    }

    /** The first and the last one, in whichever order they are given. */
    private static int[] parse(Pattern pattern, String text, ToIntFunction<String> toNumber, String problem) {
        if (!pattern.matcher(text).matches()) {
            throw new IllegalArgumentException(String.format(problem, text));
        }
        IntSummaryStatistics numbers = Stream.of(text.replace("$", "").split(":")).mapToInt(toNumber).summaryStatistics();
        return new int[]{numbers.getMin(), numbers.getMax()};
    }

    @Override
    public PrintSetup withGridlines() {
        return with(true, header, footer);
    }

    @Override
    public PrintSetup withHeader(String left, String center, String right) {
        return with(gridlines, Texts.of(left, center, right), footer);
    }

    @Override
    public PrintSetup withFooter(String left, String center, String right) {
        return with(gridlines, header, Texts.of(left, center, right));
    }

    Stream<CellRangeAddress> ranges() {
        return Stream.of(area, repeatedRows, repeatedColumns).filter(Objects::nonNull);
    }

    void applyTo(Sheet sheet) {
        boolean oldFormat = sheet instanceof HSSFSheet;
        org.apache.poi.ss.usermodel.PrintSetup setup = sheet.getPrintSetup();
        setup.setLandscape(inLandscape);
        if (paperSize != null) {
            // The enum starts with the first size, and the numbers of the files with 1.
            setup.setPaperSize((short) (paperSize.ordinal() + 1));
        }
        if (size != null && size.percent() > 0) {
            setup.setScale((short) size.percent());
        } else if (size != null) {
            sheet.setFitToPage(true);
            if (oldFormat) {
                // POI mixes up these two settings of an .xls file.
                sheet.setAutobreaks(true);
            }
            setup.setFitWidth((short) size.pagesWide());
            setup.setFitHeight((short) size.pagesTall());
        }
        margins.forEach(sheet::setMargin);
        if (gridlines) {
            sheet.setPrintGridlines(true);
        }
        if (header != null) {
            header.applyTo(sheet.getHeader(), oldFormat);
        }
        if (footer != null) {
            footer.applyTo(sheet.getFooter(), oldFormat);
        }
        if (oldFormat) {
            sheet.setRepeatingRows(repeatedRows);
            sheet.setRepeatingColumns(repeatedColumns);
        } else if (repeatedRows != null || repeatedColumns != null) {
            repeatIn(sheet);
        }
    }

    /** What the methods of POI for this do, except that they fail for a sheet with a comma in its name. */
    private void repeatIn(Sheet sheet) {
        String sheetName = SheetNameFormatter.format(sheet.getSheetName());
        Name titles = sheet.getWorkbook().createName();
        titles.setNameName(TITLES);
        titles.setSheetIndex(sheet.getWorkbook().getSheetIndex(sheet));
        titles.setRefersToFormula(Stream.of(repeatedColumns, repeatedRows).filter(Objects::nonNull)
            .map(range -> range.formatAsString(null, true)).map(range -> sheetName + "!" + range).collect(Collectors.joining(",")));
    }

    /** Only after {@link #applyTo} for all sheets, because POI cannot repeat rows in an .xls file once any sheet has a print area. */
    void applyPrintAreaTo(Sheet sheet) {
        if (area != null) {
            Workbook workbook = sheet.getWorkbook();
            workbook.setPrintArea(workbook.getSheetIndex(sheet), area.getFirstColumn(), area.getLastColumn(), area.getFirstRow(), area.getLastRow());
        }
    }
}
