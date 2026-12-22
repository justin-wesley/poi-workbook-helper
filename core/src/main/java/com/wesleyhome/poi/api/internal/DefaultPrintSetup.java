package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.PrintSetup;
import org.apache.poi.hssf.record.FooterRecord;
import org.apache.poi.hssf.record.HeaderRecord;
import org.apache.poi.hssf.record.aggregates.PageSettingsBlock;
import org.apache.poi.hssf.usermodel.HSSFSheet;
import org.apache.poi.ss.formula.SheetNameFormatter;
import org.apache.poi.ss.usermodel.Name;
import org.apache.poi.ss.usermodel.PageMargin;
import org.apache.poi.ss.usermodel.PaperSize;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTHeaderFooter;

import java.util.IntSummaryStatistics;
import java.util.Map;
import java.util.Objects;
import java.util.TreeMap;
import java.util.function.ToIntFunction;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import java.util.stream.Collectors;
import java.util.stream.Stream;

/**
 * The settings of a sheet for printing. Null is what Excel does by default.
 *
 * @param repeatedRows    has no columns, which are -1
 * @param repeatedColumns has no rows, which are -1
 * @param header          with the codes of its parts, or empty
 * @param footer          with the codes of its parts, or empty
 */
public record DefaultPrintSetup(boolean inLandscape, PaperSize paperSize, Size size, Map<PageMargin, Double> margins, CellRangeAddress area,
                                CellRangeAddress repeatedRows, CellRangeAddress repeatedColumns, boolean gridlines, String header, String footer) implements PrintSetup {
    private static final int MAX_PAGES = Short.MAX_VALUE;
    private static final int MIN_SCALE = 10;
    private static final int MAX_SCALE = 400;
    private static final int MAX_MARGIN = 49;
    private static final int MAX_TEXT_LENGTH = 255;
    /** What comes before a mistake. An ampersand and the character after it belong together. */
    private static final Pattern VALID_TEXT = Pattern.compile("([^&]|&[^LCRlcr])*+");
    private static final Pattern ROWS = Pattern.compile("\\$?[1-9]\\d{0,6}(:\\$?[1-9]\\d{0,6})?");
    private static final Pattern COLUMNS = Pattern.compile("\\$?[A-Za-z]{1,3}(:\\$?[A-Za-z]{1,3})?");
    private static final Pattern DOLLAR_SIGNS = Pattern.compile("(?<![^:])\\$?([A-Za-z]+)\\$?(\\d+)(?![^:])");
    private static final String TITLES = "_xlnm.Print_Titles";

    public static PrintSetup of(boolean landscape) {
        return new DefaultPrintSetup(landscape, null, null, Map.of(), null, null, null, false, "", "");
    }

    /** @param percent 0 to fit to pages */
    private record Size(int percent, int pagesWide, int pagesTall) {
    }

    /** The text of a header or footer as it is in the file. */
    private static String textOf(String left, String center, String right) {
        String text = partOf("&L", left) + partOf("&C", center) + partOf("&R", right);
        if (text.length() > MAX_TEXT_LENGTH) {
            throw new IllegalArgumentException(String.format("A header or footer can have up to %d characters, with a code of two in front of each text, not %d",
                MAX_TEXT_LENGTH, text.length()));
        }
        return text;
    }

    private static String partOf(String code, String text) {
        if (text == null || text.isEmpty()) {
            return "";
        }
        Matcher valid = VALID_TEXT.matcher(text);
        if (!valid.matches()) {
            valid.lookingAt();
            String rest = text.substring(valid.end());
            throw new IllegalArgumentException(String.format("The text '%s' of a header or footer has %s. Write && for an ampersand", text,
                rest.length() == 1 ? "a single & at its end" : rest.substring(0, 2) + ", which would start another part"));
        }
        return code + text;
    }

    private DefaultPrintSetup with(PaperSize paperSize, Size size, Map<PageMargin, Double> margins) {
        return new DefaultPrintSetup(inLandscape, paperSize, size, margins, area, repeatedRows, repeatedColumns, gridlines, header, footer);
    }

    private DefaultPrintSetup with(CellRangeAddress area, CellRangeAddress repeatedRows, CellRangeAddress repeatedColumns) {
        return new DefaultPrintSetup(inLandscape, paperSize, size, margins, area, repeatedRows, repeatedColumns, gridlines, header, footer);
    }

    private DefaultPrintSetup with(boolean gridlines, String header, String footer) {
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
        String withoutDollarSigns = DOLLAR_SIGNS.matcher(Objects.requireNonNull(range, "range")).replaceAll("$1$2");
        return with(DefaultSheetGenerator.parseRange(withoutDollarSigns), repeatedRows, repeatedColumns);
    }

    @Override
    public PrintSetup withRepeatedRows(String rows) {
        int[] numbers = parse(ROWS, Objects.requireNonNull(rows, "rows"), row -> Integer.parseInt(row) - 1, "'%s' are not rows such as 1:2");
        return with(area, new CellRangeAddress(numbers[0], numbers[1], -1, -1), repeatedColumns);
    }

    @Override
    public PrintSetup withRepeatedColumns(String columns) {
        int[] numbers = parse(COLUMNS, Objects.requireNonNull(columns, "columns"), CellReference::convertColStringToIndex, "'%s' are not columns such as A:B");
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
        return with(gridlines, textOf(left, center, right), footer);
    }

    @Override
    public PrintSetup withFooter(String left, String center, String right) {
        return with(gridlines, header, textOf(left, center, right));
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
        if (!header.isEmpty() || !footer.isEmpty()) {
            writeTexts(sheet);
        }
        if (oldFormat) {
            sheet.setRepeatingRows(repeatedRows);
            sheet.setRepeatingColumns(repeatedColumns);
        } else if (repeatedRows != null || repeatedColumns != null) {
            repeatIn(sheet);
        }
    }

    /** Not with the methods of POI for this, which break a text with &&L, &&C or &&R, and write empty parts that Excel misreads. */
    private void writeTexts(Sheet sheet) {
        if (sheet instanceof HSSFSheet) {
            PageSettingsBlock settings = ((HSSFSheet) sheet).getSheet().getPageSettings();
            settings.setHeader(new HeaderRecord(header));
            settings.setFooter(new FooterRecord(footer));
            return;
        }
        Workbook workbook = sheet.getWorkbook();
        XSSFWorkbook file = workbook instanceof SXSSFWorkbook ? ((SXSSFWorkbook) workbook).getXSSFWorkbook() : (XSSFWorkbook) workbook;
        CTHeaderFooter texts = file.getSheetAt(workbook.getSheetIndex(sheet)).getCTWorksheet().addNewHeaderFooter();
        if (!header.isEmpty()) {
            texts.setOddHeader(EscapedText.escape(header));
        }
        if (!footer.isEmpty()) {
            texts.setOddFooter(EscapedText.escape(footer));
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
