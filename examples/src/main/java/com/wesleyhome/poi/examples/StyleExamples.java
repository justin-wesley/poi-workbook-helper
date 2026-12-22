package com.wesleyhome.poi.examples;

import com.wesleyhome.poi.api.BuiltInStyles;
import com.wesleyhome.poi.api.RgbColor;
import com.wesleyhome.poi.api.SheetGenerator;
import com.wesleyhome.poi.api.WorkbookGenerator;
import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Workbook;

import java.time.LocalDate;
import java.util.List;

/** How cells can look. */
final class StyleExamples {

    private StyleExamples() {
    }

    /** Styles are defined once by name, and then used by any number of cells. */
    static Workbook namedStyles() {
        return WorkbookGenerator.createNewWorkbook()
            .generateStyles(styles -> styles
                .withBackgroundColor(IndexedColors.DARK_BLUE)
                .withFontColor(IndexedColors.WHITE)
                .withFontSize(14)
                .withBoldFont()
                .withHorizontalAlignment(HorizontalAlignment.CENTER)
                .as("heading")
                // reset() starts a new style that has nothing from the one before.
                .reset()
                .withBackgroundColor(IndexedColors.LIGHT_YELLOW)
                .withItalicFont()
                .as("note")
                // Without reset() the next style adds to the last one.
                .withFontColor(IndexedColors.RED)
                .withUnderline()
                .as("urgent"))
            .sheet("Named styles")
            .nextCell().havingValue("Heading").usingStyle("heading").autosize()
            .nextRow().nextCell().havingValue("Note").usingStyle("note")
            .nextRow().nextCell().havingValue("Urgent note").usingStyle("urgent")
            // Several styles are put on top of each other. BuiltInStyles lists those that every workbook has.
            .nextRow().nextCell().havingValue(1200).usingStyles("note", BuiltInStyles.CURRENCY)
            .createWorkbook();
    }

    /** Existing styles can be combined into a new one, which gets a name of its own and leaves them as they are. */
    static Workbook combinedStyles() {
        return WorkbookGenerator.createNewWorkbook()
            .generateStyles(styles -> {
                styles.withBackgroundColor(IndexedColors.LIGHT_YELLOW).as("note");
                styles.reset().withFontColor(IndexedColors.RED).withBoldFont().as("urgent");
                styles.usingStyles("note", "urgent").withUnderline().as("urgentNote");
            })
            .sheet("Combined styles")
            .nextCell().havingValue("Note").usingStyle("note")
            .nextRow().nextCell().havingValue("Urgent").usingStyle("urgent")
            .nextRow().nextCell().havingValue("Urgent note").usingStyle("urgentNote")
            .createWorkbook();
    }

    /** Any color can take the place of an IndexedColors. In an .xls file it would become the nearest of 56 colors. */
    static Workbook rgbColors() {
        RgbColor navy = RgbColor.of("#1F4E79");
        SheetGenerator sheet = WorkbookGenerator.createNewWorkbook()
            .generateStyles(styles -> styles.withBackgroundColor(navy).withFontColor(RgbColor.of(0xFFF2CC)).withBoldFont().as("brand"))
            .sheet("RGB colors");
        sheet.nextCell().havingValue("In the colors of a brand").usingStyle("brand").autosize();
        // A color can also be calculated, here from green to red.
        for (int percent = 0; percent <= 100; percent += 20) {
            sheet.nextRow().nextCell().havingValue(percent)
                .withBackgroundColor(new RgbColor(255 * percent / 100, 255 - 255 * percent / 100, 80))
                .withBottomBorder(BorderStyle.THICK, navy);
        }
        return sheet.createWorkbook();
    }

    /** Excel's own notation: text in quotes, different parts for negative numbers and zero, colors and dates. */
    static Workbook numberFormats() {
        return WorkbookGenerator.createNewWorkbook()
            .generateStyles(styles -> styles.withNumberFormat("#,##0.00 \"kg\"").as("weight"))
            .sheet("Number formats")
            .nextCell().havingValue(1234.5).usingStyle("weight").autosize()
            .nextRow().nextCell().havingValue(-0.125).withNumberFormat("+0.0%;[Red]-0.0%;0%")
            .nextRow().nextCell().havingValue(19.99).withNumberFormat("[$€-407] #,##0.00")
            .nextRow().nextCell().havingValue(LocalDate.of(2026, 1, 5)).withNumberFormat("yyyy-mm-dd")
            .createWorkbook();
    }

    /** Styling set on a cell changes that cell only, on top of its named style. */
    static Workbook inlineStyles() {
        return WorkbookGenerator.createNewWorkbook()
            .generateStyles(styles -> styles.withBackgroundColor(IndexedColors.LIGHT_YELLOW).as("note")
                .withItalicFont().as("remark"))
            .sheet("Inline styles")
            .nextCell().havingValue("Red and bold").withFontColor(IndexedColors.RED).withBoldFont()
            .nextCell().havingValue("Large and italic").withFontSize(18).withItalicFont()
            .nextRow().nextCell().havingValue("A note").usingStyle("note")
            .nextRow().nextCell().havingValue("A bold note").usingStyle("note").withBoldFont()
            .nextRow().nextCell().havingValue("A note without its background").usingStyle("note").withNoBackgroundColor()
            .nextRow().nextCell().havingValue("Underlined, not italic").usingStyle("remark").notItalic().withUnderline()
            .nextRow().nextCell().havingValue("Text that is too long for one line").withWrappedText()
            .createWorkbook();
    }

    /** The look of a finished cell can be saved as a named style for other cells. */
    static Workbook styleFromACell() {
        return WorkbookGenerator.createSheet("Style from a cell")
            .nextCell().havingValue("Original")
            .withBackgroundColor(IndexedColors.LIGHT_GREEN).withBoldFont().as("good")
            .nextCell().havingValue("Same look").usingStyle("good")
            .createWorkbook();
    }

    /** Borders can be set on all sides or one by one, and go around merged cells. */
    static Workbook bordersAndMergedCells() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Borders");
        sheet.nextCell().havingValue("Merged over three columns").mergeWithNextXCells(2)
            .withAllBorders(BorderStyle.MEDIUM, IndexedColors.DARK_BLUE)
            .withHorizontalAlignment(HorizontalAlignment.CENTER);
        // The next cell is D1, after the merged ones.
        sheet.nextCell().havingValue("After");
        sheet.nextRow().nextCell().havingValue("Underneath")
            .withBottomBorder(BorderStyle.DOUBLE, IndexedColors.RED);
        return sheet.createWorkbook();
    }

    /** One style for each value of a list. */
    static Workbook stylesFromData() {
        List<IndexedColors> colors = List.of(IndexedColors.ROSE, IndexedColors.LIGHT_GREEN, IndexedColors.PALE_BLUE);
        return WorkbookGenerator.createNewWorkbook()
            .generateStyles(styles -> styles.applyEach(colors,
                (style, color) -> style.withBackgroundColor(color).as(color.name())))
            .sheet("Styles from data")
            .generateRow(row -> row.generateCells(colors,
                (cell, color) -> cell.havingValue(color.name()).usingStyle(color.name()).autosize()))
            .createWorkbook();
    }
}
