package com.wesleyhome.poi.examples;

import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.SheetGenerator;
import com.wesleyhome.poi.api.WorkbookGenerator;
import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Workbook;

import java.util.List;

/** How cells can look. */
final class StyleExamples {

    private StyleExamples() {
    }

    /** Styles are defined once by name, and then used by any number of cells. */
    static Workbook namedStyles() {
        return WorkbookGenerator.createNewWorkbook()
            .generateStyles(styles -> styles
                // reset() starts a new style that has nothing from the one before.
                .reset()
                .withBackgroundColor(IndexedColors.DARK_BLUE)
                .withFontColor(IndexedColors.WHITE)
                .withFontSize(14)
                .withBoldFont()
                .withHorizontalAlignment(HorizontalAlignment.CENTER)
                .as("heading")
                .reset()
                .withBackgroundColor(IndexedColors.LIGHT_YELLOW)
                .withItalicFont()
                .as("note")
                // Without reset() the next style adds to the last one, and its name to that name: "urgent_note".
                .withFontColor(IndexedColors.RED)
                .withUnderline()
                .as("urgent"))
            .sheet("Named styles")
            .nextCell().havingValue("Heading").usingStyle("heading").autosize()
            .nextRow().nextCell().havingValue("Note").usingStyle("note")
            .nextRow().nextCell().havingValue("Urgent note").usingStyle("urgent_note")
            // Several styles are put on top of each other. CURRENCY is built in, like the other formats.
            .nextRow().nextCell().havingValue(1200).usingStyles("note", "CURRENCY")
            .createWorkbook();
    }

    /** Existing styles can be combined into a new one, which gets a name of its own and leaves them as they are. */
    static Workbook combinedStyles() {
        return WorkbookGenerator.createNewWorkbook()
            .generateStyles(styles -> {
                styles.reset().withBackgroundColor(IndexedColors.LIGHT_YELLOW).as("note");
                styles.reset().withFontColor(IndexedColors.RED).withBoldFont().as("urgent");
                styles.usingStyles(List.of("note", "urgent")).withUnderline().as("urgentNote");
            })
            .sheet("Combined styles")
            .nextCell().havingValue("Note").usingStyle("note")
            .nextRow().nextCell().havingValue("Urgent").usingStyle("urgent")
            .nextRow().nextCell().havingValue("Urgent note").usingStyle("urgentNote")
            .createWorkbook();
    }

    /** Styling set on a cell changes that cell only, on top of its named style. */
    static Workbook inlineStyles() {
        SheetGenerator sheet = WorkbookGenerator.createNewWorkbook()
            .generateStyles(styles -> styles.reset().withBackgroundColor(IndexedColors.LIGHT_YELLOW).as("note"))
            .sheet("Inline styles");
        // These methods return the styler of the cell, so that more styling can follow.
        sheet.nextCell().havingValue("Red and bold").withFontColor(IndexedColors.RED).withBoldFont();
        sheet.nextRow().nextCell().havingValue("A note").usingStyle("note");
        sheet.nextRow().nextCell().havingValue("A bold note").usingStyle("note").isBold();
        sheet.nextRow().nextCell().havingValue("A note without its background").usingStyle("note")
            .withNoBackgroundColor();
        sheet.nextRow().nextCell().havingValue("Text that is too long for one line").withWrappedText();
        return sheet.createWorkbook();
    }

    /** The look of a finished cell can be saved as a named style for other cells. */
    static Workbook styleFromACell() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Style from a cell");
        CellGenerator first = sheet.nextCell().havingValue("Original");
        first.withBackgroundColor(IndexedColors.LIGHT_GREEN).withBoldFont();
        first.as("good");
        return sheet.nextCell().havingValue("Same look").usingStyle("good").createWorkbook();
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
