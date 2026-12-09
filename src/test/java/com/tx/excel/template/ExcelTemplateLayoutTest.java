package com.tx.excel.template;

import org.apache.poi.ss.usermodel.ClientAnchor;
import org.apache.poi.ss.usermodel.Comment;
import org.apache.poi.ss.usermodel.ConditionalFormattingRule;
import org.apache.poi.ss.usermodel.CreationHelper;
import org.apache.poi.ss.usermodel.Drawing;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.SheetConditionalFormatting;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.ss.util.CellAddress;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.util.List;
import java.util.Map;
import java.util.TreeSet;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertTrue;

/** Sheet features that move with the rows when lists and blocks are laid out. */
class ExcelTemplateLayoutTest {

    @Test
    void commentsFollowTheirRowsAndMarkerCommentsAreRemoved() throws Exception {
        Workbook template = new XSSFWorkbook();
        Sheet sheet = template.createSheet("S");
        row(sheet, 0, "{{#each items}}");
        row(sheet, 1, "{{name}}");
        row(sheet, 2, "{{/each}}");
        row(sheet, 3, "Total");
        comment(sheet, 0, 0, "on the marker");
        comment(sheet, 1, 0, "on the item");
        comment(sheet, 3, 0, "on the total");

        try (Workbook out = render(template, Map.of("items", List.of(
                Map.of("name", "a"), Map.of("name", "b"), Map.of("name", "c"))))) {
            Map<CellAddress, ? extends Comment> comments = out.getSheetAt(0).getCellComments();
            assertEquals(new TreeSet<>(List.of(new CellAddress(0, 0), new CellAddress(3, 0))),
                    new TreeSet<>(comments.keySet()));
            assertEquals("on the item", comments.get(new CellAddress(0, 0)).getString().getString());
            assertEquals("on the total", comments.get(new CellAddress(3, 0)).getString().getString());
        }
    }

    @Test
    void conditionalFormattingCoversEveryCopyAndMovesWithRowsBelow() throws Exception {
        Workbook template = new XSSFWorkbook();
        Sheet sheet = template.createSheet("S");
        row(sheet, 0, "Header");
        row(sheet, 1, "{{items.v}}");
        row(sheet, 2, "Total");
        SheetConditionalFormatting formatting = sheet.getSheetConditionalFormatting();
        ConditionalFormattingRule rule = formatting.createConditionalFormattingRule("TRUE");
        formatting.addConditionalFormatting(new CellRangeAddress[] {CellRangeAddress.valueOf("A2")}, rule);
        formatting.addConditionalFormatting(new CellRangeAddress[] {CellRangeAddress.valueOf("A3")}, rule);

        try (Workbook out = render(template, Map.of("items", List.of(Map.of("v", 1), Map.of("v", 2), Map.of("v", 3))))) {
            SheetConditionalFormatting result = out.getSheetAt(0).getSheetConditionalFormatting();
            TreeSet<String> ranges = new TreeSet<>();
            for (int i = 0; i < result.getNumConditionalFormattings(); i++) {
                for (CellRangeAddress range : result.getConditionalFormattingAt(i).getFormattingRanges()) {
                    ranges.add(range.formatAsString());
                }
            }
            assertEquals(new TreeSet<>(List.of("A2:A4", "A5")), ranges);
        }
    }

    @Test
    void rowHeightAndHiddenRowsAreKept() throws Exception {
        Workbook template = new XSSFWorkbook();
        Sheet sheet = template.createSheet("S");
        row(sheet, 0, "{{items.v}}").setHeightInPoints(30);
        row(sheet, 1, "hidden").setZeroHeight(true);
        row(sheet, 2, "tall").setHeightInPoints(40);

        try (Workbook out = render(template, Map.of("items", List.of(Map.of("v", 1), Map.of("v", 2))))) {
            Sheet result = out.getSheetAt(0);
            assertEquals(30f, result.getRow(1).getHeightInPoints());
            assertTrue(result.getRow(2).getZeroHeight());
            assertEquals(40f, result.getRow(3).getHeightInPoints());
        }
    }

    @Test
    void placeholderTextInsideDataIsNotExpanded() throws Exception {
        Workbook template = new XSSFWorkbook();
        Sheet sheet = template.createSheet("S");
        row(sheet, 0, "{{items.name}}");
        row(sheet, 1, "{{note}}");

        try (Workbook out = render(template, Map.of(
                "secret", "S3CR3T",
                "note", "{{secret}}",
                "items", List.of(Map.of("name", "{{secret}}"))))) {
            Sheet result = out.getSheetAt(0);
            assertEquals("{{secret}}", result.getRow(0).getCell(0).getStringCellValue());
            assertEquals("{{secret}}", result.getRow(1).getCell(0).getStringCellValue());
        }
    }

    @Test
    void scratchSheetIsRemovedAndOtherSheetsAreUntouched() throws Exception {
        Workbook template = new XSSFWorkbook();
        row(template.createSheet("Data"), 0, "{{items.v}}");
        row(template.createSheet("Notes"), 0, "keep {{title}}");

        try (Workbook out = render(template, Map.of("title", "T", "items", List.of(Map.of("v", 1), Map.of("v", 2))))) {
            assertEquals(2, out.getNumberOfSheets());
            assertEquals("keep T", out.getSheet("Notes").getRow(0).getCell(0).getStringCellValue());
            assertEquals(2, out.getSheet("Data").getPhysicalNumberOfRows());
        }
    }

    private static Workbook render(Workbook template, Map<String, ?> data) throws Exception {
        ByteArrayOutputStream bytes = new ByteArrayOutputStream();
        try (template) {
            template.write(bytes);
        }
        byte[] rendered = ExcelTemplateEngine.render(new ByteArrayInputStream(bytes.toByteArray()), data);
        return WorkbookFactory.create(new ByteArrayInputStream(rendered));
    }

    private static Row row(Sheet sheet, int index, String... values) {
        Row row = sheet.createRow(index);
        for (int i = 0; i < values.length; i++) {
            row.createCell(i).setCellValue(values[i]);
        }
        return row;
    }

    private static void comment(Sheet sheet, int row, int column, String text) {
        CreationHelper helper = sheet.getWorkbook().getCreationHelper();
        Drawing<?> drawing = sheet.createDrawingPatriarch();
        ClientAnchor anchor = helper.createClientAnchor();
        anchor.setRow1(row);
        anchor.setCol1(column);
        anchor.setRow2(row + 2);
        anchor.setCol2(column + 2);
        Comment comment = drawing.createCellComment(anchor);
        comment.setString(helper.createRichTextString(text));
        sheet.getRow(row).getCell(column).setCellComment(comment);
    }
}
