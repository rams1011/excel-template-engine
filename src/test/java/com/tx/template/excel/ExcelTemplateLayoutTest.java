package com.tx.template.excel;

import com.tx.template.All7;
import org.apache.poi.ss.usermodel.ClientAnchor;
import org.apache.poi.ss.usermodel.Comment;
import org.apache.poi.ss.usermodel.ConditionalFormattingRule;
import org.apache.poi.ss.usermodel.CreationHelper;
import org.apache.poi.ss.usermodel.Drawing;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.SheetConditionalFormatting;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellAddress;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

import java.util.List;
import java.util.Map;
import java.util.TreeSet;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertTrue;

/** Sheet features that move with the rows when lists and blocks are laid out. */
class ExcelTemplateLayoutTest {

    @Test
    void commentsFollowTheirRowsAndMarkerCommentsAreRemoved() throws Exception {
        XSSFWorkbook template = All7.workbook();
        Sheet sheet = template.getSheetAt(0);
        comment(sheet, "A7", "on the marker");
        comment(sheet, "A8", "on the company code");
        comment(sheet, "B14", "on the message");

        try (Workbook out = All7.render(template, threeCompaniesWithoutSurcharges())) {
            Map<CellAddress, ? extends Comment> comments = out.getSheetAt(0).getCellComments();
            assertEquals(new TreeSet<>(List.of(new CellAddress("A7"), new CellAddress("B10"))), new TreeSet<>(comments.keySet()));
            assertEquals("on the company code", comments.get(new CellAddress("A7")).getString().getString());
            assertEquals("on the message", comments.get(new CellAddress("B10")).getString().getString());
        }
    }

    @Test
    void conditionalFormattingCoversEveryCopyAndMovesWithRowsBelow() throws Exception {
        XSSFWorkbook template = All7.workbook();
        SheetConditionalFormatting formatting = template.getSheetAt(0).getSheetConditionalFormatting();
        ConditionalFormattingRule rule = formatting.createConditionalFormattingRule("TRUE");
        formatting.addConditionalFormatting(new CellRangeAddress[] {CellRangeAddress.valueOf("C8")}, rule);
        formatting.addConditionalFormatting(new CellRangeAddress[] {CellRangeAddress.valueOf("B14")}, rule);

        try (Workbook out = All7.render(template, threeCompaniesWithoutSurcharges())) {
            SheetConditionalFormatting result = out.getSheetAt(0).getSheetConditionalFormatting();
            TreeSet<String> ranges = new TreeSet<>();
            for (int i = 0; i < result.getNumConditionalFormattings(); i++) {
                for (CellRangeAddress range : result.getConditionalFormattingAt(i).getFormattingRanges()) {
                    ranges.add(range.formatAsString());
                }
            }
            assertEquals(new TreeSet<>(List.of("C7:C9", "B10")), ranges);
        }
    }

    @Test
    void rowHeightAndHiddenRowsAreKept() throws Exception {
        XSSFWorkbook template = All7.workbook("A16", "End of report");
        Sheet sheet = template.getSheetAt(0);
        sheet.getRow(7).setHeightInPoints(30);
        sheet.getRow(13).setZeroHeight(true);
        sheet.getRow(15).setHeightInPoints(40);
        Map<String, Object> data = All7.data();
        data.put("surcharge", List.of());

        try (Workbook out = All7.render(template, data)) {
            Sheet result = out.getSheetAt(0);
            assertEquals(30f, result.getRow(7).getHeightInPoints(), "the second company");
            assertTrue(result.getRow(8).getZeroHeight(), "the message");
            assertEquals("End of report", result.getRow(9).getCell(0).getStringCellValue());
            assertEquals(40f, result.getRow(9).getHeightInPoints());
        }
    }

    @Test
    void placeholderTextInsideDataIsNotExpanded() throws Exception {
        Map<String, Object> data = All7.data();
        data.put("YTD_THROUGH", "{{RUN_TIMESTAMP}}");
        data.put("dwp", List.of(All7.dwp("{{RUN_TIMESTAMP}}", "1", "2.36")));

        try (Workbook out = All7.render(All7.workbook(), data)) {
            Sheet result = out.getSheetAt(0);
            assertEquals("YTD Through: {{RUN_TIMESTAMP}}", result.getRow(3).getCell(0).getStringCellValue());
            assertEquals("{{RUN_TIMESTAMP}}", result.getRow(6).getCell(0).getStringCellValue());
        }
    }

    @Test
    void scratchSheetIsRemovedAndOtherSheetsAreUntouched() throws Exception {
        XSSFWorkbook template = All7.workbook();
        template.createSheet("Notes").createRow(0).createCell(0).setCellValue("keep {{YTD_THROUGH}}");

        try (Workbook out = All7.render(template, All7.data())) {
            assertEquals(2, out.getNumberOfSheets());
            assertEquals("keep 10/2026", out.getSheet("Notes").getRow(0).getCell(0).getStringCellValue());
            assertEquals(9, out.getSheet(All7.SHEET).getLastRowNum());
        }
    }

    private static Map<String, Object> threeCompaniesWithoutSurcharges() {
        Map<String, Object> data = All7.data();
        List<Map<String, Object>> dwp = All7.dwp();
        dwp.add(All7.dwp("03", "1", "2.40"));
        data.put("dwp", dwp);
        data.put("surcharge", List.of());
        return data;
    }

    private static void comment(Sheet sheet, String address, String text) {
        CellAddress cell = new CellAddress(address);
        CreationHelper helper = sheet.getWorkbook().getCreationHelper();
        Drawing<?> drawing = sheet.createDrawingPatriarch();
        ClientAnchor anchor = helper.createClientAnchor();
        anchor.setRow1(cell.getRow());
        anchor.setCol1(cell.getColumn());
        anchor.setRow2(cell.getRow() + 2);
        anchor.setCol2(cell.getColumn() + 2);
        Comment comment = drawing.createCellComment(anchor);
        comment.setString(helper.createRichTextString(text));
        sheet.getRow(cell.getRow()).getCell(cell.getColumn()).setCellComment(comment);
    }
}
