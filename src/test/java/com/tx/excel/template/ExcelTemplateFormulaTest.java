package com.tx.excel.template;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.FormulaEvaluator;
import org.apache.poi.ss.usermodel.Name;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.util.List;
import java.util.Map;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertTrue;

/** Formulas in expanded rows and the totals that cover them. Row comments use Excel's 1-based numbers. */
class ExcelTemplateFormulaTest {

    @Test
    void simpleTableShiftsRowFormulasAndGrowsTotal() throws Exception {
        Workbook template = new XSSFWorkbook();
        Sheet sheet = template.createSheet("Orders");
        row(sheet, 0, "Qty", "Price", "Line", "Running");
        Row prototype = row(sheet, 1, "{{items.qty}}", "{{items.price}}");
        prototype.createCell(2).setCellFormula("A2*B2");
        prototype.createCell(3).setCellFormula("SUM($C$2:C2)");
        row(sheet, 2, "Total").createCell(2).setCellFormula("SUM(C2:C2)");

        try (Workbook out = render(template, Map.of("items", List.of(
                Map.of("qty", 1, "price", 10),
                Map.of("qty", 2, "price", 20),
                Map.of("qty", 3, "price", 30))))) {
            Sheet result = out.getSheetAt(0);
            assertEquals("A2*B2", formula(result, 1, 2));
            assertEquals("A3*B3", formula(result, 2, 2));
            assertEquals("A4*B4", formula(result, 3, 2));
            // Running total keeps its anchored start and is not stretched like a total.
            assertEquals("SUM($C$2:C2)", formula(result, 1, 3));
            assertEquals("SUM($C$2:C4)", formula(result, 3, 3));
            assertEquals("SUM(C2:C4)", formula(result, 4, 2));

            FormulaEvaluator evaluator = out.getCreationHelper().createFormulaEvaluator();
            assertEquals(140.0, value(evaluator, result, 4, 2));
            assertEquals(50.0, value(evaluator, result, 2, 3));
        }
    }

    @Test
    void eachBlockGrowsTotalAfterMarkerRowsAreRemoved() throws Exception {
        Workbook template = new XSSFWorkbook();
        Sheet sheet = template.createSheet("Orders");
        row(sheet, 0, "Name", "Amount", "Double");
        row(sheet, 1, "{{#each items}}");
        row(sheet, 2, "{{name}}", "{{amount}}").createCell(2).setCellFormula("B3*2");
        row(sheet, 3, "{{/each}}");
        Row total = row(sheet, 4, "Total");
        total.createCell(1).setCellFormula("SUM(B3:B3)");
        total.createCell(2).setCellFormula("SUM(C3:C3)");

        try (Workbook out = render(template, Map.of("items", List.of(
                Map.of("name", "Ada", "amount", 700),
                Map.of("name", "Bob", "amount", 550),
                Map.of("name", "Cy", "amount", 50))))) {
            Sheet result = out.getSheetAt(0);
            assertEquals("B2*2", formula(result, 1, 2));
            assertEquals("B4*2", formula(result, 3, 2));
            assertEquals("SUM(B2:B4)", formula(result, 4, 1));

            FormulaEvaluator evaluator = out.getCreationHelper().createFormulaEvaluator();
            assertEquals(1300.0, value(evaluator, result, 4, 1));
            assertEquals(2600.0, value(evaluator, result, 4, 2));
        }
    }

    @Test
    void nestedEachSubtotalCoversOnlyItsOwnLines() throws Exception {
        Workbook template = new XSSFWorkbook();
        Sheet sheet = template.createSheet("Orders");
        row(sheet, 0, "{{#each orders}}");
        row(sheet, 1, "{{id}}");
        row(sheet, 2, "{{#each lines}}");
        row(sheet, 3, "{{sku}}", "{{amt}}");
        row(sheet, 4, "{{/each}}");
        row(sheet, 5, "Subtotal").createCell(1).setCellFormula("SUM(B4:B4)");
        row(sheet, 6, "{{/each}}");

        try (Workbook out = render(template, Map.of("orders", List.of(
                Map.of("id", "A", "lines", List.of(Map.of("sku", "a1", "amt", 1), Map.of("sku", "a2", "amt", 2))),
                Map.of("id", "B", "lines", List.of(
                        Map.of("sku", "b1", "amt", 10), Map.of("sku", "b2", "amt", 20), Map.of("sku", "b3", "amt", 30))))))) {
            Sheet result = out.getSheetAt(0);
            FormulaEvaluator evaluator = out.getCreationHelper().createFormulaEvaluator();
            assertEquals("Subtotal", text(result, 3, 0));
            assertEquals("SUM(B2:B3)", formula(result, 3, 1));
            assertEquals(3.0, value(evaluator, result, 3, 1));
            assertEquals("B", text(result, 4, 0));
            assertEquals("Subtotal", text(result, 8, 0));
            assertEquals("SUM(B6:B8)", formula(result, 8, 1));
            assertEquals(60.0, value(evaluator, result, 8, 1));
        }
    }

    @Test
    void growsReferencesFromOtherSheetsAndNamedRanges() throws Exception {
        Workbook template = new XSSFWorkbook();
        Sheet data = template.createSheet("Data");
        row(data, 0, "Amount");
        row(data, 1, "{{items.amount}}");
        Name amounts = template.createName();
        amounts.setNameName("Amounts");
        amounts.setRefersToFormula("Data!$A$2:$A$2");
        Sheet summary = template.createSheet("Summary");
        row(summary, 0, "Total").createCell(1).setCellFormula("SUM(Data!A2:A2)");
        row(summary, 1, "Named").createCell(1).setCellFormula("SUM(Amounts)");
        // Same row numbers on another sheet must not be touched.
        row(summary, 2, "Local").createCell(1).setCellFormula("SUM(A2:A2)");

        try (Workbook out = render(template, Map.of("items", List.of(
                Map.of("amount", 5), Map.of("amount", 6), Map.of("amount", 7))))) {
            Sheet result = out.getSheet("Summary");
            assertEquals("SUM(Data!A2:A4)", formula(result, 0, 1));
            assertEquals("Data!$A$2:$A$4", out.getName("Amounts").getRefersToFormula());
            assertEquals("SUM(A2:A2)", formula(result, 2, 1));

            FormulaEvaluator evaluator = out.getCreationHelper().createFormulaEvaluator();
            assertEquals(18.0, value(evaluator, result, 0, 1));
            assertEquals(18.0, value(evaluator, result, 1, 1));
        }
    }

    @Test
    void emptyEachTurnsReferencesToRemovedRowsIntoZero() throws Exception {
        Workbook template = new XSSFWorkbook();
        Sheet sheet = template.createSheet("Orders");
        row(sheet, 0, "{{#each items}}");
        row(sheet, 1, "{{amount}}");
        row(sheet, 2, "{{/each}}");
        Row total = row(sheet, 3, "Total");
        total.createCell(1).setCellFormula("SUM(A2:A2)");
        total.createCell(2).setCellFormula("A2*2");
        row(sheet, 4, "Unrelated", "99");

        try (Workbook out = render(template, Map.of("items", List.of()))) {
            Sheet result = out.getSheetAt(0);
            assertEquals("Total", text(result, 0, 0));
            // Before the fix these still said A2, which is now the "Unrelated" row.
            assertEquals("SUM(0)", formula(result, 0, 1));
            assertEquals("0*2", formula(result, 0, 2));
            FormulaEvaluator evaluator = out.getCreationHelper().createFormulaEvaluator();
            assertEquals(0.0, value(evaluator, result, 0, 1));
        }
    }

    @Test
    void falseIfTrimsRangesThatOverlapTheRemovedRows() throws Exception {
        Workbook template = new XSSFWorkbook();
        Sheet sheet = template.createSheet("S");
        row(sheet, 0, "1");
        row(sheet, 1, "{{#if show}}");
        row(sheet, 2, "100");
        row(sheet, 3, "{{/if}}");
        row(sheet, 4, "2");
        Row total = row(sheet, 5, "Total");
        total.createCell(1).setCellFormula("SUM(A1:A5)");
        total.createCell(2).setCellFormula("SUM(A3:A5)");
        total.createCell(3).setCellFormula("SUM(A1:A3)");
        sheet.getRow(0).getCell(0).setCellValue(1);
        sheet.getRow(2).getCell(0).setCellValue(100);
        sheet.getRow(4).getCell(0).setCellValue(2);

        try (Workbook out = render(template, Map.of("show", false))) {
            Sheet result = out.getSheetAt(0);
            assertEquals("SUM(A1:A2)", formula(result, 2, 1));
            assertEquals("SUM(A2:A2)", formula(result, 2, 2));
            assertEquals("SUM(A1:A1)", formula(result, 2, 3));
            FormulaEvaluator evaluator = out.getCreationHelper().createFormulaEvaluator();
            assertEquals(3.0, value(evaluator, result, 2, 1));
        }
    }

    @Test
    void totalWhoseRangeIncludesMarkerRowsStillCoversEveryItem() throws Exception {
        Workbook template = new XSSFWorkbook();
        Sheet sheet = template.createSheet("S");
        row(sheet, 0, "{{#each items}}");
        row(sheet, 1, "{{amount}}");
        row(sheet, 2, "{{/each}}");
        row(sheet, 3, "Total").createCell(1).setCellFormula("SUM(A1:A3)");

        try (Workbook out = render(template, Map.of("items", List.of(
                Map.of("amount", 4), Map.of("amount", 5), Map.of("amount", 6))))) {
            Sheet result = out.getSheetAt(0);
            assertEquals("SUM(A1:A3)", formula(result, 3, 1));
            FormulaEvaluator evaluator = out.getCreationHelper().createFormulaEvaluator();
            assertEquals(15.0, value(evaluator, result, 3, 1));
        }
    }

    @Test
    void eachRunningTotalStaysAnchoredToFirstItem() throws Exception {
        Workbook template = new XSSFWorkbook();
        Sheet sheet = template.createSheet("S");
        row(sheet, 0, "{{#each items}}");
        row(sheet, 1, "{{amount}}").createCell(1).setCellFormula("SUM($A$2:A2)");
        row(sheet, 2, "{{/each}}");

        try (Workbook out = render(template, Map.of("items", List.of(
                Map.of("amount", 4), Map.of("amount", 5), Map.of("amount", 6))))) {
            Sheet result = out.getSheetAt(0);
            assertEquals("SUM($A$1:A1)", formula(result, 0, 1));
            assertEquals("SUM($A$1:A3)", formula(result, 2, 1));
            FormulaEvaluator evaluator = out.getCreationHelper().createFormulaEvaluator();
            assertEquals(9.0, value(evaluator, result, 1, 1));
            assertEquals(15.0, value(evaluator, result, 2, 1));
        }
    }

    @Test
    void mergedCellsRepeatForEveryItem() throws Exception {
        Workbook template = new XSSFWorkbook();
        Sheet sheet = template.createSheet("S");
        row(sheet, 0, "{{#each items}}");
        row(sheet, 1, "{{name}}", "", "{{note}}");
        row(sheet, 2, "detail");
        row(sheet, 3, "{{/each}}");
        sheet.addMergedRegion(new org.apache.poi.ss.util.CellRangeAddress(1, 1, 0, 1));
        sheet.addMergedRegion(new org.apache.poi.ss.util.CellRangeAddress(1, 2, 2, 2));

        try (Workbook out = render(template, Map.of("items", List.of(
                Map.of("name", "a", "note", "x"), Map.of("name", "b", "note", "y"))))) {
            Sheet result = out.getSheetAt(0);
            List<String> merges = new java.util.ArrayList<>();
            for (int i = 0; i < result.getNumMergedRegions(); i++) {
                merges.add(result.getMergedRegion(i).formatAsString());
            }
            merges.sort(null);
            assertEquals(List.of("A1:B1", "A3:B3", "C1:C2", "C3:C4"), merges);
            assertEquals("b", text(result, 2, 0));
        }
    }

    @Test
    void siblingBlocksKeepTotalsAndGrandTotalRight() throws Exception {
        Workbook template = new XSSFWorkbook();
        Sheet sheet = template.createSheet("S");
        row(sheet, 0, "{{#each first}}");
        row(sheet, 1, "{{v}}");
        row(sheet, 2, "{{/each}}");
        row(sheet, 3, "T1").createCell(1).setCellFormula("SUM(A2:A2)");
        row(sheet, 4, "{{#each second}}");
        row(sheet, 5, "{{v}}");
        row(sheet, 6, "{{/each}}");
        row(sheet, 7, "T2").createCell(1).setCellFormula("SUM(A6:A6)");
        row(sheet, 8, "Grand").createCell(1).setCellFormula("B4+B8");

        try (Workbook out = render(template, Map.of(
                "first", List.of(Map.of("v", 1), Map.of("v", 2)),
                "second", List.of(Map.of("v", 10), Map.of("v", 20), Map.of("v", 30))))) {
            Sheet result = out.getSheetAt(0);
            assertEquals("SUM(A1:A2)", formula(result, 2, 1));
            assertEquals("SUM(A4:A6)", formula(result, 6, 1));
            assertEquals("B3+B7", formula(result, 7, 1));
            FormulaEvaluator evaluator = out.getCreationHelper().createFormulaEvaluator();
            assertEquals(63.0, value(evaluator, result, 7, 1));
        }
    }

    @Test
    void singleItemLeavesFormulasUnchanged() throws Exception {
        Workbook template = new XSSFWorkbook();
        Sheet sheet = template.createSheet("Orders");
        row(sheet, 0, "{{items.amount}}");
        row(sheet, 1, "Total").createCell(1).setCellFormula("SUM(A1:A1)");

        try (Workbook out = render(template, Map.of("items", List.of(Map.of("amount", 9))))) {
            assertEquals("SUM(A1:A1)", formula(out.getSheetAt(0), 1, 1));
        }
    }

    @Test
    void outputAsksExcelToRecalculate() throws Exception {
        Workbook template = new XSSFWorkbook();
        row(template.createSheet("S"), 0, "{{a}}");
        try (Workbook out = render(template, Map.of("a", 1))) {
            assertTrue(out.getForceFormulaRecalculation());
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

    private static String formula(Sheet sheet, int row, int column) {
        return sheet.getRow(row).getCell(column).getCellFormula();
    }

    private static String text(Sheet sheet, int row, int column) {
        Cell cell = sheet.getRow(row).getCell(column);
        return cell.getStringCellValue();
    }

    private static double value(FormulaEvaluator evaluator, Sheet sheet, int row, int column) {
        return evaluator.evaluate(sheet.getRow(row).getCell(column)).getNumberValue();
    }
}
