package com.tx.template.excel;

import com.tx.template.All7;
import org.apache.poi.ss.usermodel.FormulaEvaluator;
import org.apache.poi.ss.usermodel.Name;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

import java.util.ArrayList;
import java.util.List;
import java.util.Map;

import static com.tx.template.All7.dwp;
import static com.tx.template.All7.row;
import static com.tx.template.All7.surcharge;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertTrue;

/**
 * Formulas in expanded rows and the totals that cover them. The lists start in row 7, under the template's six
 * heading rows; formulas use Excel's 1-based row numbers.
 */
class ExcelTemplateFormulaTest {

    @Test
    void simpleTableShiftsRowFormulasAndGrowsTotal() throws Exception {
        XSSFWorkbook template = All7.listRows(
                new String[] {"{{dwp.COMPANY_CD}}", "{{dwp.WRITTEN_PREMIUM}}", "{{dwp.DIA_RATE}}", "=B7*C7", "=SUM($D$7:D7)"},
                new String[] {"Total", "", "", "=SUM(D7:D7)"});

        try (Workbook out = All7.render(template, data(dwp("01", "10", "1"), dwp("02", "20", "2"), dwp("03", "30", "3")))) {
            Sheet result = out.getSheetAt(0);
            assertEquals("B7*C7", formula(result, 6, 3));
            assertEquals("B8*C8", formula(result, 7, 3));
            assertEquals("B9*C9", formula(result, 8, 3));
            // Running total keeps its anchored start and is not stretched like a total.
            assertEquals("SUM($D$7:D7)", formula(result, 6, 4));
            assertEquals("SUM($D$7:D9)", formula(result, 8, 4));
            assertEquals("SUM(D7:D9)", formula(result, 9, 3));

            FormulaEvaluator evaluator = out.getCreationHelper().createFormulaEvaluator();
            assertEquals(140.0, value(evaluator, result, 9, 3));
            assertEquals(50.0, value(evaluator, result, 7, 4));
        }
    }

    @Test
    void eachBlockGrowsTotalAfterMarkerRowsAreRemoved() throws Exception {
        XSSFWorkbook template = All7.listRows(
                new String[] {"{{#each dwp}}"},
                new String[] {"{{COMPANY_CD}}", "{{WRITTEN_PREMIUM}}", "=B8*2"},
                new String[] {"{{/each}}"},
                new String[] {"Total", "=SUM(B8:B8)", "=SUM(C8:C8)"});

        try (Workbook out = All7.render(template, data(dwp("01", "700", "2.36"), dwp("02", "550", "2.38"),
                dwp("03", "50", "2.40")))) {
            Sheet result = out.getSheetAt(0);
            assertEquals("B7*2", formula(result, 6, 2));
            assertEquals("B9*2", formula(result, 8, 2));
            assertEquals("SUM(B7:B9)", formula(result, 9, 1));

            FormulaEvaluator evaluator = out.getCreationHelper().createFormulaEvaluator();
            assertEquals(1300.0, value(evaluator, result, 9, 1));
            assertEquals(2600.0, value(evaluator, result, 9, 2));
        }
    }

    /** Each company with its own surcharges and a subtotal of them. */
    @Test
    void nestedEachSubtotalCoversOnlyItsOwnLines() throws Exception {
        XSSFWorkbook template = All7.listRows(
                new String[] {"{{#each dwp}}"},
                new String[] {"{{COMPANY_CD}}"},
                new String[] {"{{#each surcharge}}"},
                new String[] {"{{SURCHARGE_TEXT}}", "{{SURCHARGE_AMT}}"},
                new String[] {"{{/each}}"},
                new String[] {"Subtotal", "=SUM(B10:B10)"},
                new String[] {"{{/each}}"});

        try (Workbook out = All7.render(template, Map.of("dwp", List.of(
                row("COMPANY_CD", "01", "surcharge", List.of(surcharge("01", "1", "Late filing surcharge"),
                        surcharge("01", "2", "Too late"))),
                row("COMPANY_CD", "02", "surcharge", List.of(surcharge("02", "10", "Audit surcharge"),
                        surcharge("02", "20", "Late filing surcharge"), surcharge("02", "30", "Too late"))))))) {
            Sheet result = out.getSheetAt(0);
            FormulaEvaluator evaluator = out.getCreationHelper().createFormulaEvaluator();
            assertEquals("Subtotal", text(result, 9, 0));
            assertEquals("SUM(B8:B9)", formula(result, 9, 1));
            assertEquals(3.0, value(evaluator, result, 9, 1));
            assertEquals("02", text(result, 10, 0));
            assertEquals("Subtotal", text(result, 14, 0));
            assertEquals("SUM(B12:B14)", formula(result, 14, 1));
            assertEquals(60.0, value(evaluator, result, 14, 1));
        }
    }

    @Test
    void growsReferencesFromOtherSheetsAndNamedRanges() throws Exception {
        XSSFWorkbook template = All7.listRows(new String[] {"{{dwp.WRITTEN_PREMIUM}}"});
        Name premiums = template.createName();
        premiums.setNameName("WrittenPremium");
        premiums.setRefersToFormula(All7.SHEET + "!$A$7:$A$7");
        Sheet summary = template.createSheet("Summary");
        summaryRow(summary, 0, "Total", "SUM(" + All7.SHEET + "!A7:A7)");
        summaryRow(summary, 1, "Named", "SUM(WrittenPremium)");
        // Same row numbers on another sheet must not be touched.
        summaryRow(summary, 2, "Local", "SUM(A7:A7)");

        try (Workbook out = All7.render(template, data(dwp("01", "5", "2.36"), dwp("02", "6", "2.38"), dwp("03", "7", "2.40")))) {
            Sheet result = out.getSheet("Summary");
            assertEquals("SUM(" + All7.SHEET + "!A7:A9)", formula(result, 0, 1));
            assertEquals(All7.SHEET + "!$A$7:$A$9", out.getName("WrittenPremium").getRefersToFormula());
            assertEquals("SUM(A7:A7)", formula(result, 2, 1));

            FormulaEvaluator evaluator = out.getCreationHelper().createFormulaEvaluator();
            assertEquals(18.0, value(evaluator, result, 0, 1));
            assertEquals(18.0, value(evaluator, result, 1, 1));
        }
    }

    @Test
    void emptyEachTurnsReferencesToRemovedRowsIntoZero() throws Exception {
        XSSFWorkbook template = All7.listRows(
                new String[] {"{{#each dwp}}"},
                new String[] {"{{WRITTEN_PREMIUM}}"},
                new String[] {"{{/each}}"},
                new String[] {"Total", "=SUM(A8:A8)", "=A8*2"},
                new String[] {"Unrelated", "99"});

        try (Workbook out = All7.render(template, data())) {
            Sheet result = out.getSheetAt(0);
            assertEquals("Total", text(result, 6, 0));
            // Without the fix these would still say A8, which is now the "Unrelated" row.
            assertEquals("SUM(0)", formula(result, 6, 1));
            assertEquals("0*2", formula(result, 6, 2));
            FormulaEvaluator evaluator = out.getCreationHelper().createFormulaEvaluator();
            assertEquals(0.0, value(evaluator, result, 6, 1));
        }
    }

    /** Premiums of 1 and 2, with a premium of 100 only in a snapshot run. */
    @Test
    void falseIfTrimsRangesThatOverlapTheRemovedRows() throws Exception {
        XSSFWorkbook template = All7.listRows(
                new String[] {"1"},
                new String[] {"{{#if SNAPSHOT}}"},
                new String[] {"100"},
                new String[] {"{{/if}}"},
                new String[] {"2"},
                new String[] {"Total", "=SUM(A7:A11)", "=SUM(A9:A11)", "=SUM(A7:A9)"});
        Sheet sheet = template.getSheetAt(0);
        sheet.getRow(6).getCell(0).setCellValue(1);
        sheet.getRow(8).getCell(0).setCellValue(100);
        sheet.getRow(10).getCell(0).setCellValue(2);

        try (Workbook out = All7.render(template, Map.of("SNAPSHOT", false))) {
            Sheet result = out.getSheetAt(0);
            assertEquals("SUM(A7:A8)", formula(result, 8, 1));
            assertEquals("SUM(A8:A8)", formula(result, 8, 2));
            assertEquals("SUM(A7:A7)", formula(result, 8, 3));
            FormulaEvaluator evaluator = out.getCreationHelper().createFormulaEvaluator();
            assertEquals(3.0, value(evaluator, result, 8, 1));
        }
    }

    @Test
    void totalWhoseRangeIncludesMarkerRowsStillCoversEveryItem() throws Exception {
        XSSFWorkbook template = All7.listRows(
                new String[] {"{{#each dwp}}"},
                new String[] {"{{WRITTEN_PREMIUM}}"},
                new String[] {"{{/each}}"},
                new String[] {"Total", "=SUM(A7:A9)"});

        try (Workbook out = All7.render(template, data(dwp("01", "4", "2.36"), dwp("02", "5", "2.38"), dwp("03", "6", "2.40")))) {
            Sheet result = out.getSheetAt(0);
            assertEquals("SUM(A7:A9)", formula(result, 9, 1));
            FormulaEvaluator evaluator = out.getCreationHelper().createFormulaEvaluator();
            assertEquals(15.0, value(evaluator, result, 9, 1));
        }
    }

    @Test
    void eachRunningTotalStaysAnchoredToFirstItem() throws Exception {
        XSSFWorkbook template = All7.listRows(
                new String[] {"{{#each dwp}}"},
                new String[] {"{{WRITTEN_PREMIUM}}", "=SUM($A$8:A8)"},
                new String[] {"{{/each}}"});

        try (Workbook out = All7.render(template, data(dwp("01", "4", "2.36"), dwp("02", "5", "2.38"), dwp("03", "6", "2.40")))) {
            Sheet result = out.getSheetAt(0);
            assertEquals("SUM($A$7:A7)", formula(result, 6, 1));
            assertEquals("SUM($A$7:A9)", formula(result, 8, 1));
            FormulaEvaluator evaluator = out.getCreationHelper().createFormulaEvaluator();
            assertEquals(9.0, value(evaluator, result, 7, 1));
            assertEquals(15.0, value(evaluator, result, 8, 1));
        }
    }

    @Test
    void mergedCellsRepeatForEveryItem() throws Exception {
        XSSFWorkbook template = All7.listRows(
                new String[] {"{{#each dwp}}"},
                new String[] {"{{COMPANY_CD}}", "", "{{DIA_RATE}}"},
                new String[] {"DWP"},
                new String[] {"{{/each}}"});
        Sheet sheet = template.getSheetAt(0);
        sheet.addMergedRegion(new CellRangeAddress(7, 7, 0, 1));
        sheet.addMergedRegion(new CellRangeAddress(7, 8, 2, 2));

        try (Workbook out = All7.render(template, All7.data())) {
            Sheet result = out.getSheetAt(0);
            List<String> merges = new ArrayList<>();
            for (int i = 0; i < result.getNumMergedRegions(); i++) {
                merges.add(result.getMergedRegion(i).formatAsString());
            }
            merges.sort(null);
            assertEquals(List.of("A7:B7", "A9:B9", "C7:C8", "C9:C10"), merges);
            assertEquals("02", text(result, 8, 0));
        }
    }

    @Test
    void siblingBlocksKeepTotalsAndGrandTotalRight() throws Exception {
        XSSFWorkbook template = All7.listRows(
                new String[] {"{{#each dwp}}"},
                new String[] {"{{WRITTEN_PREMIUM}}"},
                new String[] {"{{/each}}"},
                new String[] {"DWP total", "=SUM(A8:A8)"},
                new String[] {"{{#each surcharge}}"},
                new String[] {"{{SURCHARGE_AMT}}"},
                new String[] {"{{/each}}"},
                new String[] {"Surcharge total", "=SUM(A12:A12)"},
                new String[] {"Grand total", "=B10+B14"});
        Map<String, Object> data = data(dwp("01", "1", "2.36"), dwp("02", "2", "2.38"));
        data.put("surcharge", List.of(surcharge("01", "10", "Late filing surcharge"), surcharge("02", "20", "Audit surcharge"),
                surcharge("02", "30", "Too late")));

        try (Workbook out = All7.render(template, data)) {
            Sheet result = out.getSheetAt(0);
            assertEquals("SUM(A7:A8)", formula(result, 8, 1));
            assertEquals("SUM(A10:A12)", formula(result, 12, 1));
            assertEquals("B9+B13", formula(result, 13, 1));
            FormulaEvaluator evaluator = out.getCreationHelper().createFormulaEvaluator();
            assertEquals(63.0, value(evaluator, result, 13, 1));
        }
    }

    @Test
    void singleItemLeavesFormulasUnchanged() throws Exception {
        XSSFWorkbook template = All7.listRows(
                new String[] {"{{dwp.WRITTEN_PREMIUM}}"},
                new String[] {"Total", "=SUM(A7:A7)"});

        try (Workbook out = All7.render(template, data(dwp("01", "9", "2.36")))) {
            assertEquals("SUM(A7:A7)", formula(out.getSheetAt(0), 7, 1));
        }
    }

    @Test
    void outputAsksExcelToRecalculate() throws Exception {
        try (Workbook out = All7.render(All7.workbook(), All7.data())) {
            assertTrue(out.getForceFormulaRecalculation());
        }
    }

    @SafeVarargs
    private static Map<String, Object> data(Map<String, Object>... dwp) {
        Map<String, Object> data = All7.data();
        data.put("dwp", List.of(dwp));
        return data;
    }

    private static void summaryRow(Sheet sheet, int index, String label, String formula) {
        Row row = sheet.createRow(index);
        row.createCell(0).setCellValue(label);
        row.createCell(1).setCellFormula(formula);
    }

    private static String formula(Sheet sheet, int row, int column) {
        return sheet.getRow(row).getCell(column).getCellFormula();
    }

    private static String text(Sheet sheet, int row, int column) {
        return sheet.getRow(row).getCell(column).getStringCellValue();
    }

    private static double value(FormulaEvaluator evaluator, Sheet sheet, int row, int column) {
        return evaluator.evaluate(sheet.getRow(row).getCell(column)).getNumberValue();
    }
}
