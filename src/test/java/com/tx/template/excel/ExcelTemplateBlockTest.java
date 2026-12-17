package com.tx.template.excel;

import com.tx.template.All7;
import com.tx.template.excel.block.TemplateMarker;
import com.tx.template.exception.TemplateException;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import java.nio.file.Path;
import java.util.List;
import java.util.Map;

import static com.tx.template.All7.listColumn;
import static com.tx.template.All7.shown;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

/** {@code {{#each}}}, {@code {{#if}}} and {@code {{#unless}}} blocks: their rows repeat or go, and the markers go. */
class ExcelTemplateBlockTest {

    @TempDir
    Path tempDir;

    @Test
    void theTemplateFileLeavesNoMarkers() throws Exception {
        Path output = tempDir.resolve("quicksolver_all7_ytd_202610.xlsx");
        ExcelTemplateEngine.render(All7.templatePath(), output, All7.data());
        try (Workbook workbook = WorkbookFactory.create(output.toFile())) {
            assertEquals(List.of("01", "02", "01", "02"), listColumn(workbook.getSheetAt(0), 0));
            assertNoMarkers(workbook.getSheetAt(0));
        }
    }

    @Test
    void expandsMultiRowEachAndNestedIfThenRemovesMarkers() throws Exception {
        Map<String, Object> data = All7.data();
        data.put("dwp", List.of(All7.dwp("01", "150000.50", "2.36"), All7.dwp("02", "80000.00", null)));

        try (Workbook workbook = All7.render(All7.listRows(
                new String[] {"{{#each dwp}}"},
                new String[] {"{{COMPANY_CD}}", "{{WRITTEN_PREMIUM}}"},
                new String[] {"{{#if DIA_RATE}}"},
                new String[] {"DIA rate: {{DIA_RATE}}"},
                new String[] {"{{/if}}"},
                new String[] {"{{/each}}"},
                new String[] {"Total", "{{totals.WRITTEN_PREMIUM}}"}), data)) {
            Sheet sheet = workbook.getSheetAt(0);
            assertEquals(List.of("01", "150000.5"), shown(sheet, 6, 2));
            assertEquals(List.of("DIA rate: 2.36"), shown(sheet, 7, 1));
            assertEquals(List.of("02", "80000"), shown(sheet, 8, 2));
            assertEquals(List.of("Total", "230000.5"), shown(sheet, 9, 2));
            assertEquals(9, sheet.getLastRowNum());
            assertNoMarkers(sheet);
        }
    }

    @Test
    void falseIfRemovesTheBlockAndShiftsFollowingRowsUp() throws Exception {
        Map<String, Object> data = All7.data();
        data.put("surcharge", List.of());
        data.put("SNAPSHOT", false);

        try (Workbook workbook = All7.render(All7.workbook("A13", "{{#if SNAPSHOT}}", "A15", "{{/if}}",
                "A16", "End of report"), data)) {
            Sheet sheet = workbook.getSheetAt(0);
            assertEquals(List.of("01", "02", "End of report"), listColumn(sheet, 0));
            assertNoMarkers(sheet);
        }
    }

    @Test
    void emptyEachDropsTheWholeBlock() throws Exception {
        Map<String, Object> data = All7.data();
        data.put("dwp", List.of());

        try (Workbook workbook = All7.render(All7.workbook("A16", "End of report"), data)) {
            Sheet sheet = workbook.getSheetAt(0);
            assertEquals(List.of("Company Code"), shown(sheet, 5, 1));
            assertEquals(List.of("01", "02", "End of report"), listColumn(sheet, 0));
            assertEquals(List.of("SURCHARGE", "SURCHARGE", ""), listColumn(sheet, 1));
            assertNoMarkers(sheet);
        }
    }

    @Test
    void unbalancedCloserFailsWithCellLocation() {
        TemplateException error = assertThrows(TemplateException.class, () ->
                All7.render(All7.workbook("A5", "{{/if}}"), All7.data()));
        assertTrue(error.getMessage().contains("{{/if}}"), error.getMessage());
        assertTrue(error.getMessage().contains("A5"), error.getMessage());
    }

    private static void assertNoMarkers(Sheet sheet) {
        for (Row row : sheet) {
            for (Cell cell : row) {
                String text = ExcelTemplateEngine.cellText(cell);
                if (text != null) {
                    assertNull(TemplateMarker.parse(text, row.getRowNum(), cell.getColumnIndex()), "leftover marker " + text);
                }
            }
        }
    }
}
