package com.tx.template.excel;

import com.tx.template.All7;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import java.nio.file.Path;
import java.util.List;
import java.util.Map;

import static com.tx.template.All7.shown;
import static org.junit.jupiter.api.Assertions.assertEquals;

/** The QuickSolver All7 YTD report, filled from its template file as the report engine fills it. */
class ExcelTemplateEngineTest {

    private static final List<String> NO_SURCHARGES = List.of("", "No surcharges for YTD through 10/2026", "", "", "");

    @TempDir
    Path tempDir;

    @Test
    void fillsTheHeadingsAndBothListsWithTheTemplatesFormats() throws Exception {
        Path output = tempDir.resolve("quicksolver_all7_ytd_202610.xlsx");
        ExcelTemplateEngine.render(All7.templatePath(), output, All7.data());

        try (Workbook workbook = WorkbookFactory.create(output.toFile())) {
            Sheet sheet = workbook.getSheet(All7.SHEET);
            assertEquals(List.of("QuickSolver-All7"), shown(sheet, 0, 1));
            assertEquals(List.of("Premium and Surcharge YTD Report"), shown(sheet, 1, 1));
            assertEquals(List.of("Run Date: 2026-11-01 02:03:04"), shown(sheet, 2, 1));
            assertEquals(List.of("YTD Through: 10/2026"), shown(sheet, 3, 1));
            assertEquals(List.of(All7.HEADINGS), shown(sheet, 5, 5));
            assertEquals(List.of("01", "DWP", "$150,000.50", "2.36", ""), shown(sheet, 6, 5));
            assertEquals(List.of("02", "DWP", "$80,000.00", "2.38", ""), shown(sheet, 7, 5));
            assertEquals(List.of("01", "SURCHARGE", "$1,011.00", "", "Late filing surcharge"), shown(sheet, 8, 5));
            assertEquals(List.of("02", "SURCHARGE", "$595.50", "", "Audit surcharge"), shown(sheet, 9, 5));
            assertEquals(9, sheet.getLastRowNum(), "no marker rows and no message");
            assertEquals(150000.5, sheet.getRow(6).getCell(2).getNumericCellValue(), "a number, not text");
        }
    }

    @Test
    void withoutSurchargesTheMessageTakesTheirPlace() throws Exception {
        Map<String, Object> data = All7.data();
        data.put("surcharge", List.of());
        try (Workbook workbook = All7.render(All7.workbook(), data)) {
            Sheet sheet = workbook.getSheetAt(0);
            assertEquals(List.of("02", "DWP", "$80,000.00", "2.38", ""), shown(sheet, 7, 5));
            assertEquals(NO_SURCHARGES, shown(sheet, 8, 5));
            assertEquals(8, sheet.getLastRowNum());
        }
    }

    @Test
    void withoutAnyRowsTheHeadingsAndTheMessageRemain() throws Exception {
        Map<String, Object> data = All7.data();
        data.put("dwp", List.of());
        data.put("surcharge", List.of());
        try (Workbook workbook = All7.render(All7.workbook(), data)) {
            Sheet sheet = workbook.getSheetAt(0);
            assertEquals(List.of(All7.HEADINGS), shown(sheet, 5, 5));
            assertEquals(NO_SURCHARGES, shown(sheet, 6, 5));
            assertEquals(6, sheet.getLastRowNum());
        }
    }
}
