package com.tx.template.excel;

import com.tx.template.All7;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

import java.math.BigDecimal;
import java.math.BigInteger;
import java.util.Arrays;
import java.util.List;
import java.util.Map;

import static com.tx.template.All7.listColumn;
import static com.tx.template.All7.row;
import static com.tx.template.All7.surcharge;
import static org.junit.jupiter.api.Assertions.assertEquals;

/** How placeholder paths find their data, and how numbers are written. */
class ExcelTemplateDataTest {

    @Test
    void listTableIsFoundWhateverTheKeyCase() throws Exception {
        try (Workbook out = All7.render(All7.listRows(
                new String[] {"{{Dwp.Company_Cd}}"},
                new String[] {"end"}), All7.data())) {
            assertEquals(List.of("01", "02", "end"), listColumn(out.getSheetAt(0), 0));
        }
    }

    @Test
    void itemFieldsWinInsideEachAndRootIsReachable() throws Exception {
        Map<String, Object> data = All7.data();
        data.put("COMPANY_CD", "ALL");
        data.put("SNAPSHOT", true);
        try (Workbook out = All7.render(All7.listRows(
                new String[] {"{{#each dwp}}"},
                new String[] {"{{COMPANY_CD}}", "{{@root.COMPANY_CD}}"},
                new String[] {"{{#if @root.SNAPSHOT}}"},
                new String[] {"snapshot"},
                new String[] {"{{/if}}"},
                new String[] {"{{/each}}"}), data)) {
            Sheet sheet = out.getSheetAt(0);
            assertEquals(List.of("01", "snapshot", "02", "snapshot"), listColumn(sheet, 0));
            assertEquals("ALL", sheet.getRow(6).getCell(1).getStringCellValue());
            assertEquals("ALL", sheet.getRow(8).getCell(1).getStringCellValue());
        }
    }

    /** Each company with its own surcharges. */
    @Test
    void fullPathWorksInsideDottedEachAndOuterFieldsStayVisible() throws Exception {
        Map<String, Object> data = All7.data();
        data.put("dwp", List.of(
                row("COMPANY_CD", "01", "surcharge", List.of(surcharge("01", "1011.00", "Late filing surcharge"),
                        surcharge("01", "9", "Too late"))),
                row("COMPANY_CD", "02", "surcharge", List.of(surcharge("02", "595.50", "Audit surcharge")))));
        try (Workbook out = All7.render(All7.listRows(
                new String[] {"{{#each dwp}}"},
                new String[] {"{{#each dwp.surcharge}}"},
                new String[] {"{{dwp.surcharge.SURCHARGE_TEXT}}", "{{SURCHARGE_TEXT}}", "{{COMPANY_CD}}"},
                new String[] {"{{/each}}"},
                new String[] {"{{/each}}"}), data)) {
            Sheet sheet = out.getSheetAt(0);
            assertEquals(List.of("Late filing surcharge", "Too late", "Audit surcharge"), listColumn(sheet, 0));
            assertEquals("Too late", sheet.getRow(7).getCell(1).getStringCellValue());
            assertEquals("02", sheet.getRow(8).getCell(2).getStringCellValue());
        }
    }

    @Test
    void listNestedInAMapRepeatsAsATable() throws Exception {
        Map<String, Object> data = All7.data();
        data.put("totals", row("COMPANIES", 2L, "dwp", All7.dwp()));
        try (Workbook out = All7.render(All7.listRows(
                new String[] {"{{totals.COMPANIES}}"},
                new String[] {"{{totals.dwp.COMPANY_CD}}"},
                new String[] {"end"}), data)) {
            assertEquals(List.of("2", "01", "02", "end"), listColumn(out.getSheetAt(0), 0));
        }
    }

    @Test
    void eachOverPlainValuesUsesTheListPathForTheItem() throws Exception {
        Map<String, Object> data = All7.data();
        data.put("COMPANIES", Arrays.asList("01", null, "02"));
        try (Workbook out = All7.render(All7.listRows(
                new String[] {"{{#each COMPANIES}}"},
                new String[] {"{{COMPANIES}}"},
                new String[] {"{{/each}}"}), data)) {
            Sheet sheet = out.getSheetAt(0);
            assertEquals("01", sheet.getRow(6).getCell(0).getStringCellValue());
            assertEquals(CellType.BLANK, sheet.getRow(7).getCell(0).getCellType());
            assertEquals("02", sheet.getRow(8).getCell(0).getStringCellValue());
        }
    }

    @Test
    void numbersExcelWouldRoundAreKeptExactAsText() throws Exception {
        XSSFWorkbook template = All7.listRows(new String[] {"{{WRITTEN_PREMIUM}}", "{{DIA_RATE}}", "{{SURCHARGE_AMT}}",
                "{{STANDARD_PREMIUM}}", "{{totals.WRITTEN_PREMIUM}}", "{{COMPANY_CD}}", "Total: {{totals.COMPANIES}}"});
        CellStyle number = template.createCellStyle();
        number.setDataFormat(template.getCreationHelper().createDataFormat().getFormat("#,##0"));
        template.getSheetAt(0).getRow(6).getCell(5).setCellStyle(number);
        Map<String, Object> data = All7.data();
        data.putAll(Map.of(
                "WRITTEN_PREMIUM", 1234567890123456789L,
                "DIA_RATE", 999_999_999_999_999L,
                "SURCHARGE_AMT", new BigDecimal("12345678901234567.89"),
                "STANDARD_PREMIUM", new BigDecimal("1234.5678"),
                "COMPANY_CD", "12345678901234567",
                "totals", row("WRITTEN_PREMIUM", new BigInteger("98765432109876543210"), "COMPANIES", new BigDecimal("1E+3"))));

        try (Workbook out = All7.render(template, data)) {
            Row result = out.getSheetAt(0).getRow(6);
            assertText("1234567890123456789", result.getCell(0));
            assertEquals(999_999_999_999_999.0, result.getCell(1).getNumericCellValue());
            assertText("12345678901234567.89", result.getCell(2));
            assertEquals(1234.5678, result.getCell(3).getNumericCellValue());
            assertText("98765432109876543210", result.getCell(4));
            assertText("12345678901234567", result.getCell(5));
            assertText("Total: 1000", result.getCell(6));
        }
    }

    private static void assertText(String expected, Cell cell) {
        assertEquals(CellType.STRING, cell.getCellType());
        assertEquals(expected, cell.getStringCellValue());
    }
}
