package com.tx.template.excel;

import com.tx.template.All7;
import com.tx.template.exception.MissingTemplateDataException;
import com.tx.template.exception.TemplateException;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

import java.math.BigDecimal;
import java.time.LocalDate;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;

import static com.tx.template.All7.shown;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

/** Data placed into formulas stays data; strict mode reports keys missing from the data. */
class ExcelTemplateStrictAndFormulaDataTest {

    private static final String ATTACK = "1)+HYPERLINK(\"http://evil\",\"x\")";
    private static final String QUOTED_ATTACK = "(\"1)+HYPERLINK(\"\"http://evil\"\",\"\"x\"\")\")";

    @Test
    void textValueInAFormulaCannotAddFormulaCode() throws Exception {
        Map<String, Object> data = All7.data();
        data.put("YTD_THROUGH", ATTACK);
        try (Workbook out = All7.render(All7.workbook("F4", "={{YTD_THROUGH}}*2"), data)) {
            assertEquals(QUOTED_ATTACK + "*2", out.getSheetAt(0).getRow(3).getCell(5).getCellFormula());
        }
    }

    @Test
    void valuesBecomeTypedLiteralsAndQuotesAreEscapedInsideText() throws Exception {
        String text = "x".repeat(300);
        Map<String, Object> data = All7.data();
        data.putAll(Map.of("SNAPSHOT", true, "DIA_RATE", -1.5, "REPORT_MONTH", 3, "ACCOUNT_NAME", "O\"Neil",
                "YTD_START", LocalDate.of(2026, 1, 2), "SURCHARGE_TEXT", text));
        try (Workbook out = All7.render(All7.workbook(
                "F4", "=IF({{SNAPSHOT}},{{DIA_RATE}}*{{REPORT_MONTH}},\"Dear {{ACCOUNT_NAME}}\")",
                "G4", "={{YTD_START}}+1",
                "H4", "=LEN({{SURCHARGE_TEXT}})"), data)) {
            Row result = out.getSheetAt(0).getRow(3);
            assertEquals("IF(TRUE,(-1.5)*3,\"Dear O\"\"Neil\")", result.getCell(5).getCellFormula());
            assertEquals("46024+1", result.getCell(6).getCellFormula());
            assertEquals("LEN((\"" + "x".repeat(255) + "\"&\"" + "x".repeat(45) + "\"))", result.getCell(7).getCellFormula());
        }
    }

    @Test
    void formulaPlaceholdersAreFilledInRepeatedRowsToo() throws Exception {
        Map<String, Object> data = All7.data();
        data.put("dwp", List.of(All7.dwp(ATTACK, "2", "2.36"), All7.dwp("02", "5", "2.38")));
        try (Workbook out = All7.render(All7.workbook("F8", "=C8*{{REPORT_MONTH}}&{{dwp.COMPANY_CD}}"), data)) {
            Sheet result = out.getSheetAt(0);
            assertEquals("C7*10&" + QUOTED_ATTACK, result.getRow(6).getCell(5).getCellFormula());
            assertEquals("C8*10&(\"02\")", result.getRow(7).getCell(5).getCellFormula());
        }
    }

    @Test
    void formulaThatIsInvalidOnceFilledNamesItsCell() {
        Map<String, Object> data = All7.data();
        data.put("ACCOUNT_NAME", "y");
        TemplateException error = assertThrows(TemplateException.class,
                () -> All7.render(All7.workbook("F4", "={{YTD_THROUGH}}{{ACCOUNT_NAME}}"), data));
        assertTrue(error.getMessage().contains(All7.SHEET + "!F4"), error.getMessage());
    }

    @Test
    void strictModeListsEveryMissingKeyWithWhereItIsUsed() {
        XSSFWorkbook template = All7.workbook("A3", "Run Date: {{RUN_TIMESTMP}}",
                "A13", "{{#if SHOW_SURCHARGE_NOTE}}", "A15", "{{/if}}");
        template.getSheetAt(0).getFooter().setCenter("{{ACCOUNT_NAME}}");
        Map<String, Object> data = All7.data();
        data.put("YTD_THROUGH", null);
        data.put("dwp", List.of(All7.dwp("01", "1", "2.36"), All7.row("COMPANY_CD", "02", "WRITTEN_PREMIUM", new BigDecimal("2"))));

        MissingTemplateDataException error = assertThrows(MissingTemplateDataException.class,
                () -> All7.render(template, data, ExcelTemplateOptions.defaults().strict(true)));
        Map<String, String> expected = new LinkedHashMap<>();
        expected.put("ACCOUNT_NAME", All7.SHEET + " header/footer");
        expected.put("RUN_TIMESTMP", All7.SHEET + "!A3");
        expected.put("dwp.DIA_RATE", All7.SHEET + "!D8");
        expected.put("SHOW_SURCHARGE_NOTE", All7.SHEET + "!A13");
        assertEquals(expected, error.missing());
    }

    @Test
    void strictModeAcceptsNullValuesAndTheBlankRowOfAnEmptyTable() throws Exception {
        Map<String, Object> data = All7.data();
        data.put("RUN_TIMESTAMP", null);
        data.put("dwp", List.of());
        try (Workbook out = All7.render(All7.listRows(
                new String[] {"{{dwp.COMPANY_CD}}", "DWP", "{{dwp.WRITTEN_PREMIUM}}", "{{DIA_RATE}}"}),
                data, ExcelTemplateOptions.defaults().strict(true))) {
            Sheet sheet = out.getSheetAt(0);
            assertEquals(List.of("Run Date: "), shown(sheet, 2, 1));
            assertEquals(6, sheet.getLastRowNum());
            assertEquals(List.of("", "DWP", "", ""), shown(sheet, 6, 4), "placeholders cleared, fixed text kept");
        }
    }

    @Test
    void lenientModeStillRendersMissingKeysBlank() throws Exception {
        try (Workbook out = All7.render(All7.workbook("A3", "Run Date: {{RUN_TIMESTMP}}"), All7.data())) {
            assertEquals("Run Date: ", out.getSheetAt(0).getRow(2).getCell(0).getStringCellValue());
        }
    }
}
