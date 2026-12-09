package com.tx.excel.template;

import com.tx.excel.template.exception.ExcelTemplateException;
import com.tx.excel.template.exception.MissingTemplateDataException;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.time.LocalDate;
import java.util.HashMap;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

/** Data placed into formulas stays data; strict mode reports keys missing from the data. */
class ExcelTemplateStrictAndFormulaDataTest {

    private static final String ATTACK = "1)+HYPERLINK(\"http://evil\",\"x\")";

    @Test
    void textValueInAFormulaCannotAddFormulaCode() throws Exception {
        XSSFWorkbook template = new XSSFWorkbook();
        formula(template.createSheet("S").createRow(0).createCell(0), "{{price}}*2");
        try (Workbook out = render(template, Map.of("price", ATTACK))) {
            assertEquals("(\"1)+HYPERLINK(\"\"http://evil\"\",\"\"x\"\")\")*2",
                    out.getSheetAt(0).getRow(0).getCell(0).getCellFormula());
        }
    }

    @Test
    void valuesBecomeTypedLiteralsAndQuotesAreEscapedInsideText() throws Exception {
        XSSFWorkbook template = new XSSFWorkbook();
        Row row = template.createSheet("S").createRow(0);
        formula(row.createCell(0), "IF({{flag}},{{rate}}*{{qty}},\"Dear {{name}}\")");
        formula(row.createCell(1), "{{day}}+1");
        formula(row.createCell(2), "LEN({{note}})");
        String note = "x".repeat(300);
        try (Workbook out = render(template, Map.of("flag", true, "rate", -1.5, "qty", 3,
                "name", "O\"Neil", "day", LocalDate.of(2026, 1, 2), "note", note))) {
            Row result = out.getSheetAt(0).getRow(0);
            assertEquals("IF(TRUE,(-1.5)*3,\"Dear O\"\"Neil\")", result.getCell(0).getCellFormula());
            assertEquals("46024+1", result.getCell(1).getCellFormula());
            assertEquals("LEN((\"" + "x".repeat(255) + "\"&\"" + "x".repeat(45) + "\"))",
                    result.getCell(2).getCellFormula());
        }
    }

    @Test
    void formulaPlaceholdersAreFilledInRepeatedRowsToo() throws Exception {
        XSSFWorkbook template = new XSSFWorkbook();
        Sheet sheet = template.createSheet("S");
        sheet.createRow(0).createCell(0).setCellValue("Qty");
        Row row = sheet.createRow(1);
        row.createCell(0).setCellValue("{{items.qty}}");
        formula(row.createCell(1), "A2*{{rate}}&{{items.unit}}");
        List<Map<String, Object>> items = List.of(Map.of("qty", 2, "unit", ATTACK), Map.of("qty", 5, "unit", "kg"));
        try (Workbook out = render(template, Map.of("rate", 3, "items", items))) {
            Sheet result = out.getSheetAt(0);
            assertEquals("A2*3&(\"1)+HYPERLINK(\"\"http://evil\"\",\"\"x\"\")\")", result.getRow(1).getCell(1).getCellFormula());
            assertEquals("A3*3&(\"kg\")", result.getRow(2).getCell(1).getCellFormula());
        }
    }

    @Test
    void formulaThatIsInvalidOnceFilledNamesItsCell() {
        XSSFWorkbook template = new XSSFWorkbook();
        formula(template.createSheet("S").createRow(2).createCell(1), "{{a}}{{b}}");
        ExcelTemplateException error = assertThrows(ExcelTemplateException.class,
                () -> render(template, Map.of("a", "x", "b", "y")));
        assertTrue(error.getMessage().contains("S!B3"), error.getMessage());
    }

    @Test
    void strictModeListsEveryMissingKeyWithWhereItIsUsed() {
        XSSFWorkbook template = new XSSFWorkbook();
        Sheet sheet = template.createSheet("S");
        sheet.getFooter().setCenter("{{footerText}}");
        sheet.createRow(0).createCell(0).setCellValue("{{titel}}");
        Row table = sheet.createRow(1);
        table.createCell(0).setCellValue("{{items.name}}");
        table.createCell(1).setCellValue("{{items.price}}");
        sheet.createRow(2).createCell(0).setCellValue("{{#if showNotes}}");
        sheet.createRow(3).createCell(0).setCellValue("note {{nullable}}");
        sheet.createRow(4).createCell(0).setCellValue("{{/if}}");
        Map<String, Object> data = new HashMap<>();
        data.put("title", "Report");
        data.put("nullable", null);
        data.put("items", List.of(Map.of("name", "a", "price", 1), Map.of("name", "b")));

        MissingTemplateDataException error = assertThrows(MissingTemplateDataException.class,
                () -> render(template, data, ExcelTemplateOptions.defaults().strict(true)));
        Map<String, String> expected = new LinkedHashMap<>();
        expected.put("footerText", "S header/footer");
        expected.put("titel", "S!A1");
        expected.put("items.price", "S!B2");
        expected.put("showNotes", "S!A3");
        assertEquals(expected, error.missing());
    }

    @Test
    void strictModeAcceptsNullValuesAndTheBlankRowOfAnEmptyTable() throws Exception {
        XSSFWorkbook template = new XSSFWorkbook();
        Sheet sheet = template.createSheet("S");
        sheet.createRow(0).createCell(0).setCellValue("{{title}}");
        Row table = sheet.createRow(1);
        table.createCell(0).setCellValue("{{items.name}}");
        table.createCell(1).setCellValue("{{price}}");
        Map<String, Object> data = new HashMap<>();
        data.put("title", null);
        data.put("items", List.of());
        try (Workbook out = render(template, data, ExcelTemplateOptions.defaults().strict(true))) {
            assertEquals(2, out.getSheetAt(0).getPhysicalNumberOfRows());
        }
    }

    @Test
    void lenientModeStillRendersMissingKeysBlank() throws Exception {
        XSSFWorkbook template = new XSSFWorkbook();
        template.createSheet("S").createRow(0).createCell(0).setCellValue("Hi {{titel}}");
        try (Workbook out = render(template, Map.of())) {
            assertEquals("Hi ", out.getSheetAt(0).getRow(0).getCell(0).getStringCellValue());
        }
    }

    /** Stores formula text as Excel would, without POI parsing it (placeholders are not valid formula). */
    private static void formula(Cell cell, String formula) {
        ((XSSFCell) cell).getCTCell().addNewF().setStringValue(formula);
    }

    private static Workbook render(XSSFWorkbook template, Map<String, ?> data) throws Exception {
        return render(template, data, ExcelTemplateOptions.defaults());
    }

    private static Workbook render(XSSFWorkbook template, Map<String, ?> data, ExcelTemplateOptions options)
            throws Exception {
        ByteArrayOutputStream bytes = new ByteArrayOutputStream();
        template.write(bytes);
        byte[] rendered = ExcelTemplateEngine.render(new ByteArrayInputStream(bytes.toByteArray()), data, options);
        return WorkbookFactory.create(new ByteArrayInputStream(rendered));
    }
}
