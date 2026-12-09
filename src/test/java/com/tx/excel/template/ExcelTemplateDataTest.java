package com.tx.excel.template;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.math.BigDecimal;
import java.math.BigInteger;
import java.util.Arrays;
import java.util.List;
import java.util.Map;

import static org.junit.jupiter.api.Assertions.assertEquals;

/** How placeholder paths find their data, and how numbers are written. */
class ExcelTemplateDataTest {

    @Test
    void listTableIsFoundWhateverTheKeyCase() throws Exception {
        try (Workbook out = render(template(
                new String[] {"{{Items.Name}}"},
                new String[] {"end"}), Map.of("items", List.of(Map.of("name", "a"), Map.of("name", "b"))))) {
            assertEquals(List.of("a", "b", "end"), column(out, 3));
        }
    }

    @Test
    void itemFieldsWinInsideEachAndRootIsReachable() throws Exception {
        try (Workbook out = render(template(
                new String[] {"{{#each items}}"},
                new String[] {"{{title}}", "{{@root.title}}"},
                new String[] {"{{#if @root.showNotes}}"},
                new String[] {"note"},
                new String[] {"{{/if}}"},
                new String[] {"{{/each}}"}), Map.of(
                "title", "Report",
                "showNotes", true,
                "items", List.of(Map.of("title", "Mr"), Map.of("title", "Ms"))))) {
            Sheet sheet = out.getSheetAt(0);
            assertEquals(List.of("Mr", "note", "Ms", "note"), column(out, 4));
            assertEquals("Report", sheet.getRow(0).getCell(1).getStringCellValue());
            assertEquals("Report", sheet.getRow(2).getCell(1).getStringCellValue());
        }
    }

    @Test
    void fullPathWorksInsideDottedEachAndOuterFieldsStayVisible() throws Exception {
        try (Workbook out = render(template(
                new String[] {"{{#each orders}}"},
                new String[] {"{{#each orders.lines}}"},
                new String[] {"{{orders.lines.sku}}", "{{sku}}", "{{id}}"},
                new String[] {"{{/each}}"},
                new String[] {"{{/each}}"}), Map.of("orders", List.of(
                Map.of("id", "A", "lines", List.of(Map.of("sku", "a1"), Map.of("sku", "a2"))),
                Map.of("id", "B", "lines", List.of(Map.of("sku", "b1"))))))) {
            Sheet sheet = out.getSheetAt(0);
            assertEquals(List.of("a1", "a2", "b1"), column(out, 3));
            assertEquals("a2", sheet.getRow(1).getCell(1).getStringCellValue());
            assertEquals("B", sheet.getRow(2).getCell(2).getStringCellValue());
        }
    }

    @Test
    void listNestedInAMapRepeatsAsATable() throws Exception {
        try (Workbook out = render(template(
                new String[] {"{{order.id}}"},
                new String[] {"{{order.lines.sku}}"},
                new String[] {"end"}), Map.of("order", Map.of("id", "A",
                "lines", List.of(Map.of("sku", "x"), Map.of("sku", "y")))))) {
            assertEquals(List.of("A", "x", "y", "end"), column(out, 4));
        }
    }

    @Test
    void eachOverPlainValuesUsesTheListPathForTheItem() throws Exception {
        try (Workbook out = render(template(
                new String[] {"{{#each tags}}"},
                new String[] {"{{tags}}"},
                new String[] {"{{/each}}"}), Map.of("tags", Arrays.asList("red", null, "blue")))) {
            Sheet sheet = out.getSheetAt(0);
            assertEquals("red", sheet.getRow(0).getCell(0).getStringCellValue());
            assertEquals(CellType.BLANK, sheet.getRow(1).getCell(0).getCellType());
            assertEquals("blue", sheet.getRow(2).getCell(0).getStringCellValue());
        }
    }

    @Test
    void numbersExcelWouldRoundAreKeptExactAsText() throws Exception {
        Workbook template = new XSSFWorkbook();
        Sheet sheet = template.createSheet("S");
        Row row = sheet.createRow(0);
        String[] keys = {"id", "maxExact", "bigAmount", "amount", "bigInteger", "numericText", "decimalWords"};
        for (int i = 0; i < keys.length; i++) {
            row.createCell(i).setCellValue("{{" + keys[i] + "}}");
        }
        row.getCell(6).setCellValue("Total: {{decimalWords}}");
        CellStyle number = template.createCellStyle();
        number.setDataFormat(template.getCreationHelper().createDataFormat().getFormat("#,##0"));
        row.getCell(5).setCellStyle(number);

        try (Workbook out = render(template, Map.of(
                "id", 1234567890123456789L,
                "maxExact", 999_999_999_999_999L,
                "bigAmount", new BigDecimal("12345678901234567.89"),
                "amount", new BigDecimal("1234.5678"),
                "bigInteger", new BigInteger("98765432109876543210"),
                "numericText", "12345678901234567",
                "decimalWords", new BigDecimal("1E+3")))) {
            Row result = out.getSheetAt(0).getRow(0);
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

    /** Column A of the first sheet, top to bottom (blank cells skipped). */
    private static List<String> column(Workbook workbook, int rows) {
        Sheet sheet = workbook.getSheetAt(0);
        List<String> values = new java.util.ArrayList<>();
        for (int r = 0; r < rows; r++) {
            Row row = sheet.getRow(r);
            values.add(row == null || row.getCell(0) == null ? null : row.getCell(0).getStringCellValue());
        }
        return values;
    }

    private static Workbook template(String[]... rows) {
        Workbook workbook = new XSSFWorkbook();
        Sheet sheet = workbook.createSheet("S");
        for (int r = 0; r < rows.length; r++) {
            Row row = sheet.createRow(r);
            for (int c = 0; c < rows[r].length; c++) {
                row.createCell(c).setCellValue(rows[r][c]);
            }
        }
        return workbook;
    }

    private static Workbook render(Workbook template, Map<String, ?> data) throws Exception {
        ByteArrayOutputStream bytes = new ByteArrayOutputStream();
        try (template) {
            template.write(bytes);
        }
        byte[] rendered = ExcelTemplateEngine.render(new ByteArrayInputStream(bytes.toByteArray()), data);
        return WorkbookFactory.create(new ByteArrayInputStream(rendered));
    }
}
