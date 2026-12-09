package com.tx.excel.template;

import com.tx.excel.template.exception.ExcelTemplateException;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.util.ArrayList;
import java.util.List;
import java.util.Map;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

/** {@code {{#unless}}}: rows shown only when a value is false, empty or missing. */
class ExcelTemplateUnlessTest {

    private static final String[][] SURCHARGE_SECTION = {
            {"{{#each surcharge}}"},
            {"{{surcharge.text}}"},
            {"{{/each}}"},
            {"{{#unless surcharge}}"},
            {"No surcharges for this period"},
            {"{{/unless}}"},
            {"end"}};

    @Test
    void messageShowsOnlyWhenTheListIsEmpty() throws Exception {
        try (Workbook out = render(template(SURCHARGE_SECTION), Map.of("surcharge", List.of()))) {
            assertEquals(List.of("No surcharges for this period", "end"), column(out));
        }
        try (Workbook out = render(template(SURCHARGE_SECTION),
                Map.of("surcharge", List.of(Map.of("text", "Late filing"), Map.of("text", "Audit"))))) {
            assertEquals(List.of("Late filing", "Audit", "end"), column(out));
        }
    }

    @Test
    void unlessWorksPerItemInsideEach() throws Exception {
        try (Workbook out = render(template(
                new String[] {"{{#each people}}"},
                new String[] {"{{people.name}}"},
                new String[] {"{{#unless people.email}}"},
                new String[] {"(no email on file)"},
                new String[] {"{{/unless}}"},
                new String[] {"{{/each}}"}), Map.of("people", List.of(
                Map.of("name", "Ann", "email", "ann@example.com"), Map.of("name", "Bo", "email", ""))))) {
            assertEquals(List.of("Ann", "Bo", "(no email on file)"), column(out));
        }
    }

    @Test
    void unlessMustBeClosedByUnless() {
        ExcelTemplateException error = assertThrows(ExcelTemplateException.class, () -> render(template(
                new String[] {"{{#unless flag}}"},
                new String[] {"x"},
                new String[] {"{{/if}}"}), Map.of("flag", false)));
        assertTrue(error.getMessage().contains("{{#unless}}") && error.getMessage().contains("{{/if}}"),
                error.getMessage());
    }

    private static List<String> column(Workbook workbook) {
        List<String> values = new ArrayList<>();
        for (Row row : workbook.getSheetAt(0)) {
            values.add(row.getCell(0).getStringCellValue());
        }
        return values;
    }

    private static XSSFWorkbook template(String[]... rows) {
        XSSFWorkbook workbook = new XSSFWorkbook();
        Sheet sheet = workbook.createSheet("S");
        for (int r = 0; r < rows.length; r++) {
            Row row = sheet.createRow(r);
            for (int c = 0; c < rows[r].length; c++) {
                row.createCell(c).setCellValue(rows[r][c]);
            }
        }
        return workbook;
    }

    private static Workbook render(XSSFWorkbook template, Object data) throws Exception {
        ByteArrayOutputStream bytes = new ByteArrayOutputStream();
        template.write(bytes);
        byte[] rendered = ExcelTemplateEngine.render(new ByteArrayInputStream(bytes.toByteArray()), data);
        return WorkbookFactory.create(new ByteArrayInputStream(rendered));
    }
}
