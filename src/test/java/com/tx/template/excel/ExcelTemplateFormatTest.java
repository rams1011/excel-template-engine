package com.tx.template.excel;

import com.tx.template.All7;
import com.tx.template.exception.TemplateException;
import com.tx.template.exception.TemplateSyntaxException;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;

import java.io.ByteArrayInputStream;
import java.math.BigDecimal;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import java.util.ArrayList;
import java.util.List;
import java.util.Map;

import static com.tx.template.All7.row;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

/** A placeholder's own format, such as {{AMOUNT:#,##0.00}}, turns its value into text in that format. */
class ExcelTemplateFormatTest {

    private static final ExcelTemplateOptions CST = ExcelTemplateOptions.defaults().zone(All7.CST)
            .textFormats(DateTimeFormatter.ofPattern("MM/dd/yyyy"), DateTimeFormatter.ofPattern("MM/dd/yyyy hh:mm a"),
                    DateTimeFormatter.ofPattern("HH:mm"));

    @Test
    void formatsApplyInTextHeadersFootersAndQuotedFormulaText() throws Exception {
        XSSFWorkbook template = All7.workbook(
                "A3", "Through {{YTD_END:dd MMM yyyy}} (default {{YTD_END}})",
                "A4", "Premium: {{TOTAL:$#,##0.00}}",
                "F4", "=\"As of \" & \"{{YTD_END:dd/MM/yyyy}}\"");
        template.getSheetAt(0).getFooter().setCenter("Report for {{YTD_END:MMMM yyyy}} - &P");
        Map<String, Object> data = All7.data();
        data.put("TOTAL", new BigDecimal("1234567.5"));

        try (Workbook out = All7.render(template, data, CST)) {
            Sheet sheet = out.getSheetAt(0);
            assertEquals("Through " + DateTimeFormatter.ofPattern("dd MMM yyyy").format(All7.YTD_END) + " (default 10/31/2026)",
                    sheet.getRow(2).getCell(0).getStringCellValue());
            assertEquals("Premium: $1,234,567.50", sheet.getRow(3).getCell(0).getStringCellValue());
            assertEquals("\"As of \" & \"31/10/2026\"", sheet.getRow(3).getCell(5).getCellFormula());
            String footer = ((XSSFSheet) sheet).getCTWorksheet().getHeaderFooter().getOddFooter();
            assertTrue(footer.contains("Report for " + DateTimeFormatter.ofPattern("MMMM yyyy").format(All7.YTD_END) + " - &P"),
                    footer);
        }
    }

    @Test
    void aFormattedPlaceholderAloneInACellBecomesText() throws Exception {
        List<Map<String, Object>> dwp = new ArrayList<>();
        dwp.add(row("PREMIUM_MONTH", LocalDateTime.of(2026, 10, 31, 9, 5), "AMOUNT", 1234.5));
        dwp.add(row("PREMIUM_MONTH", LocalDateTime.of(2026, 3, 1, 14, 30).atZone(All7.CST).toInstant(), "AMOUNT", 2));
        dwp.add(row("PREMIUM_MONTH", null, "AMOUNT", null));
        Map<String, Object> data = All7.data();
        data.put("dwp", dwp);
        XSSFWorkbook template = All7.listRows(new String[] {
                "{{dwp.PREMIUM_MONTH:dd/MM/yyyy HH:mm}}", "{{dwp.AMOUNT:0.00}}", "{{dwp.AMOUNT}}"});

        try (Workbook out = All7.render(template, data, CST)) {
            Sheet sheet = out.getSheetAt(0);
            int first = All7.FIRST_LIST_ROW;
            assertEquals("31/10/2026 09:05", text(sheet.getRow(first).getCell(0)));
            assertEquals("1234.50", text(sheet.getRow(first).getCell(1)));
            assertEquals(CellType.NUMERIC, sheet.getRow(first).getCell(2).getCellType(), "without a format it stays a number");
            assertEquals("01/03/2026 14:30", text(sheet.getRow(first + 1).getCell(0)), "an instant is shown in the render's zone");
            assertEquals("2.00", text(sheet.getRow(first + 1).getCell(1)));
            assertEquals(CellType.BLANK, sheet.getRow(first + 2).getCell(0).getCellType());
            assertEquals(CellType.BLANK, sheet.getRow(first + 2).getCell(1).getCellType());
        }
    }

    @Test
    void formatMistakesAreFoundBeforeAnythingIsFilled() {
        XSSFWorkbook template = All7.workbook(
                "A3", "Through {{YTD_END:yyyy-ll}}",
                "A4", "{{TOTAL:}}",
                "F4", "=SUM({{TOTAL:0.00}}, 1)");
        template.getSheetAt(0).getHeader().setLeft("{{YTD_END:qqq-pp}}");
        byte[] bytes = All7.bytes(template);

        List<String> problems = ExcelTemplateEngine.problems(new ByteArrayInputStream(bytes));
        assertEquals(4, problems.size(), problems.toString());
        assertTrue(problems.get(0).startsWith(All7.SHEET + " header/footer: {{YTD_END:qqq-pp}}: 'qqq-pp' is neither"),
                problems.get(0));
        assertTrue(problems.get(1).startsWith(All7.SHEET + "!A3: {{YTD_END:yyyy-ll}}"), problems.get(1));
        assertTrue(problems.get(2).startsWith(All7.SHEET + "!A4: {{TOTAL:}} has no format"), problems.get(2));
        assertTrue(problems.get(3).startsWith(All7.SHEET + "!F4: {{TOTAL:0.00}} has a format but is outside quotes"),
                problems.get(3));

        Map<String, Object> data = All7.data();
        data.put("TOTAL", 1);
        TemplateSyntaxException error = assertThrows(TemplateSyntaxException.class,
                () -> ExcelTemplateEngine.render(new ByteArrayInputStream(bytes), data));
        assertEquals(problems, error.problems());
    }

    @Test
    void aFormatThatDoesNotSuitTheValueNamesItsCell() {
        Map<String, Object> data = All7.data();
        data.put("TOTAL", 12.5);
        data.put("ACCOUNT_NAME", "Acme");

        TemplateException text = assertThrows(TemplateException.class,
                () -> All7.render(All7.workbook("A3", "Account {{ACCOUNT_NAME:0.00}}"), data));
        assertEquals(All7.SHEET + "!A3, {{ACCOUNT_NAME:0.00}}: a format is only for numbers and dates", text.getMessage());

        TemplateException number = assertThrows(TemplateException.class,
                () -> All7.render(All7.workbook("A4", "{{TOTAL:dd/MM/yyyy}}"), data));
        assertEquals(All7.SHEET + "!A4, {{TOTAL:dd/MM/yyyy}}: 'dd/MM/yyyy' is not a number format such as 0.00 or #,##0.00",
                number.getMessage());

        TemplateException dateOnly = assertThrows(TemplateException.class,
                () -> All7.render(All7.workbook("A4", "{{YTD_END:dd/MM/yyyy HH:mm}}"), data));
        assertTrue(dateOnly.getMessage().startsWith(All7.SHEET + "!A4, {{YTD_END:dd/MM/yyyy HH:mm}}: 'dd/MM/yyyy HH:mm' is not"
                + " a format for this date"), dateOnly.getMessage());
    }

    @Test
    void bracesWithoutANameAreText() throws Exception {
        try (Workbook out = All7.render(All7.workbook("A3", "Time {{ 12:30 }}, {{}} and {x}"), All7.data())) {
            assertEquals("Time {{ 12:30 }}, {{}} and {x}", out.getSheetAt(0).getRow(2).getCell(0).getStringCellValue());
        }
    }

    @ParameterizedTest
    @CsvSource(delimiter = '|', value = {
            "Year {{1YEAR}}           | '{{1YEAR}}' is not a placeholder; write {{name}}, {{list.field}} or {{name:format}}",
            "{{COMPANY CD}}           | '{{COMPANY CD}}' is not a placeholder; write {{name}}, {{list.field}} or {{name:format}}",
            "{{COMPANY-CD:0}}         | '{{COMPANY-CD:0}}' is not a placeholder; write {{name}}, {{list.field}} or {{name:format}}",
            "Year {{REPORT_YEAR       | 'Year {{REPORT_YEAR' has a {{ without its }}",
            "Year {{REPORT_YEAR}      | 'Year {{REPORT_YEAR}' has a {{ without its }}",
            "{{#if}}                  | {{#if}} needs a name such as dwp, dwp.surcharge or @root.dwp",
            "{{#each 1dwp}}           | {{#each 1dwp}} needs a name such as dwp, dwp.surcharge or @root.dwp",
            "{{#foreach dwp}}         | '{{#foreach dwp}}' is not a block marker; write {{#each list}}, {{#if name}} or {{#unless name}}, and {{/each}}, {{/if}} or {{/unless}}",
            "x {{#if REPORT_YEAR}}    | {{#if REPORT_YEAR}} must be alone in its cell",
            "{{/if}} x                | {{/if}} must be alone in its cell"}, quoteCharacter = '`')
    void whatLooksLikeAMisspeltPlaceholderOrMarkerIsRefused(String text, String problem) {
        TemplateSyntaxException error = assertThrows(TemplateSyntaxException.class,
                () -> All7.render(All7.workbook("A3", text), All7.data()));
        assertEquals(List.of(All7.SHEET + "!A3: " + problem), error.problems());
    }

    @Test
    void misspeltNamesInFormulasAndHeadersAreRefusedToo() {
        XSSFWorkbook template = All7.workbook("F4", "=\"As of {{1YEAR}}\"");
        template.getSheetAt(0).getHeader().setLeft("{{#if REPORT_YEAR}}");
        List<String> problems = ExcelTemplateEngine.problems(new ByteArrayInputStream(All7.bytes(template)));
        assertEquals(List.of(All7.SHEET + " header/footer: {{#if REPORT_YEAR}} must be alone in its cell",
                All7.SHEET + "!F4: '{{1YEAR}}' is not a placeholder; write {{name}}, {{list.field}} or {{name:format}}"), problems);
    }

    private static String text(Cell cell) {
        assertEquals(CellType.STRING, cell.getCellType(), "a formatted value is text");
        return cell.getStringCellValue();
    }
}
