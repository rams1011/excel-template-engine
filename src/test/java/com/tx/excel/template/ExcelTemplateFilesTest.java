package com.tx.excel.template;

import com.tx.excel.template.exception.ExcelTemplateException;
import com.tx.excel.template.factory.ExcelTemplateFactory;
import com.tx.excel.template.factory.ExcelTemplateLayout;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTHeaderFooter;

import java.io.ByteArrayInputStream;
import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.List;
import java.util.Map;
import java.util.stream.Stream;

import static org.junit.jupiter.api.Assertions.assertArrayEquals;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;

/** Print header/footer text and writing output files. */
class ExcelTemplateFilesTest {

    @TempDir
    Path tempDir;

    @Test
    void ampersandsInHeaderAndFooterValuesPrintLiterally() throws Exception {
        byte[] template;
        String rawHeader;
        try (XSSFWorkbook workbook = new XSSFWorkbook()) {
            XSSFSheet sheet = workbook.createSheet("S");
            sheet.getHeader().setLeft("{{left}}");
            sheet.getHeader().setCenter("{{company}} - &P");
            sheet.getHeader().setRight("Fixed");
            sheet.getFooter().setCenter("{{company}}");
            sheet.getFirstHeader().setCenter("First {{company}}");
            rawHeader = sheet.getCTWorksheet().getHeaderFooter().getOddHeader();
            template = bytes(workbook);
        }

        byte[] rendered = ExcelTemplateEngine.render(new ByteArrayInputStream(template),
                Map.of("company", "AT&T R&D", "left", "Q&A &R"));

        try (XSSFWorkbook out = new XSSFWorkbook(new ByteArrayInputStream(rendered))) {
            CTHeaderFooter text = out.getSheetAt(0).getCTWorksheet().getHeaderFooter();
            // Inserted & is doubled; the template's own &L/&C/&R/&P codes are untouched.
            assertEquals(rawHeader.replace("{{left}}", "Q&&A &&R").replace("{{company}}", "AT&&T R&&D"),
                    text.getOddHeader());
            assertEquals("&CAT&&T R&&D", text.getOddFooter());
            assertEquals("&CFirst AT&&T R&&D", text.getFirstHeader());
        }
    }

    @Test
    void renderingOverTheTemplateFileReplacesIt() throws Exception {
        Path file = tempDir.resolve("report.xlsx");
        Files.write(file, workbookWith("{{title}}"));

        ExcelTemplateEngine.render(file, file, Map.of("title", "Done"));

        try (Workbook out = WorkbookFactory.create(file.toFile())) {
            assertEquals("Done", out.getSheetAt(0).getRow(0).getCell(0).getStringCellValue());
        }
        assertEquals(List.of(file), files());
    }

    @Test
    void failedRenderLeavesExistingOutputAndNoTemporaryFile() throws Exception {
        Path template = tempDir.resolve("bad.xlsx");
        Files.write(template, workbookWith("{{/if}}"));
        Path output = tempDir.resolve("out.xlsx");
        byte[] previous = "previous report".getBytes();
        Files.write(output, previous);

        assertThrows(ExcelTemplateException.class, () -> ExcelTemplateEngine.render(template, output, Map.of()));

        assertArrayEquals(previous, Files.readAllBytes(output));
        assertEquals(List.of(template, output), files());
    }

    @Test
    void renderCreatesMissingOutputDirectories() throws Exception {
        Path template = tempDir.resolve("t.xlsx");
        Files.write(template, workbookWith("{{title}}"));
        Path output = tempDir.resolve("a/b/out.xlsx");

        ExcelTemplateEngine.render(template, output, Map.of("title", "x"));

        try (Workbook out = WorkbookFactory.create(output.toFile())) {
            assertEquals("x", out.getSheetAt(0).getRow(0).getCell(0).getStringCellValue());
        }
    }

    @Test
    void factoryCanWriteTheTemplateOverItsSample() throws Exception {
        Path sample = tempDir.resolve("sample.xlsx");
        try (XSSFWorkbook workbook = new XSSFWorkbook()) {
            Sheet sheet = workbook.createSheet("S");
            row(sheet, 0, "Payroll");
            row(sheet, 1, "Name", "Amount");
            row(sheet, 2, "Ada", "700");
            row(sheet, 3, "Bob", "550");
            try (OutputStream out = Files.newOutputStream(sample)) {
                workbook.write(out);
            }
        }

        ExcelTemplateFactory.writeTemplate(sample, sample,
                new ExcelTemplateLayout().header(0, 0, "title").table(1, 2, "items"));

        try (Workbook out = WorkbookFactory.create(sample.toFile())) {
            Sheet sheet = out.getSheetAt(0);
            assertEquals("{{title}}", sheet.getRow(0).getCell(0).getStringCellValue());
            assertEquals("{{items.amount}}", sheet.getRow(2).getCell(1).getStringCellValue());
            assertEquals(2, sheet.getLastRowNum());
        }
        assertEquals(List.of(sample), files());
    }

    private List<Path> files() throws Exception {
        try (Stream<Path> list = Files.list(tempDir)) {
            return list.sorted().toList();
        }
    }

    private static byte[] workbookWith(String a1) throws Exception {
        try (XSSFWorkbook workbook = new XSSFWorkbook()) {
            row(workbook.createSheet("S"), 0, a1);
            return bytes(workbook);
        }
    }

    private static byte[] bytes(Workbook workbook) throws Exception {
        java.io.ByteArrayOutputStream out = new java.io.ByteArrayOutputStream();
        workbook.write(out);
        return out.toByteArray();
    }

    private static void row(Sheet sheet, int index, String... values) {
        Row row = sheet.createRow(index);
        for (int i = 0; i < values.length; i++) {
            row.createCell(i).setCellValue(values[i]);
        }
    }
}
