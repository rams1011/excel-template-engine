package com.tx.template.excel;

import com.tx.template.All7;
import com.tx.template.excel.factory.ExcelTemplateFactory;
import com.tx.template.excel.factory.ExcelTemplateLayout;
import com.tx.template.exception.TemplateException;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTHeaderFooter;

import java.io.ByteArrayInputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.List;
import java.util.Map;
import java.util.stream.Stream;

import static com.tx.template.All7.shown;
import static org.junit.jupiter.api.Assertions.assertArrayEquals;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;

/** Print header/footer text and writing output files. */
class ExcelTemplateFilesTest {

    @TempDir
    Path tempDir;

    @Test
    void ampersandsInHeaderAndFooterValuesPrintLiterally() throws Exception {
        XSSFWorkbook workbook = All7.workbook();
        XSSFSheet sheet = workbook.getSheetAt(0);
        sheet.getHeader().setLeft("{{SURCHARGE_TEXT}}");
        sheet.getHeader().setCenter("{{ACCOUNT_NAME}} - &P");
        sheet.getHeader().setRight("Fixed");
        sheet.getFooter().setCenter("{{ACCOUNT_NAME}}");
        sheet.getFirstHeader().setCenter("First {{ACCOUNT_NAME}}");
        String rawHeader = sheet.getCTWorksheet().getHeaderFooter().getOddHeader();
        Map<String, Object> data = All7.data();
        data.put("ACCOUNT_NAME", "AT&T R&D");
        data.put("SURCHARGE_TEXT", "Q&A &R");

        byte[] rendered = ExcelTemplateEngine.render(new ByteArrayInputStream(All7.bytes(workbook)), data);

        try (XSSFWorkbook out = new XSSFWorkbook(new ByteArrayInputStream(rendered))) {
            CTHeaderFooter text = out.getSheetAt(0).getCTWorksheet().getHeaderFooter();
            // Inserted & is doubled; the template's own &L/&C/&R/&P codes are untouched.
            assertEquals(rawHeader.replace("{{SURCHARGE_TEXT}}", "Q&&A &&R").replace("{{ACCOUNT_NAME}}", "AT&&T R&&D"),
                    text.getOddHeader());
            assertEquals("&CAT&&T R&&D", text.getOddFooter());
            assertEquals("&CFirst AT&&T R&&D", text.getFirstHeader());
        }
    }

    @Test
    void renderingOverTheTemplateFileReplacesIt() throws Exception {
        Path file = tempDir.resolve("quicksolver-all7-ytd.xlsx");
        Files.copy(All7.templatePath(), file);

        ExcelTemplateEngine.render(file, file, All7.data());

        try (Workbook out = WorkbookFactory.create(file.toFile())) {
            assertEquals(List.of("YTD Through: 10/2026"), shown(out.getSheetAt(0), 3, 1));
            assertEquals(List.of("01", "DWP"), shown(out.getSheetAt(0), 6, 2));
        }
        assertEquals(List.of(file), files());
    }

    @Test
    void failedRenderLeavesExistingOutputAndNoTemporaryFile() throws Exception {
        Path template = tempDir.resolve("bad.xlsx");
        Files.write(template, All7.bytes(All7.workbook("A15", "{{/if}}")));
        Path output = tempDir.resolve("quicksolver_all7_ytd_202610.xlsx");
        byte[] previous = "previous report".getBytes();
        Files.write(output, previous);

        assertThrows(TemplateException.class, () -> ExcelTemplateEngine.render(template, output, All7.data()));

        assertArrayEquals(previous, Files.readAllBytes(output));
        assertEquals(List.of(template, output), files());
    }

    @Test
    void renderCreatesMissingOutputDirectories() throws Exception {
        Path output = tempDir.resolve("all7/2026/quicksolver_all7_ytd_202610.xlsx");

        ExcelTemplateEngine.render(All7.templatePath(), output, All7.data());

        try (Workbook out = WorkbookFactory.create(output.toFile())) {
            assertEquals(List.of("YTD Through: 10/2026"), shown(out.getSheetAt(0), 3, 1));
        }
    }

    @Test
    void factoryCanWriteTheTemplateOverItsSample() throws Exception {
        // A filled All7 report as the sample: its headings name the fields of the list.
        Path sample = tempDir.resolve("sample.xlsx");
        ExcelTemplateEngine.render(All7.templatePath(), sample, All7.data());

        ExcelTemplateFactory.writeTemplate(sample, sample,
                new ExcelTemplateLayout().header(3, 0, "YTD_THROUGH").table(5, 6, "dwp"));

        try (Workbook out = WorkbookFactory.create(sample.toFile())) {
            Sheet sheet = out.getSheetAt(0);
            assertEquals(List.of("{{YTD_THROUGH}}"), shown(sheet, 3, 1));
            assertEquals(List.of("{{dwp.companyCode}}", "{{dwp.accountName}}", "{{dwp.standardPremium}}",
                    "{{dwp.effectiveDIARate}}", "{{dwp.surcharge}}"), shown(sheet, 6, 5));
            assertEquals(6, sheet.getLastRowNum());
        }
        assertEquals(List.of(sample), files());
    }

    private List<Path> files() throws Exception {
        try (Stream<Path> list = Files.list(tempDir)) {
            return list.sorted().toList();
        }
    }
}
