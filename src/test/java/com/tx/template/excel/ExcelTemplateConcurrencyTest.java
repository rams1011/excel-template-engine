package com.tx.template.excel;

import com.tx.template.All7;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

import java.io.ByteArrayInputStream;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import java.util.ArrayList;
import java.util.List;
import java.util.Map;
import java.util.concurrent.Callable;
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;
import java.util.concurrent.Future;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertNull;

/** Renders from many threads at once must not share state: each output matches its own data. */
class ExcelTemplateConcurrencyTest {

    private static final int THREADS = 8;
    private static final int RENDERS_PER_THREAD = 20;
    private static final DateTimeFormatter TEXT = DateTimeFormatter.ofPattern("yyyy-MM-dd HH:mm:ss");

    @Test
    void concurrentRendersEachGetTheirOwnValues() throws Exception {
        byte[] template = All7.bytes(All7.workbook());
        ExecutorService pool = Executors.newFixedThreadPool(THREADS);
        try {
            List<Future<Void>> results = new ArrayList<>();
            for (int t = 0; t < THREADS; t++) {
                int thread = t;
                results.add(pool.submit((Callable<Void>) () -> {
                    for (int i = 0; i < RENDERS_PER_THREAD; i++) {
                        renderAndCheck(template, thread * 1000 + i);
                    }
                    return null;
                }));
            }
            for (Future<Void> result : results) {
                result.get();
            }
        } finally {
            pool.shutdownNow();
        }
    }

    @Test
    void diagnosticCellTextFormatsNumbersAndKeepsTextAndFormulas() throws Exception {
        try (XSSFWorkbook workbook = All7.workbook()) {
            Row row = workbook.getSheetAt(0).getRow(7);
            row.createCell(5).setCellValue(150000.5);
            row.createCell(6).setCellFormula("C8*D8");
            row.createCell(7).setCellValue(true);
            assertEquals("{{dwp.COMPANY_CD}}", ExcelTemplateEngine.cellText(row.getCell(0)));
            assertNull(ExcelTemplateEngine.cellText(row.getCell(4)), "E8 is a styled blank cell");
            assertEquals("150000.5", ExcelTemplateEngine.cellText(row.getCell(5)));
            assertEquals("C8*D8", ExcelTemplateEngine.cellText(row.getCell(6)));
            assertEquals("TRUE", ExcelTemplateEngine.cellText(row.getCell(7)));
        }
    }

    /** Run n has its own run time, YTD text, number of companies, premiums and surcharge text. */
    private static void renderAndCheck(byte[] template, int n) throws Exception {
        Map<String, Object> data = All7.data();
        LocalDateTime run = All7.RUN_TIMESTAMP.plusDays(n % 365);
        List<Map<String, Object>> dwp = new ArrayList<>();
        for (int i = 0; i <= n % 5; i++) {
            dwp.add(All7.dwp(String.format("%02d", i + 1), String.valueOf(n * 10 + i), "2.36"));
        }
        data.put("RUN_TIMESTAMP", run);
        data.put("YTD_THROUGH", "run " + n);
        data.put("dwp", dwp);
        data.put("surcharge", List.of(All7.surcharge("01", "1", "Surcharge " + n)));
        byte[] rendered = ExcelTemplateEngine.render(new ByteArrayInputStream(template), data);
        try (Workbook out = WorkbookFactory.create(new ByteArrayInputStream(rendered))) {
            Sheet sheet = out.getSheetAt(0);
            assertEquals("Run Date: " + TEXT.format(run), sheet.getRow(2).getCell(0).getStringCellValue());
            assertEquals("YTD Through: run " + n, sheet.getRow(3).getCell(0).getStringCellValue());
            for (int i = 0; i < dwp.size(); i++) {
                Row row = sheet.getRow(All7.FIRST_LIST_ROW + i);
                assertEquals(String.format("%02d", i + 1), row.getCell(0).getStringCellValue());
                assertEquals(n * 10 + i, row.getCell(2).getNumericCellValue());
            }
            assertEquals("Surcharge " + n, sheet.getRow(All7.FIRST_LIST_ROW + dwp.size()).getCell(4).getStringCellValue());
        }
    }
}
