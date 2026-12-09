package com.tx.excel.template;

import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.time.LocalDate;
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

    @Test
    void concurrentRendersEachGetTheirOwnValues() throws Exception {
        byte[] template = template();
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
        try (XSSFWorkbook workbook = new XSSFWorkbook()) {
            Row row = workbook.createSheet("S").createRow(0);
            row.createCell(0).setCellValue(1250.5);
            row.createCell(1).setCellValue("{{title}}");
            row.createCell(2).setCellFormula("A1*2");
            row.createCell(3).setCellValue(true);
            row.createCell(4);
            assertEquals("1250.5", ExcelTemplateEngine.cellText(row.getCell(0)));
            assertEquals("{{title}}", ExcelTemplateEngine.cellText(row.getCell(1)));
            assertEquals("A1*2", ExcelTemplateEngine.cellText(row.getCell(2)));
            assertEquals("TRUE", ExcelTemplateEngine.cellText(row.getCell(3)));
            assertNull(ExcelTemplateEngine.cellText(row.getCell(4)));
        }
    }

    private static void renderAndCheck(byte[] template, int n) throws Exception {
        List<Map<String, Object>> items = new ArrayList<>();
        for (int i = 0; i <= n % 5; i++) {
            items.add(Map.of("name", "item-" + n + "-" + i, "amount", n * 10 + i));
        }
        byte[] rendered = ExcelTemplateEngine.render(new ByteArrayInputStream(template), Map.of(
                "title", "Report " + n,
                "day", LocalDate.of(2026, 1, 1).plusDays(n % 365),
                "items", items));
        try (Workbook out = WorkbookFactory.create(new ByteArrayInputStream(rendered))) {
            Sheet sheet = out.getSheetAt(0);
            assertEquals("Report " + n, sheet.getRow(0).getCell(0).getStringCellValue());
            assertEquals(LocalDate.of(2026, 1, 1).plusDays(n % 365),
                    sheet.getRow(0).getCell(1).getLocalDateTimeCellValue().toLocalDate());
            assertEquals(42.0, sheet.getRow(1).getCell(0).getNumericCellValue());
            for (int i = 0; i < items.size(); i++) {
                Row row = sheet.getRow(2 + i);
                assertEquals("item-" + n + "-" + i, row.getCell(0).getStringCellValue());
                assertEquals(n * 10 + i, row.getCell(1).getNumericCellValue());
            }
            assertEquals("Total", sheet.getRow(2 + items.size()).getCell(0).getStringCellValue());
        }
    }

    /** Text, a date-formatted placeholder, a plain number, a list table and a row below it. */
    private static byte[] template() throws Exception {
        try (XSSFWorkbook workbook = new XSSFWorkbook()) {
            Sheet sheet = workbook.createSheet("S");
            CellStyle date = workbook.createCellStyle();
            date.setDataFormat(workbook.getCreationHelper().createDataFormat().getFormat("dd-mmm-yyyy"));
            Row top = sheet.createRow(0);
            top.createCell(0).setCellValue("{{title}}");
            top.createCell(1).setCellValue("{{day}}");
            top.getCell(1).setCellStyle(date);
            sheet.createRow(1).createCell(0).setCellValue(42);
            Row items = sheet.createRow(2);
            items.createCell(0).setCellValue("{{items.name}}");
            items.createCell(1).setCellValue("{{items.amount}}");
            sheet.createRow(3).createCell(0).setCellValue("Total");
            ByteArrayOutputStream out = new ByteArrayOutputStream();
            workbook.write(out);
            return out.toByteArray();
        }
    }
}
